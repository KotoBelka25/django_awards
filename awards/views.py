from django.shortcuts import render, redirect, get_object_or_404
from django.http import HttpResponse, JsonResponse
from django.contrib import messages
from django.conf import settings
from django.views.decorators.http import require_http_methods
from functools import wraps
import io
import zipfile
import pandas as pd
from docx import Document
import re

from .models import AwardTemplate, GenerationLog
from .utils import process_data_with_inflection, MORPH_AVAILABLE

# Декоратор для проверки авторизации
def login_required(view_func):
    @wraps(view_func)
    def wrapper(request, *args, **kwargs):
        if not request.session.get('authenticated'):
            return redirect('awards:login')
        return view_func(request, *args, **kwargs)
    return wrapper

# ========== ФУНКЦИЯ ДЛЯ ЗАМЕНЫ С СОХРАНЕНИЕМ ФОРМАТИРОВАНИЯ ==========
def replace_in_paragraph(paragraph, data):
    """
    Заменяет плейсхолдеры в параграфе с сохранением ТОЧНОГО регистра из Excel.
    """
    # Сохраняем форматирование первого run
    if not paragraph.runs:
        return
    
    first_run = paragraph.runs[0]
    font_name = first_run.font.name
    font_size = first_run.font.size
    bold = first_run.font.bold
    italic = first_run.font.italic
    underline = first_run.font.underline
    
    # Получаем полный текст параграфа
    full_text = paragraph.text
    
    # Проверяем, нужно ли что-то заменять
    needs_replace = False
    for key in data.keys():
        placeholder = f"{{{{{key}}}}}"
        if placeholder in full_text:
            needs_replace = True
            break
    
    if not needs_replace:
        return
    
    # Заменяем все плейсхолдеры, СОХРАНЯЯ регистр из data
    new_text = full_text
    for key, value in data.items():
        placeholder = f"{{{{{key}}}}}"
        if placeholder in new_text:
            # Просто преобразуем в строку, НЕ МЕНЯЯ регистр
            str_value = str(value) if value is not None else ""
            new_text = new_text.replace(placeholder, str_value)
            print(f"   Замена: {placeholder} -> {str_value} (регистр сохранён)")
    
    # Очищаем параграф и создаём новый run с сохранением форматирования
    paragraph.clear()
    new_run = paragraph.add_run(new_text)
    
    # Восстанавливаем форматирование
    if font_name:
        new_run.font.name = font_name
    if font_size:
        new_run.font.size = font_size
    if bold:
        new_run.font.bold = bold
    if italic:
        new_run.font.italic = italic
    if underline:
        new_run.font.underline = underline

# ========== СТРАНИЦЫ ==========

def login_view(request):
    """Страница входа"""
    if request.method == 'POST':
        password = request.POST.get('password')
        if password == getattr(settings, 'SIMPLE_AUTH_PASSWORD', 'admin123'):
            request.session['authenticated'] = True
            return redirect('awards:index')
        else:
            messages.error(request, 'Неверный пароль')
    return render(request, 'awards/login.html')

def logout_view(request):
    """Выход из системы"""
    request.session.flush()
    return redirect('awards:login')

def index_view(request):
    """Главная страница"""
    if not request.session.get('authenticated'):
        return redirect('awards:login')
    templates = AwardTemplate.objects.filter(is_active=True)
    return render(request, 'awards/index.html', {'templates': templates})

def help_view(request):
    """Страница инструкции"""
    if not request.session.get('authenticated'):
        return redirect('awards:login')
    return render(request, 'awards/help.html')

# ========== API ==========

def get_templates_api(request):
    """API: получить список шаблонов"""
    templates = AwardTemplate.objects.filter(is_active=True).values(
        'id', 'name', 'document_type'
    )
    return JsonResponse(list(templates), safe=False)

@require_http_methods(["POST"])
def upload_template_view(request):
    """Загружает новый шаблон"""
    try:
        name = request.POST.get('name')
        document_type = request.POST.get('document_type', 'other')
        file = request.FILES.get('file')
        
        if not name:
            return JsonResponse({'success': False, 'message': 'Введите название шаблона'}, status=400)
        
        if not file:
            return JsonResponse({'success': False, 'message': 'Выберите файл'}, status=400)
        
        if not file.name.endswith('.docx'):
            return JsonResponse({'success': False, 'message': 'Файл должен быть в формате .docx'}, status=400)
        
        template = AwardTemplate.objects.create(
            name=name,
            file=file,
            document_type=document_type,
            is_active=True
        )
        
        return JsonResponse({
            'success': True,
            'message': f'Шаблон "{name}" успешно загружен',
            'template': {
                'id': template.id,
                'name': template.name,
                'document_type': template.document_type
            }
        })
        
    except Exception as e:
        import traceback
        traceback.print_exc()
        return JsonResponse({'success': False, 'message': str(e)}, status=500)

def delete_template_view(request, template_id):
    """Удаляет шаблон"""
    try:
        template = AwardTemplate.objects.get(id=template_id)
        template.delete()
        return JsonResponse({'success': True, 'message': 'Шаблон удалён'})
    except AwardTemplate.DoesNotExist:
        return JsonResponse({'success': False, 'message': 'Шаблон не найден'}, status=404)

# ========== ГЛАВНАЯ ФУНКЦИЯ ГЕНЕРАЦИИ ==========
def generate_view(request):
    """Генерация документов с сохранением форматирования"""
    if request.method != 'POST':
        return JsonResponse({'success': False, 'message': 'Метод не разрешён'}, status=405)
    
    template_id = request.POST.get('template_id')
    if not template_id:
        return JsonResponse({'success': False, 'message': 'Шаблон не выбран'}, status=400)
    
    try:
        template = AwardTemplate.objects.get(id=template_id)
    except AwardTemplate.DoesNotExist:
        return JsonResponse({'success': False, 'message': 'Шаблон не найден'}, status=404)
    
    if 'excel_file' not in request.FILES:
        return JsonResponse({'success': False, 'message': 'Excel файл не загружен'}, status=400)
    
    excel_file = request.FILES['excel_file']
    
    try:
        df = pd.read_excel(io.BytesIO(excel_file.read()))
        
        if df.empty:
            return JsonResponse({'success': False, 'message': 'Excel файл пуст'}, status=400)
        
        output_streams = []
        
        for index, row in df.iterrows():
            raw_data = row.to_dict()
            
            # Применяем склонение
            processed_data = process_data_with_inflection(raw_data)
            
            # === КЛЮЧЕВОЕ ИСПРАВЛЕНИЕ: исправляем регистр после склонения ===
            processed_data = fix_names_case(processed_data)
            
            # Создаём временный файл в памяти из бинарных данных
            template_file = io.BytesIO(template.file_data)
            doc = Document(template_file)
            
            # Заменяем плейсхолдеры с сохранением форматирования
            doc = replace_in_document(doc, processed_data)
            
            # Сохраняем в память
            output_stream = io.BytesIO()
            doc.save(output_stream)
            output_stream.seek(0)
            output_streams.append((output_stream, processed_data))
            
            # Логируем
            recipient = processed_data.get('Фамилия', processed_data.get('fio', processed_data.get('name', 'Неизвестно')))
            GenerationLog.objects.create(
                template=template,
                recipient_name=recipient,
                ip_address=request.META.get('REMOTE_ADDR', '')
            )
        
        # Формируем ответ
        if len(output_streams) == 1:
            stream, data = output_streams[0]
            response = HttpResponse(
                stream.getvalue(),
                content_type='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
            )
            recipient_name = data.get('Фамилия', data.get('fio', data.get('name', 'document')))
            filename = f"{template.document_type}_{recipient_name}.docx"
            filename = ''.join(c for c in filename if c.isalnum() or c in '._-')
            response['Content-Disposition'] = f'attachment; filename="{filename}"'
            return response
        else:
            zip_stream = io.BytesIO()
            with zipfile.ZipFile(zip_stream, 'w') as zf:
                for i, (stream, data) in enumerate(output_streams):
                    recipient_name = data.get('Фамилия', data.get('fio', data.get('name', f'doc_{i+1}')))
                    filename = f"{template.document_type}_{recipient_name}.docx"
                    filename = ''.join(c for c in filename if c.isalnum() or c in '._-')
                    zf.writestr(filename, stream.getvalue())
            
            zip_stream.seek(0)
            response = HttpResponse(
                zip_stream.getvalue(),
                content_type='application/zip'
            )
            response['Content-Disposition'] = f'attachment; filename="{template.document_type}_пакет.zip"'
            return response
            
    except Exception as e:
        import traceback
        traceback.print_exc()
        return JsonResponse({'success': False, 'message': str(e)}, status=500)


def fix_names_case(data):
    """
    Исправляет регистр для полей Фамилия, Имя, Отчество
    Даже если они уже были изменены склонением
    """
    for field in ['Фамилия', 'Имя', 'Отчество']:
        if field in data and data[field]:
            value = str(data[field])
            if len(value) == 1:
                data[field] = value.upper()
            else:
                # Первая буква заглавная, остальные как есть (уже строчные)
                data[field] = value[0].upper() + value[1:]
    return data


def replace_in_paragraph(paragraph, data):
    """
    Заменяет плейсхолдеры, сохраняя форматирование и регистр
    """
    text = paragraph.text
    
    # Проверяем, есть ли плейсхолдеры
    has_placeholder = False
    for key in data:
        if f'{{{{{key}}}}}' in text:
            has_placeholder = True
            break
    
    if not has_placeholder:
        return
    
    # Выполняем замену
    new_text = text
    for key, value in data.items():
        placeholder = f'{{{{{key}}}}}'
        if placeholder in new_text:
            value_str = str(value) if value is not None else ''
            new_text = new_text.replace(placeholder, value_str)
    
    # Меняем текст в первом run (сохраняем форматирование)
    if paragraph.runs:
        paragraph.runs[0].text = new_text
        for run in paragraph.runs[1:]:
            run.text = ''
    else:
        paragraph.add_run(new_text)


def replace_in_document(doc, data):
    """
    Заменяет плейсхолдеры во всём документе
    """
    # Заменяем в параграфах
    for paragraph in doc.paragraphs:
        replace_in_paragraph(paragraph, data)
    
    # Заменяем в таблицах
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    replace_in_paragraph(paragraph, data)
    
    return doc
    
@require_http_methods(["POST"])
def upload_template_view(request):
    """Загружает новый шаблон в базу данных"""
    try:
        name = request.POST.get('name')
        document_type = request.POST.get('document_type', 'other')
        file = request.FILES.get('file')
        
        if not name:
            return JsonResponse({'success': False, 'message': 'Введите название шаблона'}, status=400)
        
        if not file:
            return JsonResponse({'success': False, 'message': 'Выберите файл'}, status=400)
        
        if not file.name.endswith('.docx'):
            return JsonResponse({'success': False, 'message': 'Файл должен быть в формате .docx'}, status=400)
        
        # Читаем файл в бинарные данные
        file_data = file.read()
        file_size = len(file_data)
        
        # Сохраняем в базу данных
        template = AwardTemplate.objects.create(
            name=name,
            document_type=document_type,
            file_data=file_data,  # Сохраняем бинарные данные
            file_name=file.name,
            file_size=file_size,
            is_active=True
        )
        
        return JsonResponse({
            'success': True,
            'message': f'Шаблон "{name}" успешно загружен в БД',
            'template': {
                'id': template.id,
                'name': template.name,
                'document_type': template.document_type,
                'file_name': template.file_name,
                'file_size': template.file_size
            }
        })
        
    except Exception as e:
        import traceback
        traceback.print_exc()
        return JsonResponse({'success': False, 'message': str(e)}, status=500)
    
def download_template(request, template_id):
    """Скачать шаблон из базы данных"""
    template = get_object_or_404(AwardTemplate, id=template_id)
    
    response = HttpResponse(
        template.file_data,
        content_type='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    )
    response['Content-Disposition'] = f'attachment; filename="{template.file_name}"'
    return response