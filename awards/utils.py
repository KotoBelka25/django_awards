import re
import io
import zipfile
from datetime import datetime
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import pandas as pd
# awards/utils.py
import re

# Загрузка pymorphy3 для склонения
try:
    import pymorphy3
    morph = pymorphy3.MorphAnalyzer()
    MORPH_AVAILABLE = True
    print("✅ pymorphy3 успешно загружен")
except ImportError:
    MORPH_AVAILABLE = False
    print("⚠️ pymorphy3 не установлен, склонение будет отключено")
except Exception as e:
    MORPH_AVAILABLE = False
    print(f"⚠️ Ошибка загрузки pymorphy3: {e}")

# Словарь падежей
CASE_MAP = {
    'nomn': 'nomn',   # Именительный
    'gent': 'gent',   # Родительный
    'datv': 'datv',   # Дательный
    'accs': 'accs',   # Винительный
    'ablt': 'ablt',   # Творительный
    'loct': 'loct',   # Предложный
}

def inflect_word(word, target_case, gender=None):
    """
    Склоняет слово в нужный падеж с учётом пола.
    
    Args:
        word: слово для склонения
        target_case: падеж (nomn, gent, datv, accs, ablt, loct)
        gender: 'male' или 'female' (опционально)
    """
    if not MORPH_AVAILABLE or not word or not isinstance(word, str):
        return word
    
    try:
        words = word.split()
        inflected_words = []
        
        for w in words:
            clean_word = re.sub(r'[^\w\-]', '', w)
            punctuation = re.sub(r'[\w\-]', '', w)
            
            if clean_word:
                parsed = morph.parse(clean_word)[0]
                
                # Пытаемся найти форму с правильным родом
                inflected = None
                if gender:
                    gender_tag = 'masc' if gender == 'male' else 'femn'
                    for form in parsed.lexeme:
                        tag_str = str(form.tag)
                        if target_case in tag_str and gender_tag in tag_str:
                            inflected = form
                            break
                
                # Если не нашли форму с родом, пробуем обычное склонение
                if not inflected:
                    inflected = parsed.inflect({target_case})
                
                if inflected:
                    inflected_words.append(inflected.word + punctuation)
                else:
                    inflected_words.append(w)
            else:
                inflected_words.append(w)
        
        return ' '.join(inflected_words)
    except Exception as e:
        print(f"Ошибка склонения '{word}': {e}")
        return word

def process_data_with_inflection(data_dict):
    """
    Обрабатывает данные, склоняя поля с суффиксами падежей.
    Пол используется ТОЛЬКО из столбца 'Пол' в Excel.
    """
    if not MORPH_AVAILABLE:
        print("⚠️ Склонение недоступно (pymorphy3 не установлен)")
        return data_dict
    
    processed_data = data_dict.copy()  # Сохраняем все исходные данные
    
    # === ОПРЕДЕЛЯЕМ ПОЛ ТОЛЬКО ИЗ EXCEL ===
    gender = None
    
    # Проверяем поле 'Пол' в данных Excel
    if 'Пол' in data_dict and data_dict['Пол']:
        raw_gender = str(data_dict['Пол']).lower().strip()
        if raw_gender in ['м', 'male', 'мужской', 'муж', 'm', 'man', '1']:
            gender = 'male'
            print(f"  [DEBUG] Пол из Excel: '{data_dict['Пол']}' -> male")
        elif raw_gender in ['ж', 'female', 'женский', 'жен', 'f', 'woman', '2']:
            gender = 'female'
            print(f"  [DEBUG] Пол из Excel: '{data_dict['Пол']}' -> female")
        else:
            print(f"  [ОШИБКА] Нераспознанное значение пола в Excel: '{data_dict['Пол']}'")
            print(f"  Используйте: м, мужской, male, ж, женский, female")
            gender = 'male'  # Значение по умолчанию
    else:
        print(f"  [ПРЕДУПРЕЖДЕНИЕ] Столбец 'Пол' отсутствует в Excel! Используем мужской род по умолчанию.")
        gender = 'male'  # Значение по умолчанию
    
    # Добавляем пол в обработанные данные
    processed_data['Пол'] = 'male' if gender == 'male' else 'female'
    
    # Обрабатываем каждый ключ в данных
    for key, value in data_dict.items():
        # Ищем суффиксы падежей в названии столбца
        match = re.match(r'(.+)_(nomn|gent|datv|accs|ablt|loct)$', key.lower())
        
        if match and isinstance(value, str) and value:
            base_name = match.group(1)
            case_suffix = match.group(2)
            target_case = CASE_MAP.get(case_suffix)
            
            if target_case:
                # Передаём пол в функцию склонения
                inflected_value = inflect_word(value, target_case, gender)
                # Сохраняем оригинальное имя поля без суффикса
                original_key = key.rsplit('_', 1)[0]
                processed_data[original_key] = inflected_value
                print(f"   Склоняем: '{value}' -> '{inflected_value}' (столбец: {key}, пол: {gender})")
            else:
                processed_data[key] = value
        else:
            # Если столбец без суффикса, оставляем как есть
            # (но уже скопировано в processed_data в начале функции)
            pass
    
    return processed_data

def replace_placeholders(doc, data):
    """Заменяет плейсхолдеры в документе Word"""
    # Замена в параграфах
    for paragraph in doc.paragraphs:
        for key, value in data.items():
            placeholder = f"{{{{{key}}}}}"
            if placeholder in paragraph.text:
                # Сохраняем форматирование
                if paragraph.runs:
                    # Берём первый run для сохранения стиля
                    first_run = paragraph.runs[0]
                    font_name = first_run.font.name
                    font_size = first_run.font.size
                    bold = first_run.font.bold
                    italic = first_run.font.italic
                    
                    # Очищаем и добавляем новый текст
                    paragraph.clear()
                    new_run = paragraph.add_run(paragraph.text.replace(placeholder, str(value)))
                    
                    # Восстанавливаем форматирование
                    if font_name:
                        new_run.font.name = font_name
                    if font_size:
                        new_run.font.size = font_size
                    if bold:
                        new_run.font.bold = bold
                    if italic:
                        new_run.font.italic = italic
                else:
                    paragraph.text = paragraph.text.replace(placeholder, str(value))
    
    # Замена в таблицах
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    for key, value in data.items():
                        placeholder = f"{{{{{key}}}}}"
                        if placeholder in paragraph.text:
                            if paragraph.runs:
                                first_run = paragraph.runs[0]
                                font_name = first_run.font.name
                                font_size = first_run.font.size
                                bold = first_run.font.bold
                                italic = first_run.font.italic
                                
                                paragraph.clear()
                                new_run = paragraph.add_run(paragraph.text.replace(placeholder, str(value)))
                                
                                if font_name:
                                    new_run.font.name = font_name
                                if font_size:
                                    new_run.font.size = font_size
                                if bold:
                                    new_run.font.bold = bold
                                if italic:
                                    new_run.font.italic = italic
                            else:
                                paragraph.text = paragraph.text.replace(placeholder, str(value))
    
    return doc

def replace_placeholders_preserve_formatting(doc, data):
    """
    Заменяет плейсхолдеры во всём документе с сохранением форматирования.
    Сохраняет: шрифт, размер, начертание (жирный, курсив), цвет.
    """
    from docx.oxml.ns import qn
    from docx.oxml import parse_xml
    
    def replace_in_paragraph(paragraph):
        if not paragraph.runs:
            return
        
        # Сохраняем форматирование каждого run
        runs_data = []
        for run in paragraph.runs:
            runs_data.append({
                'text': run.text,
                'font_name': run.font.name,
                'font_size': run.font.size,
                'bold': run.font.bold,
                'italic': run.font.italic,
                'underline': run.font.underline,
            })
        
        # Объединяем текст всех runs для поиска плейсхолдеров
        full_text = ''.join([r['text'] for r in runs_data])
        
        # Проверяем, нужно ли что-то заменять
        needs_replace = False
        for key in data.keys():
            if f"{{{{{key}}}}}" in full_text:
                needs_replace = True
                break
        
        if not needs_replace:
            return
        
        # Заменяем плейсхолдеры
        new_full_text = full_text
        for key, value in data.items():
            placeholder = f"{{{{{key}}}}}"
            if placeholder in new_full_text:
                new_full_text = new_full_text.replace(placeholder, str(value))
                print(f"   Замена: {placeholder} -> {value}")
        
        # Очищаем параграф
        paragraph.clear()
        
        # Создаём новый run с объединённым текстом
        new_run = paragraph.add_run(new_full_text)
        
        # Восстанавливаем форматирование из первого run
        if runs_data:
            first = runs_data[0]
            if first['font_name']:
                new_run.font.name = first['font_name']
            if first['font_size']:
                new_run.font.size = first['font_size']
            if first['bold']:
                new_run.font.bold = first['bold']
            if first['italic']:
                new_run.font.italic = first['italic']
            if first['underline']:
                new_run.font.underline = first['underline']
    
    # Заменяем в параграфах
    for paragraph in doc.paragraphs:
        replace_in_paragraph(paragraph)
    
    # Заменяем в таблицах
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    replace_in_paragraph(paragraph)
    
    return doc