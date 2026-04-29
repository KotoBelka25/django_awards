from django.db import models
from django.utils import timezone

class TemplateCategory(models.Model):
    """Категория шаблонов"""
    name = models.CharField(max_length=100, unique=True, verbose_name='Название')
    description = models.TextField(blank=True, verbose_name='Описание')
    icon = models.CharField(max_length=50, blank=True, verbose_name='Иконка')
    sort_order = models.IntegerField(default=0, verbose_name='Порядок')
    is_active = models.BooleanField(default=True, verbose_name='Активна')
    created_at = models.DateTimeField(auto_now_add=True)
    
    class Meta:
        verbose_name = 'Категория'
        verbose_name_plural = 'Категории'
        ordering = ['sort_order', 'name']
    
    def __str__(self):
        return self.name

"""Шаблон документа (хранится в БД)"""
class AwardTemplate(models.Model):
    DOCUMENT_TYPES = [
        ('gramota', 'Грамота'),
        ('diploma', 'Диплом'),
        ('thankyou', 'Благодарственное письмо'),
        ('certificate', 'Сертификат'),
        ('order', 'Приказ'),
        ('other', 'Другое'),
    ]
    
    name = models.CharField(max_length=255, verbose_name='Название')
    description = models.TextField(blank=True, verbose_name='Описание')
    file_data = models.BinaryField(verbose_name='Файл шаблона (бинарные данные)', null=True, blank=True)
    file_name = models.CharField(max_length=255, blank=True, verbose_name='Имя файла')
    file_size = models.IntegerField(default=0, verbose_name='Размер файла (байты)')
    
    document_type = models.CharField(max_length=50, choices=DOCUMENT_TYPES, default='other', verbose_name='Тип документа')
    category = models.ForeignKey(TemplateCategory, on_delete=models.SET_NULL, null=True, blank=True, verbose_name='Категория')
    
    use_inflection = models.BooleanField(default=True, verbose_name='Использовать склонение')
    is_active = models.BooleanField(default=True, verbose_name='Активен')
    
    version = models.IntegerField(default=1, verbose_name='Версия')
    parent_template = models.ForeignKey('self', on_delete=models.SET_NULL, null=True, blank=True, verbose_name='Родительский шаблон')
    
    created_by = models.CharField(max_length=100, blank=True, verbose_name='Создал')
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)
    
    class Meta:
        verbose_name = 'Шаблон'
        verbose_name_plural = 'Шаблоны'
        ordering = ['-created_at']
    
    def __str__(self):
        return self.name

class TemplateField(models.Model):
    """Поля шаблона (плейсхолдеры)"""
    FIELD_TYPES = [
        ('text', 'Текст'),
        ('number', 'Число'),
        ('date', 'Дата'),
        ('email', 'Email'),
        ('phone', 'Телефон'),
    ]
    
    INFLECTION_CASES = [
        ('nomn', 'Именительный (кто? что?)'),
        ('gent', 'Родительный (кого? чего?)'),
        ('datv', 'Дательный (кому? чему?)'),
        ('accs', 'Винительный (кого? что?)'),
        ('ablt', 'Творительный (кем? чем?)'),
        ('loct', 'Предложный (о ком? о чём?)'),
    ]
    
    template = models.ForeignKey(AwardTemplate, on_delete=models.CASCADE, related_name='fields', verbose_name='Шаблон')
    field_name = models.CharField(max_length=100, verbose_name='Название поля')
    field_description = models.TextField(blank=True, verbose_name='Описание')
    field_type = models.CharField(max_length=50, choices=FIELD_TYPES, default='text', verbose_name='Тип поля')
    is_required = models.BooleanField(default=True, verbose_name='Обязательное')
    default_value = models.TextField(blank=True, verbose_name='Значение по умолчанию')
    example_value = models.TextField(blank=True, verbose_name='Пример значения')
    
    # Склонение
    needs_inflection = models.BooleanField(default=False, verbose_name='Требует склонения')
    inflection_cases = models.CharField(max_length=100, blank=True, verbose_name='Доступные падежи')
    
    sort_order = models.IntegerField(default=0, verbose_name='Порядок')
    created_at = models.DateTimeField(auto_now_add=True)
    
    class Meta:
        verbose_name = 'Поле шаблона'
        verbose_name_plural = 'Поля шаблонов'
        ordering = ['sort_order', 'field_name']
    
    def __str__(self):
        return f"{self.template.name} - {self.field_name}"


class GeneratedDocument(models.Model):
    """Сгенерированный документ"""
    STATUS_CHOICES = [
        ('success', 'Успешно'),
        ('error', 'Ошибка'),
        ('pending', 'В процессе'),
    ]
    
    template = models.ForeignKey(AwardTemplate, on_delete=models.CASCADE, verbose_name='Шаблон')
    recipient_name = models.CharField(max_length=255, verbose_name='Получатель')
    document_file = models.FileField(upload_to='generated/', blank=True, null=True, verbose_name='Файл документа')
    source_data = models.JSONField(default=dict, verbose_name='Исходные данные')
    
    status = models.CharField(max_length=50, default='success', choices=STATUS_CHOICES, verbose_name='Статус')
    error_message = models.TextField(blank=True, verbose_name='Сообщение об ошибке')
    
    generated_by = models.CharField(max_length=100, blank=True, verbose_name='Кто сгенерировал')
    ip_address = models.GenericIPAddressField(null=True, blank=True, verbose_name='IP адрес')
    session_id = models.CharField(max_length=100, blank=True, verbose_name='ID сессии')
    
    generated_at = models.DateTimeField(auto_now_add=True)
    downloaded_at = models.DateTimeField(null=True, blank=True, verbose_name='Дата скачивания')
    
    class Meta:
        verbose_name = 'Сгенерированный документ'
        verbose_name_plural = 'Сгенерированные документы'
        ordering = ['-generated_at']
    
    def __str__(self):
        return f"{self.template.name} - {self.recipient_name} - {self.generated_at}"


class GenerationLog(models.Model):
    """Лог генерации документов"""
    recipient_name = models.CharField(max_length=255, verbose_name='Получатель', blank=True, default='')
    template = models.ForeignKey(AwardTemplate, on_delete=models.CASCADE, verbose_name='Шаблон')
    excel_file_name = models.CharField(max_length=255, blank=True, verbose_name='Имя Excel файла')
    row_count = models.IntegerField(default=0, verbose_name='Количество строк')
    document_count = models.IntegerField(default=0, verbose_name='Количество документов')
    
    status = models.CharField(max_length=50, default='started', verbose_name='Статус')
    error_message = models.TextField(blank=True, verbose_name='Ошибка')
    processing_time_ms = models.IntegerField(null=True, blank=True, verbose_name='Время обработки (мс)')
    
    generated_by = models.CharField(max_length=100, blank=True, verbose_name='Кто сгенерировал')
    ip_address = models.GenericIPAddressField(null=True, blank=True, verbose_name='IP адрес')
    
    started_at = models.DateTimeField(auto_now_add=True)
    completed_at = models.DateTimeField(null=True, blank=True, verbose_name='Время завершения')
    
    class Meta:
        verbose_name = 'Лог генерации'
        verbose_name_plural = 'Логи генерации'
        ordering = ['-started_at']
    
    def __str__(self):
        return f"{self.template.name} - {self.started_at}"
    
