from django.contrib import admin
from .models import TemplateCategory, AwardTemplate, TemplateField, GeneratedDocument, GenerationLog

@admin.register(AwardTemplate)
class AwardTemplateAdmin(admin.ModelAdmin):
    list_display = ['name', 'document_type', 'file_name', 'file_size', 'is_active', 'created_at']
    list_filter = ['document_type', 'is_active']
    search_fields = ['name', 'file_name']
    readonly_fields = ['created_at', 'updated_at', 'file_size']
    
    fieldsets = (
        ('Основная информация', {
            'fields': ('name', 'description', 'document_type', 'category')
        }),
        ('Файл в БД', {
            'fields': ('file_name', 'file_size', 'file_data'),
            'classes': ('wide',)
        }),
        ('Настройки', {
            'fields': ('use_inflection', 'is_active')
        }),
        ('Даты', {
            'fields': ('created_at', 'updated_at'),
            'classes': ('collapse',)
        }),
    )