from django import forms
from .models import UploadedTemplate

class TemplateUploadForm(forms.ModelForm):
    class Meta:
        model = UploadedTemplate
        fields = ['file']  # Убрали поле name
        widgets = {
            'file': forms.FileInput(attrs={'class': 'form-control', 'accept': '.docx'}),
        }