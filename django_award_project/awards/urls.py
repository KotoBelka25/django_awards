from django.urls import path
from . import views

app_name = 'awards'

urlpatterns = [
    path('', views.index_view, name='index'),
    path('login/', views.login_view, name='login'),
    path('logout/', views.logout_view, name='logout'),
    path('help/', views.help_view, name='help'),
    
    # API маршруты
    path('api/templates/', views.get_templates_api, name='api_templates'),
    path('api/upload/', views.upload_template_view, name='api_upload'),
    path('api/delete/<int:template_id>/', views.delete_template_view, name='api_delete'),
    path('api/generate/', views.generate_view, name='api_generate'),
]