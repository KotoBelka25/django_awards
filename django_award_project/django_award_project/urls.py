from django.contrib import admin
from django.urls import path, include
from django.conf import settings
from django.conf.urls.static import static
from awards import views as awards_views

urlpatterns = [
    path('admin/', admin.site.urls),
    path('login/', awards_views.login_view, name='login'),  # Добавьте эту строку
    path('logout/', awards_views.logout_view, name='logout'),  # Добавьте эту строку
    path('', include('awards.urls')),
]

if settings.DEBUG:
    urlpatterns += static(settings.MEDIA_URL, document_root=settings.MEDIA_ROOT)