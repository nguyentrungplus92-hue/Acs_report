"""ACS Report - URL Configuration."""
from django.conf import settings
from django.contrib import admin
from django.urls import path, include, re_path
from django.views.static import serve


urlpatterns = [
    path('admin/', admin.site.urls),
    path('api/v1/', include('reports.api.urls')),
    # File tinh (CSS admin, icon...) khi chay bang Waitress (NSSM service).
    # runserver tu phuc vu /static/; Waitress thi khong -> doc tu STATIC_ROOT (chay collectstatic truoc).
    re_path(r'^static/(?P<path>.*)$', serve, {'document_root': settings.STATIC_ROOT}),
    path('', include('reports.urls')),
]
