from django.urls import path

from . import views

app_name = 'reports_api'

urlpatterns = [
    path('reports/', views.list_reports, name='list_reports'),
    path('reports/<str:code>/pdf/', views.export_pdf, name='export_pdf'),
]
