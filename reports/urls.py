"""URLs cho reports app."""
from django.urls import path
from reports.views import dashboard, zfv0001, zfv0002, zfv0003, zfv0004, zfv0005, zfv0007, zfv0010, zfv0011, zfv0012, zfv0015
from reports.api import pages as api_pages


app_name = 'reports'

urlpatterns = [
    # Dashboard
    path('', dashboard.dashboard_view, name='dashboard'),

    # ZFV0001 - Balance Sheet
    path('zfv001/', zfv0001.zfv0001_view, name='zfv001'),

    # Reports khác sẽ thêm dần ở đây:
    path('zfv002/', zfv0002.zfv0002_view, name='zfv002'),
    path('zfv003/', zfv0003.zfv0003_view, name='zfv003'),
    path('zfv004/', zfv0004.zfv0004_view, name='zfv004'),
    path('zfv005/', zfv0005.zfv0005_view, name='zfv005'),
    path('zfv007/', zfv0007.zfv0007_view, name='zfv007'),
    path('zfv010/', zfv0010.zfv0010_view, name='zfv010'),
    path('zfv011/', zfv0011.zfv0011_view, name='zfv011'),
    path('zfv012/', zfv0012.zfv0012_view, name='zfv012'),
    path('zfv015/', zfv0015.zfv0015_view, name='zfv015'),

    # Trang huong dan API (giong trang API cua Auto_SAP)
    path('api-docs/zfv004_client.py', api_pages.download_client_script, name='api_client_script'),
    path('<str:code>/api/', api_pages.api_doc_view, name='api_doc'),
]
