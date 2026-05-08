"""URLs cho reports app."""
from django.urls import path
from reports.views import dashboard, zfv0001, zfv0002, zfv0003, zfv0004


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
]
