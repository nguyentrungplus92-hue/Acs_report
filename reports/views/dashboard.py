"""
Dashboard - hiển thị danh sách reports user được truy cập.

Chấp nhận 2 nguồn đăng nhập:
1. Django Admin (login trực tiếp qua /admin/)
2. SSO từ SCM_NAVI
"""
from django.shortcuts import render

from reports.services import get_user_perm_from_request, get_username_from_request


def dashboard_view(request):
    """Trang chủ - hiển thị danh sách reports user được xem."""
    username = get_username_from_request(request)
    
    if not username:
        # Chưa login bất kỳ cách nào
        return render(request, 'reports/no_login.html', status=401)

    # Lấy UserPermission (auto-create nếu là Django superuser)
    user_perm = get_user_perm_from_request(request)
    if not user_perm:
        return render(
            request, 'reports/no_permission.html',
            {
                'username': username,
                'reason': 'Tài khoản chưa được cấp quyền vào hệ thống. '
                          'Vui lòng liên hệ Admin để được cấp quyền.',
            },
            status=403,
        )

    # Lấy danh sách reports user được truy cập
    accessible_reports = user_perm.get_accessible_reports()
    
    reports_with_perm = []
    for report in accessible_reports:
        perm = user_perm.get_effective_permission(report)
        reports_with_perm.append({
            'report': report,
            'perm': perm,
        })

    return render(request, 'reports/dashboard.html', {
        'username': username,
        'user_perm': user_perm,
        'reports_with_perm': reports_with_perm,
        'api_codes': _api_codes(),
    })


def _api_codes():
    """Cac report co API xuat PDF (hien nut 'API' tren dashboard)."""
    from reports.api.views import REPORTS
    return set(REPORTS)
