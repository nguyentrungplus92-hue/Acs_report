"""
Decorators cho phân quyền report.

Usage:
    @require_report_permission('ZRFV0001', action='view')
    def zfv0001_view(request):
        # request.user_perm + request.report_config + request.effective_perm có sẵn
        ...
"""
from functools import wraps
from django.http import JsonResponse
from django.shortcuts import render

from .models import ReportConfig
from .services import get_user_perm_from_request, get_username_from_request


def require_login(view_func):
    """Yêu cầu user đã đăng nhập từ chương trình mẹ."""
    @wraps(view_func)
    def wrapper(request, *args, **kwargs):
        if not get_username_from_request(request):
            return render(request, 'reports/no_login.html', status=401)
        return view_func(request, *args, **kwargs)
    return wrapper


def require_report_permission(report_code, action='view'):
    """
    Yêu cầu user có quyền với report cụ thể.
    
    Args:
        report_code: vd "ZRFV0001"
        action: 'view' | 'export_pdf' | 'export_excel'
    """
    valid_actions = {'view', 'export_pdf', 'export_excel'}
    if action not in valid_actions:
        raise ValueError(f"action phải là một trong {valid_actions}")
    
    def decorator(view_func):
        @wraps(view_func)
        def wrapper(request, *args, **kwargs):
            # 1. Login check
            username = get_username_from_request(request)
            if not username:
                return render(request, 'reports/no_login.html', status=401)
            
            # 2. UserPermission
            user_perm = get_user_perm_from_request(request)
            if not user_perm:
                return render(
                    request, 'reports/no_permission.html',
                    {
                        'username': username,
                        'reason': 'Tài khoản chưa được cấp quyền vào hệ thống',
                    },
                    status=403,
                )
            
            # 3. Report config
            try:
                report = ReportConfig.objects.get(code=report_code, status='active')
            except ReportConfig.DoesNotExist:
                return render(
                    request, 'reports/no_permission.html',
                    {
                        'username': username,
                        'reason': f'Report {report_code} không tồn tại hoặc đã bị tắt',
                    },
                    status=404,
                )
            
            # 4. Permission check
            perm = user_perm.get_effective_permission(report)
            action_key = f'can_{action}'
            
            if not perm or not perm.get(action_key, False):
                return render(
                    request, 'reports/no_permission.html',
                    {
                        'username': username,
                        'reason': f'Bạn không có quyền {action} cho report {report.name}',
                        'report': report,
                    },
                    status=403,
                )
            
            # 5. Inject vào request
            request.user_perm = user_perm
            request.report_config = report
            request.effective_perm = perm
            
            return view_func(request, *args, **kwargs)
        return wrapper
    return decorator


def require_company_access(param_name='bukrs'):
    """
    Yêu cầu user có quyền truy cập Company Code.
    Tương đương AUTHORITY-CHECK 'F_BKPF_BUK' trong SAP.
    """
    def decorator(view_func):
        @wraps(view_func)
        def wrapper(request, *args, **kwargs):
            bukrs = request.POST.get(param_name) or request.GET.get(param_name)
            
            if not bukrs:
                return view_func(request, *args, **kwargs)
            
            user_perm = getattr(request, 'user_perm', None) or get_user_perm_from_request(request)
            if not user_perm:
                return JsonResponse({'error': 'Chưa đăng nhập'}, status=401)
            
            if not user_perm.can_access_company_code(bukrs):
                return render(
                    request, 'reports/no_permission.html',
                    {
                        'username': user_perm.username,
                        'reason': f'Bạn không có quyền truy cập Company Code {bukrs}',
                    },
                    status=403,
                )
            
            return view_func(request, *args, **kwargs)
        return wrapper
    return decorator
