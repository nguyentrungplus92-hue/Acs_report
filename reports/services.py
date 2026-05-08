"""
Helper functions cho Authorization.

Khi user truy cập dashboard:
- Nếu là Django superuser → auto-create UserPermission với is_admin=True
- User từ SCM_NAVI → phải có UserPermission sẵn (Admin tự cấp qua Admin UI)
"""
from .models import UserPermission


def get_username_from_request(request):
    """Lấy username từ request (đã được ParentSessionMiddleware set)."""
    return getattr(request, 'parent_username', '') or ''


def get_user_permission(username, request=None):
    """
    Lấy UserPermission theo username.
    
    Nếu user là Django superuser và chưa có UserPermission → tự tạo với quyền Admin.
    """
    if not username:
        return None
    
    try:
        return UserPermission.objects.get(username=username, is_active=True)
    except UserPermission.DoesNotExist:
        # Nếu user là Django superuser, auto-create UserPermission
        if request is not None and _is_django_superuser(request, username):
            return _create_admin_permission(username, request)
        return None


def _is_django_superuser(request, username):
    """Check user có phải Django superuser không."""
    if not hasattr(request, 'user') or not request.user.is_authenticated:
        return False
    if request.user.username != username:
        return False
    return request.user.is_superuser


def _create_admin_permission(username, request):
    """Auto-create UserPermission với quyền Admin cho Django superuser."""
    display_name = ''
    email = ''
    
    if hasattr(request, 'user') and request.user.is_authenticated:
        full_name = request.user.get_full_name()
        display_name = full_name or username
        email = request.user.email or ''
    
    perm = UserPermission.objects.create(
        username=username,
        display_name=display_name,
        email=email,
        is_admin=True,
        is_active=True,
        allowed_company_codes='*',
    )
    return perm


def get_user_perm_from_request(request):
    """Shortcut: lấy UserPermission trực tiếp từ request."""
    username = get_username_from_request(request)
    return get_user_permission(username, request=request)
