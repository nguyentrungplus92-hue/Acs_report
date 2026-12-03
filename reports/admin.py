"""Django Admin cho ACS Reports."""
from django.contrib import admin
from .models import (
    ReportConfig,
    UserGroup, GroupReportPermission,
    UserPermission, ReportPermission,
    ApiClient, ApiCallLog,
)


# ===================================================================
# Group Permission Inline
# ===================================================================

class GroupReportPermissionInline(admin.TabularInline):
    model = GroupReportPermission
    extra = 1
    fields = ['report', 'can_view', 'can_export_pdf', 'can_export_excel']
    autocomplete_fields = ['report']


@admin.register(UserGroup)
class UserGroupAdmin(admin.ModelAdmin):
    list_display = ['name', 'description', 'is_active',
                    'user_count', 'report_count', 'updated_at']
    list_filter = ['is_active']
    search_fields = ['name', 'description']
    list_editable = ['is_active']
    inlines = [GroupReportPermissionInline]

    def user_count(self, obj):
        return obj.users.count() or '-'
    user_count.short_description = "Số user"

    def report_count(self, obj):
        return obj.report_permissions.count() or '-'
    report_count.short_description = "Reports"


# ===================================================================
# User Permission Inline + Admin
# ===================================================================

class ReportPermissionInline(admin.TabularInline):
    model = ReportPermission
    extra = 0
    fields = ['report', 'can_view', 'can_export_pdf', 'can_export_excel']
    autocomplete_fields = ['report']
    verbose_name = "Report Permission (User-level - ghi đè Group)"
    verbose_name_plural = "Report Permissions (User-level - ghi đè Group)"


@admin.register(UserPermission)
class UserPermissionAdmin(admin.ModelAdmin):
    list_display = ['username', 'display_name', 'is_admin', 'allow_all_reports',
                    'group_list', 'report_count_display', 'company_codes_short', 'is_active']
    list_filter = ['is_admin', 'allow_all_reports', 'is_active', 'groups']
    search_fields = ['username', 'display_name', 'email']
    list_editable = ['is_admin', 'allow_all_reports', 'is_active']
    filter_horizontal = ['groups']
    inlines = [ReportPermissionInline]

    fieldsets = (
        ('Thông tin cơ bản', {
            'fields': ('username', 'display_name', 'email', 'is_active'),
        }),
        ('Quyền truy cập', {
            'fields': ('is_admin', 'allow_all_reports', 'groups'),
            'description': (
                '<b>Admin</b> có toàn quyền với mọi report (cả admin UI). '
                '<br><b>Cho phép tất cả báo cáo (*)</b>: mặc định cho phép user '
                'xem/export tất cả reports - bỏ tick để giới hạn theo Report Permissions ở dưới. '
                '<br><b>Nhóm</b> cung cấp quyền mặc định, có thể ghi đè bằng '
                'Report Permission bên dưới.'
            ),
        }),
        ('Phân quyền dữ liệu SAP', {
            'fields': ('allowed_company_codes', 'allowed_business_areas'),
            'description': 'Hạn chế dữ liệu user được xem theo Company Code / '
                           'Business Area. Dùng "*" để cho phép tất cả.',
        }),
    )

    def group_list(self, obj):
        groups = list(obj.groups.values_list('name', flat=True))
        return ', '.join(groups) if groups else '-'
    group_list.short_description = 'Nhóm'

    def report_count_display(self, obj):
        if obj.is_admin:
            return '(All - Admin)'
        if obj.allow_all_reports:
            return '(All - *)'
        return obj.get_accessible_reports().count() or '-'
    report_count_display.short_description = 'Reports'

    def company_codes_short(self, obj):
        if obj.is_admin:
            return '(All - Admin)'
        codes = obj._parse_text_list(obj.allowed_company_codes)
        if not codes:
            return '❌'
        if '*' in codes:
            return '* (All)'
        return ', '.join(codes[:3]) + ('...' if len(codes) > 3 else '')
    company_codes_short.short_description = 'Companies'


# ===================================================================
# Standalone Permission Admins
# ===================================================================

@admin.register(ReportPermission)
class ReportPermissionAdmin(admin.ModelAdmin):
    list_display = ['user', 'report', 'can_view', 'can_export_pdf', 'can_export_excel']
    list_filter = ['can_view', 'report']
    search_fields = ['user__username', 'report__code', 'report__name']
    list_editable = ['can_view', 'can_export_pdf', 'can_export_excel']
    autocomplete_fields = ['report']


@admin.register(GroupReportPermission)
class GroupReportPermissionAdmin(admin.ModelAdmin):
    list_display = ['group', 'report', 'can_view', 'can_export_pdf', 'can_export_excel']
    list_filter = ['group', 'report']
    search_fields = ['group__name', 'report__code', 'report__name']
    list_editable = ['can_view', 'can_export_pdf', 'can_export_excel']
    autocomplete_fields = ['report']


# ===================================================================
# Report Catalog
# ===================================================================

@admin.register(ReportConfig)
class ReportConfigAdmin(admin.ModelAdmin):
    list_display = ['code', 'name', 'view_name', 'status', 'updated_at']
    list_filter = ['status']
    search_fields = ['code', 'program_id', 'name']
    list_editable = ['status']


# ===================================================================
# Note: FSVersionNodeAdmin đã được LOẠI BỎ.
# FS Version giờ đọc trực tiếp từ SAP, không cần quản lý qua Admin.
# ===================================================================



# ===================================================================
# API Client
# ===================================================================

@admin.register(ApiClient)
class ApiClientAdmin(admin.ModelAdmin):
    list_display = ['name', 'is_active', 'masked_key', 'allowed_ips', 'allowed_output_dirs', 'created_at']
    list_filter = ['is_active']
    search_fields = ['name']

    def masked_key(self, obj):
        k = obj.api_key or ''
        return f"{k[:4]}…{k[-4:]}" if len(k) > 8 else '***'
    masked_key.short_description = 'API key'


@admin.register(ApiCallLog)
class ApiCallLogAdmin(admin.ModelAdmin):
    list_display = ['created_at', 'report_code', 'client', 'status', 'http_status', 'documents', 'duration', 'file_path']
    list_filter = ['status', 'report_code', 'client']
    search_fields = ['file_path', 'message']
    date_hierarchy = 'created_at'
    readonly_fields = [f.name for f in ApiCallLog._meta.fields]

    def has_add_permission(self, request):
        return False

    def has_change_permission(self, request, obj=None):
        return False
