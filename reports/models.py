"""
App models cho ACS Reports - Phân quyền & Report catalog.

Hierarchy phân quyền:
    Admin > User Report Permission > Group Report Permission > None
"""
from django.db import models


# ===================================================================
# Report Catalog
# ===================================================================

class ReportConfig(models.Model):
    """
    Catalog các SAP Report đã port từ ABAP.
    Mỗi entry = 1 chương trình (vd ZRFV0001).
    """
    
    STATUS_CHOICES = [
        ('active', 'Đang hoạt động'),
        ('paused', 'Tạm dừng'),
    ]
    
    code = models.CharField(
        "Report Code", max_length=20, unique=True,
        help_text="ID chương trình ABAP gốc, vd: ZRFV0001",
    )
    program_id = models.CharField(
        "ABAP Program ID", max_length=20, blank=True,
    )
    name = models.CharField("Tên báo cáo", max_length=200)
    description = models.TextField("Mô tả", blank=True)
    
    view_name = models.CharField(
        "Django View Name", max_length=100,
        help_text="Named URL, vd: 'reports:zfv0001'",
    )
    
    status = models.CharField(
        "Trạng thái", max_length=20,
        choices=STATUS_CHOICES, default='active',
    )
    
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ['code']
        verbose_name = "Report Config"
        verbose_name_plural = "Report Configs"

    def __str__(self):
        return f"{self.code} - {self.name}"


# ===================================================================
# User Group
# ===================================================================

class UserGroup(models.Model):
    """Nhóm người dùng - dùng để gán quyền chung cho nhiều user."""
    
    name = models.CharField("Tên nhóm", max_length=100, unique=True)
    description = models.TextField("Mô tả", blank=True)
    is_active = models.BooleanField("Kích hoạt", default=True)
    
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)
    
    class Meta:
        verbose_name = "Nhóm người dùng"
        verbose_name_plural = "Nhóm người dùng"
        ordering = ['name']
    
    def __str__(self):
        return self.name
    
    def get_accessible_reports(self):
        report_ids = self.report_permissions.values_list('report_id', flat=True)
        return ReportConfig.objects.filter(id__in=report_ids, status='active')


class GroupReportPermission(models.Model):
    """Quyền của group với từng report."""
    
    group = models.ForeignKey(
        UserGroup, on_delete=models.CASCADE,
        related_name='report_permissions',
    )
    report = models.ForeignKey(
        ReportConfig, on_delete=models.CASCADE,
        related_name='group_permissions',
    )
    
    can_view = models.BooleanField("Được xem", default=True)
    can_export_pdf = models.BooleanField("Được export PDF", default=True)
    can_export_excel = models.BooleanField("Được export Excel", default=True)
    
    class Meta:
        verbose_name = "Group Report Permission"
        verbose_name_plural = "Group Report Permissions"
        unique_together = ['group', 'report']
    
    def __str__(self):
        perms = []
        if self.can_view: perms.append('Xem')
        if self.can_export_pdf: perms.append('PDF')
        if self.can_export_excel: perms.append('Excel')
        return f"{self.group.name} - {self.report.code}: {', '.join(perms) or '(không có quyền)'}"


# ===================================================================
# User Permission
# ===================================================================

class UserPermission(models.Model):
    """
    Thông tin user và quyền.
    Link với chương trình mẹ (SCM_NAVI) qua username.
    """
    
    username = models.CharField(
        "Username", max_length=100, unique=True,
        help_text="Username từ chương trình mẹ (SCM_NAVI)",
    )
    display_name = models.CharField("Tên hiển thị", max_length=200, blank=True)
    email = models.EmailField("Email", blank=True)
    
    is_admin = models.BooleanField(
        "Quyền Admin", default=False,
        help_text="Cho phép truy cập Admin + xem TẤT CẢ reports",
    )
    is_active = models.BooleanField("Kích hoạt", default=True)
    
    # Wildcard cho TAT CA reports - khi True, user co quyen full
    # tren MOI report ma khong can tao ReportPermission rieng le.
    # Khi can restrict, set False roi them ReportPermission cu the.
    allow_all_reports = models.BooleanField(
        "Cho phép tất cả báo cáo (*)",
        default=True,
        help_text=(
            "Mặc định cho phép user xem/export tất cả reports. "
            "Bỏ tick để giới hạn theo từng report cụ thể "
            "(qua Report Permissions ở dưới)."
        ),
    )
    
    groups = models.ManyToManyField(
        UserGroup, blank=True,
        related_name='users', verbose_name="Nhóm",
    )
    
    # Phân quyền dữ liệu SAP-specific
    allowed_company_codes = models.TextField(
        "Company Codes được phép", blank=True,
        help_text="Mỗi dòng 1 mã, vd:\nV010\nV020\n* (= tất cả)",
    )
    allowed_business_areas = models.TextField(
        "Business Areas được phép", blank=True,
        help_text="Mỗi dòng 1 mã, để trống = tất cả",
    )
    
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)
    
    class Meta:
        verbose_name = "User Permission"
        verbose_name_plural = "User Permissions"
        ordering = ['username']
    
    def __str__(self):
        admin_tag = " [ADMIN]" if self.is_admin else ""
        groups_str = ", ".join(self.groups.values_list('name', flat=True))
        return f"{self.username}{admin_tag}" + (f" ({groups_str})" if groups_str else "")
    
    # =================================================================
    # Permission lookup methods
    # =================================================================
    
    def get_report_permission(self, report):
        try:
            return self.report_permissions.get(report=report)
        except ReportPermission.DoesNotExist:
            return None
    
    def get_group_report_permission(self, report):
        for group in self.groups.filter(is_active=True):
            try:
                return group.report_permissions.get(report=report)
            except GroupReportPermission.DoesNotExist:
                continue
        return None
    
    def get_effective_permission(self, report):
        """
        Logic phan quyen theo thu tu uu tien:
        1. Admin → full quyen tren moi report
        2. allow_all_reports (wildcard *) → full quyen tren moi report
        3. User-specific ReportPermission → quyen rieng le
        4. Group ReportPermission → quyen tu group
        5. None → khong co quyen
        """
        if self.is_admin:
            return {
                'can_view': True,
                'can_export_pdf': True,
                'can_export_excel': True,
                'source': 'admin',
            }
        
        # Wildcard: cho phep tat ca reports
        if self.allow_all_reports:
            return {
                'can_view': True,
                'can_export_pdf': True,
                'can_export_excel': True,
                'source': 'wildcard',
            }
        
        user_perm = self.get_report_permission(report)
        if user_perm:
            return self._perm_to_dict(user_perm, 'user_report')
        
        group_perm = self.get_group_report_permission(report)
        if group_perm:
            return self._perm_to_dict(group_perm, 'group_report')
        
        return None
    
    @staticmethod
    def _perm_to_dict(perm, source):
        return {
            'can_view': perm.can_view,
            'can_export_pdf': perm.can_export_pdf,
            'can_export_excel': perm.can_export_excel,
            'source': source,
        }
    
    def can_access_report(self, report):
        perm = self.get_effective_permission(report)
        return perm is not None and perm.get('can_view', False)
    
    def can_access_company_code(self, bukrs):
        """Tương đương AUTHORITY-CHECK 'F_BKPF_BUK' trong SAP."""
        if self.is_admin:
            return True
        codes = self._parse_text_list(self.allowed_company_codes)
        if not codes:
            return False
        if '*' in codes:
            return True
        return bukrs in codes
    
    def get_allowed_business_areas(self):
        if self.is_admin:
            return []
        return self._parse_text_list(self.allowed_business_areas)
    
    @staticmethod
    def _parse_text_list(text):
        if not text:
            return []
        return [x.strip() for x in text.strip().split('\n') if x.strip()]
    
    def get_accessible_reports(self):
        from django.db.models import Q
        
        # Admin va wildcard: thay tat ca reports active
        if self.is_admin or self.allow_all_reports:
            return ReportConfig.objects.filter(status='active')
        
        user_report_ids = set(self.report_permissions.values_list('report_id', flat=True))
        group_report_ids = set()
        for group in self.groups.filter(is_active=True):
            group_report_ids.update(
                group.report_permissions.values_list('report_id', flat=True)
            )
        
        all_report_ids = user_report_ids | group_report_ids
        return ReportConfig.objects.filter(
            id__in=all_report_ids, status='active',
        )


class ReportPermission(models.Model):
    """Quyền user-level cho từng report (override group)."""
    
    user = models.ForeignKey(
        UserPermission, on_delete=models.CASCADE,
        related_name='report_permissions',
    )
    report = models.ForeignKey(
        ReportConfig, on_delete=models.CASCADE,
        related_name='user_permissions',
    )
    
    can_view = models.BooleanField("Được xem", default=True)
    can_export_pdf = models.BooleanField("Được export PDF", default=True)
    can_export_excel = models.BooleanField("Được export Excel", default=True)
    
    class Meta:
        verbose_name = "Report Permission"
        verbose_name_plural = "Report Permissions"
        unique_together = ['user', 'report']
    
    def __str__(self):
        return f"{self.user.username} - {self.report.code}"


# ===================================================================
# Note: FSVersionNode đã được LOẠI BỎ.
# Cây FS Version giờ đọc real-time từ SAP qua RFC 
# (FAGL_011ZC + FAGL_011PC) trong reports/sap_client.py.
# ===================================================================

