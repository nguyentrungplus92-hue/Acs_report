# ACS Reports

Hệ thống báo cáo SAP ABAP được port sang Django web platform.

## Cấu trúc

```
Acs_report/
├── acs_report/              Django config (settings, urls, wsgi)
├── reports/                 App chính
│   ├── core.py              🎯 Framework dùng chung (1 file)
│   ├── zfv0001.py           📊 ZFV0001 - Balance Sheet (1 file, port từ ZRFV0001)
│   ├── views/               Views (mỗi report 1 file)
│   │   ├── dashboard.py
│   │   └── zfv0001.py       View cho ZFV0001
│   ├── models.py            App models (UserPermission, ReportConfig...)
│   ├── sap_models.py        SAP read-only models (T001, GLT0...)
│   ├── middleware.py        SSO với SCM_NAVI
│   ├── decorators.py        @require_report_permission
│   └── admin.py
├── templates/reports/
│   ├── base.html
│   ├── dashboard.html
│   ├── no_login.html
│   ├── no_permission.html
│   └── zfv0001/             Templates riêng của ZFV0001
│       ├── selection_screen.html
│       └── report.html
├── manage.py
└── requirements.txt
```

## Naming convention

| Thành phần | Format | Lý do |
|-----------|--------|-------|
| **Python file** | lowercase: `zfv0001.py` | PEP 8 |
| **URL path** | `/reports/zfv0001/` | RESTful |
| **URL name** | `reports:zfv0001` | Django reverse() |
| **ABAP reference** | `ZRFV0001` (comment) | Truy nguồn gốc |

## Nội dung `reports/zfv0001.py`

File gộp tất cả logic của report ZFV0001:

1. **DATA CLASSES** - BalanceSheetParams, BSLineItem, BSPage...
2. **FORM** - BalanceSheetParamsForm (Selection Screen)
3. **AGGREGATOR** - BalanceSheetAggregator (EDIT_DATA_RTN logic)
4. **REPORT** - BalanceSheetReport(BaseReport) - main class
5. **EXCEL RENDERER** - BalanceSheetExcelRenderer

## Thêm Report mới (vd ZFV0002 - P&L)

Chỉ cần **2 files + 1 folder template**:

```
reports/
├── zfv0002.py              ← Tạo mới (gộp tất cả logic)
└── views/
    └── zfv0002.py          ← View

templates/reports/
└── zfv0002/                ← Tạo folder mới
    ├── selection_screen.html
    └── report.html
```

Rồi add route trong `reports/urls.py`:
```python
path('zfv0002/', zfv0002.zfv0002_view, name='zfv0002'),
```

Và insert ReportConfig qua Django Admin với `code='ZRFV0002'`, `view_name='reports:zfv0002'`.

## Setup

```bash
# 1. Tạo venv & cài deps
python -m venv venv
venv\Scripts\activate
pip install -r requirements.txt

# 2. Tạo DB ACS_Reports trên Postgres
# (dùng pgAdmin hoặc psql)

# 3. Migration
python manage.py makemigrations reports
python manage.py migrate

# 4. Tạo superuser (để login Django Admin)
python manage.py createsuperuser

# 5. Sync FS Version sample (cho test)
python manage.py sync_fs_version --versn PCV1

# 6. Run server
python manage.py runserver 8001
```

Truy cập: http://127.0.0.1:8001/

## Tạo data ban đầu

Sau khi chạy server, login Django Admin:
```
http://127.0.0.1:8001/admin/
```

Tạo tối thiểu 2 entries:

**1. Report Config:**
- Code: `ZRFV0001`
- Name: `Company Balance Sheet`
- View name: `reports:balance_sheet`
- Status: `active`

**2. User Permission** (cho user của bạn trong SCM_NAVI):
- Username: *(username thực trong SCM_NAVI)*
- Is admin: ✅ (để có toàn quyền)
- Allowed company codes: `*`

Hoặc nhanh hơn qua Django Shell:
```python
python manage.py shell

from reports.models import ReportConfig, UserPermission

ReportConfig.objects.get_or_create(
    code='ZRFV0001',
    defaults={
        'name': 'Company Balance Sheet',
        'view_name': 'reports:balance_sheet',
    }
)

UserPermission.objects.create(
    username='your_scm_username',  # THAY bang username thuc
    is_admin=True,
    allowed_company_codes='*',
)
```

## Thêm Report mới

```bash
# 1. Tạo folder domain
mkdir reports/<new_report>/

# 2. Tạo 5 files:
#    data.py, forms.py, aggregator.py, report.py, (optional) excel_renderer.py

# 3. Tạo view: reports/views/<new_report>.py

# 4. Add route vào reports/urls.py

# 5. Insert vào Admin:
#    ReportConfig(code='ZRFV0002', name='P&L', view_name='reports:profit_loss')
```
