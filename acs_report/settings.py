"""
ACS Reports - Django Settings.
Mirror đúng pattern Auto_SAP project.
"""
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent

# === SECRET_KEY phải GIỐNG chương trình mẹ (SCM_NAVI) ===
SECRET_KEY = 'django-insecure-hh4_o(87l9d3*48q$xehb0vyr)k(+5r%*ts1qb+#p1u32-xe9o'

DEBUG = True
ALLOWED_HOSTS = ['*']

INSTALLED_APPS = [
    'django.contrib.admin',
    'django.contrib.auth',
    'django.contrib.contenttypes',
    'django.contrib.sessions',
    'django.contrib.messages',
    'django.contrib.staticfiles',
    'django.contrib.humanize',
    'reports',                  # App DUY NHẤT
]

MIDDLEWARE = [
    'django.middleware.security.SecurityMiddleware',
    'django.contrib.sessions.middleware.SessionMiddleware',
    'django.middleware.common.CommonMiddleware',
    'django.middleware.csrf.CsrfViewMiddleware',
    'django.contrib.auth.middleware.AuthenticationMiddleware',        # Phải chạy TRƯỚC ParentSession
    'reports.middleware.ParentSessionMiddleware',                     # SSO với SCM_NAVI + detect Django user
    'django.contrib.messages.middleware.MessageMiddleware',
    'django.middleware.clickjacking.XFrameOptionsMiddleware',
]

ROOT_URLCONF = 'acs_report.urls'
WSGI_APPLICATION = 'acs_report.wsgi.application'

TEMPLATES = [
    {
        'BACKEND': 'django.template.backends.django.DjangoTemplates',
        'DIRS': [BASE_DIR / 'templates'],
        'APP_DIRS': True,
        'OPTIONS': {
            'context_processors': [
                'django.template.context_processors.debug',
                'django.template.context_processors.request',
                'django.contrib.auth.context_processors.auth',
                'django.contrib.messages.context_processors.messages',
            ],
        },
    },
]

# === DATABASES ===
DATABASES = {
    'default': {
        'ENGINE': 'django.db.backends.postgresql',
        'NAME': 'ACS_Reports',
        'USER': 'postgres',
        'PASSWORD': 'admin',
        'HOST': 'localhost',
        'PORT': '5432',
    },
    'parent_db': {
        # Database chương trình mẹ (SCM_NAVI) - chỉ đọc session
        'ENGINE': 'django.db.backends.postgresql',
        'NAME': 'SCM_control',
        'USER': 'postgres',
        'PASSWORD': 'admin',
        'HOST': 'localhost',     # Đổi thành IP server SCM_NAVI khi deploy
        'PORT': '5432',
    },
}

# Note: SAP data lấy qua RFC (reports/sap_client.py), không qua Django ORM
# nên không cần DATABASE_ROUTERS.

LANGUAGE_CODE = 'vi'
TIME_ZONE = 'Asia/Ho_Chi_Minh'
USE_I18N = True
USE_TZ = True

# === Session/Cookie config cho SSO ===
# Web me (SCM_NAVI) van dung 'sessionid' (cookie mac dinh).
# Web con (Acs_report) phai dung TEN COOKIE KHAC de:
#   1. Khong de ghi cookie sessionid cua web me khi login Django Admin
#   2. SSO van doc duoc cookie sessionid tu web me qua middleware
SESSION_COOKIE_NAME = 'acs_report_sessionid'
CSRF_COOKIE_NAME = 'acs_report_csrftoken'

# Session khong expire qua nhanh (giu user login lau hon)
SESSION_COOKIE_AGE = 60 * 60 * 8       # 8 hours
SESSION_SAVE_EVERY_REQUEST = True       # Reset expiry moi request

STATIC_URL = '/static/'
STATICFILES_DIRS = [BASE_DIR / 'static']
STATIC_ROOT = BASE_DIR / 'staticfiles'

DEFAULT_AUTO_FIELD = 'django.db.models.BigAutoField'

# === Logging ===
import os
os.makedirs(BASE_DIR / 'log', exist_ok=True)

LOGGING = {
    'version': 1,
    'disable_existing_loggers': False,
    'formatters': {
        'verbose': {
            'format': '[{asctime}] {levelname} {name} - {message}',
            'style': '{',
        },
    },
    'handlers': {
        'console': {'class': 'logging.StreamHandler', 'formatter': 'verbose'},
        'file': {
            'class': 'logging.handlers.RotatingFileHandler',
            'filename': BASE_DIR / 'log' / 'acs_report.log',
            'maxBytes': 10 * 1024 * 1024,
            'backupCount': 5,
            'formatter': 'verbose',
        },
    },
    'loggers': {
        'reports': {'handlers': ['console', 'file'], 'level': 'INFO'},
    },
}

# === Email ===
EMAIL_BACKEND = 'django.core.mail.backends.smtp.EmailBackend'
EMAIL_HOST = '157.8.1.154'
EMAIL_PORT = 25
EMAIL_USE_TLS = False
DEFAULT_FROM_EMAIL = 'psnv.isg@vn.panasonic.com'


# =============================================================================
# SAP RFC Configuration
# =============================================================================
# Dùng 1 shared user (BGD_MM) cho toàn project.
# Toggle giữa ECC (production hiện tại) và HANA (tương lai S/4HANA).

SAP_SYSTEM = 'ECC'  # 'ECC' | 'HANA'

SAP_CONFIG = {
    'ECC': {
        'ASHOST': '10.209.11.76',
        'CLIENT': '300',
        'SYSNR': '00',
        'USER': 'BGD_MM',
        'PASSWD': 'SapMM123',
        'BATCH_SIZE': 15,
    },
    'HANA': {
        'ASHOST': 'hana.cmcconsulting.vn',
        'CLIENT': '120',
        'SYSNR': '12',
        'USER': 'locnx',
        'PASSWD': 'Lockhongvui98',
        'BATCH_SIZE': 15,
    },
}
