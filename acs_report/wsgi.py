"""WSGI config cho ACS Reports."""
import os
from django.core.wsgi import get_wsgi_application

os.environ.setdefault('DJANGO_SETTINGS_MODULE', 'acs_report.settings')
application = get_wsgi_application()
