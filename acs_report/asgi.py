"""ASGI config cho ACS Reports."""
import os
from django.core.asgi import get_asgi_application

os.environ.setdefault('DJANGO_SETTINGS_MODULE', 'acs_report.settings')
application = get_asgi_application()
