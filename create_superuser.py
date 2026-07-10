import os
import sys
import django

os.environ.setdefault('DJANGO_SETTINGS_MODULE', 'TestAF.settings')
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
django.setup()

from django.contrib.auth.models import User

try:
    User.objects.get(username='admin')
    print('Superuser already exists')
except User.DoesNotExist:
    User.objects.create_superuser('admin', 'admin@example.com', 'admin123')
    print('Superuser created successfully')