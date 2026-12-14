"""Local service defaults; runtime data never belongs to the distributable HTML."""
import os
import secrets
from pathlib import Path

SITE_ROOT = Path(__file__).resolve().parents[3]
RUNTIME_ROOT = Path(os.environ.get('XYCABIN_RUNTIME', SITE_ROOT / 'AD-Temporary Space/build/runtime')).resolve()
RUNTIME_ROOT.mkdir(parents=True, exist_ok=True)
PRODUCTION = os.environ.get('XYCABIN_ENV') == 'production'
SECRET_KEY = os.environ.get('XYCABIN_SECRET_KEY', '')
if not SECRET_KEY:
    if PRODUCTION:
        raise RuntimeError('生产环境必须通过 XYCABIN_SECRET_KEY 提供独立密钥')
    secret_file = RUNTIME_ROOT / 'django-secret.key'
    if not secret_file.exists():
        try:
            with secret_file.open('x', encoding='ascii') as stream:
                stream.write(secrets.token_urlsafe(64))
        except FileExistsError:
            pass
    SECRET_KEY = secret_file.read_text(encoding='ascii').strip()
DEBUG = False
ALLOWED_HOSTS = os.environ.get('XYCABIN_ALLOWED_HOSTS', '127.0.0.1,localhost,[::1],testserver').split(',')
ROOT_URLCONF = 'xyserver.urls'
INSTALLED_APPS = ['django.contrib.auth', 'django.contrib.contenttypes', 'django.contrib.sessions', 'xyserver.apps.XyCabinConfig']
MIDDLEWARE = ['django.middleware.security.SecurityMiddleware', 'django.contrib.sessions.middleware.SessionMiddleware',
              'django.middleware.common.CommonMiddleware', 'django.middleware.csrf.CsrfViewMiddleware',
              'django.contrib.auth.middleware.AuthenticationMiddleware', 'django.middleware.clickjacking.XFrameOptionsMiddleware',
              'xyserver.middleware.NoStoreAPI']
AUTH_USER_MODEL = 'xycabin.User'
AUTHENTICATION_BACKENDS = ['xyserver.backends.CabinBackend']
DATABASES = {'default': {'ENGINE': 'django.db.backends.sqlite3', 'NAME': RUNTIME_ROOT / 'xycabin.sqlite3', 'OPTIONS': {'timeout': 20}}}
if os.environ.get('XYCABIN_DB_ENGINE') == 'postgresql':
    DATABASES['default'] = {'ENGINE': 'django.db.backends.postgresql', 'NAME': os.environ['XYCABIN_DB_NAME'],
                           'USER': os.environ['XYCABIN_DB_USER'], 'PASSWORD': os.environ['XYCABIN_DB_PASSWORD'],
                           'HOST': os.environ.get('XYCABIN_DB_HOST', '127.0.0.1'), 'PORT': os.environ.get('XYCABIN_DB_PORT', '5432')}
AUTH_PASSWORD_VALIDATORS = [{'NAME': 'django.contrib.auth.password_validation.MinimumLengthValidator', 'OPTIONS': {'min_length': 8}}]
SESSION_COOKIE_NAME = 'xycabin_session'
SESSION_COOKIE_HTTPONLY = True
SESSION_COOKIE_SAMESITE = 'Lax'
SESSION_COOKIE_SECURE = PRODUCTION
CSRF_COOKIE_NAME = 'xycabin_csrf'
CSRF_COOKIE_SAMESITE = 'Lax'
CSRF_COOKIE_SECURE = PRODUCTION
CSRF_FAILURE_VIEW = 'xyserver.views.csrf_failure'
CSRF_TRUSTED_ORIGINS = [v for v in os.environ.get('XYCABIN_TRUSTED_ORIGINS', '').split(',') if v]
SESSION_COOKIE_AGE = 86400
SECURE_CONTENT_TYPE_NOSNIFF = True
SECURE_SSL_REDIRECT = PRODUCTION
SECURE_HSTS_SECONDS = 31536000 if PRODUCTION else 0
# Set only behind an explicitly configured trusted reverse proxy.
if os.environ.get('XYCABIN_TRUST_PROXY') == '1':
    SECURE_PROXY_SSL_HEADER = ('HTTP_X_FORWARDED_PROTO', 'https')
DATA_UPLOAD_MAX_MEMORY_SIZE = 1024 * 1024
SUBMISSION_MAX_BYTES = 250 * 1024 * 1024
USE_TZ = True
TIME_ZONE = 'Asia/Hong_Kong'
DEFAULT_AUTO_FIELD = 'django.db.models.BigAutoField'
LANGUAGE_CODE = 'zh-hans'
