"""Private SMTP configuration; saving never connects or sends mail."""
import base64
import hashlib
import re
from email.utils import formataddr

from cryptography.fernet import Fernet, InvalidToken
from django.conf import settings
from django.core.exceptions import ValidationError
from django.core.mail import get_connection
from django.core.validators import validate_email
from django.db import transaction

from .models import AuditEvent, MailSettings
from .services import display_brand, flag, text


def cipher():
    # The existing high-entropy server secret stays outside the database and HTML.
    key = hashlib.sha256(b'xycabin-mail-v1\0' + settings.SECRET_KEY.encode('utf-8')).digest()
    return Fernet(base64.urlsafe_b64encode(key))


def public_profile(row=None):
    row = row or MailSettings.objects.filter(key='main').first() or MailSettings()
    return {'from_email': row.from_email, 'from_name': display_brand(row.from_name),
            'smtp_host': row.smtp_host, 'smtp_port': row.smtp_port,
            'smtp_security': row.smtp_security, 'smtp_username': row.smtp_username,
            'has_auth_code': bool(row.auth_code_encrypted),
            'configured': bool(row.from_email and row.smtp_host and row.smtp_username and row.auth_code_encrypted)}


def clean_line(data, key, maximum, required=True):
    original = data.get(key, '')
    if isinstance(original, str) and re.search(r'[\x00-\x1f\x7f]', original):
        raise ValidationError({key: '内容不能包含换行或控制字符'})
    return text(data, key, maximum, required)


@transaction.atomic
def save_profile(data, actor):
    address = clean_line(data, 'from_email', 254).lower()
    try:
        validate_email(address)
    except ValidationError:
        raise ValidationError({'from_email': '请填写有效的发信邮箱地址'})
    name = clean_line(data, 'from_name', 100, False)
    host = clean_line(data, 'smtp_host', 253).lower()
    if not re.fullmatch(r'[a-z0-9](?:[a-z0-9.-]*[a-z0-9])?', host) or any(not p or len(p) > 63 or p.startswith('-') or p.endswith('-') for p in host.split('.')):
        raise ValidationError({'smtp_host': '请填写SMTP服务器主机名，不包含协议、路径或端口'})
    port = data.get('smtp_port')
    if type(port) is not int or not 1 <= port <= 65535:
        raise ValidationError({'smtp_port': '端口须为1–65535的整数'})
    security = data.get('smtp_security')
    if security not in ('ssl', 'starttls'):
        raise ValidationError({'smtp_security': '请选择SSL/TLS或STARTTLS加密方式'})
    username = clean_line(data, 'smtp_username', 254, False) or address
    code = clean_line(data, 'auth_code', 2048, False)
    clear = flag(data, 'clear_auth_code', False)
    if clear and code:
        raise ValidationError({'auth_code': '不能同时清除和填写新授权码'})
    row, _ = MailSettings.objects.select_for_update().get_or_create(key='main')
    if row.auth_code_encrypted and (row.smtp_host != host or row.smtp_username != username) and not (code or clear):
        raise ValidationError({'auth_code': '更换SMTP服务器或登录账号时，请重新填写授权码，或勾选清除原授权码'})
    row.from_email, row.from_name = address, name
    row.smtp_host, row.smtp_port, row.smtp_security, row.smtp_username = host, port, security, username
    if clear:
        row.auth_code_encrypted = ''
    elif code:
        row.auth_code_encrypted = cipher().encrypt(code.encode('utf-8')).decode('ascii')
    row.save()
    AuditEvent.objects.create(actor=actor, action='mail.settings.update', target='main')
    return public_profile(row)


def registration_mail_connection():
    """Build the configured verification SMTP connection; construction sends nothing."""
    row = MailSettings.objects.filter(key='main').first()
    if row is None or not public_profile(row)['configured']:
        raise ValidationError('请先完善发送验证码邮箱设置')
    try:
        code = cipher().decrypt(row.auth_code_encrypted.encode('ascii')).decode('utf-8')
    except (InvalidToken, UnicodeError, ValueError):
        raise ValidationError('发信授权码无法读取，请由管理员重新保存授权码')
    connection = get_connection('django.core.mail.backends.smtp.EmailBackend', host=row.smtp_host,
                                port=row.smtp_port, username=row.smtp_username, password=code,
                                use_ssl=row.smtp_security == 'ssl', use_tls=row.smtp_security == 'starttls', timeout=10)
    return connection, formataddr((display_brand(row.from_name), row.from_email))
