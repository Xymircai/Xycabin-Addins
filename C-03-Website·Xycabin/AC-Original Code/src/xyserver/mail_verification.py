"""Session-bound email codes. Only digests are persisted; SMTP is server-side."""
import hashlib
import logging
import re
import secrets
from datetime import timedelta
from smtplib import SMTPException

from django.core.exceptions import ValidationError
from django.core.mail import EmailMessage
from django.core.validators import validate_email
from django.utils import timezone
from django.utils.crypto import constant_time_compare, salted_hmac

from .mail_settings import registration_mail_connection
from .models import EmailVerification, User
from .services import check_captcha, system_settings, text, throttle, throttle_key

logger = logging.getLogger(__name__)


class EmailCodeFailure(Exception):
    def __init__(self, message, status=503, retry_after=0):
        super().__init__(message)
        self.status, self.retry_after = status, retry_after


def binding(request, create=False, purpose='register'):
    session_key = {'register':'registration_email_token', 'reset':'password_reset_email_token',
                   'activate':'activation_email_token'}[purpose]
    token = request.session.get(session_key)
    if not token and create:
        token = secrets.token_urlsafe(32)
        request.session[session_key] = token
    return hashlib.sha256(token.encode()).hexdigest() if token else ''


def digest(key, email, code):
    return salted_hmac('xy-registration-email', key + ':' + email + ':' + code, algorithm='sha256').hexdigest()


def code_digest(key, email, code, account=None):
    if account is None:
        return digest(key, email, code)
    # A code cannot outlive the account's current password or transfer to a different account.
    value = ':'.join((key, email, str(account.pk), account.password, code))
    return salted_hmac('xy-password-reset', value, algorithm='sha256').hexdigest()


def checked_email(data):
    email = text(data, 'email', 254).lower()
    try:
        validate_email(email)
    except ValidationError:
        raise ValidationError({'email': '请输入有效的邮箱地址'}) from None
    return email


def mail_connection():
    try:
        return registration_mail_connection()
    except ValidationError:
        raise EmailCodeFailure('发信邮箱尚未就绪，请联系管理员检查邮箱设置') from None


def deliver_code(key, email, subject, use, connection, sender, account=None):
    code = '%06d' % secrets.randbelow(1000000)
    now = timezone.now()
    hashed = code_digest(key, email, code, account)
    EmailVerification.objects.update_or_create(binding_hash=key, defaults={'email': email, 'code_digest': hashed,
        'requested_at': now, 'sent_at': None, 'expires_at': now + timedelta(minutes=10), 'attempts': 0, 'consumed': False})
    try:
        body = '%s：%s\n\n验证码10分钟内有效，仅用于本次%s，请勿转发。若非本人操作，请忽略本邮件。' % (subject, code, use)
        with connection:
            sent = EmailMessage(subject, body, sender, [email], connection=connection).send(fail_silently=False)
        if sent != 1:
            raise SMTPException('Not delivered to SMTP')
    except (SMTPException, OSError, ValueError, UnicodeError):
        EmailVerification.objects.filter(binding_hash=key, code_digest=hashed).update(consumed=True, code_digest='')
        raise EmailCodeFailure('验证码发送失败，请联系管理员检查发信邮箱设置，稍后重试') from None
    updated = EmailVerification.objects.filter(binding_hash=key, code_digest=hashed, consumed=False).update(sent_at=timezone.now())
    if not updated:
        raise EmailCodeFailure('验证码请求已更新，请重新获取验证码', 409)


def send_code(request, data):
    config = system_settings()
    if not config['registration_enabled'] or not config['email_verification_enabled']:
        raise EmailCodeFailure('注册邮箱验证暂未开放', 403)
    email = checked_email(data)
    check_captcha(request, 'register', data, email=email)
    if User.objects.filter(email_key=email).exists():
        raise ValidationError({'email': '该邮箱已注册，请直接登录'})
    connection, sender = mail_connection()
    if not throttle(request, 'registration-email', 10, 600):
        raise EmailCodeFailure('获取验证码过于频繁，请稍后重试', 429, 60)
    if not throttle_key('registration-email-hour:' + email, 6, 3600) or not throttle_key('registration-email-global', 100, 3600):
        raise EmailCodeFailure('验证码发送次数已达上限，请稍后重试', 429, 60)
    if not throttle_key('registration-email-minute:' + email, 1, 60):
        raise EmailCodeFailure('请稍候再获取验证码', 429, 60)
    deliver_code(binding(request, True), email, config['site_title'] + ' 注册验证码', '注册', connection, sender)
    return {'message': '验证码已发送，请查收邮件；10分钟内有效。', 'retry_after': 60, 'expires_in': 600}


def send_reset_code(request, data):
    email = checked_email(data)
    check_captcha(request, 'reset', data, consume=True)
    if not throttle(request, 'password-reset-mail', 10, 600):
        raise EmailCodeFailure('获取验证码过于频繁，请稍后重试', 429, 60)
    if not throttle_key('password-reset-mail-hour:' + email, 6, 3600) or not throttle_key('password-reset-mail-global', 100, 3600):
        raise EmailCodeFailure('验证码发送次数已达上限，请稍后重试', 429, 60)
    if not throttle_key('password-reset-mail-minute:' + email, 1, 60):
        raise EmailCodeFailure('请稍候再获取验证码', 429, 60)

    connection, sender = mail_connection()
    key = binding(request, create=True, purpose='reset')
    account = User.objects.filter(email_key=email, email_verified=True, is_active=True).first()
    if account is None:
        EmailVerification.objects.filter(binding_hash=key).update(consumed=True, code_digest='')
    else:
        try:
            deliver_code(key, email, system_settings()['site_title'] + ' 密码重置验证码', '密码重置', connection, sender, account)
        except EmailCodeFailure:
            logger.warning('Password reset email could not be delivered.')
    return {'message': '如果邮箱已验证并可用于找回密码，请查收验证码。验证码10分钟内有效。', 'retry_after': 60, 'expires_in': 600}


def consume_code(request, email, code, account=None, *, purpose=None):
    """Called in the account transaction; return errors so failed attempts commit."""
    key = binding(request, purpose=purpose or ('reset' if account is not None else 'register'))
    return consume_bound_code(key, email, code, account)


def consume_bound_code(key, email, code, account):
    row = EmailVerification.objects.select_for_update().filter(binding_hash=key).first() if key else None
    if not row or row.email != email or row.consumed or not row.sent_at or row.expires_at <= timezone.now():
        return '邮箱验证码未发送、已使用或已过期，请重新获取'
    row.attempts += 1
    valid = isinstance(code, str) and bool(re.fullmatch(r'[0-9]{6}', code)) and constant_time_compare(row.code_digest, code_digest(key, email, code, account))
    if valid:
        row.consumed, row.code_digest = True, ''
    elif row.attempts >= 5:
        row.consumed, row.code_digest = True, ''
    row.save(update_fields=['attempts', 'consumed', 'code_digest'])
    return None if valid else '邮箱验证码不正确，请重新输入；连续错误5次需重新获取'
