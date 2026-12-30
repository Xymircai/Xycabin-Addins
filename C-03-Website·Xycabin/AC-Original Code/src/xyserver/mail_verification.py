"""Session-bound email codes. Only digests are persisted; SMTP is server-side."""
import hashlib
import logging
import math
import re
import secrets
from datetime import timedelta
from smtplib import SMTPException

from django.core.exceptions import ValidationError
from django.core.mail import EmailMessage
from django.core.validators import validate_email
from django.db import transaction
from django.utils import timezone
from django.utils.crypto import constant_time_compare, salted_hmac

from .mail_settings import registration_mail_connection
from .models import EmailVerification, User
from .services import check_captcha, system_settings, text, throttle, throttle_key

logger = logging.getLogger(__name__)
MAX_ATTEMPTS = 5
LIFETIME = 600
EXPIRED = '邮箱验证码未发送、已使用或已过期，请重新获取'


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
        'requested_at': now, 'sent_at': None, 'expires_at': now + timedelta(seconds=LIFETIME), 'attempts': 0, 'consumed': False})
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
    if account is not None:
        try:
            deliver_code(key, email, system_settings()['site_title'] + ' 密码重置验证码', '密码重置', connection, sender, account)
        except EmailCodeFailure:
            logger.warning('Password reset email could not be delivered.')
            account = None
    if account is None:
        # Wrong-code feedback and lockout must be indistinguishable for an
        # unavailable recipient. This challenge cannot match any submitted code.
        now = timezone.now()
        EmailVerification.objects.update_or_create(binding_hash=key, defaults={
            'email': email, 'code_digest': '', 'requested_at': now, 'sent_at': now,
            'expires_at': now + timedelta(seconds=LIFETIME), 'attempts': 0, 'consumed': False})
    return {'message': '如果邮箱已验证并可用于找回密码，请查收验证码。验证码10分钟内有效。', 'retry_after': 60, 'expires_in': 600}


def profile_binding(request, owner):
    return salted_hmac('cabin-profile-email', f'{request.session.session_key}:{owner.pk}:{owner.email}',
                       algorithm='sha256').hexdigest()


def consume_code(request, email, code, account=None, *, purpose='register'):
    """Called in the account transaction. Return errors so failed attempts commit."""
    return consume_bound_code(binding(request, purpose=purpose), email, code, account)


def consume_bound_code(key, email, code, account):
    return check_bound_code(key, email, code, account, consume=True).get('message')


@transaction.atomic
def check_bound_code(key, email, code, account, *, consume=False):
    """A successful preview is read-only. All other changes use the same attempt counter."""
    row = EmailVerification.objects.select_for_update().filter(binding_hash=key, email=email,
        consumed=False, sent_at__isnull=False, attempts__lt=MAX_ATTEMPTS).first() if key else None
    now = timezone.now()
    unavailable = {'verified': False, 'remaining': 0, 'message': EXPIRED}
    if not row or row.expires_at <= now:
        return unavailable
    valid = (isinstance(code, str) and re.fullmatch(r'[0-9]{6}', code)
             and constant_time_compare(row.code_digest, code_digest(key, email, code, account)))
    if valid and not consume:
        return {'verified': True, 'expires_in': math.ceil((row.expires_at - now).total_seconds())}
    attempts = row.attempts + (0 if valid else 1)
    remaining = MAX_ATTEMPTS - attempts
    retire = bool(valid or not remaining)
    # Also guard the write on databases where select_for_update is a no-op.
    updated = EmailVerification.objects.filter(pk=row.pk, consumed=False, attempts=row.attempts,
        code_digest=row.code_digest, requested_at=row.requested_at, expires_at__gt=timezone.now()).update(
        attempts=attempts, consumed=retire, code_digest='' if retire else row.code_digest)
    if not updated:
        return unavailable
    if valid:
        return {'verified': True}
    message = (f'验证码不正确，还可尝试 {remaining} 次' if remaining
               else f'已连续输错 {MAX_ATTEMPTS} 次，请重新获取验证码')
    return {'verified': False, 'remaining': remaining, 'message': message}
