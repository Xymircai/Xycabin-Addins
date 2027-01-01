"""WPS account authentication. Native requests never accept a website session as proof."""
import re
import secrets
import unicodedata
from datetime import timedelta

from django.contrib.auth.hashers import check_password
from django.core import signing
from django.core.exceptions import PermissionDenied, ValidationError
from django.core.validators import validate_email
from django.db import connection, transaction
from django.db.models import Q
from django.http import JsonResponse
from django.utils import timezone
from django.utils.crypto import constant_time_compare, salted_hmac
from django.views.decorators.csrf import csrf_exempt
from django.views.decorators.debug import sensitive_variables

from . import console, mail_verification as mail, visits
from .models import AddinDevice, AuditEvent, BrowserAlias, User
from .services import read_json, system_settings, text, throttle, throttle_key
from .views import email_code_error, endpoint

TRUST = timedelta(days=45)
LIMIT = 3
CHALLENGE = 'xycabin.addin.login.v1'
STALE = '登录验证已失效，请重新输入账号和密码。'
REVOKED = '加载项登录已失效，可能已被退出或账号状态已变更，请重新登录。'


def _hash(purpose, *parts):
    return salted_hmac('xycabin.addin.' + purpose, ':'.join(map(str, parts)), algorithm='sha256').hexdigest()


def _account_state(user):
    # Password and session_epoch both participate. An email change requires a fresh challenge.
    return _hash('account', user.pk, user.get_session_auth_hash(), user.email)


def _blocked(user):
    if (not user or not user.is_active or user.removed_at or
            user.registration_status != User.RegistrationStatus.APPROVED or
            (user.is_superuser and not user.is_staff)):
        return '此账号暂不可用，请确认注册已通过且账号已启用。'
    if user.activation_due:
        return '账号尚未激活，请先到官网完成首次登录。'
    if not user.password or not user.has_usable_password():
        return '请先到官网设置非空密码再登录。'
    try:
        validate_email(user.email)
    except ValidationError:
        return '请先到官网个人设置中填写有效邮箱。'
    return ''


def _label(data, field, limit, required=True):
    value = text(data, field, limit, required)
    if any(unicodedata.category(c) in ('Cc', 'Cs', 'Cf', 'Zl', 'Zp') for c in value):
        raise ValidationError('请勿输入控制字符或换行。')
    return value


def _machine(data):
    for field in ('machine_id', 'device_key'):
        if not re.fullmatch('[a-f0-9]{64}', text(data, field, 64)):
            raise ValidationError('加载项设备标识无效。')
    client = text(data, 'client', 8)
    version = text(data, 'version', 32)
    if client not in ('word', 'excel') or not re.fullmatch(r'[0-9]{1,5}(?:\.[0-9]{1,5}){2}', version):
        raise ValidationError('未知的加载项或版本。')
    return dict(machine_key=_hash('machine', data['machine_id']),
                proof_digest=_hash('proof', data['device_key']),
                device_name=_label(data, 'device_name', 128), system=_label(data, 'system', 128),
                client=client, version=version)


def _serialize():
    # SQLite ignores SELECT FOR UPDATE. Start a write transaction before reading the device set.
    if connection.vendor == 'sqlite':
        AddinDevice.objects.filter(pk=-1).update(session_digest=None)


def _user_locked(pk):
    _serialize()
    return User.objects.select_for_update().filter(pk=pk).first()


def _response(user, device, **extra):
    return JsonResponse(dict(ok=True, user_id=user.pk, username=user.username, nickname=user.first_name,
                             trust_until=device.trust_until.isoformat(), **extra))


def _audit(actor, action, device):
    AuditEvent.objects.create(actor=actor, action='addin.' + action, target=f'{device.user_id}/{device.pk}')


@sensitive_variables()
def _issue(request, user, machine, trust_until):
    now = timezone.now()
    state = _account_state(user)
    devices = AddinDevice.objects.filter(user=user)
    devices.exclude(account_state=state).delete()
    devices.filter(session_digest=None, trust_until__lte=now).delete()
    token = secrets.token_hex(32)
    device, _ = devices.update_or_create(user=user, machine_key=machine['machine_key'], defaults=dict(
        machine, session_digest=_hash('session', token), account_state=state, trust_until=trust_until,
        login_at=now, last_seen=now))
    # Exclude the just-issued session even when several timestamps are identical.
    others = devices.exclude(pk=device.pk).exclude(session_digest=None).order_by('-login_at', '-pk')
    for evicted in others[LIMIT - 1:]:
        devices.filter(pk=evicted.pk).update(session_digest=None)
        _audit(user, 'evicted', evicted)
    visits.record_addin(request, user, device, 'login')
    _audit(user, 'login', device)
    return _response(user, device, token=token)


def _binding(user, machine, device):
    return _hash('challenge', _account_state(user), machine['machine_key'], machine['proof_digest'],
                 device.pk if device else 0)


def _send(request, user, key):
    # Resends for this account and machine replace the previous code. SMTP runs outside the DB lock.
    connection, sender = mail.mail_connection()
    if (not throttle_key(f'addin-send-minute:{user.pk}', 1, 60)
            or not throttle_key(f'addin-send-hour:{user.pk}', 6, 3600)
            or not throttle(request, 'addin-send', 20, 3600)
            or not throttle_key('addin-send-global', 100, 3600)):
        raise mail.EmailCodeFailure('获取验证码过于频繁，请稍后重试。', 429, 60)
    subject = ' '.join(system_settings()['site_title'].splitlines()) + ' 加载项新设备登录验证码'
    mail.deliver_code(key, user.email, subject, 'WPS 加载项新设备登录', connection, sender, user)
    return JsonResponse(dict(device_required=True, challenge=signing.dumps([user.pk, key], salt=CHALLENGE),
                             masked_email=user.email[:1] + '***@' + user.email.rsplit('@', 1)[1],
                             retry_after=60, expires_in=mail.LIFETIME))


@sensitive_variables()
def _login(request, data, machine):
    name = _label(data, 'identifier', 254)
    password = data.get('password')
    if not isinstance(password, str) or not password.strip() or len(password) > 256:
        raise ValidationError('请输入密码，尚未设置密码请先到官网完善账号。')
    if not throttle(request, 'addin-login', 25, 600):
        raise mail.EmailCodeFailure('登录尝试过于频繁，请稍后重试。', 429, 600)
    candidate = User.objects.filter(username_key=name.casefold()).first()
    if not candidate and '@' in name:
        candidate = User.objects.filter(email_key=name.lower()).first()
    if not candidate:
        User().set_password(password)
    elif not throttle_key(f'addin-user:{candidate.pk}', 12, 600):
        raise mail.EmailCodeFailure('登录尝试过于频繁，请稍后重试。', 429, 600)
    if not candidate or not check_password(password, candidate.password):
        return JsonResponse({'message': '账号或密码不正确，尚未设置密码请先到官网完善账号。'}, status=401)
    with transaction.atomic():
        user = _user_locked(candidate.pk)
        if not user or not constant_time_compare(_account_state(user), _account_state(candidate)):
            raise mail.EmailCodeFailure(STALE, 409)
        reason = _blocked(user)
        if reason:
            raise mail.EmailCodeFailure(reason, 403)
        device = AddinDevice.objects.filter(user=user, machine_key=machine['machine_key']).first()
        if (device and user.email_verified and device.trust_until > timezone.now()
                and constant_time_compare(device.account_state, _account_state(user))
                and constant_time_compare(device.proof_digest, machine['proof_digest'])):
            return _issue(request, user, machine, device.trust_until)
        key = _binding(user, machine, device)
    return _send(request, user, key)


@sensitive_variables()
def _verify(request, data, machine):
    if not throttle(request, 'addin-code', 30, 600):
        raise mail.EmailCodeFailure('验证过于频繁，请稍后重试。', 429, 600)
    try:
        pk, key = signing.loads(text(data, 'challenge', 512), salt=CHALLENGE, max_age=mail.LIFETIME)
    except (signing.BadSignature, ValueError, TypeError):
        raise mail.EmailCodeFailure(STALE, 409) from None
    with transaction.atomic():
        user = _user_locked(pk)
        if _blocked(user):
            raise mail.EmailCodeFailure(STALE, 409)
        device = AddinDevice.objects.filter(user=user, machine_key=machine['machine_key']).first()
        if not constant_time_compare(key, _binding(user, machine, device)):
            raise mail.EmailCodeFailure(STALE, 409)
        result = mail.check_bound_code(key, user.email, data.get('code'), user, consume=True)
        if not result['verified']:
            return JsonResponse(result, status=400)  # Commit the failed-attempt counter.
        if not user.email_verified:
            user.email_verified = True
            user.save(update_fields=['email_verified'])
        return _issue(request, user, machine, timezone.now() + TRUST)


@sensitive_variables()
def _session(request, data, machine, logout):
    token = data.get('token')
    if not isinstance(token, str) or not re.fullmatch('[a-f0-9]{64}', token):
        raise mail.EmailCodeFailure(REVOKED, 401)
    event = data.get('event')
    if not logout and event not in ('startup', 'refresh'):
        raise ValidationError('请选择有效的复核方式。')
    sessions = AddinDevice.objects.filter(session_digest=_hash('session', token), machine_key=machine['machine_key'],
                                          proof_digest=machine['proof_digest'])
    pk = sessions.values_list('user_id', flat=True).first()
    if pk is None:
        raise mail.EmailCodeFailure(REVOKED, 401)
    with transaction.atomic():
        user = _user_locked(pk)
        device = sessions.filter(user_id=pk).first()
        if not device:
            raise mail.EmailCodeFailure(REVOKED, 401)
        if _blocked(user) or not user.email_verified or not constant_time_compare(device.account_state, _account_state(user)):
            device.delete()
            return JsonResponse({'message': REVOKED}, status=401)
        if logout:
            sessions.update(session_digest=None)
            _audit(user, 'logout', device)
            return JsonResponse({'ok': True})
        device.last_seen = timezone.now()
        if event == 'startup':
            for field in ('device_name', 'system', 'client', 'version'):
                setattr(device, field, machine[field])
            device.save(update_fields=['last_seen', 'device_name', 'system', 'client', 'version'])
            visits.record_addin(request, user, device, event)
        else:
            device.save(update_fields=['last_seen'])
        return _response(user, device)


@csrf_exempt
@sensitive_variables()
@endpoint(['POST'])
def native(request, action):
    # Cookie-independent native transport only. The website endpoints below require CSRF protection.
    if request.content_type != 'application/json' or request.headers.get('Origin') or request.headers.get('Sec-Fetch-Site'):
        return JsonResponse({'message': '请通过 WPS 加载项登录。'}, status=403)
    if len(request.body) > 8192:
        raise ValidationError('请求内容过长。')
    data = read_json(request)
    try:
        machine = _machine(data)
        if action == 'login':
            return _login(request, data, machine)
        if action == 'verify':
            return _verify(request, data, machine)
        if action in ('check', 'logout'):
            return _session(request, data, machine, action == 'logout')
        return JsonResponse({'message': '未知操作'}, status=404)
    except mail.EmailCodeFailure as error:
        return email_code_error(error)


def _list(user):
    if _blocked(user) or not user.email_verified:
        return []
    rows = AddinDevice.objects.filter(user=user, account_state=_account_state(user)).filter(
        Q(session_digest__isnull=False) | Q(trust_until__gt=timezone.now())).order_by('-last_seen', '-pk')
    return [dict(id=d.pk, device_name=d.device_name, system=d.system, client=d.client, version=d.version,
                 login_at=d.login_at, last_seen=d.last_seen, trust_until=d.trust_until,
                 active=bool(d.session_digest)) for d in rows]


@endpoint(['GET', 'POST'], authenticated=True)
@transaction.atomic
def devices(request, identity=None):
    personal = identity is None
    write = request.method == 'POST'
    data = read_json(request) if write else {}
    if personal:
        actor = user = _user_locked(request.user.pk) if write else request.user
        if write and (not actor or actor.pk != data.get('account') or not actor.is_active
                      or actor.get_session_auth_hash() != request.user.get_session_auth_hash()):
            raise PermissionDenied
    else:
        actor = console.lock_actor(request) if write else request.user
        console.require(actor, 'users')
        console.require(actor, 'state')
        targets = User.objects.select_for_update() if write else User.objects
        if not actor.is_superuser:
            targets = targets.filter(is_staff=False, is_superuser=False)
        user = targets.filter(pk=identity, removed_at=None).first() if identity < 2**63 else None
        if not user:
            raise PermissionDenied
    alias = ''
    if personal:
        key = visits.current_browser_key(request)
        aliases = BrowserAlias.objects.filter(user=user, browser_key=key)
        alias = aliases.values_list('alias', flat=True).first() or ''
    if write:
        if personal and data.get('action') == 'alias' and 'alias' in data:
            alias = _label(data, 'alias', 48, False)
            if alias:
                BrowserAlias.objects.update_or_create(user=user, browser_key=key, defaults={'alias': alias})
            else:
                aliases.delete()
        elif data.get('action') == 'revoke' and type(data.get('id')) is int and 0 < data['id'] < 2**63:
            device = AddinDevice.objects.filter(user=user, pk=data['id']).first()
            if not device:
                raise PermissionDenied
            _audit(actor, 'revoke', device)
            device.delete()
        else:
            raise ValidationError('无效的设备操作。')
    response = JsonResponse({'devices': _list(user), 'alias': alias})
    if personal:
        visits.current_browser_key(request, response)
    return response
