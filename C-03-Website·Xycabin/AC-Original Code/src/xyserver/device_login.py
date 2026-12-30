"""Extra sign-in step for superusers. A remembered browser never replaces a password."""
import secrets

from django.core.exceptions import ValidationError
from django.core.validators import validate_email
from django.http import JsonResponse
from django.middleware.csrf import get_token
from django.utils import timezone
from django.utils.crypto import constant_time_compare, salted_hmac

from . import mail_verification as mail
from .models import User
from .services import system_settings, throttle, throttle_key

COOKIE = '__Host-xycabin-device'
MAX_AGE = 30 * 24 * 3600
PENDING = 'pending_device_login'
STALE = '登录验证已失效，请重新输入账号和密码。'


def _state(user):
    # get_session_auth_hash covers both the password hash and the revocable session epoch.
    return salted_hmac('xycabin.superuser.device.v1',
                       f'{user.pk}:{user.get_session_auth_hash()}:{user.email}', algorithm='sha256').hexdigest()


def _binding(request, user, key):
    return salted_hmac('xycabin.superuser.login.v1', f'{request.session.session_key}:{_state(user)}:{key}',
                       algorithm='sha256').hexdigest()


def remember(response, user):
    # The cookie holds only an opaque random value and Django's time-limited signature.
    response.set_signed_cookie(COOKIE, secrets.token_urlsafe(32), salt=_state(user),
                               secure=True, httponly=True, samesite='Strict', path='/', max_age=MAX_AGE)
    return response


def _send(request, user, key=None):
    connection, sender = mail.mail_connection()
    if not throttle_key(f'device-minute:{user.pk}', 1, 60):
        raise mail.EmailCodeFailure('验证码发送过于频繁，请在 60 秒后重试。', 429, 60)
    if (not throttle_key(f'device-hour:{user.pk}', 6, 3600)
            or not throttle(request, 'device-send', 20, 3600)
            or not throttle_key('device-global', 100, 3600)):
        raise mail.EmailCodeFailure('验证码发送次数已达上限，请在 1 小时后重试。', 429, 3600)
    # Only rotate the session after SMTP accepts the message. A failed first send
    # must not destroy a guest session or leave a pending sign-in.
    first = key is None
    if first:
        key = secrets.token_hex(32)
    title = ' '.join(system_settings()['site_title'].splitlines())
    try:
        mail.deliver_code(key, user.email, title + ' 新设备登录验证码',
                          '超级管理员新设备登录', connection, sender, user)
    except mail.EmailCodeFailure as error:
        if error.status != 503:
            raise
        # deliver_code has already retired the previous code for this key.
        message = '验证码发送失败。' + ('' if first else '旧验证码已失效。') + '请在 60 秒后重试，若仍失败请联系站点维护人员。'
        return JsonResponse({'message': message, 'remaining': 0, 'retry_after': 60}, status=503,
                            headers={'Retry-After': '60'})
    if first:
        # Do not carry pre-login identifiers, activation state or guest rights into this step.
        request.session.flush()
        request.session.create()
        request.session.set_expiry(2 * mail.LIFETIME)
        request.session[PENDING] = {'account': user.pk, 'key': key, 'binding': _binding(request, user, key),
                                    'started': timezone.now().timestamp()}
    masked = user.email[:1] + '***@' + user.email.rsplit('@', 1)[1]
    return JsonResponse({'device_required': True, 'masked_email': masked, 'csrf_token': get_token(request),
                         'retry_after': 60, 'expires_in': mail.LIFETIME})


def challenge(request, user):
    if request.user.is_authenticated:
        raise mail.EmailCodeFailure('请先退出当前账号，再登录超级管理员账号。', 409)
    if not user.is_staff or user.activation_due:
        raise mail.EmailCodeFailure('超级管理员账号状态异常，请联系站点维护人员。', 403)
    try:
        validate_email(user.email)
    except ValidationError:
        raise mail.EmailCodeFailure('超级管理员尚未绑定可用邮箱，请联系站点维护人员。', 403) from None
    if not user.email_verified:
        raise mail.EmailCodeFailure('超级管理员邮箱尚未验证，请在已登录设备的个人设置中完成邮箱验证。', 403)
    if request.get_signed_cookie(COOKIE, default=None, salt=_state(user), max_age=MAX_AGE):
        return None
    return _send(request, user)


def _pending(request, *, resend):
    pending = request.session.get(PENDING)
    if not pending or not pending.get('key') or request.user.is_authenticated:
        raise mail.EmailCodeFailure(STALE, 409)
    # Keep a fixed password-proof deadline even if requests extend the session.
    # A resend during the first 10 minutes has a full 10 minutes of validity.
    age = timezone.now().timestamp() - pending['started']
    if age >= (1 if resend else 2) * mail.LIFETIME:
        raise mail.EmailCodeFailure(STALE, 409)
    rows = User.objects if resend else User.objects.select_for_update()
    user = rows.filter(pk=pending['account'], is_superuser=True, is_staff=True, is_active=True,
                       removed_at=None, registration_status=User.RegistrationStatus.APPROVED,
                       activation_due=None, email_verified=True).first()
    if not user or not constant_time_compare(_binding(request, user, pending['key']), pending['binding']):
        raise mail.EmailCodeFailure(STALE, 409)
    return user, pending['key']


def resend(request):
    return _send(request, *_pending(request, resend=True))


def verify(request, code):
    """Called in the login transaction. Return the failure so failed attempts commit."""
    user, key = _pending(request, resend=False)
    if not throttle(request, 'device-check', 30, 600):
        raise mail.EmailCodeFailure('验证过于频繁，请稍后再试。', 429, 600)
    result = mail.check_bound_code(key, user.email, code, user, consume=True)
    return user, result
