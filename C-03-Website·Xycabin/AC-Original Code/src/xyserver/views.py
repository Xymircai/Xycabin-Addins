import base64
import io
import json
from zipfile import ZipFile
import re
from collections import defaultdict
from functools import lru_cache, wraps
from pathlib import Path
from uuid import UUID, uuid4

from django.conf import settings
from django.contrib.auth import authenticate, login, logout, update_session_auth_hash
from django.contrib.auth.password_validation import validate_password
from django.core.cache import cache
from django.core.exceptions import PermissionDenied, ValidationError
from django.core.paginator import Paginator
from django.core.validators import validate_email
from django.db import IntegrityError, transaction
from django.db.models import Case, Count, IntegerField, Q, Value, When
from django.http import FileResponse, Http404, HttpResponse, HttpResponseRedirect, JsonResponse, StreamingHttpResponse
from django.middleware.csrf import get_token
from django.utils import timezone
from django.utils.html import json_script
from django.utils.http import content_disposition_header
from django.utils.http import parse_etags
from django.views.decorators.csrf import ensure_csrf_cookie
from django.views.decorators.cache import never_cache
from django.views.decorators.http import require_safe

from site_core import (FAVICON_FILE, FAVICON_TYPE, TUTORIAL_TYPES,
                       tutorial_files)

from .catalog_library import catalog_preview_asset, list_catalog, managed_file_metadata, resource_people
from . import daily, archives, disk_inventory, download_policy, folder_rules, music_library, operations
from . import almanac, file_attachments, life, services
from .file_manifest import version_manifest
from .learning import (can_manage, insert_item, item_data, item_index, item_name, learning_path,
                       move_item, nested_group_counts, organize_items, parent_folder, preview_type, trail,
                       with_learning_sizes)
from .learning_names import learning_name_sort_key
from .models import AuditEvent, Category, FolderRule, LearningItem, Resource, SiteSettings, SiteVisit, SubmissionTutorial, UploadSubmission, User, WelcomeDownload
from .mail_settings import public_profile, save_profile
from .mail_verification import EmailCodeFailure, checked_email, consume_code, send_code, send_reset_code
from .registration_review import send_approval_notice
from . import recycle, visits, console, device_login as devices
from .authority import can, allowed
from .site_gate import login_page
from .site_startup import signed_in_shell
from .site_delivery import installer_bytes, media_response, read_site_delivery
from .site_bundles import asset_response, bundles
from .release_assets import publish_release, release_details, release_entries, release_id, release_order
from .release_assets import RELEASE_ASSETS, REPOSITORY, mirror_source, registry, release_file, replace_release, record_release_notes, sync_release
from .services import (catalog_settings, BUILTIN_NAVIGATION_CATEGORIES, NAVIGATION_KEY, NON_CATALOG_CATEGORIES, WEB_DIRECTORY_KEY, attachment_url, category_data, consume_captcha, defaults, download_targets,
                       checked_version, flag, hidden_navigation, installer_channels, load_defaults, managed_resources,
                       issue_captcha, navigation_key, navigation_selection, position, public_site, published_resources, read_json, resource_data, safe_baidu,
                       safe_download, system_settings, text, throttle, throttle_key, update_resource_downloads, user_data, valid_slug, validate_guides,
                       validate_resource, web_directory_settings, welcome_download_data, welcome_targets)
from .submissions import (POLICY_KEY, publish_submission, save_submission, storage_path, store_upload, submission_attachment,
                          submission_data, submission_file_types, submission_formats, upload_attachment, upload_categories, upload_details_required,
                          upload_filename, validate_submission_formats)
from .tutorial_uploads import ordered_media, delete_tutorials, tutorial_upload_path, validate_tutorial_file


from . import invoice_policy as bills, invoice_jobs
from .services import avatar_key, avatar_url, attach_people, personal_data, directory_groups, directory_link, directory_url


def download_sign_in(request):
    if request.method == 'GET' and request.headers.get('Sec-Fetch-Mode') == 'navigate':
        return HttpResponseRedirect('/?login=download')
    return JsonResponse({'message': '请先登录'}, status=401)


def endpoint(methods, administrator=False, authenticated=False):
    def decorate(fn):
        @wraps(fn)
        def wrapped(request, *args, **kwargs):
            if request.method not in methods:
                return JsonResponse({'message': '不支持此操作'}, status=405)
            if authenticated and not request.user.is_authenticated:
                if request.path.startswith('/downloads/'):
                    return download_sign_in(request)
                return JsonResponse({'message': '请先登录'}, status=401)
            if administrator and (not request.user.is_authenticated or not request.user.is_staff):
                return JsonResponse({'message': '此操作仅限管理员'}, status=403 if request.user.is_authenticated else 401)
            if administrator and not allowed(request.user, fn.__name__, request.method):
                return JsonResponse({'message': '未获此操作权限，请刷新后重试'}, status=403)
            try:
                return fn(request, *args, **kwargs)
            except PermissionDenied:
                return JsonResponse({'message': '当前账号没有这项权限'}, status=403)
            except ValidationError as error:
                errors = {k: '；'.join(v) for k, v in error.message_dict.items()} if hasattr(error, 'message_dict') else {}
                return JsonResponse({'message': '；'.join(error.messages), 'errors': errors}, status=400)
            except IntegrityError:
                return JsonResponse({'message': '账号、邮箱或标识已经存在'}, status=409)
        return wrapped
    return decorate


def csrf_failure(request, reason=''):
    return JsonResponse({'message': '会话校验失败，请刷新页面后重试'}, status=403)


def auth_response(request, status=200):
    return JsonResponse({'user': personal_data(request.user) if request.user.is_authenticated else None,
                         'csrf_token': get_token(request)}, status=status)


@require_safe
def avatar_image(request, identity, revision):
    if identity > 2**63 - 1 or not re.fullmatch('[0-9a-f]{32}', revision):
        raise Http404
    private = request.path.startswith('/api/avatars/')
    users = User.objects.filter(pk=identity)
    if not (private and request.user.is_authenticated and can(request.user, 'restore')):
        users = users.filter(removed_at__isnull=True)
    if not (users.exists() and SiteSettings.objects.filter(key=avatar_key(identity), data__revision=revision).exists()):
        raise Http404
    try:
        stream = (settings.RUNTIME_ROOT / 'avatars' / f'{identity}-{revision}.png').open('rb')
    except FileNotFoundError:
        raise Http404
    response = FileResponse(stream, content_type='image/png')
    response['Cache-Control'] = 'private, no-store' if private else 'public, max-age=31536000, immutable'
    response['X-Content-Type-Options'] = 'nosniff'
    return response


@endpoint(['POST', 'DELETE'], authenticated=True)
def change_avatar(request):
    from PIL import Image, ImageOps
    from django.db import connection
    identity = request.user.pk
    data = request.POST if request.method == 'POST' else read_json(request)
    if str(data.get('account')) != str(identity):
        raise PermissionDenied
    if not throttle_key(f'avatar:{identity}', 20, 600):
        return JsonResponse({'message': '更换头像过于频繁，请稍后重试'}, status=429)
    folder = settings.RUNTIME_ROOT / 'avatars'
    revision = ''
    if request.method == 'POST':
        sources = request.FILES.getlist('avatar')
        if len(sources) != 1 or sources[0].size > 2 * 1024 * 1024:
            raise ValidationError('请选择一张不超过 2 MB 的裁切图片')
        try:
            with Image.open(sources[0], formats=['JPEG', 'PNG', 'WEBP']) as source:
                if source.width * source.height > 4096**2 or getattr(source, 'is_animated', False):
                    raise ValidationError('头像尺寸过大或包含动画')
                bitmap = ImageOps.fit(ImageOps.exif_transpose(source).convert('RGBA'), (256, 256),
                                      method=Image.Resampling.LANCZOS)
                bitmap.info.clear()
        except (OSError, ValueError, SyntaxError, Image.DecompressionBombError) as error:
            raise ValidationError('请上传完整的 PNG、JPEG 或 WebP 图片') from error
        folder.mkdir(parents=True, exist_ok=True)
        revision = uuid4().hex
    # Serialize the revision swap so that a concurrent reset cannot remove a newer file.
    key = avatar_key(identity)
    path = folder / f'{identity}-{revision}.png'
    try:
        if revision:
            bitmap.save(path, format='PNG')
        with transaction.atomic():
            if connection.vendor == 'sqlite':
                SiteSettings.objects.filter(pk=-1).update(data={})
            User.objects.select_for_update().get(pk=identity)
            row, _ = SiteSettings.objects.select_for_update().get_or_create(key=key)
            previous = row.data.get('revision', '')
            if revision:
                row.data = {'revision': revision}
                row.save(update_fields=['data'])
            else:
                row.delete()
            if re.fullmatch('[a-f0-9]{32}', previous):
                old = folder / f'{identity}-{previous}.png'
                transaction.on_commit(lambda: old.unlink(missing_ok=True), robust=True)
    except Exception:
        if revision:
            path.unlink(missing_ok=True)
        raise
    return auth_response(request)


def browsing(request):
    return request.user.is_authenticated or request.session.get('guest') is True


@endpoint(['POST'])
def guest_entry(request):
    if not request.user.is_authenticated:
        request.session['guest'] = True
        request.session.set_expiry(0)
    return JsonResponse({'ok': True})


def browse_only(fn):
    """Allow the guest session to read this specific view, never to mutate it."""
    @wraps(fn)
    def wrapped(request, *args, **kwargs):
        if not request.user.is_authenticated and (request.method not in ('GET', 'HEAD') or not browsing(request)):
            return JsonResponse({'message': '请先登录'}, status=401)
        return fn(request, *args, **kwargs)
    return wrapped


def bootstrap_data(request, packages):
    if browsing(request):
        saved = catalog_settings(music_library.KEY, avatar_key(request.user.pk))
        music = saved.get(music_library.KEY, {})
        data = public_site(packages, request.user, saved=saved)
        data['music_tracks'] = music_library.public_tracks(music)
        data['music_defaults'] = music_library.audio_defaults(music)
    else:
        config = system_settings()
        data = {key: config[key] for key in ('registration_enabled', 'email_verification_enabled')}
        data['site'] = {'brand_icon': config['brand_icon']}
    return {'public': data, 'guest': not request.user.is_authenticated and browsing(request),
            'user': personal_data(request.user, saved) if request.user.is_authenticated else None,
            'csrf_token': get_token(request)}


@never_cache
@ensure_csrf_cookie
@endpoint(['GET'])
def bootstrap(request):
    _, packages = site_delivery() if browsing(request) else (None, {})
    return JsonResponse(bootstrap_data(request, packages))


@endpoint(['GET'], administrator=True)
def admin_operations(request, panel):
    if panel == 'disk':
        return JsonResponse(disk_inventory.disk_breakdown())
    if panel not in ('quota', 'renewal'):
        raise Http404
    return JsonResponse(operations.status(panel))


@never_cache
@endpoint(['GET'], administrator=True)
def admin_renewal_guide_image(request, image):
    if image not in ('tencent-renew', 'aliyun-product', 'aliyun-domains', 'aliyun-renew'):
        raise Http404()
    path = Path(__file__).with_name('renewal_guide') / (image + '.png')
    try:
        return FileResponse(path.open('rb'), content_type='image/png')
    except FileNotFoundError as error:
        raise Http404() from error


@never_cache
@endpoint(['POST'], administrator=True)
def admin_renewal_credentials(request, provider):
    if provider not in ('domain', 'server'):
        raise Http404()
    if not request.user.is_superuser:
        return JsonResponse({'message': '只有超级管理员可以查看云控制台账密'}, status=403)
    if settings.PRODUCTION and not request.is_secure():
        return JsonResponse({'message': '请通过 HTTPS 查看账密'}, status=403)
    if not throttle_key(f'renewal-reauth:{request.user.pk}', 5, 300):
        return JsonResponse({'message': '验证次数过多，请五分钟后再试'}, status=429)
    password = read_json(request).get('password')
    if not isinstance(password, str) or not password or not request.user.check_password(password):
        audit(request, 'renewal.credentials.denied', provider)
        return JsonResponse({'message': '当前账号密码不正确'}, status=403)
    credentials = operations.renewal_credentials(provider)
    if credentials is None:
        return JsonResponse({'message': '此续费账号尚未配置'}, status=404)
    audit(request, 'renewal.credentials.reveal', provider)
    return JsonResponse(credentials)


@endpoint(['GET', 'POST'], administrator=True)
def admin_disk_cleanup(request):
    cutoff = timezone.now()
    page_caches = (load_defaults, read_site_delivery, login_page, configured_videos)
    caches = sum(cached.cache_info().currsize for cached in page_caches)
    if request.method == 'GET':
        items = [item for item, _, _ in operations.cleanup_candidates(cutoff)]
        if caches:
            items.append({'id': 'memory_cache', 'kind': 'memory_cache', 'name': '网站内存缓存', 'size': None,
                          'count': caches})
        host = disk_inventory.host_storage('candidates')
        if host:
            items.extend(host['items'])
        return JsonResponse({'items': items, 'history_available': bool(host),
                             'deployment_available': bool(host and host.get('deployment_available')),
                             'empty_sudoers_available': bool(host and host.get('empty_sudoers_available')),
                             'held_stages': host.get('held_stages', []) if host else [],
                             'held_stage_count': host.get('held_stage_count', 0) if host else 0})

    body = read_json(request)
    selected = body.get('items')
    if (not isinstance(selected, list) or not selected or len(selected) > 5000
            or any(not isinstance(key, str) or len(key) > 160 for key in selected)):
        raise ValidationError('请选择要清理的项目。')
    selected = set(selected)
    clear_memory = 'memory_cache' in selected
    selected.discard('memory_cache')
    historical = {key for key in selected if key.startswith('history:')}
    deployment = {key for key in selected if key.startswith('deployment:')}
    empty_sudoers = {key for key in selected if key.startswith('sudoers_empty:')}
    host_items = historical | deployment | empty_sudoers
    if len(host_items) > 1000 or any(not re.fullmatch(r'(?:history|deployment|sudoers_empty):[a-f0-9]{64}', key)
                                    for key in host_items):
        raise ValidationError('请刷新清理清单并重新选择项目。一次最多可清理 1000 项主机文件。')
    if historical and body.get('confirm_history') is not True:
        raise ValidationError('请先确认清理所选历史整站备份。')
    if deployment and body.get('confirm_deployment') is not True:
        raise ValidationError('请先确认已保留仍需使用的更新包。')
    if empty_sudoers and body.get('confirm_empty_sudoers') is not True:
        raise ValidationError('请先确认清理所选空 sudoers 临时目录。')
    result = operations.apply_cleanup(selected - host_items, operations.cleanup_candidates(cutoff), cutoff)
    if host_items:
        cleaned = disk_inventory.host_storage(sorted(host_items))
        if cleaned:
            for key in ('removed', 'skipped', 'failed', 'bytes'):
                result[key] += cleaned[key]
        else:
            result['failed'] += len(host_items)
    if clear_memory:
        for cached in page_caches:
            cached.cache_clear()
    if result['removed']:
        disk_inventory.invalidate()
    result['memory_cache'] = caches if clear_memory else 0
    audit(request, 'storage.cleanup', f"removed={result['removed']} memory_cache={result['memory_cache']} failed={result['failed']}")
    return JsonResponse(result)


@ensure_csrf_cookie
@endpoint(['GET'])
def session(request):
    if settings.PRODUCTION and request.user.is_authenticated:
        from .invoice_jobs import wake
        wake()
    if not request.user.is_authenticated:
        return auth_response(request)
    # Read the public icon alongside the avatar and optional music settings in one query.
    keys = ['main', avatar_key(request.user.pk)]
    if request.GET.get('music') == '1':
        keys.append(music_library.KEY)
    saved = dict(SiteSettings.objects.filter(key__in=keys).values_list('key', 'data'))
    data = {'user': personal_data(request.user, saved), 'csrf_token': get_token(request),
            'brand_icon': services.brand_icon(saved.get('main', {}))}
    if music_library.KEY in keys:
        data['music_defaults'] = music_library.audio_defaults(saved.get(music_library.KEY, {}))
    return JsonResponse(data)


@never_cache
@endpoint(['GET', 'POST', 'DELETE'], authenticated=True)
def daily_reading(request):
    if request.method == 'DELETE':
        daily.forget(User, request.user)
        return JsonResponse({'configured': False})
    with transaction.atomic():
        if request.method == 'POST':
            daily.save(request.user, daily.profile(read_json(request)))
        edit = request.method == 'GET' and request.GET.get('edit') == '1'
        return JsonResponse(daily.reading(request.user, request.GET.get('offset', 480), edit))


@never_cache
@endpoint(['GET', 'POST'], authenticated=True)
def daily_period(request):
    data = read_json(request) if request.method == 'POST' else None
    return JsonResponse(almanac.period(request.user, request.GET, data))


@never_cache
@endpoint(['GET', 'POST', 'DELETE'], authenticated=True)
def daily_life(request):
    if request.method == 'GET':
        return JsonResponse(life.read(request.user, request.GET))
    return JsonResponse(life.write(request.user, read_json(request), request.method == 'DELETE'))


@never_cache
@endpoint(['POST'])
def daily_weather(request):
    if not browsing(request):
        return JsonResponse({'message': '请先进入网站'}, status=401)
    if not (throttle_key(f'weather:{request.user.pk}', 12, 60) if request.user.is_authenticated
            else throttle(request, 'guest-weather', 24, 60)):
        return JsonResponse({'message': '请稍等一分钟再查天气'}, status=429)
    return JsonResponse(daily.forecast(read_json(request), request.META.get('REMOTE_ADDR', '')))


@endpoint(['GET'])
def captcha(request):
    purpose = request.GET.get('purpose', '')
    if purpose not in ('register', 'login', 'reset'):
        raise ValidationError('验证码用途无效')
    if not throttle(request, 'captcha', 90, 60):
        return JsonResponse({'message': '换图过于频繁，请稍后重试'}, status=429)
    return JsonResponse(issue_captcha(request, purpose))


def clean_username(raw_username):
    username = raw_username.strip() if isinstance(raw_username, str) else ''
    if not 1 <= len(username) <= 15 or re.search(r'[\x00-\x1f\x7f-\x9f\u2028\u2029\ud800-\udfff]', username):
        raise ValidationError({'username': '请输入 1–15 个字符，支持中文、符号和表情，不含控制字符。'})
    return username


@endpoint(['POST'])
def register(request):
    if not system_settings()['registration_enabled']:
        return JsonResponse({'message': '注册暂未开放'}, status=403)
    if not throttle(request, 'register', 12, 3600):
        return JsonResponse({'message': '注册尝试过于频繁，请稍后重试'}, status=429)
    data = read_json(request)
    birth_raw = data.get('birthday')
    time_raw = data.get('time')
    birth_profile = None
    if birth_raw not in ('', None):
        birth_input = {'birthday': birth_raw}
        if time_raw not in ('', None):
            birth_input['time'] = time_raw
        birth_profile = daily.profile(birth_input)
    consume_captcha(request, 'register', data)
    username = clean_username(data.get('username'))
    password = data.get('password', '')
    if not isinstance(password, str) or len(password) > 64 or not password.strip():
        raise ValidationError({'password': '密码格式无效'})
    if data.get('confirm') != password:
        raise ValidationError({'confirm': '两次输入的密码不一致'})
    email = text(data, 'email', 254).lower()
    try:
        validate_email(email)
    except ValidationError as error:
        raise ValidationError({'email': error.messages})
    try:
        validate_password(password)
    except ValidationError as error:
        raise ValidationError({'password': error.messages})
    with transaction.atomic():
        verification = system_settings()['email_verification_enabled']
        email_error = consume_code(request, email, data.get('email_code')) if verification else None
        if email_error is None:
            # Preserve the chosen Unicode spelling so the same input works at sign-in.
            user = User(username=username, email=email, is_active=False, email_verified=verification,
                        registration_status=User.RegistrationStatus.PENDING)
            user.set_password(password)
            user.save()
            if birth_profile:
                daily.save(user, birth_profile)
            AuditEvent.objects.create(actor=user, action='register', target=str(user.pk))
    if email_error:
        raise ValidationError({'email_code': email_error})
    return JsonResponse({'user': None, 'status': User.RegistrationStatus.PENDING,
                         'message': '注册申请已提交，审核通过后即可登录。请留意邮箱。',
                         'csrf_token': get_token(request)}, status=201)


@endpoint(['POST'])
def registration_email_code(request):
    return email_code_response(request, send_code)


@endpoint(['POST'])
def password_reset_email_code(request):
    return email_code_response(request, send_reset_code)


def email_code_response(request, sender):
    try:
        return JsonResponse(sender(request, read_json(request)))
    except EmailCodeFailure as error:
        return email_code_error(error)


def email_code_error(error):
    response = JsonResponse({'message': str(error), 'retry_after': error.retry_after}, status=error.status)
    if error.retry_after:
        response['Retry-After'] = str(error.retry_after)
    return response


@never_cache
@endpoint(['POST'], authenticated=True)
def account_profile(request, action):
    """Self service only. The supplied ID guards against account switches in another tab."""
    import unicodedata
    from django.contrib.auth.hashers import check_password
    from . import mail_verification as mail

    data = read_json(request)
    owner = request.user
    if action not in ('nickname', 'password', 'email-code', 'email'):
        return JsonResponse({'message': '未知的设置项'}, status=404)
    if data.get('account') != owner.pk or getattr(owner, 'activation_due', None):
        return JsonResponse({'message': '登录状态已变化，请刷新后重试'}, status=403)
    if action != 'nickname':
        if not throttle_key(f'profile-auth:{owner.pk}', 15, 600) or not throttle(request, 'profile-auth', 60, 600):
            return JsonResponse({'message': '尝试过于频繁，请稍后重试'}, status=429)
        current = data.get('current')
        if not isinstance(current, str) or not current or not check_password(current, owner.password):
            raise ValidationError({'current': '当前密码不正确'})

    if action in ('email-code', 'email'):
        email = checked_email(data)
        if email == owner.email and owner.email_verified:
            raise ValidationError('该邮箱已经验证，无需更换')
        if User.objects.filter(email_key=email).exclude(pk=owner.pk).exists():
            raise ValidationError('该邮箱已被其他账号使用')
        # Keep this code separate from registration, first login and password reset.
        binding = mail.profile_binding(request, owner)
        if action == 'email-code':
            try:
                connection, sender = mail.mail_connection()
                if (not throttle_key(f'profile-send:{owner.pk}', 6, 3600)
                        or not throttle_key('profile-send-hour:' + email, 6, 3600)
                        or not throttle_key('profile-send-global', 100, 3600)
                        or not throttle_key('profile-send-minute:' + email, 1, 60)):
                    raise EmailCodeFailure('发送过于频繁，请稍后再试', 429, 60)
                mail.deliver_code(binding, email, system_settings()['site_title'] + ' 绑定邮箱验证码',
                                  '绑定邮箱', connection, sender, owner)
            except EmailCodeFailure as error:
                return JsonResponse({'message': str(error), 'retry_after': error.retry_after}, status=error.status)
            return JsonResponse({'message': '验证码已发送，10 分钟内有效。', 'retry_after': 60})

    with transaction.atomic():
        user = User.objects.select_for_update().get(pk=owner.pk)
        if (not user.is_active or user.email != owner.email
                or user.get_session_auth_hash() != owner.get_session_auth_hash()):
            return JsonResponse({'message': '账号状态已变化，请刷新后重试'}, status=409)
        if action == 'nickname':
            # first_name is the existing optional display field. Login and audit IDs stay stable.
            if 'nickname' not in data:
                raise ValidationError('请提交昵称')
            nickname = text(data, 'nickname', 24, required=False)
            if any(unicodedata.category(c) in ('Cc', 'Cs', 'Cf', 'Zl', 'Zp') for c in nickname):
                raise ValidationError('昵称不能包含控制字符或换行')
            user.first_name = nickname
            user.save(update_fields=['first_name'])
        elif action == 'password':
            password = data.get('password')
            if not isinstance(password, str) or len(password) > 64 or not password.strip():
                raise ValidationError('新密码请使用 8 至 64 个字符')
            if password != data.get('confirm'):
                raise ValidationError('两次输入的新密码不一致')
            if password == current:
                raise ValidationError('新密码不能与当前密码相同')
            validate_password(password, user)
            user.set_password(password)
            user.save(update_fields=['password'])
        else:
            error = mail.consume_bound_code(binding, email, data.get('code'), user)
            if error:
                # Return within the transaction so incorrect attempts count towards the limit.
                return JsonResponse({'message': error, 'errors': {'email_code': error}}, status=400)
            user.email, user.email_verified = email, True
            fields = ['email', 'email_key', 'email_verified']
            if user.is_superuser:
                # Re-binding the old address later must not revive its device cookies.
                user.session_epoch += 1
                fields.append('session_epoch')
            user.save(update_fields=fields)
    if action == 'password' or (action == 'email' and user.is_superuser):
        update_session_auth_hash(request, user)
    return JsonResponse({'user': personal_data(user), 'csrf_token': get_token(request)})


@endpoint(['POST'])
def password_reset(request):
    if not throttle(request, 'password-reset-submit', 25, 600):
        return JsonResponse({'message': '重试次数过多，请稍后再试'}, status=429)
    data = read_json(request)
    email = checked_email(data)
    password = data.get('password', '')
    if not isinstance(password, str) or len(password) > 64 or not password.strip():
        raise ValidationError({'password': '密码格式无效'})
    if data.get('confirm') != password:
        raise ValidationError({'confirm': '两次输入的密码不一致'})
    try:
        validate_password(password)
    except ValidationError as error:
        raise ValidationError({'password': error.messages}) from None

    current_user_id = request.user.pk
    with transaction.atomic():
        account = User.objects.select_for_update().filter(email_key=email, email_verified=True, is_active=True).first()
        invalid = consume_code(request, email, data.get('email_code'), account, purpose='reset')
        if account is not None and not invalid:
            account.set_password(password)
            account.save(update_fields=['password'])
            AuditEvent.objects.create(actor=account, action='password.reset', target=str(account.pk))
    if invalid or account is None:
        raise ValidationError({'email_code': invalid or '请重新获取验证码'})
    if current_user_id == account.pk:
        logout(request)
    return JsonResponse({'message': '密码已重置，请用新密码登录。', 'csrf_token': get_token(request)})


@endpoint(['POST'])
def sign_in(request):
    if not throttle(request, 'login', 15, 600):
        return JsonResponse({'message': '登录尝试过于频繁，请十分钟后重试'}, status=429)
    data = read_json(request)
    consume_captcha(request, 'login', data)
    username = text(data, 'username', 64)
    password = data.get('password', '')
    if not isinstance(password, str):
        raise ValidationError({'password': '请输入有效的密码'})
    user = authenticate(request, username=username, password=password)
    if user is None or (user.is_superuser and not password):
        status = getattr(request, 'registration_status', None)
        if status == User.RegistrationStatus.PENDING:
            return JsonResponse({'message': '注册申请正在审核，审核通过后即可登录。'}, status=403)
        if status == User.RegistrationStatus.REJECTED:
            return JsonResponse({'message': '注册申请未通过，请联系管理员。'}, status=403)
        return JsonResponse({'message': '用户名或密码不正确，或账号已停用', 'errors': {'password': '用户名或密码不正确，或账号已停用'}}, status=401)
    if user.is_superuser:
        try:
            challenge = devices.challenge(request, user)
        except EmailCodeFailure as error:
            return email_code_error(error)
        if challenge is not None:
            return challenge
    elif user.activation_due:
        if user.activation_due <= timezone.now():
            raise ValidationError('临时密码已过期，请联系管理员重置')
        request.session.flush()
        request.session['pending_activation'] = [user.pk, user.get_session_auth_hash()]
        request.session.set_expiry(1200)
        return JsonResponse({'activation': True, 'csrf_token': get_token(request)})
    return finish_login(request, user)


def finish_login(request, user):
    request.session.pop('guest', None)
    request.session.pop('pending_activation', None)
    request.session.pop(devices.PENDING, None)
    login(request, user, backend='xyserver.backends.CabinBackend')
    request.session.set_expiry(system_settings()['session_hours'] * 3600)
    return auth_response(request)


@never_cache
@endpoint(['POST'])
def device_login(request):
    data = read_json(request)
    try:
        if set(data) == {'send'} and data['send'] is True:
            return devices.resend(request)
        if set(data) != {'code'}:
            raise ValidationError('请提交新设备登录验证码。')
        with transaction.atomic():
            user, result = devices.verify(request, data['code'])
            if not result['verified']:
                return JsonResponse(result, status=400)
            return devices.remember(finish_login(request, user), user)
    except EmailCodeFailure as error:
        return email_code_error(error)


def activation_account(request, email, *, lock=False):
    pending = request.session.get('pending_activation')
    if not pending or request.user.is_authenticated:
        raise PermissionDenied
    rows = User.objects.select_for_update() if lock else User.objects
    user = rows.filter(pk=pending[0], activation_due__gt=timezone.now(), is_staff=False, is_superuser=False,
                       removed_at=None, is_active=True, registration_status='approved').first()
    if not user or user.get_session_auth_hash() != pending[1]:
        raise ValidationError('激活会话已失效，请重新登录')
    if User.objects.exclude(pk=user.pk).filter(email_key=email).exists():
        raise ValidationError('该邮箱已被占用')
    return user


@never_cache
@endpoint(['POST'])
def verify_email_code(request):
    from . import mail_verification as mail
    data = read_json(request)
    purpose = data.get('purpose')
    code = data.get('code')
    if purpose not in ('register', 'reset', 'profile', 'activate'):
        raise ValidationError('验证码用途无效')
    if not isinstance(code, str) or not re.fullmatch('[0-9]{6}', code):
        raise ValidationError({'email_code': '请输入 6 位数字验证码'})
    if not throttle(request, 'email-code-preview', 60, 600):
        return JsonResponse({'message': '验证过于频繁，请稍后重试'}, status=429)
    email = checked_email(data)
    account = None
    if purpose == 'profile':
        account = request.user
        if not account.is_authenticated or data.get('account') != account.pk or account.activation_due:
            raise PermissionDenied
        key = mail.profile_binding(request, account)
    else:
        key = mail.binding(request, purpose=purpose)
        if purpose == 'register':
            config = system_settings()
            if not config['registration_enabled'] or not config['email_verification_enabled']:
                raise PermissionDenied
        elif purpose == 'reset':
            account = User.objects.filter(email_key=email, email_verified=True, is_active=True).first()
        else:
            account = activation_account(request, email)
    return JsonResponse(mail.check_bound_code(key, email, code, account))


@endpoint(['POST'])
def activate(request):
    from . import mail_verification as mail
    data = read_json(request)
    email = checked_email(data)
    if data.get('send') is True:
        user = activation_account(request, email)
        if (not throttle(request, 'activate', 10, 600)
                or not throttle_key('activate-user:' + str(user.pk), 6, 3600)
                or not throttle_key('activate-email:' + email, 1, 60)):
            return JsonResponse({'message': '发送过于频繁，请稍后再试'}, status=429)
        try:
            connection, sender = mail.mail_connection()
            key = mail.binding(request, create=True, purpose='activate')
            mail.deliver_code(key, email, system_settings()['site_title'] + ' 首次登录验证码', '账号激活', connection, sender, user)
        except EmailCodeFailure as exc:
            return JsonResponse({'message': str(exc)}, status=exc.status)
        return JsonResponse({'message': '验证码已发送，10 分钟内有效'})
    with transaction.atomic():
        user = activation_account(request, email, lock=True)
        password = data.get('password')
        if not isinstance(password, str) or len(password) > 64 or not password.strip() or password != data.get('confirm'):
            raise ValidationError('请核对新密码和确认密码')
        validate_password(password, user)
        if user.check_password(password):
            raise ValidationError('新密码不能与临时密码相同')
        invalid = consume_code(request, email, data.get('code'), user, purpose='activate')
        if invalid:
            return JsonResponse({'message': invalid, 'errors': {'email_code': invalid}}, status=400)
        user.set_password(password)
        user.activation_due, user.email, user.email_verified = None, email, True
        user.save()
        console.event(user, 'activated', user.pk)
    request.session.flush()
    login(request, user, backend='xyserver.backends.CabinBackend')
    request.session.set_expiry(system_settings()['session_hours'] * 3600)
    return auth_response(request)


@endpoint(['POST'])
def sign_out(request):
    logout(request)
    return auth_response(request)


@endpoint(['GET'], administrator=True)
def overview(request):
    visible_users = manageable_users(request.user)
    return JsonResponse({'users': visible_users.count(), 'administrators': visible_users.filter(is_staff=True, is_active=True).count(),
                         'resources': Resource.active().count(), 'categories': Category.objects.count()})


def audit(request, action, target):
    AuditEvent.objects.create(actor=request.user, action=action, target=str(target))


def submission_page(request, rows, review=False):
    page = Paginator(rows.select_related('resource__category'), 12).get_page(request.GET.get('page', 1))
    items = [dict(submission_data(item, review=review), owner_id=item.uploader_id) for item in page]
    attach_people(items)
    return {'items': items,
            'page': page.number, 'pages': page.paginator.num_pages}


@endpoint(['GET', 'POST'], authenticated=True)
def uploads(request):
    if request.method == 'GET':
        data = submission_page(request, UploadSubmission.objects.filter(uploader=request.user))
        return JsonResponse({**data, 'categories': upload_categories(), 'max_file_size': settings.SUBMISSION_MAX_BYTES})
    files = request.FILES.getlist('file')
    if len(files) != 1:
        raise ValidationError({'file': '每次请选择一个文件'})
    details = upload_details_required(files[0].name)
    target_index = item_index(text(request.POST, 'index_number', 64, required=True)) if details else ''
    with transaction.atomic():
        item = save_submission(request.user, request.POST, files[0], target_index=target_index)
        bills.publish_if_direct(request.user,item,None)
    return JsonResponse({'item': submission_data(item)}, status=201)


def submission_guide_resource(user, identity, *, lock=False):
    submission = UploadSubmission.objects.filter(pk=identity, uploader=user,
                                                status=UploadSubmission.Status.APPROVED).first()
    if submission is None or not submission.resource_id:
        raise Http404()
    query = download_policy.permitted_resources(Resource.active(), user)
    if lock:
        query = query.select_for_update()
    resource = query.select_related('category').filter(pk=submission.resource_id).first()
    if resource is None:
        raise Http404()
    return resource


def author_guide_data(resource):
    guides = resource_data(resource, public=True)['guides']
    by_id = {guide['id']: guide for guide in guides}
    for asset in resource.submission_tutorials.all():
        if asset.guide_id in by_id:
            by_id[asset.guide_id].setdefault('uploads', []).append(
                {'id': str(asset.pk), 'filename': asset.filename, 'review_label': asset.get_review_status_display()})
    return {'title': resource.data['name'], 'guides': guides, 'revision': resource.updated_at.isoformat()}


@endpoint(['GET', 'PATCH'], authenticated=True)
def submission_guide(request, identity):
    if request.method == 'GET':
        resource = submission_guide_resource(request.user, identity)
        return JsonResponse(author_guide_data(resource))
    fields = read_json(request)
    with transaction.atomic():
        resource = submission_guide_resource(request.user, identity, lock=True)
        if fields.get('revision') != resource.updated_at.isoformat():
            return JsonResponse({'message': '指南已有更新，请关闭后重新打开编辑'}, status=409)
        guides = validate_guides(fields.get('guides'), resource_data(resource, public=True)['guides'])
        resource.data['guides'] = guides
        resource.save(update_fields=['data', 'updated_at'])
        delete_tutorials(resource.submission_tutorials.exclude(guide_id__in=[guide['id'] for guide in guides]))
        audit(request, 'submission.guide.update', resource.slug)
    return JsonResponse(author_guide_data(resource))


@endpoint(['POST'], authenticated=True)
def submission_guide_upload(request, identity, guide_id):
    resource = submission_guide_resource(request.user, identity)
    if not any(guide['id'] == guide_id for guide in resource_data(resource, public=True)['guides']):
        raise Http404()
    files = request.FILES.getlist('file')
    if len(files) != 1:
        raise ValidationError({'file': '每次请选择一个演示文件'})
    upload = files[0]
    filename = upload_filename(upload)
    validate_tutorial_file(upload, filename)
    asset = SubmissionTutorial(resource=resource, guide_id=guide_id, filename=filename)
    if not bills.direct(request.user,resource.library_folder):
        asset.review_status = UploadSubmission.Status.PENDING

    def save():
        with transaction.atomic():
            current = submission_guide_resource(request.user, identity, lock=True)
            if current.pk != resource.pk or not any(
                guide['id'] == guide_id for guide in resource_data(current, public=True)['guides']
            ):
                raise Http404()
            asset.save(force_insert=True)
            audit(request, 'submission.tutorial.create', asset.pk)

    store_upload(tutorial_upload_path(asset.pk), upload, save)
    return JsonResponse({'id': str(asset.pk), 'filename': asset.filename,
                         'review_label': asset.get_review_status_display()}, status=201)


@endpoint(['DELETE'], authenticated=True)
def submission_guide_delete(request, identity, guide_id, asset_id):
    with transaction.atomic():
        resource = submission_guide_resource(request.user, identity, lock=True)
        rows = resource.submission_tutorials.filter(guide_id=guide_id, pk=asset_id)
        if not rows.exists():
            raise Http404()
        delete_tutorials(rows)
        audit(request, 'submission.tutorial.delete', asset_id)
    return JsonResponse({'ok': True})


def catalog_category(library, *, manage=False, lock=False):
    if library in NON_CATALOG_CATEGORIES:
        raise Http404()
    rows = Category.objects.filter(slug=library)
    if lock:
        rows = rows.select_for_update()
    category = (rows if manage else rows.filter(visible=True)).first()
    if category is None:
        raise Http404()
    return category


def parse_rule_values(raw):
    if raw is None or raw == '':
        return None
    if isinstance(raw, (dict, list)):
        return raw
    try:
        parsed = json.loads(raw)
    except (TypeError, ValueError):
        raise ValidationError({'rule_values': '命名字段数据格式无效'}) from None
    if not isinstance(parsed, (dict, list)):
        raise ValidationError({'rule_values': '命名字段数据格式无效'})
    return parsed



@browse_only
@endpoint(['GET', 'POST'])
def catalog_items(request, library):
    manage = can(request.user, 'resources') and request.GET.get('manage') == '1'
    if request.method == 'GET':
        category = catalog_category(library, manage=manage)
        try:
            folder = parent_folder(request.GET.get('parent'), library=library, user=request.user)
        except Http404:
            return JsonResponse({'message': '文件夹不存在，可能已被删除'}, status=404)
        if request.GET.get('rail') == '1' and not folder and not manage:
            roots = LearningItem.active().filter(library=library, kind='folder', parent=None)
            folders = download_policy.permitted_learning(roots, request.user)
            files = published_resources(request.user).filter(category=category, library_folder=None)
            return JsonResponse({'items': list(folders.order_by('index_number', 'name_sort_key', 'id')
                                               .values('id', 'kind', 'name')),
                                 'resources': list(files.values_list('slug', flat=True))})
        listing = list_catalog(category, folder, request.user, request.GET, manage=manage)
        fold_plan = listing.pop('_fold_plan', None)
        if library == 'tools' and folder is None and not manage:
            # Assign the built-in tool to its designated publisher, independently of the viewer.
            author = User.objects.filter(Q(first_name='向宇') | Q(first_name='', username='向宇'),
                                         is_superuser=True, is_active=True, removed_at=None).order_by('pk').first()
            entry = {'owner': '向宇'}
            if author:
                entry['owner_id'] = author.pk
                attach_people([entry])
            listing['project_author'] = entry
        file_attachments.enrich(listing['items'], request.user, resource_key='resource', manage=manage)
        if fold_plan is not None:
            from . import invoice_bridge
            invoice_bridge.merge_channel_into_items(listing['items'], fold_plan, request.user, library=library,
                                                    query=request.GET.get('q', '').strip()[:160])
        inv_policy = bills.public(folder)
        from . import invoice_bridge, invoice_correct
        invoice_correct.enrich_invoice_flags(listing['items'], request.user, resource_key='resource', invoice_policy=inv_policy)
        invoice_bridge.enrich_library_invoice_bundle(listing['items'], request.user, resource_key='resource')
        if not request.user.is_authenticated:
            listing.pop('active_rule', None)
            return JsonResponse(listing)
        active_rule = listing.get('active_rule')
        file_types = (active_rule['allowed_extensions'] if active_rule and active_rule.get('allowed_extensions')
                      else submission_file_types(category.slug))
        extra = {'available_rules': folder_rules.available_rule_choices()} if can(request.user, 'rules') else {}
        return JsonResponse({**listing, **extra, 'direct_publish': bills.direct(request.user,folder), 'invoice_policy': inv_policy, 'upload_rules': {
            'file_types': file_types,
            'max_file_size': settings.SUBMISSION_MAX_BYTES,
        }})
    if request.content_type == 'multipart/form-data':
        catalog_category(library)
        files = request.FILES.getlist('file')
        if len(files) != 1:
            raise ValidationError({'file': '每次请选择一个文件'})
        folder = parent_folder(request.POST.get('parent'), library=library, user=request.user)
        active_rule = folder_rules.effective_folder_rule(folder)['rule']
        rule_values = parse_rule_values(request.POST.get('rule_values'))
        fields = request.POST.copy()
        fields['category'] = library
        details = upload_details_required(files[0].name)
        target_index = item_index(text(fields, 'index_number', 64, required=True)) if details else ''
        bills.guard_upload(folder)
        with transaction.atomic():
            item = save_submission(request.user, fields, files[0], target_folder=folder.pk if folder else None,
                                   target_index=target_index, folder_rule=active_rule, rule_values=rule_values)
            bills.capture(item,active_rule,rule_values,files[0].name,sub=True)
            bills.publish_if_direct(request.user,item,folder)
        return JsonResponse({'item': submission_data(item)}, status=201)
    if not can(request.user, 'resources'):
        return JsonResponse({'message': '此操作仅限管理员'}, status=403)
    fields = read_json(request)
    rule_mode, rule_obj = folder_rules.parse_folder_rule_assignment(fields)
    if (rule_obj or rule_mode != LearningItem.RuleMode.INHERIT) and not can(request.user, 'rules'):
        raise PermissionDenied
    try:
        with transaction.atomic():
            catalog_category(library, manage=manage, lock=True)
            folder = parent_folder(fields.get('parent'), library=library)
            item = insert_item(request.user, folder, item_name(fields.get('name')), library=library,
                               index_number=item_index(fields.get('index_number', '')),
                               rule_mode=rule_mode, folder_rule=rule_obj)
    except IntegrityError:
        return JsonResponse({'message': '此文件夹已有同名项目，或所在文件夹已被删除'}, status=409)
    return JsonResponse({'item': item_data(item, request.user)}, status=201)


@transaction.atomic
def edit_catalog_resource(request, library, identity, *, moving=False, deleting=False):
    if not identity.startswith('resource-'):
        raise Http404()
    slug = valid_slug(identity.removeprefix('resource-'))
    if moving:
        fields = read_json(request)
        if 'parent' not in fields:
            raise ValidationError('请选择移动目标')
        # Lock the destination before the resource, so deleting or moving a folder
        # cannot race with adding a resource to it.
        folder = parent_folder(fields['parent'], library=library, lock=True)
    row = Resource.active().select_for_update().filter(slug=slug, category__slug=library).first()
    if row is None:
        raise Http404()
    if request.method == 'DELETE' or deleting:
        from . import invoice_bridge
        outcomes = invoice_bridge.cascade_trash_children_for_item(request.user, row)
        recycle.trash(row, request.user)
        invoice_jobs.trash_published(row, request.user)
        if outcomes:
            invoice_bridge.write_library_audit(request, outcomes)
        audit(request, 'resource.trash', row.slug)
        return JsonResponse({'ok': True, 'attachments_removed': len(outcomes)})
    changes, event = [], 'resource.library.update'
    if moving:
        bills.guard_move(row,folder)
        if folder is not None:
            active_rule = folder_rules.effective_folder_rule(folder)['rule']
            if active_rule is not None:
                candidate = (row.data.get('filename') or '').strip() or (row.data.get('name') or '').strip()
                folder_rules.validate_filename_against_rule(
                    active_rule, candidate, allow_attachment_tag=folder_rules.is_attachment_file(row)
                )
        row.library_folder = folder
        changes.append('library_folder')
        event = 'resource.library.move'
    else:
        fields = read_json(request)
        active_rule = folder_rules.effective_folder_rule(row.library_folder)['rule'] if row.library_folder_id else None
        if 'rule_values' in fields and active_rule is not None:
            current_filename = (row.data.get('filename') or '').strip() or (row.data.get('name') or '').strip()
            parsed_values = parse_rule_values(fields['rule_values'])
            cur_stem, _, _ = folder_rules.split_filename_extension(current_filename, active_rule.allowed_extensions)
            _, preserved = folder_rules.extract_auto_timestamp_suffix(cur_stem, active_rule)
            siblings = {
                str(other.data.get('filename') or other.data.get('name') or '').casefold()
                for other in Resource.active().filter(library_folder=row.library_folder).exclude(pk=row.pk)
            }
            composed = folder_rules.allocate_unique_rule_filename(
                active_rule, current_filename, parsed_values, siblings, preserved_suffix=preserved
            )
            stem, _, _ = folder_rules.split_filename_extension(composed, active_rule.allowed_extensions)
            row.data['name'] = stem[:100]
            if row.data.get('filename'):
                row.data['filename'] = composed
            submission = getattr(row, 'submission', None)
            if submission is not None:
                submission.filename = composed
                submission.save(update_fields=['filename'])
            changes.append('data')
            event = 'resource.content.update'
        elif 'name' in fields:
            title = item_name(fields['name'])
            if len(title) > 100:
                raise ValidationError({'name': '资源名称最多 100 个字符'})
            if active_rule is not None:
                current_filename = (row.data.get('filename') or '').strip()
                _, ext_dot, _ = folder_rules.split_filename_extension(current_filename, active_rule.allowed_extensions)
                candidate = title if (not ext_dot or title.lower().endswith(ext_dot)) else (title + ext_dot)
                folder_rules.validate_filename_against_rule(
                    active_rule, candidate, allow_attachment_tag=folder_rules.is_attachment_file(row)
                )
                if current_filename:
                    row.data['filename'] = candidate
                    submission = getattr(row, 'submission', None)
                    if submission is not None:
                        submission.filename = candidate
                        submission.save(update_fields=['filename'])
            row.data['name'] = title
            changes.append('data')
            event = 'resource.content.update'
        if 'index_number' in fields:
            row.library_index = item_index(fields['index_number'])
            changes.append('library_index')
        if not changes:
            raise ValidationError('请输入名称或索引号')
    row.save(update_fields=[*changes, 'updated_at'])
    audit(request, event, row.slug)
    return JsonResponse({'item': {'index_number': row.library_index, 'name': row.data.get('name', ''),
                                  'filename': row.data.get('filename', '')}})


@endpoint(['PATCH', 'DELETE'], administrator=True)
def catalog_item(request, library, identity):
    catalog_category(library, manage=True)
    if isinstance(identity, UUID):
        return learning_item(request, identity, library=library)
    return edit_catalog_resource(request, library, identity)


@endpoint(['POST'], administrator=True)
def move_catalog_item(request, library, identity):
    catalog_category(library, manage=True)
    if isinstance(identity, UUID):
        return move_learning_item(request, identity, library=library)
    return edit_catalog_resource(request, library, identity, moving=True)


@endpoint(['POST'], administrator=True)
def trash_catalog_batch(request, library):
    catalog_category(library, manage=True)
    items = {}
    for identity in batch_input(request):
        if isinstance(identity, str) and identity.startswith('resource-'):
            valid_slug(identity.removeprefix('resource-'))
            items[identity] = None
        else:
            folder_id = batch_uuid(identity)
            items[str(folder_id)] = folder_id
    results = []
    for identity, folder_id in items.items():
        if folder_id is None:
            try:
                edit_catalog_resource(request, library, identity, deleting=True)
                error = None
            except Http404:
                error = (404, '此项目已不存在')
        else:
            error = trash_learning_record(request, folder_id, library=library)
        results.append({'id': identity, 'ok': error is None, 'message': error[1] if error else ''})
    return JsonResponse({'items': results})


@browse_only
@endpoint(['GET', 'POST'])
def learning_items(request):
    try:
        if request.method == 'GET':
            folder = parent_folder(request.GET.get('parent'), user=request.user)
            query = request.GET.get('q', '').strip()[:160].casefold()
            rows = LearningItem.active().filter(parent=folder, library='learning').select_related('owner', 'folder_rule')
            rows = visible_learning_files(rows, request.user)
            if request.GET.get('rail') == '1' and not folder:
                return JsonResponse({'items': list(rows.order_by('index_number', 'name_sort_key', 'id')
                                                    .values('id', 'kind', 'name'))})
            from . import invoice_bridge
            child_models = list(visible_learning_files(
                LearningItem.active().filter(parent=folder, library='learning', kind=LearningItem.Kind.FILE), request.user))
            fold_plan = invoice_bridge.channel_fold_plan(child_models)
            hidden_ids = [fold_plan['items_by_target'][t].pk for t in fold_plan['hidden_targets'] if t in fold_plan['items_by_target']]
            if hidden_ids:
                rows = rows.exclude(pk__in=hidden_ids)
            if query:
                matched_targets = invoice_bridge.matching_parent_targets(fold_plan, query)
                extra_pids = [fold_plan['items_by_target'][t].pk for t in matched_targets if t in fold_plan['items_by_target']]
                rows = rows.filter(Q(name_key__contains=query) | Q(pk__in=extra_pids)) if extra_pids else rows.filter(name_key__contains=query)
            descendants = visible_learning_files(
                LearningItem.active().filter(library='learning', parent__isnull=False), request.user)
            sort_by_size = request.GET.get('sort') == 'size'
            if sort_by_size:
                rows = with_learning_sizes(rows, descendants)
            rows, groups, columns = organize_items(rows, request.GET, sized=sort_by_size)
            page = Paginator(rows, 30).get_page(request.GET.get('page', 1))
            indicators = download_policy.policy_indicators(folder)
            parent_rule = folder_rules.effective_folder_rule(folder)
            if not sort_by_size:
                page.object_list = with_learning_sizes(page.object_list, descendants)
            items = [dict(item_data(item, request.user, parent_indicators=indicators, parent_rule=parent_rule),
                          group_path=[getattr(item, column) for column in columns])
                     for item in page]
            attach_people(items)
            file_attachments.enrich(items, request.user)
            invoice_bridge.merge_channel_into_items(items, fold_plan, request.user, library='learning', query=query)
            inv_policy = bills.public(folder)
            from . import invoice_bridge, invoice_correct
            invoice_correct.enrich_invoice_flags(items, request.user, invoice_policy=inv_policy)
            invoice_bridge.enrich_library_invoice_bundle(items, request.user)
            counts = nested_group_counts(rows, [item['group_path'] for item in items], columns)
            if not request.user.is_authenticated:
                return JsonResponse({'items': items, 'groups': groups, 'group_counts': counts,
                                     'trail': trail(folder), 'page': page.number, 'pages': page.paginator.num_pages,
                                     'total': page.paginator.count})
            extra = {'available_rules': folder_rules.available_rule_choices()} if can(request.user, 'rules') else {}
            return JsonResponse({'items': items, 'groups': groups, 'group_counts': counts,
                                 'trail': trail(folder), 'page': page.number, 'pages': page.paginator.num_pages,
                                 'total': page.paginator.count,
                                 'direct_publish': bills.direct(request.user,folder), 'invoice_policy': inv_policy,
                                 'active_rule': folder_rules.active_rule_payload(folder, effective=parent_rule),
                                 **extra})
        if request.content_type == 'multipart/form-data':
            folder = parent_folder(request.POST.get('parent'), user=request.user)
            files = request.FILES.getlist('file')
            if len(files) != 1:
                raise ValidationError({'file': '每次请求须包含一个文件'})
            upload = files[0]
            bills.guard_upload(folder)
            rule_values = None
            final_name = item_name(upload.name)
            active_rule = folder_rules.effective_folder_rule(folder)['rule']
            if active_rule is not None:
                rule_values = parse_rule_values(request.POST.get('rule_values'))
                if rule_values is not None:
                    used_keys = set(LearningItem.active().filter(parent=folder, library='learning').values_list('name_key', flat=True))
                    final_name = folder_rules.allocate_unique_rule_filename(active_rule, upload.name, rule_values, used_keys)
                else:
                    folder_rules.validate_filename_against_rule(active_rule, final_name)
            details = upload_details_required(final_name)
            idx_val = item_index(text(request.POST, 'index_number', 64, required=True)) if details else ''
            ver_val = checked_version(text(request.POST, 'version', 40, required=True)) if details else ''
            desc_val = text(request.POST, 'description', 400, required=True) if details else ''
            item = None
            max_tries = 5 if (active_rule is not None and rule_values is not None) else 1
            for attempt in range(max_tries):
                try:
                    upload.seek(0)
                    item = insert_item(request.user, folder, final_name, upload,
                                       index_number=idx_val, version=ver_val, description=desc_val)
                    break
                except IntegrityError:
                    if attempt + 1 >= max_tries:
                        raise
                    used_keys = set(LearningItem.active().filter(parent=folder, library='learning').values_list('name_key', flat=True))
                    final_name = folder_rules.allocate_unique_rule_filename(active_rule, upload.name, rule_values, used_keys)
            bills.capture(item,active_rule,rule_values,upload.name)
        else:
            fields = read_json(request)
            folder = parent_folder(fields.get('parent'), user=request.user)
            if can(request.user, 'rules'):
                rule_mode, rule_obj = folder_rules.parse_folder_rule_assignment(fields)
            else:
                rule_mode, rule_obj = LearningItem.RuleMode.INHERIT, None
            item = insert_item(request.user, folder, item_name(fields.get('name')),
                               index_number=item_index(fields.get('index_number', '')),
                               rule_mode=rule_mode, folder_rule=rule_obj)
    except Http404:
        return JsonResponse({'message': '文件夹不存在，可能已被删除'}, status=404)
    except IntegrityError:
        return JsonResponse({'message': '此文件夹已有同名项目，或所在文件夹已被删除'}, status=409)
    return JsonResponse({'item': item_data(item, request.user)}, status=201)


@endpoint(['PATCH', 'DELETE'], authenticated=True)
def learning_item(request, identity, library='learning'):
    if request.method == 'DELETE':
        error = trash_learning_record(request, identity, library=library)
        if error:
            status, message = error
            return JsonResponse({'message': message}, status=status)
        return JsonResponse({'ok': True})
    items = LearningItem.active().filter(library=library)
    item = download_policy.permitted_learning(items, request.user).filter(pk=identity).first()
    if item is None:
        return JsonResponse({'message': '此项目已不存在'}, status=404)
    if not can_manage(request.user, item):
        return JsonResponse({'message': '仅所有者或管理员可管理此项目'}, status=403)
    fields = read_json(request)
    changes = {}
    active_rule = (folder_rules.effective_folder_rule(item.parent)['rule']
                   if item.kind == LearningItem.Kind.FILE and item.parent_id else None)
    if 'rule_values' in fields and active_rule is not None:
        parsed_values = parse_rule_values(fields['rule_values'])
        cur_stem, _, _ = folder_rules.split_filename_extension(item.name, active_rule.allowed_extensions)
        cur_no_ts, preserved = folder_rules.extract_auto_timestamp_suffix(cur_stem, active_rule)
        is_att = folder_rules.is_attachment_file(item)
        _, att_tail = folder_rules.extract_attachment_suffix(cur_no_ts, active_rule, allow_custom=is_att) if is_att else ('', '')
        siblings = set(items.filter(parent_id=item.parent_id).exclude(pk=item.pk).values_list('name_key', flat=True))
        if is_att and att_tail:
            sep = active_rule.separator or folder_rules.DEFAULT_SEPARATOR
            raw_tag = att_tail[len(sep):] if att_tail.startswith(sep) else att_tail
            if raw_tag.startswith('附件（') and raw_tag.endswith('）'):
                raw_tag = raw_tag[3:-1]
            name = folder_rules.allocate_attachment_filename(active_rule, item.name, parsed_values, siblings, tag=raw_tag)
        else:
            name = folder_rules.allocate_unique_rule_filename(
                active_rule, item.name, parsed_values, siblings, preserved_suffix=preserved
            )
        if Path(name).suffix.lower() != Path(item.name).suffix.lower():
            raise ValidationError({'name': '重命名时请保留文件扩展名'})
        changes.update(name=name, name_key=name.casefold(), name_sort_key=learning_name_sort_key(name))
    elif 'name' in fields:
        name = item_name(fields['name'])
        if item.kind == LearningItem.Kind.FILE and Path(name).suffix.lower() != Path(item.name).suffix.lower():
            raise ValidationError({'name': '重命名时请保留文件扩展名'})
        if active_rule is not None:
            folder_rules.validate_filename_against_rule(
                active_rule, name, allow_attachment_tag=folder_rules.is_attachment_file(item)
            )
        changes.update(name=name, name_key=name.casefold(), name_sort_key=learning_name_sort_key(name))
    if 'index_number' in fields:
        changes['index_number'] = item_index(fields['index_number'])
    if not changes:
        raise ValidationError('请输入名称或索引号')
    changes['updated_at'] = timezone.now()
    try:
        with transaction.atomic():
            changed = items.filter(pk=identity).update(**changes)
    except IntegrityError:
        return JsonResponse({'message': '此文件夹已有同名项目'}, status=409)
    if not changed:
        return JsonResponse({'message': '此项目已不存在'}, status=404)
    for field, value in changes.items():
        setattr(item, field, value)
    return JsonResponse({'item': item_data(item, request.user)})


@endpoint(['POST'], authenticated=True)
@transaction.atomic
def move_learning_item(request, identity, library='learning'):
    fields = read_json(request)
    if 'parent' not in fields:
        raise ValidationError('请选择移动目标')
    try:
        item = move_item(request.user, identity, fields['parent'], library=library)
    except PermissionDenied:
        return JsonResponse({'message': '仅所有者或管理员可移动此项目'}, status=403)
    except Http404:
        return JsonResponse({'message': '项目或目标文件夹不存在'}, status=404)
    except IntegrityError:
        return JsonResponse({'message': '目标文件夹已有同名项目'}, status=409)
    audit(request, 'learning.move', item.pk)
    return JsonResponse({'item': item_data(item, request.user)})


@transaction.atomic
def trash_learning_record(request, identity, *, library='learning'):
    rows = LearningItem.active().filter(library=library)
    item = download_policy.permitted_learning(rows, request.user).select_for_update().filter(pk=identity).first()
    if item is None:
        return 404, '此项目已不存在'
    if not can_manage(request.user, item):
        return 403, '仅所有者或管理员可管理此项目'
    if (LearningItem.active().filter(parent=item).exists()
            or Resource.active().filter(library_folder=item).exists()):
        return 409, '请先将文件夹中的项目移入回收站'
    if item.kind=='folder' and bills.InvoiceDocument.objects.filter(folder=item).exists():
        return 409, '该目录关联发票原件或识别任务，暂不能移入回收站'
    outcomes = []
    if item.kind == LearningItem.Kind.FILE:
        from . import invoice_bridge
        outcomes = invoice_bridge.cascade_trash_children_for_item(request.user, item)
    recycle.trash(item, request.user)
    if item.kind == LearningItem.Kind.FILE:
        invoice_jobs.trash_published(item, request.user)
    if outcomes:
        invoice_bridge.write_library_audit(request, outcomes)
    audit(request, 'learning.trash', item.pk)
    return None


def batch_input(request):
    items = read_json(request).get('items')
    if not isinstance(items, list) or not 1 <= len(items) <= 30:
        raise ValidationError('请选择 1 至 30 个项目')
    return items


def batch_uuid(value):
    try:
        return UUID(value if isinstance(value, str) else '')
    except ValueError:
        raise ValidationError('项目标识无效') from None


@endpoint(['POST'], authenticated=True)
def trash_learning_batch(request):
    ids = dict.fromkeys(batch_uuid(value) for value in batch_input(request))
    results = []
    for identity in ids:
        error = trash_learning_record(request, identity)
        results.append({'id': str(identity), 'ok': error is None, 'message': error[1] if error else ''})
    return JsonResponse({'items': results})


@never_cache
@endpoint(['GET', 'HEAD'], authenticated=True)
def learning_download(request, identity):
    item = visible_learning_files(LearningItem.active().filter(kind=LearningItem.Kind.FILE), request.user).filter(pk=identity).first()
    if item is None:
        raise Http404()
    denial = download_policy.require_password(request, item)
    if denial is not None:
        return denial
    bills.guard_file(item)
    response = media_response(request, learning_path(item), 'application/octet-stream')
    response['Content-Disposition'] = content_disposition_header(True, item.name)
    return response


@never_cache
@endpoint(['GET', 'HEAD'], authenticated=True)
def catalog_preview(request, slug):
    asset = catalog_preview_asset(slug, request.user)
    if asset is None:
        raise Http404()
    resource, path, mime = asset
    bills.guard_file(resource)
    denial = download_policy.require_password(request, resource)
    return denial if denial is not None else media_response(request, path, mime)


@never_cache
@endpoint(['GET', 'HEAD'], authenticated=True)
def learning_preview(request, identity):
    item = visible_learning_files(LearningItem.active().filter(kind=LearningItem.Kind.FILE), request.user).filter(pk=identity).first()
    mime = preview_type(item) if item else None
    if not mime:
        raise Http404()
    denial = download_policy.require_password(request, item)
    bills.guard_file(item)
    return denial if denial is not None else media_response(request, learning_path(item), mime)


def visible_learning_files(rows, user):
    if can(user, 'access'):
        return rows
    approved = Q(review_status=UploadSubmission.Status.APPROVED)
    if user.is_authenticated:
        approved |= Q(owner=user)
    return download_policy.permitted_learning(rows, user).filter(approved)


CLEARED_REVIEW_KEY = 'cleared_review_records'


def cleared_review_ids(bucket):
    stored = SiteSettings.objects.filter(key=CLEARED_REVIEW_KEY).values_list('data', flat=True).first()
    values = stored.get(bucket, []) if isinstance(stored, dict) else []
    result = set()
    for raw in values:
        try:
            result.add(UUID(str(raw)))
        except (ValueError, TypeError):
            continue
    return result


def mark_cleared_review_ids(bucket, identities):
    if not identities:
        return
    row, _ = SiteSettings.objects.select_for_update().get_or_create(
        key=CLEARED_REVIEW_KEY, defaults={'data': {}})
    data = dict(row.data) if isinstance(row.data, dict) else {}
    existing = list(data.get(bucket, []))
    seen = set(existing)
    for identity in identities:
        key = str(identity)
        if key not in seen:
            seen.add(key)
            existing.append(key)
    data[bucket] = existing[-5000:]
    row.data = data
    row.save(update_fields=['data'])


def remove_review_upload_item(request, item):
    if item.status == UploadSubmission.Status.APPROVED:
        mark_cleared_review_ids('uploads', [item.pk])
        audit(request, 'upload.clear', item.pk)
        return 'hidden'
    blob = storage_path(item)
    bills.UploadFieldSnapshot.objects.filter(identity='sub:' + str(item.pk)).delete()
    item.delete()
    try:
        recycle.unlink_file(blob, settings.RUNTIME_ROOT / 'submissions', settings.RUNTIME_ROOT)
    except OSError:
        pass
    audit(request, 'upload.delete', item.pk)
    return 'deleted'


def remove_shared_upload_item(request, kind, item):
    if item.review_status == UploadSubmission.Status.APPROVED:
        mark_cleared_review_ids(kind, [item.pk])
        audit(request, f'upload.{kind}.clear', item.pk)
        return 'hidden'
    if kind == 'learning':
        blob = learning_path(item)
        file_attachments.purge(item)
        item.delete()
        try:
            recycle.unlink_file(blob, settings.RUNTIME_ROOT / 'learning', settings.RUNTIME_ROOT)
        except OSError:
            pass
    else:
        blob = tutorial_upload_path(item.pk)
        item.delete()
        try:
            recycle.unlink_file(blob, settings.RUNTIME_ROOT / 'submission-tutorials', settings.RUNTIME_ROOT)
        except OSError:
            pass
    audit(request, f'upload.{kind}.delete', item.pk)
    return 'deleted'


@endpoint(['GET'], administrator=True)
def shared_upload_queue(request):
    status = request.GET.get('status', UploadSubmission.Status.PENDING)
    if status not in UploadSubmission.Status.values:
        raise ValidationError('请选择有效的审核状态')
    cleared_learning = cleared_review_ids('learning')
    cleared_tutorial = cleared_review_ids('tutorial')
    learning = shared_upload_records('learning').filter(review_status=status).exclude(pk__in=cleared_learning).select_related('owner')
    tutorials = shared_upload_records('tutorial').filter(review_status=status).exclude(pk__in=cleared_tutorial).select_related('resource')
    items = [{'id': str(item.pk), 'kind': 'learning', 'name': item.name, 'location': '启学指南',
              'owner_id': item.owner_id,
              'created_at': item.created_at.isoformat()} for item in learning.order_by('-created_at')[:100]]
    items += [{'id': str(item.pk), 'kind': 'tutorial', 'name': item.filename,
               'location': item.resource.data.get('name', item.resource.slug),
               'created_at': item.created_at.isoformat()} for item in tutorials.order_by('-created_at')[:100]]
    attach_people(items)
    items.sort(key=lambda item: item['created_at'], reverse=True)
    return JsonResponse({'items': items})


@endpoint(['PATCH', 'DELETE'], administrator=True)
def review_shared_upload(request, kind, identity):
    rows = shared_upload_records(kind)
    if request.method == 'DELETE':
        with transaction.atomic():
            item = rows.select_for_update().filter(pk=identity).first()
            if item is None:
                raise Http404()
            mode = remove_shared_upload_item(request, kind, item)
        return JsonResponse({'mode': mode, 'message': '已从审核列表清除记录' if mode == 'hidden' else '已彻底删除记录与送审文件'})
    status = read_json(request).get('status')
    if status not in (UploadSubmission.Status.APPROVED, UploadSubmission.Status.REJECTED):
        raise ValidationError('请选择通过或拒绝')
    with transaction.atomic():
        if kind=='learning' and status==UploadSubmission.Status.APPROVED:
            item=rows.filter(pk=identity).first()
            if item:
                bills.guard_upload(item.parent)
        if not rows.filter(pk=identity, review_status=UploadSubmission.Status.PENDING).update(review_status=status):
            return JsonResponse({'message': '文件已处理或已删除，请刷新列表'}, status=409)
        audit(request, f'upload.{kind}.{status}', identity)
    return JsonResponse({'message': '文件审核已保存'})


@endpoint(['POST'], administrator=True)
def clear_shared_uploads(request):
    raw_items = read_json(request).get('items')
    if not isinstance(raw_items, list) or not 1 <= len(raw_items) <= 200:
        raise ValidationError('请选择 1 至 200 条记录')
    deleted = hidden = 0
    with transaction.atomic():
        for entry in raw_items:
            if not isinstance(entry, dict):
                continue
            kind = entry.get('kind')
            if kind not in ('learning', 'tutorial'):
                raise ValidationError('记录类型无效')
            try:
                identity = UUID(str(entry.get('id', '')))
            except (ValueError, TypeError):
                raise ValidationError('记录编号无效') from None
            item = shared_upload_records(kind).select_for_update().filter(pk=identity).first()
            if item is None:
                continue
            mode = remove_shared_upload_item(request, kind, item)
            if mode == 'hidden':
                hidden += 1
            else:
                deleted += 1
    return JsonResponse({'cleared': deleted + hidden, 'deleted': deleted, 'hidden': hidden})


def shared_upload_records(kind):
    if kind == 'learning':
        return LearningItem.active().filter(kind=LearningItem.Kind.FILE)
    if kind == 'tutorial':
        return SubmissionTutorial.objects.filter(resource__trashed_at__isnull=True)
    raise Http404()


@never_cache
@endpoint(['GET', 'HEAD'], administrator=True)
def download_shared_review_file(request, kind, identity):
    item = shared_upload_records(kind).filter(pk=identity).first()
    if not item:
        raise Http404()
    denial = download_policy.require_password(request, item if kind == 'learning' else item.resource)
    if denial is not None:
        return denial
    if kind == 'learning':
        bills.guard_file(item)
        return upload_attachment(learning_path(item), item.name)
    return upload_attachment(tutorial_upload_path(item.pk), item.filename)


@never_cache
@endpoint(['GET'], administrator=True)
def rail_counts(request):
    from .models import InvoiceRecord
    counts = {}
    if can(request.user, 'review'):
        pending = UploadSubmission.Status.PENDING
        counts['uploads'] = UploadSubmission.objects.filter(status=pending).exclude(pk__in=cleared_review_ids('uploads')).count()
        counts['uploads'] += web_queue().filter(data__status='pending').count()
        for kind in ('learning', 'tutorial'):
            counts['uploads'] += shared_upload_records(kind).filter(review_status=pending).exclude(pk__in=cleared_review_ids(kind)).count()
    if can(request.user, 'invoice_review'):
        ids = [key for key,folder in bills.tree(request.user).items()
               if bills.allowed(request.user,folder,'invoice_review') and
               (request.user.is_superuser or download_policy.require_password(request,folder) is None)]
        counts['invoices'] = InvoiceRecord.objects.filter(
            document__folder_id__in=ids, document__stage__in=['pending','partial','released'],
            kind='invoice', state__in=['review','duplicate','approval']).count()
    return JsonResponse(counts)


@endpoint(['GET'], administrator=True)
def review_queue(request):
    status = request.GET.get('status', UploadSubmission.Status.PENDING)
    if status not in UploadSubmission.Status.values:
        raise ValidationError('请选择有效的审核状态')
    rows = UploadSubmission.objects.filter(status=status).exclude(pk__in=cleared_review_ids('uploads'))
    return JsonResponse(submission_page(request, rows, review=True))


@endpoint(['POST'], administrator=True)
def clear_review_uploads(request):
    raw_ids = read_json(request).get('ids')
    if not isinstance(raw_ids, list) or not 1 <= len(raw_ids) <= 200:
        raise ValidationError('请选择 1 至 200 条投稿记录')
    identities = []
    for raw in raw_ids:
        try:
            identities.append(UUID(str(raw)))
        except (ValueError, TypeError):
            raise ValidationError('投稿编号无效') from None
    deleted = hidden = 0
    with transaction.atomic():
        for item in UploadSubmission.objects.select_for_update().filter(pk__in=identities):
            mode = remove_review_upload_item(request, item)
            if mode == 'hidden':
                hidden += 1
            else:
                deleted += 1
    return JsonResponse({'cleared': deleted + hidden, 'deleted': deleted, 'hidden': hidden})


@endpoint(['PATCH', 'DELETE'], administrator=True)
def review_upload(request, identity):
    if request.method == 'DELETE':
        with transaction.atomic():
            item = UploadSubmission.objects.select_for_update().filter(pk=identity).first()
            if item is None:
                raise Http404()
            mode = remove_review_upload_item(request, item)
        return JsonResponse({'mode': mode, 'message': '已从审核列表清除记录' if mode == 'hidden' else '已彻底删除投稿记录与送审文件'})
    item = UploadSubmission.objects.filter(pk=identity).first()
    if item is None:
        raise Http404()
    data = read_json(request)
    status = text(data, 'status', 12)
    if status not in (UploadSubmission.Status.APPROVED, UploadSubmission.Status.REJECTED):
        raise ValidationError({'status': '请选择通过或拒绝'})
    note = text(data, 'review_note', 400, required=status == UploadSubmission.Status.REJECTED)
    with transaction.atomic():
        changed = UploadSubmission.objects.filter(pk=item.pk, status=UploadSubmission.Status.PENDING).update(
            status=status, review_note=note, reviewed_by=request.user, reviewed_at=timezone.now())
        if not changed:
            return JsonResponse({'message': '这份投稿已审核，请刷新列表。'}, status=409)
        if status == UploadSubmission.Status.APPROVED:
            category = Category.objects.filter(pk=item.category_id, visible=True).first()
            if category is None:
                raise ValidationError('投稿分类已隐藏或删除，请恢复分类后再发布')
            try:
                folder = parent_folder(item.target_folder, library=category.slug, lock=True)
            except Http404:
                raise ValidationError('投稿的目标文件夹已删除，请恢复后再发布') from None
            bills.guard_upload(folder)
            item.resource = publish_submission(item, category, folder=folder)
            bills.UploadFieldSnapshot.objects.filter(identity='sub:'+str(item.pk)).update(identity=bills.key(item.resource))
            item.save(update_fields=['resource'])
        audit(request, 'upload.approve' if status == UploadSubmission.Status.APPROVED else 'upload.reject', item.pk)
    item.refresh_from_db()
    return JsonResponse({'item': submission_data(item, review=True)})


@never_cache
@endpoint(['GET', 'HEAD'], administrator=True)
def download_review_file(request, identity):
    item = UploadSubmission.objects.filter(pk=identity).first()
    if item is None:
        raise Http404()
    denial = download_policy.require_password(request, item.resource)
    if item.resource_id:
        bills.guard_file(item.resource)
    return denial if denial is not None else submission_attachment(item)


def _backup_owner(request):
    if not request.user.is_superuser:
        raise PermissionDenied


@endpoint(['GET', 'POST'], administrator=True)
def config_backups(request):
    _backup_owner(request)
    if request.method == 'GET':
        return JsonResponse(services.list_config_backups())
    note = text(read_json(request), 'note', 120, False)
    return JsonResponse({'filename': services.manual_config_backup(request.user, note)}, status=201)


@endpoint(['DELETE'], administrator=True)
def delete_config_backup(request, category, filename):
    _backup_owner(request)
    services.delete_config_backup(request.user, category, filename)
    return JsonResponse({'message': '已删除手动备份'})


@endpoint(['GET'], administrator=True)
def download_config_backup(request, category, filename):
    _backup_owner(request)
    mode = request.GET.get('mode', 'redacted')
    raw = services.download_config_backup(request.user, category, filename, mode)
    response = HttpResponse(raw, content_type='application/json; charset=utf-8')
    response['Content-Disposition'] = content_disposition_header(True, mode + '-' + filename)
    return response


@endpoint(['POST'], administrator=True)
def config_backup_changes(request, restore=False):
    _backup_owner(request)
    upload = None
    if request.content_type == 'multipart/form-data':
        upload = request.FILES.get('file')
        if upload is None or len(request.FILES.getlist('file')) != 1:
            raise ValidationError('请选择一个备份文件')
        data = {'confirm': request.POST.get('confirm'), 'modules': request.POST.getlist('modules'),
                'preview_token': request.POST.get('preview_token')}
    else:
        data = read_json(request)
    return JsonResponse(services.preview_or_restore_config(request.user, data, upload, restore=restore))


@endpoint(['GET', 'POST'], administrator=True)
def users(request):
    if request.method == 'GET':
        response = console.listed(request)
        result = json.loads(response.content)
        items = result.get('items')
        if not items:
            return response
        keys = [avatar_key(item['id']) for item in items]
        saved = dict(SiteSettings.objects.filter(key__in=keys).values_list('key', 'data'))
        for item in items:
            url = avatar_url(item['id'], saved)
            item['avatar'] = url.replace('/media/', '/api/', 1) if item.get('removed') else url
        return JsonResponse(result)
    return save_user(request)


def manageable_users(actor):
    return console.visible(actor)


@endpoint(['GET', 'POST'], administrator=True)
def account_actions(request):
    return console.matrix(request) if request.method == 'GET' else console.change(request)


@endpoint(['GET', 'POST'], administrator=True)
def account_excel(request):
    from .account_excel import handle
    return handle(request)


@endpoint(['PATCH', 'DELETE'], administrator=True)
def user_detail(request, identity):
    return save_user(request, identity)


@endpoint(['POST'], administrator=True)
def review_registration(request, identity):
    action = read_json(request).get('action')
    status = User.RegistrationStatus
    accounts = User.objects.filter(pk=identity, is_superuser=False, is_staff=False, removed_at=None)
    if not accounts.exists():
        raise Http404()
    if action in ('approve', 'reject'):
        approved = action == 'approve'
        with transaction.atomic():
            changed = accounts.filter(registration_status=status.PENDING, is_staff=False).update(
                registration_status=status.APPROVED if approved else status.REJECTED,
                registration_reviewed_at=timezone.now(), is_active=approved)
            if not changed:
                return JsonResponse({'message': '该申请已处理，请刷新列表'}, status=409)
            audit(request, 'user.register.' + action, identity)
        if not approved:
            return JsonResponse({'message': '注册申请已拒绝'})
    elif action == 'retry-email':
        if not accounts.filter(registration_status=status.APPROVED,
                               registration_reviewed_at__isnull=False, is_active=True).exists():
            raise ValidationError('仅审核通过且启用的账号可发送通知')
    else:
        raise ValidationError('请选择有效的审核操作')
    sent = send_approval_notice(identity, request.build_absolute_uri('/'))
    return JsonResponse({'email_sent': sent, 'message': '审核已通过，已发送通知邮件' if sent
                         else '审核已通过，通知邮件未发送，可在用户管理中重发'})


@transaction.atomic
def save_user(request, identity=None):
    actor = console.lock_actor(request)
    admins = User.objects.filter(is_staff=True, is_active=True)
    user = manageable_users(actor).select_for_update().filter(pk=identity).first() if identity else User()
    if user is None:
        raise Http404()
    if user.is_staff and not actor.is_superuser and user.pk != actor.pk:
        raise PermissionDenied
    if not identity:
        console.require(actor, 'create')
    if request.method == 'DELETE':
        console.require(actor, 'delete')
        if user.pk == request.user.pk:
            raise ValidationError('不能删除当前登录账号')
        if user.is_staff and user.is_active and len(admins) <= 1:
            raise ValidationError('须保留至少一个有效管理员')
        audit(request, 'user.delete', user.pk)
        console.remove(user, actor)
        user.save()
        return JsonResponse({'message': '账号已移入回收站'})
    data = read_json(request)
    username = text(data, 'username', 64)
    if username != user.username:
        username = clean_username(username)
    email = text(data, 'email', 254, False).lower() if 'email' in data else user.email
    if user.is_superuser and email != user.email:
        raise ValidationError({'email': '请在个人设置中通过邮箱验证更换超级管理员邮箱。'})
    if email:
        try:
            validate_email(email)
        except ValidationError:
            raise ValidationError({'email': '邮箱格式无效'})
    if user.registration_status != User.RegistrationStatus.APPROVED:
        raise ValidationError('请先处理此账号的注册申请')
    current_role = 'superadmin' if user.is_superuser else 'admin' if user.is_staff else 'user'
    role = data.get('role', current_role)
    if user.is_superuser and role != current_role:
        raise ValidationError('不能修改超级管理员权限')
    if not user.is_superuser and role not in ('admin', 'user'):
        raise ValidationError({'role': '请选择普通用户或管理员'})
    if role != current_role and not request.user.is_superuser:
        return JsonResponse({'message': '只有超级管理员可以设置用户角色'}, status=403)
    active = flag(data, 'active')
    staff = role in ('admin', 'superadmin')
    if 'project_access' in data:
        if not actor.is_superuser:
            raise PermissionDenied
        if staff or user.activation_due or type(data['project_access']) is not bool:
            raise ValidationError('内测授权仅适用于已激活的普通用户，请检查授权选项。')
    if identity and user.pk == request.user.pk and (not staff or not active):
        raise ValidationError('不能停用当前账号或移除自己的管理员权限')
    if identity and user.is_staff and user.is_active and (not staff or not active) and len(admins) <= 1:
        raise ValidationError('须保留至少一个有效管理员')
    password = data.get('password', '')
    clear_password = bool(data.get('clear_password'))
    can_clear_password = actor.is_superuser and user.pk != actor.pk
    if identity:
        for changed, cap in ((password or clear_password, 'password'), (username != user.username, 'rename'),
                             (email != user.email, 'email'), (active != user.is_active, 'state')):
            if changed:
                console.require(actor, cap)
    if user.activation_due and (staff or password or clear_password or email != user.email):
        raise ValidationError('待激活账号请使用临时密码重置，完成激活后再修改邮箱和角色')
    if staff and not user.is_superuser and (not user.is_staff or 'permissions' in data):
        if not actor.is_superuser:
            raise PermissionDenied
        console.assign(user, data)
        audit(request, 'user.grant', user.pk or username)
    if not staff and user.is_staff:
        console.archive(user)
    if 'project_access' in data and data['project_access'] != user.project_access:
        user.project_access = data['project_access']
        if not user.project_access:
            console.interrupt_owner(user)
        audit(request, 'project.grant' if user.project_access else 'project.revoke', user.pk or username)
    if not active and user.is_active:
        console.disable(user)
    if not isinstance(password, str):
        raise ValidationError({'password': '密码格式无效'})
    if clear_password:
        if not can_clear_password:
            raise PermissionDenied
        user.set_password('')
    elif not identity and not password:
        if can_clear_password:
            user.set_password('')
        else:
            raise ValidationError({'password': '新增账号需要设置密码'})
    elif password:
        console.validate_account_password(actor, password)
        user.set_password(password)
    user.username, user.email, user.is_staff, user.is_active = username, email, staff, active
    if user.email_key != (email or None):
        user.email_verified = False
    user.save()
    audit(request, 'user.update' if identity else 'user.create', user.pk)
    if password and user.pk == request.user.pk:
        update_session_auth_hash(request, user)
    return JsonResponse({'item': user_data(user)}, status=200 if identity else 201)


@endpoint(['GET', 'POST'], administrator=True)
def categories(request):
    if request.method == 'GET':
        return JsonResponse({'items': [category_data(c) for c in Category.objects.all()]})
    return save_category(request)


@endpoint(['GET', 'PATCH'], administrator=True)
def navigation_pane(request):
    if request.method == 'GET':
        return JsonResponse({'hidden': hidden_navigation()})
    data = {'hidden': navigation_selection(read_json(request).get('hidden'))}
    with transaction.atomic():
        SiteSettings.objects.update_or_create(key=NAVIGATION_KEY, defaults={'data': data})
        audit(request, 'settings.update', NAVIGATION_KEY)
    return JsonResponse(data)


@endpoint(['PATCH', 'DELETE'], administrator=True)
def category_detail(request, slug):
    return save_category(request, slug)


# One versioned directory and one settings record per submission. Personal history
# never enters the public directory payload. Serialize every change on its revision.
def web_queue():
    return SiteSettings.objects.filter(key__startswith='websub:')


def locked_directory():
    from django.db import connection
    if connection.vendor == 'sqlite':
        SiteSettings.objects.filter(pk=-1).update(data={})
    row, _ = SiteSettings.objects.select_for_update().get_or_create(key=WEB_DIRECTORY_KEY)
    return row


def propose_link(directory, fields, *, publish, exclude=None):
    from copy import deepcopy
    item = directory_link(fields, submitted=True)
    name = text(fields, 'group', 60)
    groups = deepcopy(web_directory_settings(directory.data)['groups'])
    if any(directory_url(link['url']) == item['url'] for group in groups for link in group['links']):
        raise ValidationError('这个网址已收录')
    if web_queue().filter(data__url=item['url'], data__status='pending').exclude(pk=exclude).exists():
        raise ValidationError('这个网址正在等待审核')
    group = next((g for g in groups if g['name'].casefold() == name.casefold()), None)
    if group is None:
        group = {'name': name, 'links': []}
        groups.append(group)
    group['links'].append(item)
    if len(groups) > 24 or sum(len(g['links']) for g in groups) > 500:
        raise ValidationError('网址导航最多支持 24 个标签页、500 个网址')
    if publish:
        directory.data = {'groups': groups, 'revision': directory.data.get('revision', 0) + 1}
        directory.save(update_fields=['data'])
    return {'badge': '', **item, 'group': group['name']}


@never_cache
@endpoint(['GET', 'POST'], authenticated=True)
def link_submissions(request):
    if request.method == 'GET':
        rows = web_queue().order_by('-pk')
        if request.GET.get('review') == '1':
            if not can(request.user, 'review'):
                raise PermissionDenied
            status = request.GET.get('status', 'pending')
            if status not in ('pending', 'approved', 'rejected', 'withdrawn'):
                raise ValidationError('请选择有效的审核状态')
            rows = rows.filter(data__status=status)
        else:
            rows = rows.filter(data__owner_id=request.user.pk)
        page = Paginator(rows, 20).get_page(request.GET.get('page', 1))
        items = [row.data for row in page]
        attach_people(items)
        return JsonResponse({**web_directory_settings(), 'items': items,
                             'page': page.number, 'pages': page.paginator.num_pages})
    direct = can(request.user, 'navigation')
    if not direct and not throttle_key(f'links:{request.user.pk}', 30, 3600):
        return JsonResponse({'message': '提交过于频繁，请稍后再试'}, status=429)
    fields = read_json(request)
    with transaction.atomic():
        directory = locked_directory()
        link = propose_link(directory, fields, publish=direct)
        identity = uuid4().hex[:24]
        item = dict(link, id=identity, owner_id=request.user.pk, note='',
                    status='approved' if direct else 'pending', created_at=timezone.now().isoformat())
        SiteSettings.objects.create(key='websub:' + identity, data=item)
        audit(request, 'link.publish' if direct else 'link.submit', identity)
    attach_people([item])
    return JsonResponse({**web_directory_settings(directory.data), 'item': item}, status=201)


@endpoint(['PATCH', 'DELETE'], authenticated=True)
def link_decision(request, identity):
    withdraw = request.method == 'DELETE'
    if not withdraw and not can(request.user, 'review'):
        raise PermissionDenied
    fields = {} if withdraw else read_json(request)
    with transaction.atomic():
        directory = locked_directory()
        row = web_queue().select_for_update().filter(key='websub:' + identity).first()
        if not row or (withdraw and row.data['owner_id'] != request.user.pk):
            raise Http404
        item = row.data
        if item['status'] != 'pending':
            return JsonResponse({'message': '投稿状态已更新，请刷新列表'}, status=409)
        if withdraw:
            item['status'] = 'withdrawn'
        elif fields.get('status') == 'approved':
            item.update(propose_link(directory, {**item, **fields}, publish=True, exclude=row.pk))
            item['status'] = 'approved'
        elif fields.get('status') == 'rejected':
            item.update(status='rejected', note=text(fields, 'note', 400))
        else:
            raise ValidationError('请选择通过或驳回')
        item['updated_at'] = timezone.now().isoformat()
        row.save(update_fields=['data'])
        audit(request, 'link.' + item['status'], identity)
    attach_people([item])
    return JsonResponse({**web_directory_settings(directory.data), 'item': item})


@endpoint(['GET', 'PATCH'], administrator=True)
def web_directory(request):
    if request.method == 'GET':
        return JsonResponse(web_directory_settings())
    data = read_json(request)
    groups = directory_groups(data.get('groups'))
    revision = data.get('revision')
    if type(revision) is not int or revision < 0:
        raise ValidationError('请刷新页面后再保存网址导航')
    with transaction.atomic():
        row = locked_directory()
        if row.data.get('revision', 0) != revision:
            return JsonResponse({'message': '网址导航已被更新，请刷新页面后再编辑'}, status=409)
        pending = set(web_queue().filter(data__status='pending').values_list('data__url', flat=True))
        if any(item['url'] in pending for group in groups for item in group['links']):
            raise ValidationError('该网址正在等待审核，请在投稿审核中处理')
        row.data = {'groups': groups, 'revision': revision + 1}
        row.save(update_fields=['data'])
        audit(request, 'settings.update', WEB_DIRECTORY_KEY)
    return JsonResponse(row.data)


def save_music(request, identity=None):
    try:
        order = int(request.POST.get('position', '0'))
    except ValueError:
        raise ValidationError({'position': '排序须为 0–10000 的整数'}) from None
    fields = {'name': request.POST.get('name', ''), 'description': request.POST.get('description', ''),
              'position': order, 'enabled': request.POST.get('enabled') == 'true'}
    entry = music_library.save_track(fields, request.FILES.get('file'), request.user, identity)
    return JsonResponse({
        'item': entry,
        'items': music_library.music_entries(),
        'public_tracks': music_library.public_tracks(),
    }, status=201 if identity is None else 200)


@never_cache
@endpoint(['GET'], authenticated=True)
def music_preferences(request):
    return JsonResponse(music_library.audio_defaults())


@never_cache
@endpoint(['GET', 'POST'], administrator=True)
def admin_music(request):
    if request.method == 'GET':
        return JsonResponse({
            'items': music_library.music_entries(),
            'defaults': music_library.audio_defaults(),
            'public_tracks': music_library.public_tracks(),
        })
    return save_music(request)


@endpoint(['PATCH', 'POST'], administrator=True)
def admin_music_defaults(request):
    updated = music_library.save_audio_defaults(read_json(request), request.user)
    return JsonResponse({'defaults': updated})


@endpoint(['POST'], administrator=True)
def admin_music_batch(request):
    payload = read_json(request)
    action = str(payload.get('action', '')).strip()
    if action == 'delete' and not request.user.is_superuser and not can(request.user, 'music_delete'):
        raise PermissionDenied
    outcome = music_library.batch_tracks(payload.get('ids'), action, request.user)
    return JsonResponse({**outcome, 'public_tracks': music_library.public_tracks()})


@endpoint(['POST', 'DELETE'], administrator=True)
def admin_music_detail(request, identity):
    if request.method == 'DELETE':
        music_library.delete_track(identity, request.user)
        return JsonResponse({
            'message': '曲目已删除',
            'items': music_library.music_entries(),
            'public_tracks': music_library.public_tracks(),
        })
    return save_music(request, identity)


@transaction.atomic
def save_category(request, slug=None):
    item = Category.objects.select_for_update().filter(slug=slug).first() if slug else Category()
    if item is None:
        raise Http404()
    if request.method == 'DELETE':
        if item.slug not in NON_CATALOG_CATEGORIES and LearningItem.objects.filter(library=item.slug).exists():
            raise ValidationError('此分类仍有文件夹或回收站条目，请先清理后再删除分类')
        if item.resources.filter(trashed_at__isnull=True).exists():
            raise ValidationError('此分类仍有资源，请先将资源移走或移入回收站')
        if item.resources.exists():
            raise ValidationError('此分类仍有关联的回收站资源，请先恢复并移动资源，或等待清理到期资源')
        audit(request, 'category.delete', slug)
        item.delete()
        saved = SiteSettings.objects.select_for_update().filter(key=NAVIGATION_KEY).first()
        key = navigation_key(slug)
        if saved and key in saved.data.get('hidden', []):
            saved.data['hidden'].remove(key)
            saved.save(update_fields=['data'])
        return JsonResponse({'message': '分类已删除'})
    data = read_json(request)
    item.slug = slug or valid_slug(text(data, 'id', 48))
    if not slug and item.slug == 'learning':
        raise ValidationError({'id': '此标识已用于启学指南'})
    item.name, item.caption = text(data, 'name', 60), text(data, 'caption', 160, False)
    item.icon = text(data, 'icon', 24)
    if item.icon not in defaults()['icons']:
        raise ValidationError({'icon': '请选择现有图标'})
    item.position, item.visible = position(data), flag(data, 'visible')
    if item.slug not in BUILTIN_NAVIGATION_CATEGORIES:
        item.show_in_nav = flag(data, 'show_in_nav', item.show_in_nav)
    if item.protected and not item.visible:
        raise ValidationError('内置加载项分类须保留公开')
    item.save()
    audit(request, 'category.update' if slug else 'category.create', item.slug)
    return JsonResponse({'item': category_data(item)}, status=200 if slug else 201)


@endpoint(['GET', 'POST'], administrator=True)
def resources(request):
    if request.method == 'GET':
        _, packages = site_delivery()
        rows = list(managed_resources().select_related('library_folder'))
        items = list(managed_file_metadata(rows, packages))
        resource_people(items, 'id')
        file_attachments.enrich(items, request.user, resource_key='id', manage=True)
        from . import invoice_correct
        invoice_correct.enrich_invoice_flags(items, request.user, resource_key='id')
        learning_root_count = LearningItem.active().filter(library='learning', parent__isnull=True).count()
        return JsonResponse({'items': items, 'learning_root_count': learning_root_count})
    return save_resource(request)


@endpoint(['PATCH', 'DELETE'], administrator=True)
def resource_detail(request, slug):
    return save_resource(request, slug)


@endpoint(['PATCH'], administrator=True)
@transaction.atomic
def resource_download_settings(request, slug):
    item = Resource.active().select_for_update().filter(slug=slug).first()
    if not item:
        raise Http404()
    fields = read_json(request)
    update_resource_downloads(item.data, fields, uploaded=bool(getattr(item, 'submission', None)), builtin=item.builtin)
    if not item.builtin and 'version' in fields:
        item.data['version'] = checked_version(text(fields, 'version', 40, required=False),
                                               previous=item.data.get('version', ''))
    item.save(update_fields=['data'])
    audit(request, 'resource.download.update', slug)
    return JsonResponse({'item': resource_data(item)})


@never_cache
@endpoint(['GET','POST','PATCH','DELETE'], administrator=True)
def guide_media(request, slug, guide_id):
    @transaction.atomic
    def change(asset=None):
        resource = Resource.active().select_for_update().filter(slug=slug).first()
        if not resource or not any(g['id']==guide_id for g in resource_data(resource,public=True)['guides']):
            raise Http404()
        rows = resource.submission_tutorials.filter(guide_id=guide_id, review_status=UploadSubmission.Status.APPROVED)
        def listing():
            return [{'id':str(row.pk),'name':row.filename} for row in ordered_media(rows.select_related('resource'))]
        current = listing()
        if request.method=='GET':
            return current
        order = [row['id'] for row in current]
        if asset:
            replace = request.POST.get('replace')
            if replace:
                if replace not in order:
                    raise ValidationError('素材已变更，请重新加载')
                order[order.index(replace)] = str(asset.pk)
                delete_tutorials(rows.filter(pk=replace))
            else:
                if len(order)>=20:
                    raise ValidationError('每个案例最多 20 个素材')
                order.append(str(asset.pk))
            asset.resource = resource
            asset.save(force_insert=True)
        elif request.method=='DELETE':
            identity = read_json(request).get('id')
            if identity not in order:
                raise Http404()
            order.remove(identity)
            delete_tutorials(rows.filter(pk=identity))
        else:
            wanted = read_json(request).get('order')
            if not isinstance(wanted,list) or not all(isinstance(i,str) for i in wanted) or sorted(wanted)!=sorted(order):
                raise ValidationError('素材顺序与当前列表不符，请重新加载')
            order = wanted
        resource.data.setdefault('tutorial_order',{})[guide_id] = order
        resource.save(update_fields=['data'])
        audit(request,'resource.media.'+request.method.lower(),slug+'/'+guide_id)
        return listing()

    if request.method=='POST':
        upload = request.FILES.get('file')
        if not upload:
            raise ValidationError('请选择一个演示文件')
        filename = upload_filename(upload)
        validate_tutorial_file(upload,filename)
        asset = SubmissionTutorial(guide_id=guide_id,filename=filename)
        result = store_upload(tutorial_upload_path(asset.pk),upload,lambda: change(asset))
    else:
        result = change()
    return JsonResponse({'items':result})


@transaction.atomic
def save_resource(request, slug=None):
    item = Resource.active().select_for_update().filter(slug=slug).first() if slug else None
    if slug and item is None:
        raise Http404()
    if request.method == 'DELETE':
        recycle.trash(item, request.user)
        invoice_jobs.trash_published(item, request.user)
        audit(request, 'resource.trash', slug)
        return JsonResponse({'message': '资源已移入回收站', 'item': recycle.item_data(item)})
    fields = read_json(request)
    identity, category, data, visible, order = validate_resource(fields, item)
    if item is None:
        item = Resource(slug=identity)
    elif item.category_id != category.pk:
        item.library_folder = None
    item.category, item.data, item.visible, item.position = category, data, visible, order
    item.save()
    if slug:
        delete_tutorials(item.submission_tutorials.exclude(guide_id__in=[guide['id'] for guide in data['guides']]))
    action = 'resource.create'
    if slug:
        action = 'resource.update' if {'filename', 'download_url', 'direct_download_url', 'baidu_download_url'} & fields.keys() else 'resource.content.update'
    audit(request, action, item.slug)
    return JsonResponse({'item': resource_data(item)}, status=200 if slug else 201)


@endpoint(['PATCH'], administrator=True)
@transaction.atomic
def set_brand_icon(request):
    patch = read_json(request)
    if set(patch) != {'brand_icon'} or patch['brand_icon'] not in services.BRAND_ICONS:
        raise ValidationError({'brand_icon': '请选择有效的品牌图标'})
    row, _ = SiteSettings.objects.select_for_update().get_or_create(key='main')
    row.data.update(patch)
    row.save(update_fields=['data'])
    audit(request, 'brand_icon.update', patch['brand_icon'])
    return JsonResponse(patch)


@endpoint(['GET', 'POST'], administrator=True)
def welcome_downloads(request):
    if request.method == 'GET':
        rows = list(WelcomeDownload.objects.all())
        sources = Resource.active().filter(slug__in={row.resource_slug for row in rows if row.resource_slug})
        indicators = {item.slug: download_policy.policy_indicators(item)
                      for item in sources.select_related('library_folder')}
        return JsonResponse({'brand_icon': system_settings()['brand_icon'],
                             'items': [welcome_download_data(row, linked_indicators=indicators.get(row.resource_slug))
                                       for row in rows]})
    return save_welcome_download(request)


@endpoint(['PATCH', 'DELETE'], administrator=True)
def welcome_download_detail(request, identity):
    return save_welcome_download(request, identity)


@transaction.atomic
def save_welcome_download(request, identity=None):
    row = WelcomeDownload.objects.select_for_update().filter(pk=identity).first() if identity else WelcomeDownload()
    if row is None:
        raise Http404()
    if request.method == 'DELETE':
        audit(request, 'welcome_download.delete', str(row.pk))
        row.delete()
        return JsonResponse({'message': '首页下载项已删除'})

    data = read_json(request)
    source = text(data, 'resource_slug', 64, False)
    linked = Resource.active().filter(slug=source).first() if source else None
    if source and linked is None:
        raise ValidationError({'resource_slug': '请选择已有资源'})
    category = text(data, 'category', 16)
    if category not in dict(WelcomeDownload.GROUPS):
        raise ValidationError({'category': '请选择下载分类'})
    row.resource_slug, row.category = source, category
    row.name = text(data, 'name', 100, required=not source)
    row.summary = text(data, 'summary', 400, required=not source)
    row.download_url = safe_download(text(data, 'download_url', 2000, False))
    if 'baidu_download_url' in data:
        row.baidu_download_url = safe_baidu(text(data, 'baidu_download_url', 2000, False))
    row.position, row.visible = position(data), flag(data, 'visible')
    row.save()
    audit(request, 'welcome_download.update' if identity else 'welcome_download.create', str(row.pk))
    return JsonResponse({'item': welcome_download_data(row, linked_indicators=download_policy.policy_indicators(linked))},
                        status=200 if identity else 201)


@endpoint(['GET'], administrator=True)
def release_downloads(request):
    synced = registry()
    items = [{'id': row.slug, 'name': row.data['name'], 'filename': RELEASE_ASSETS[row.slug],
              'current': synced.get(row.slug), 'versions': release_details(row.slug, synced.get(row.slug), row.data)}
             for row in Resource.active().filter(slug__in=RELEASE_ASSETS, submission__isnull=True).order_by('position')]
    try:
        source = mirror_source()[0]
    except ValidationError:
        source = 'unavailable'
    return JsonResponse({'repository': REPOSITORY, 'source': source, 'items': items})


@transaction.atomic
def save_attachment_version(request, slug, version, notes=''):
    resource = Resource.active().select_for_update().filter(slug=slug, submission__isnull=True).first()
    if resource is None or slug not in RELEASE_ASSETS:
        raise Http404()
    _, packages = site_delivery()
    synced = registry().get(slug)
    direct, baidu = download_targets(resource_data(resource, public=True), synced, slug in packages)
    if not (direct or baidu):
        raise ValidationError('此资源尚无当前文件，请先上传附件。')
    if synced and any(release_order(v)[0] >= release_order({'tag': version})[0] for v in synced.get('older', [])):
        raise ValidationError('修改当前版本号时须高于已有的历史版本。')
    resource.data['attachment_version'] = version
    if resource.builtin:
        record_release_notes(resource, version, notes,
                             synced.get('published_at') if synced else None,
                             synced.get('published_on') if synced else None)
    else:
        resource.data['version'] = version
    resource.save(update_fields=['data', 'updated_at'])
    audit(request, 'release.version.update', slug)
    return JsonResponse({'item': {'version': version}})


@endpoint(['POST', 'PATCH', 'DELETE'], administrator=True)
def update_release_download(request, slug):
    if request.method == 'DELETE':
        target = text(read_json(request), 'target', 32)
        publish_release(slug, None, request.user, target=target, delete=True)
        return JsonResponse({'removed': True})
    if request.method == 'POST' and request.content_type != 'multipart/form-data':
        return JsonResponse({'item': sync_release(slug, request.user)})
    fields = request.POST if request.method == 'POST' else read_json(request)
    target = text(fields, 'target', 32, required=False)
    files = request.FILES.getlist('file')
    if len(files) > 1:
        raise ValidationError('请选择一个本地附件。')
    notes = text(fields, 'release_notes', 4000, required=slug in ('word', 'excel') and bool(files or target))
    if target and not files:
        publish_release(slug, None, request.user, notes=notes, target=target)
        return JsonResponse({'updated': True})
    version = checked_version(text(fields, 'version', 40))
    if not files:
        return save_attachment_version(request, slug, version, notes)
    return JsonResponse({'item': replace_release(slug, files[0], version, request.user, notes, target)})


@browse_only
@endpoint(['GET'])
def visit_summary(request):
    return JsonResponse(visits.summary(request.GET))


@endpoint(['GET'], administrator=True)
@transaction.atomic
def visit_details(request):
    scope = visits.visible_entries(request.user, request.GET.get('source', 'all'))
    entries = visits.named_entries(scope)
    rows = entries.order_by('-entered_at', '-id')
    client = request.GET.get('client', '').strip()
    if client:
        if client not in ('web', *visits.ADDINS):
            raise ValidationError('请选择有效的客户端')
        rows = rows.filter(client=client)
    name = request.GET.get('device_name', '').strip()
    if len(name) > 128:
        raise ValidationError('设备名搜索最多支持 128 个字符')
    if name:
        rows = rows.filter(shown_name__icontains=name)
    account = request.GET.get('account', '').strip()
    if len(account) > 150:
        raise ValidationError('账号搜索最多支持 150 个字符')
    if account:
        rows = rows.filter(username__icontains=account)
    for key, field in [('ip', 'ip'), ('system', 'device'), ('browser', 'device'),
                       ('browser_id', 'browser_key'), ('session_id', 'session_key')]:
        value = request.GET.get(key, '').strip()
        if value:
            if key.endswith('_id'):
                if not re.fullmatch('[0-9a-fA-F]{1,12}', value):
                    raise ValidationError('编号应为 1–12 位十六进制字符')
                rows = rows.filter(**{field + '__istartswith': value})
            else:
                rows = rows.filter(**{field + '__icontains': value[:120]})
    if request.GET.get('person'):
        identity = request.GET['person']
        if identity == 'legacy':
            rows = rows.filter(account_id=None, username=request.GET.get('exact', ''))
        elif re.fullmatch('[0-9]{1,18}', identity):
            rows = rows.filter(account_id=int(identity))
        else:
            raise ValidationError('账号编号无效')
    if 'period' in request.GET:
        start, end = visits.date_bounds(request.GET)
        rows = rows.filter(day__range=(start, end))
    role_filter = request.GET.get('role', '').strip()
    super_sq = User.objects.filter(removed_at__isnull=True, is_superuser=True).values('id')
    admin_sq = User.objects.filter(removed_at__isnull=True, is_superuser=False, is_staff=True).values('id')
    user_sq = User.objects.filter(removed_at__isnull=True, is_superuser=False, is_staff=False).values('id')
    if role_filter:
        if role_filter == 'superadmin' and request.user.is_superuser:
            rows = rows.filter(account_id__in=super_sq)
        elif role_filter == 'admin':
            rows = rows.filter(account_id__in=admin_sq)
        elif role_filter == 'user':
            rows = rows.filter(account_id__in=user_sq)
        elif role_filter == 'guest':
            rows = rows.filter(account_id=None, username='游客')
        elif role_filter == 'removed':
            rows = rows.exclude(account_id=None, username='游客').exclude(
                account_id__in=User.objects.filter(removed_at__isnull=True).values('id'))
        else:
            raise ValidationError('请选择有效的角色筛选条件')
    multi_filter = request.GET.get('multi_device', '').strip()
    if multi_filter not in ('', '1', '0'):
        raise ValidationError('请选择有效的多端筛选条件')
    sort = request.GET.get('sort', '').strip()
    direction = request.GET.get('direction', 'desc').strip()
    visit_sorts = {
        'entered_at': 'entered_at',
        'username': 'username',
        'ip': 'ip',
        'device': 'shown_device',
        'client': 'client',
        'browser': 'browser_key',
        'session': 'session_key',
        'role': 'role_rank',
        'activity': 'activity',
    }
    if direction not in ('asc', 'desc') or (sort and sort not in visit_sorts):
        raise ValidationError('请选择有效的排序方式')
    if sort and sort != 'activity':
        if sort == 'role':
            rows = rows.annotate(role_rank=Case(
                When(account_id__in=super_sq, then=Value(3)),
                When(account_id__in=admin_sq, then=Value(2)),
                When(account_id__in=user_sq, then=Value(1)),
                default=Value(0), output_field=IntegerField(),
            ))
        prefix = '-' if direction == 'desc' else ''
        rows = rows.order_by(prefix + visit_sorts[sort], '-entered_at', '-id')
    by_id = by_name = None
    if sort == 'activity' or multi_filter:
        raw = list(rows.values_list('id', 'account_id', 'username', 'entered_at'))
        by_id, by_name = visits.activity_maps(scope)

        def activity(row):
            return visits.activity_for(by_id, by_name, row[1], row[2])

        if multi_filter:
            want_multi = multi_filter == '1'
            raw = [r for r in raw if (activity(r).devices >= 2) == want_multi]
        if sort == 'activity':
            def _act(rec):
                totals = activity(rec)
                sign = -1 if direction == 'desc' else 1
                return sign * totals.visits, sign * totals.devices, -rec[3].timestamp(), -rec[0]
            raw.sort(key=_act)
        page = Paginator([r[0] for r in raw], 30).get_page(request.GET.get('page', 1))
        page_ids = list(page)
        bulk = entries.in_bulk(page_ids)
        page_rows = [bulk[pk] for pk in page_ids if pk in bulk]
    else:
        page = Paginator(rows, 30).get_page(request.GET.get('page', 1))
        page_rows = page
    return JsonResponse({'items': visits.enrich_entries(page_rows, scope=scope, by_id=by_id, by_name=by_name),
                         'total': page.paginator.count, 'page': page.number,
                         'page_count': page.paginator.num_pages})


@endpoint(['GET', 'PATCH'], administrator=True)
def resource_recycle(request):
    if request.method == 'PATCH':
        days = read_json(request).get('days')
        if type(days) is not int or not 1 <= days <= 365:
            raise ValidationError('保留天数须为 1 至 365 的整数')
        with transaction.atomic():
            SiteSettings.objects.update_or_create(key=recycle.POLICY_KEY, defaults={'data': {'days': days}})
            audit(request, 'settings.update', recycle.POLICY_KEY)
        return JsonResponse({'days': days})
    sort = request.GET.get('sort', 'trashed_at').strip() or 'trashed_at'
    direction = request.GET.get('direction', 'desc').strip() or 'desc'
    page = Paginator(recycle.listed_items(sort=sort, direction=direction), 30).get_page(request.GET.get('page', 1))
    return JsonResponse({'items': [recycle.list_entry(row) for row in page], 'days': recycle.retention_days(),
                         'total': page.paginator.count, 'page': page.number, 'page_count': page.paginator.num_pages})


@endpoint(['POST'], administrator=True)
def restore_resource(request, slug):
    restore_resource_record(request, slug)
    return JsonResponse({'message': '资源已恢复'})


@transaction.atomic
def restore_resource_record(request, slug):
    item = Resource.objects.select_for_update().filter(slug=slug, trashed_at__isnull=False).first()
    if item is None:
        raise Http404()
    if item.library_folder_id and not LearningItem.active().filter(pk=item.library_folder_id).exists():
        raise ValidationError('请先恢复原文件夹，再恢复此资源')
    recycle.restore(item)
    invoice_jobs.restore_published(item, request.user)
    audit(request, 'resource.restore', slug)


@endpoint(['POST'], administrator=True)
def restore_learning_item(request, identity):
    restore_learning_record(request, identity)
    return JsonResponse({'message': '启学指南项目已恢复'})


@transaction.atomic
def restore_learning_record(request, identity):
    item = LearningItem.objects.select_for_update().filter(pk=identity, trashed_at__isnull=False).first()
    if item is None:
        raise Http404()
    if item.parent_id and not LearningItem.active().select_for_update().filter(pk=item.parent_id).first():
        raise ValidationError('请先恢复原文件夹，再恢复此项目')
    if LearningItem.active().filter(library=item.library, parent_id=item.parent_id, name_key=item.name_key).exists():
        raise ValidationError('原位置已有同名项目，请先重命名或移除同名项目')
    recycle.restore(item)
    if item.kind == LearningItem.Kind.FILE:
        invoice_jobs.restore_published(item, request.user)
    audit(request, 'learning.restore', item.pk)


@endpoint(['POST'], administrator=True)
def restore_recycle_batch(request):
    submitted = []
    for item in batch_input(request):
        if (not isinstance(item, dict) or item.get('type') not in ('resource', 'file', 'folder')
                or not isinstance(item.get('id'), str)):
            raise ValidationError('请选择回收站中的资源或启学指南项目')
        kind = item['type']
        identity = valid_slug(item['id']) if kind == 'resource' else batch_uuid(item['id'])
        submitted.append(('resource' if kind == 'resource' else 'learning', identity))
    items = list(dict.fromkeys(submitted))
    parents = dict(LearningItem.objects.filter(pk__in=[identity for kind, identity in items if kind == 'learning'])
                   .values_list('pk', 'parent_id'))

    resource_parents = dict(Resource.objects.filter(slug__in=[identity for kind, identity in items if kind == 'resource'])
                            .values_list('slug', 'library_folder_id'))

    def depth(entry):
        kind, identity = entry
        parent = resource_parents.get(identity) if kind == 'resource' else identity
        seen = set()
        identity = parent
        while identity in parents and identity not in seen:
            seen.add(identity)
            identity = parents[identity]
        return len(seen) + (kind == 'resource')

    results = []
    for kind, identity in sorted(items, key=depth):
        restore = restore_resource_record if kind == 'resource' else restore_learning_record
        error = ''
        try:
            restore(request, identity)
        except Http404:
            error = '项目已恢复或清理'
        except ValidationError as exc:
            error = '，'.join(exc.messages)
        except IntegrityError:
            error = '原位置出现同名项目'
        results.append({'id': str(identity), 'type': kind, 'ok': not error, 'message': error})
    return JsonResponse({'items': results})


@endpoint(['GET', 'PATCH'], administrator=True)
@transaction.atomic
def configuration(request):
    allowed_fields = set()
    if can(request.user, 'site'):
        allowed_fields.update(['site_title', 'site_intro'])
    if can(request.user, 'login'):
        allowed_fields.update(['registration_enabled', 'session_hours', 'email_verification_enabled'])
    def limited(value):
        return {k: v for k, v in value.items() if k in allowed_fields}
    if request.method == 'GET':
        return JsonResponse({'item': limited(system_settings()), 'database': 'PostgreSQL' if 'postgresql' in settings.DATABASES['default']['ENGINE'] else 'SQLite', 'email_verification_enabled': system_settings()['email_verification_enabled']})
    patch = read_json(request)
    previous = patch.pop('previous', None)
    if not patch or not set(patch) <= allowed_fields:
        raise PermissionDenied
    row, _ = SiteSettings.objects.select_for_update().get_or_create(key='main')
    current = system_settings(row.data)
    if previous is not None and previous != {k: current[k] for k in patch}:
        return JsonResponse({'message': '此组设置已被修改，请刷新核对后再保存'}, status=409)
    data = {**current, **patch}
    hours = data.get('session_hours')
    if type(hours) is not int or not 1 <= hours <= 720:
        raise ValidationError({'session_hours': '登录有效期须为 1–720 小时'})
    value = {'site_title': text(data, 'site_title', 60), 'site_intro': text(data, 'site_intro', 1000),
             'registration_enabled': flag(data, 'registration_enabled'), 'session_hours': hours,
             'email_verification_enabled': flag(data, 'email_verification_enabled', current['email_verification_enabled'])}
    base = defaults()['site']
    overrides = {**value}
    if 'brand_icon' in row.data:
        overrides['brand_icon'] = current['brand_icon']
    for key in ('title', 'intro'):
        if overrides['site_' + key] == base[key]:
            overrides.pop('site_' + key)
    row.data = overrides
    row.save(update_fields=['data'])
    audit(request, 'settings.update', 'main')
    return JsonResponse({'item': limited(value)})


@endpoint(['GET', 'PATCH'], administrator=True)
def mail_configuration(request):
    if request.method == 'GET':
        return JsonResponse({'item': public_profile(), 'email_verification_enabled': system_settings()['email_verification_enabled']})
    return JsonResponse({'item': save_profile(read_json(request), request.user), 'email_verification_enabled': system_settings()['email_verification_enabled']})


@endpoint(['GET', 'PATCH'], administrator=True)
def submission_format_settings(request):
    if request.method == 'GET':
        return JsonResponse({'item': submission_formats()})
    value = validate_submission_formats(read_json(request))
    with transaction.atomic():
        row, _ = SiteSettings.objects.select_for_update().get_or_create(key=POLICY_KEY)
        # Legacy clients still PATCH only skills/tools. Retain the current attachment limit.
        row.data = {**row.data, **value}
        row.save(update_fields=['data'])
        audit(request, 'settings.update', POLICY_KEY)
    return JsonResponse({'item': value})


def delivery_parts():
    path = settings.SITE_ROOT / 'AA-Program/XyCabin.html'
    try:
        entry = path.stat()
        return read_site_delivery(path, entry.st_mtime_ns, entry.st_size)
    except FileNotFoundError:
        return '', {}, {}, {}


def site_delivery():
    return delivery_parts()[:2]


@never_cache
@endpoint(['GET', 'HEAD'])
def update_manifest(request):
    page, packages = site_delivery()
    manifest = version_manifest(packages, request.user, page=page)
    # Installed Excel clients require a Revision in the schema-1 product entries.
    for entry in manifest['products'].values():
        if entry['version'].count('.') == 2:
            entry['version'] += '.0'
    return JsonResponse(manifest)


@never_cache
@endpoint(['GET', 'HEAD'])
def addin_update(request, product):
    page, packages = site_delivery()
    item = version_manifest(packages, request.user, page=page)['products'].get(product)
    if item is None:
        return JsonResponse({'message': '该插件尚未发布可下载的版本'}, status=404)
    return JsonResponse({'product': product, 'version': item['version'],
                         'downloadPage': item['download_page'], 'notes': item['notes']})


@require_safe
def site_code(request, kind, digest):
    page = delivery_parts()[0]
    if not request.user.is_authenticated and browsing(request) and kind in ('core', 'library', 'style', 'food', 'travel'):
        asset = bundles(page)[1].get(kind)
        if not asset or asset.url != request.path:
            raise Http404
        from .site_bundles import _accepts_gzip
        compressed = _accepts_gzip(request.headers.get('Accept-Encoding', ''))
        content = asset.compressed if compressed else asset.content
        response = HttpResponse(content if request.method == 'GET' else b'', content_type=asset.mime)
        if compressed:
            response['Content-Encoding'] = 'gzip'
        response['Content-Length'] = len(content)
        response['Cache-Control'] = 'private, max-age=31536000, immutable'
        response['Vary'] = 'Cookie, Accept-Encoding'
        response['X-Content-Type-Options'] = 'nosniff'
        return response
    return asset_response(request, page, kind, digest)


@never_cache
def index(request):
    if settings.PRODUCTION and request.user.is_authenticated:
        from .invoice_jobs import wake
        wake()
    page, packages, _, labels = delivery_parts()
    if not page:
        return HttpResponse('请先执行 src/run_server.py setup 生成网页', status=503)
    bootstrap = bootstrap_data(request, packages)
    if browsing(request):
        if request.GET.get('cabin_inline') != '1':
            page = bundles(page)[0]
        page = signed_in_shell(page, bootstrap, labels)
        data_id = 'site-data'
    else:
        page = login_page(page)
        data_id = 'gate-data'
    marker = f'<script id="{data_id}" type="application/json">'
    initial_data = json_script(bootstrap, 'site-bootstrap')
    response = HttpResponse(page.replace(marker, initial_data + marker, 1), content_type='text/html; charset=utf-8')
    response['X-AuditCabin-Revision'] = '20261220-skies'
    response['X-AuditCabin-Architecture'] = 'r25'
    response['X-Frame-Options'] = 'SAMEORIGIN'
    response['Content-Security-Policy'] = "frame-ancestors 'self'"
    if request.GET.get('preview') != 'sidebar':
        visits.record_entry(request, response)
    return response


@require_safe
def favicon(request):
    # A text-only site update can replace the snapshot before the standalone ICO.
    page, _ = site_delivery()
    embedded = re.search(r'<link rel="icon" href="data:image/vnd.microsoft.icon;base64,([A-Za-z0-9+/]+=*)"', page[:32768])
    if embedded:
        return FileResponse(io.BytesIO(base64.b64decode(embedded[1], validate=True)), content_type=FAVICON_TYPE)
    return FileResponse((settings.SITE_ROOT / FAVICON_FILE).open('rb'), content_type=FAVICON_TYPE)


@lru_cache(maxsize=1)
def configured_videos(path, modified_at):
    from site_core import load, page_media
    return page_media(vars(load(path)), settings.SITE_ROOT)[1]


@browse_only
@endpoint(['GET', 'HEAD'])
def daily_picture(request, name):
    if not re.fullmatch(r'(?:dish-[01][0-9]{2}|sun|cloud|rain|snow|night)\.webp', name):
        raise Http404()
    return _picture(request, 'daily-v1.zip', name)


@browse_only
@endpoint(['GET', 'HEAD'])
def weather_picture(request, name):
    if not re.fullmatch(r'(?:sun|cloud|fog|rain|storm|snow|night)-(?:mobile|hd|qhd|uhd)\.webp', name):
        raise Http404()
    return _picture(request, 'weather-v2.zip', name)


@browse_only
@endpoint(['GET', 'HEAD'])
def weather_anime_picture(request, name):
    if not re.fullmatch(r'(?:dawn|day|dusk|night)-(?:clear|cloudy|overcast|fog|rain|storm|snow)-(?:hd|mobile)\.webp', name):
        raise Http404()
    return _picture(request, 'weather-v3.zip', name)


def _resource_archive(archive):
    for candidate in (
        settings.SITE_ROOT / 'AB-Resource' / 'D1-Graphic' / archive,
        settings.SITE_ROOT / 'AB-Resource' / archive,
        settings.SITE_ROOT / 'AB-Graphic' / archive,
    ):
        if candidate.is_file():
            return candidate
    return settings.SITE_ROOT / 'AB-Resource' / 'D1-Graphic' / archive


def _picture(request, archive, name):
    try:
        with ZipFile(_resource_archive(archive)) as bundle:
            entry = bundle.getinfo(name)
            content = bundle.read(entry) if request.method == 'GET' else b''
    except (FileNotFoundError, KeyError):
        raise Http404()
    response = HttpResponse(content, content_type='image/webp')
    response['Content-Length'] = str(entry.file_size)
    response['Cache-Control'] = 'private, max-age=604800, immutable'
    return response


@browse_only
@endpoint(['GET', 'HEAD'])
def atlas_item(request, name):
    # Only one requested illustration is read. Photos never enter the HTML or session.
    if not re.fullmatch(r'(?:[0-3]\d-(?:[01]\.jpg|map\.webp)|credits\.json)', name):
        raise Http404()
    path = _resource_archive('atlas-v1.zip')
    try:
        with ZipFile(path) as bundle:
            entry = bundle.getinfo(name)
            content = bundle.read(entry) if request.method == 'GET' else b''
    except (FileNotFoundError, KeyError):
        raise Http404()
    mime = {'jpg': 'image/jpeg', 'webp': 'image/webp', 'json': 'application/json'}[name.split('.')[-1]]
    response = HttpResponse(content, content_type=mime)
    response['Cache-Control'] = 'private, max-age=604800, immutable'
    response['Content-Length'] = str(entry.file_size)
    return response


@browse_only
@endpoint(['GET', 'HEAD'])
def site_asset(request, identity):
    page, _, media, _ = delivery_parts()
    if not page or not re.fullmatch(r'[a-f0-9]{64}', identity):
        raise Http404()
    item = media.get(identity)
    if not item:
        raise Http404()
    etag = f'"{identity}"'
    headers = {'ETag': etag, 'Cache-Control': 'private, no-cache', 'Accept-Ranges': 'bytes', 'X-Accel-Buffering': 'no'}
    if etag in parse_etags(request.headers.get('If-None-Match', '')):
        return HttpResponse(status=304, headers=headers)
    content, content_type = item
    interval = re.fullmatch(r'bytes=(\d{0,20})-(\d{0,20})', request.headers.get('Range', ''))
    if interval and any(interval.groups()):
        size = len(content)
        first, last = interval.groups()
        start = int(first) if first else max(0, size - int(last))
        end = min(int(last), size - 1) if (first and last) else size - 1
        if start > end or start >= size:
            return HttpResponse(status=416, headers={**headers, 'Content-Range': f'bytes */{size}'})
        chunk = content[start:end + 1]
        return HttpResponse(chunk, status=206, content_type=content_type,
                            headers={**headers, 'Content-Range': f'bytes {start}-{end}/{size}',
                                     'Content-Length': str(len(chunk))})
    return HttpResponse(content, content_type=content_type, headers=headers)


@browse_only
@endpoint(['GET', 'HEAD'])
def site_music(request, identity):
    if not re.fullmatch(r'[a-f0-9]{32}', identity):
        raise Http404()
    path = music_library.published_path(UUID(hex=identity))
    info = music_library.audio_stream_info(path)
    etag = f'"{identity}-o{info["offset"]}"'
    if etag in parse_etags(request.headers.get('If-None-Match', '')) and not request.headers.get('Range'):
        return HttpResponse(status=304, headers={
            'ETag': etag,
            'Cache-Control': 'private, max-age=300',
            'Accept-Ranges': 'bytes',
            'X-Accel-Buffering': 'no',
        })
    response = media_response(request, path, info['mime'], base_offset=info['offset'])
    response['ETag'] = etag
    response['Cache-Control'] = 'private, max-age=300'
    if info['duration'] > 0:
        response['X-Audio-Duration'] = f"{info['duration']:.2f}"
    return response


@browse_only
@endpoint(['GET', 'HEAD'])
def site_video(request, identity):
    config = settings.SITE_ROOT / 'AA-Program/C3-XycabinSite_Configure.py'
    item = configured_videos(config, config.stat().st_mtime_ns).get(identity)
    if not item:
        raise Http404()
    return media_response(request, *item)


@browse_only
@endpoint(['GET', 'HEAD'])
def tutorial_media(request, slug, guide_id, filename):
    row = published_resources(request.user).filter(slug=slug).first()
    if row is None:
        raise Http404()
    denial = download_policy.require_password(request, row)
    if denial is not None:
        return denial
    resource = resource_data(row, public=True)
    if not any(guide['id'] == guide_id for guide in resource['guides']):
        raise Http404()
    item = next((path for path in tutorial_files(settings.SITE_ROOT, resource, guide_id)
                 if path.name == filename), None)
    if item is None:
        raise Http404()
    return media_response(request, item, TUTORIAL_TYPES[item.suffix.lower()])


@browse_only
@endpoint(['GET', 'HEAD'])
def uploaded_tutorial_media(request, identity):
    asset = SubmissionTutorial.objects.select_related('resource__category', 'resource__submission').filter(
        Q(resource__submission__isnull=True) | Q(resource__submission__status=UploadSubmission.Status.APPROVED),
        pk=identity, resource__visible=True, resource__category__visible=True, resource__trashed_at__isnull=True,
        review_status=UploadSubmission.Status.APPROVED,
    ).first()
    if asset is None or not any(
        guide['id'] == asset.guide_id for guide in resource_data(asset.resource, public=True)['guides']
    ):
        raise Http404()
    if not published_resources(request.user).filter(pk=asset.resource_id).exists():
        raise Http404()
    denial = download_policy.require_password(request, asset.resource)
    return denial if denial is not None else media_response(request, tutorial_upload_path(asset.pk), TUTORIAL_TYPES[Path(asset.filename).suffix.lower()])


def local_attachment(filename):
    folder = (settings.SITE_ROOT / 'AD-Temporary Space/build/preview/downloads').resolve()
    path = (folder / filename).resolve()
    if not path.is_relative_to(folder) or not path.is_file():
        raise Http404()
    return FileResponse(path.open('rb'), as_attachment=True, filename=filename, content_type='application/octet-stream')


@never_cache
@endpoint(['GET', 'HEAD'])
def download(request, filename):
    if not attachment_url(filename):
        raise Http404()
    if not request.user.is_authenticated:
        return download_sign_in(request)
    matches = managed_resources().filter(data__filename=filename, submission__isnull=True)
    rows = list(published_resources(request.user).filter(pk__in=matches.values('pk')))
    if not rows or matches.exclude(pk__in=[row.pk for row in rows]).exists():
        raise Http404()
    for row in rows:
        denial = download_policy.require_password(request, row)
        if denial is not None:
            return denial
    releases = registry()
    for row in rows:
        synced = releases.get(row.slug)
        if synced and download_targets(resource_data(row, public=True), synced)[0] == 'release':
            return resource_download_response(row, 'default')
    if not any(row.data.get('download_url', '') is not None for row in rows):
        raise Http404()
    return local_attachment(filename)


def external_download(value):
    if not value:
        raise Http404()
    return HttpResponseRedirect(safe_download(value))


@never_cache
@endpoint(['GET', 'HEAD'], authenticated=True)
def download_resource(request, slug, channel='default', version_id=None):
    row = published_resources(request.user).filter(slug=slug).first()
    if row is None or channel not in ('default', 'baidu'):
        raise Http404()
    denial = download_policy.require_password(request, row)
    return denial if denial is not None else resource_download_response(row, channel, version_id)


def resource_download_response(row, channel, version_id=None):
    bills.guard_file(row)
    data = resource_data(row, public=True)
    if channel == 'baidu':
        return external_download(download_targets(data)[1])
    slug = row.slug
    synced = registry().get(slug)
    _, packages = site_delivery() if row.builtin else ('', {})
    target, _ = download_targets(data, synced, slug in packages)
    if version_id:
        if target != 'release':
            raise Http404()
        synced = next((v for v in release_entries(synced, data) if release_id(v) == version_id), None)
        if not synced:
            raise Http404()
    if target == 'release':
        path = release_file(slug, synced)
        if path.resolve() != path or not path.is_file():
            raise Http404()
        return FileResponse(path.open('rb'), as_attachment=True, filename=synced['filename'],
                            content_type='application/octet-stream')
    if target == 'embedded':
        package = packages[slug]
        return FileResponse(io.BytesIO(installer_bytes(package)),
                            as_attachment=True, filename=package['filename'], content_type='application/octet-stream')
    upload = getattr(row, 'submission', None)
    if upload and target == f'/downloads/resources/{slug}':
        if upload.status != UploadSubmission.Status.APPROVED:
            raise Http404()
        return submission_attachment(upload)
    filename = data.get('filename', '')
    if target and target == attachment_url(filename):
        return local_attachment(filename)
    return external_download(target)


def archive_selection(user, library, folder_ids, identities):
    if not 1 <= len(folder_ids) + len(identities) <= 30:
        raise ValidationError('请选择 1 至 30 个文件或文件夹')
    folders = download_policy.permitted_learning(
        LearningItem.active().filter(library=library, kind=LearningItem.Kind.FOLDER), user)
    if library == 'learning':
        files = visible_learning_files(
            LearningItem.active().filter(library=library, kind=LearningItem.Kind.FILE), user)
        file_ids = list(dict.fromkeys(batch_uuid(value) for value in identities))
        lookup, parent_field = 'pk', 'parent_id'
    else:
        if library != 'addins':
            catalog_category(library)
        files = published_resources(user).filter(category__slug=library).select_related('submission')
        file_ids = list(dict.fromkeys(value.removeprefix('resource-') for value in identities))
        lookup, parent_field = 'slug', 'library_folder_id'

    selected_files = {getattr(row, lookup): row for row in files.filter(**{f'{lookup}__in': file_ids})}
    selected_ids = list(dict.fromkeys(batch_uuid(value) for value in folder_ids))
    if len(selected_files) != len(file_ids):
        raise Http404()

    root_names = set()
    directories, entries = {}, []
    name = '批量下载.zip'
    if selected_ids:
        indexed, children = {}, defaultdict(list)
        for folder in folders.order_by('name_sort_key', 'pk'):
            indexed[folder.pk] = folder
            children[folder.parent_id].append(folder)
        if any(identity not in indexed for identity in selected_ids):
            raise Http404()
        selected_set = set(selected_ids)
        roots = []
        for identity in selected_ids:
            parent = indexed[identity].parent_id
            while parent in indexed and parent not in selected_set:
                parent = indexed[parent].parent_id
            if parent not in selected_set:
                roots.append(indexed[identity])
        if len(roots) == 1 and not file_ids:
            name = archives.zip_name(roots[0].name) + '.zip'
        frontier = [(folder, archives.unique_name(folder.name, root_names)) for folder in roots]
        while frontier:
            folder, path = frontier.pop()
            directories[folder.pk] = path
            entries.append((path, folder))
            if len(entries) > 2000:
                raise ValidationError('所选文件夹包含的项目过多，请分批下载')
            names = set()
            frontier.extend((child, path + '/' + archives.unique_name(child.name, names))
                            for child in children[folder.pk])

    used_names = defaultdict(set)
    for path in directories.values():
        parent, _, component = path.rpartition('/')
        used_names[parent].add(component.casefold())
    for row in files.filter(**{f'{parent_field}__in': list(directories)}).iterator():
        parent = directories[getattr(row, parent_field)]
        entries.append((parent + '/' + archives.unique_name(archive_filename(row), used_names[parent]), row))
        if len(entries) > 2000:
            raise ValidationError('所选文件夹包含的项目过多，请分批下载')
    for identity in file_ids:
        row = selected_files[identity]
        if getattr(row, parent_field) not in directories:
            entries.append((archives.unique_name(archive_filename(row), root_names), row))
    if len(entries) > 2000:
        raise ValidationError('所选文件夹包含的项目过多，请分批下载')
    return name, entries


def archive_filename(item):
    if isinstance(item, LearningItem):
        return item.name
    synced = registry().get(item.slug)
    data = resource_data(item, public=True)
    return (synced or {}).get('filename') or data.get('filename') or data['name']


def archive_identity(item):
    if isinstance(item, Resource):
        return {'kind': 'resource', 'id': item.slug, 'name': item.data['name']}
    kind = 'learning'
    if item.kind == LearningItem.Kind.FOLDER:
        kind = 'learning-folder' if item.library == 'learning' else 'catalog-folder'
    return {'kind': kind, 'id': str(item.pk), 'name': item.name}


@never_cache
@endpoint(['GET'], authenticated=True)
def library_archive(request, library):
    name, items = archive_selection(request.user, library, request.GET.getlist('folder'), request.GET.getlist('item'))
    from . import invoice_bridge
    channel_extra = invoice_bridge.archive_channel_children(items, request.user)
    all_rows = [*items, *channel_extra]
    entries, external, policies, locked = [], [], set(), {}
    nonempty = {path.rpartition('/')[0] for path, _ in all_rows}
    identifiers = [bills.key(row) for _,row in all_rows]
    if bills.InvoiceDocument.objects.filter(published__in=identifiers).exclude(stage='released').exists():
        raise PermissionDenied
    for path, item in all_rows:
        folder = isinstance(item, LearningItem) and item.kind == LearningItem.Kind.FOLDER
        if not folder or path not in nonempty:
            policy = download_policy.effective_password(item)
            if policy is not None:
                key = download_policy.unlock_key(policy)
                policies.add(key)
                if download_policy.locked(request, policy):
                    locked.setdefault(key, archive_identity(item))
        if folder:
            entries.append((path, None))
    inspect = request.GET.get('inspect') == '1'
    if locked:
        if len(policies) > 32:
            raise ValidationError('此文件夹含有过多不同的下载密码，请分批下载')
        return JsonResponse({'lock': next(iter(locked.values()))} if inspect else
                            {'message': '请先验证此下载中的资源密码'}, status=200 if inspect else 423)

    for path, item in all_rows:
        if isinstance(item, LearningItem):
            if item.kind == LearningItem.Kind.FILE:
                asset = learning_path(item)
                if not asset.is_file():
                    raise Http404()
                entries.append((path, asset))
            continue
        channel = ''
        try:
            attachment = resource_download_response(item, 'default')
        except Http404:
            baidu = download_targets(resource_data(item, public=True))[1]
            if not baidu:
                raise
            channel = '/baidu'
            attachment = external_download(baidu)
        if isinstance(attachment, FileResponse):
            stream = attachment.file_to_stream
            with stream:
                entries.append((path, stream.getvalue() if isinstance(stream, io.BytesIO) else Path(stream.name)))
        else:
            external.append({'name': item.data['name'], 'url': f'/downloads/resources/{item.slug}{channel}'})
    file_attachments.append_archive(items, entries)
    if len(items) == 1 and not request.GET.getlist('folder') and request.GET.get('include_attachments') == '1':
        name = archives.zip_name(Path(items[0][0]).stem) + '（含附件）.zip'
    try:
        size = archives.zip_size(entries) if entries else 0
    except FileNotFoundError as error:
        raise Http404() from error
    except ValueError as error:
        raise ValidationError(str(error)) from error
    if inspect:
        return JsonResponse({'archive': bool(entries), 'external': external, 'filename': name,
                             'bytes': size, 'files': sum(asset is not None for _, asset in entries),
                             'transfer': str(uuid4())})
    transfer = request.GET.get('transfer')
    stream = archives.zip_stream(entries)
    if transfer:
        key = f'archive-progress:{request.user.pk}:{batch_uuid(transfer)}'

        def report(sent, elapsed, state):
            cache.set(key, {'sent': sent, 'total': size, 'elapsed': elapsed, 'state': state}, 300)

        stream = archives.tracked_stream(entries, size, report)
    response = StreamingHttpResponse(stream, content_type='application/zip')
    response['Content-Length'] = str(size)
    response['Content-Disposition'] = content_disposition_header(True, name)
    response['X-Accel-Buffering'] = 'no'
    return response


@never_cache
@endpoint(['GET'], authenticated=True)
def archive_progress(request, transfer):
    data = cache.get(f'archive-progress:{request.user.pk}:{transfer}')
    return JsonResponse(data or {'state': 'waiting'})


def accessible_download(user, kind, identity):
    linked = None
    if kind == 'resource':
        item = published_resources(user).filter(slug=identity).first()
    elif kind == 'learning':
        rows = LearningItem.active().filter(library='learning', kind=LearningItem.Kind.FILE)
        item = visible_learning_files(rows, user).filter(pk=batch_uuid(identity)).first()
    elif kind in ('learning-folder', 'catalog-folder'):
        rows = LearningItem.active().filter(kind=LearningItem.Kind.FOLDER)
        if kind == 'learning-folder':
            rows = rows.filter(library='learning')
        else:
            rows = rows.filter(library__in=Category.objects.filter(visible=True).exclude(
                slug__in=NON_CATALOG_CATEGORIES).values('slug'))
        item = download_policy.permitted_learning(rows, user).filter(pk=batch_uuid(identity)).first()
    elif kind == 'welcome':
        if not identity.isascii() or not identity.isdecimal() or len(identity) > 18:
            raise Http404()
        item = download_policy.visible_rows(WelcomeDownload.objects.filter(visible=True), user).filter(pk=identity).first()
        if item and item.resource_slug:
            linked = published_resources(user).filter(slug=item.resource_slug).first()
            if linked is None:
                raise Http404()
    elif can(user, 'review') and kind in ('review', 'shared-learning', 'shared-tutorial'):
        key = batch_uuid(identity)
        if kind == 'review':
            item = UploadSubmission.objects.filter(pk=key).select_related('resource').first()
            if item:
                return item.resource, None
        elif kind == 'shared-learning':
            item = shared_upload_records('learning').filter(pk=key).first()
        else:
            item = shared_upload_records('tutorial').filter(pk=key).select_related('resource').first()
            if item:
                return item.resource, None
    else:
        raise Http404()
    if item is None:
        raise Http404()
    return item, linked


def attachment_parent(request, kind, identity):
    if kind not in ('resource', 'learning'):
        raise Http404()
    item, _ = accessible_download(request.user, kind, identity)
    if isinstance(item, Resource):
        upload = getattr(item, 'submission', None)
        if upload and upload.status != UploadSubmission.Status.APPROVED:
            raise Http404()
    return item


@endpoint(['POST'], authenticated=True)
def add_file_attachment(request, kind, identity):
    return file_attachments.change(request, lambda: attachment_parent(request, kind, identity))


@endpoint(['PATCH', 'DELETE'], authenticated=True)
def edit_file_attachment(request, kind, identity, attachment):
    return file_attachments.change(request, lambda: attachment_parent(request, kind, identity), attachment)


@never_cache
@endpoint(['GET', 'HEAD'], authenticated=True)
def file_attachment(request, kind, identity, attachment, inline=False):
    return file_attachments.serve(request, attachment_parent(request, kind, identity), attachment, inline=inline)


@endpoint(['GET', 'POST'], authenticated=True)
def download_access(request, kind, identity):
    try:
        item, linked = accessible_download(request.user, kind, identity)
    except Http404:
        return JsonResponse({'message': '该资源不存在或当前账号无权查看'}, status=404)
    policy = download_policy.effective_password(linked) or download_policy.effective_password(item)
    if request.method == 'GET' or not download_policy.locked(request, policy):
        return JsonResponse({'locked': download_policy.locked(request, policy)})
    if not throttle_key(f'file-password:{request.user.pk}', 12, 60):
        return JsonResponse({'message': '尝试次数过多，请稍后再试'}, status=429)
    if not download_policy.unlock(request, policy, read_json(request).get('password')):
        return JsonResponse({'message': '下载密码不正确'}, status=400)
    return JsonResponse({'locked': False})


@endpoint(['GET', 'PATCH'], administrator=True)
@transaction.atomic
def admin_download_policy(request, kind, identity):
    model = download_policy.POLICY_MODELS.get(kind)
    if model is None:
        return JsonResponse({'message': '资源类型无效'}, status=404)
    rows = model.objects if kind == 'welcome' else model.active()
    if kind == 'learning':
        query = {'pk': batch_uuid(identity)}
    elif kind == 'welcome':
        if not identity.isascii() or not identity.isdecimal() or len(identity) > 18:
            raise Http404()
        query = {'pk': identity}
    else:
        query = {'slug': identity}
    if request.method == 'PATCH':
        rows = rows.select_for_update()
    item = rows.filter(**query).first()
    if item is None:
        return JsonResponse({'message': '此项目已不存在'}, status=404)
    if request.method == 'PATCH':
        download_policy.change_policy(item, read_json(request))
        audit(request, 'download_policy.update', f'{kind}:{identity}')
    data = download_policy.policy_data(item)
    if kind == 'learning':
        parent = item.parent
    elif kind == 'resource':
        parent = item.library_folder
    elif item.resource_slug:
        parent = Resource.active().filter(slug=item.resource_slug).first()
    else:
        parent = None
    inherited = download_policy.policy_indicators(parent)
    data.update(download_policy.policy_indicators(item, parent_indicators=inherited))
    data['inherited_password'] = bool(inherited['download_status'])
    return JsonResponse(data)


@endpoint(['GET', 'POST'], administrator=True)
def admin_folder_rules(request):
    if request.method == 'GET':
        counts = dict(LearningItem.active().filter(
            kind=LearningItem.Kind.FOLDER, rule_mode=LearningItem.RuleMode.CUSTOM, folder_rule__isnull=False,
        ).values_list('folder_rule_id').annotate(total=Count('pk')))
        items = [folder_rules.rule_payload(rule, folder_count=counts.get(rule.pk, 0))
                 for rule in FolderRule.objects.all()]
        return JsonResponse({'items': items})
    cleaned = folder_rules.validate_rule_payload(read_json(request))
    with transaction.atomic():
        try:
            rule = FolderRule.objects.create(created_by=request.user, **cleaned)
        except IntegrityError:
            raise ValidationError({'name': '已存在同名规则，请换一个名称'}) from None
        audit(request, 'folder_rule.create', rule.pk)
    return JsonResponse({'item': folder_rules.rule_payload(rule, folder_count=0)}, status=201)


@endpoint(['PATCH', 'DELETE'], administrator=True)
@transaction.atomic
def admin_folder_rule_detail(request, identity):
    rule = FolderRule.objects.select_for_update().filter(pk=identity).first()
    if rule is None:
        return JsonResponse({'message': '该规则不存在或已被删除'}, status=404)
    if request.method == 'DELETE':
        active_count = LearningItem.active().filter(
            kind=LearningItem.Kind.FOLDER, rule_mode=LearningItem.RuleMode.CUSTOM, folder_rule=rule,
        ).count()
        if active_count:
            return JsonResponse({'message': f'该规则正被 {active_count} 个文件夹使用，请先解除关联后再删除'}, status=409)
        LearningItem.objects.filter(folder_rule=rule).update(
            rule_mode=LearningItem.RuleMode.INHERIT, folder_rule=None)
        rule.delete()
        audit(request, 'folder_rule.delete', identity)
        return JsonResponse({'ok': True})
    cleaned = folder_rules.validate_rule_payload(read_json(request), exclude_id=rule.pk)
    for key, value in cleaned.items():
        setattr(rule, key, value)
    try:
        rule.save()
    except IntegrityError:
        raise ValidationError({'name': '已存在同名规则，请换一个名称'}) from None
    audit(request, 'folder_rule.update', rule.pk)
    active_count = LearningItem.active().filter(
        kind=LearningItem.Kind.FOLDER, rule_mode=LearningItem.RuleMode.CUSTOM, folder_rule=rule,
    ).count()
    return JsonResponse({'item': folder_rules.rule_payload(rule, folder_count=active_count)})


@endpoint(['GET', 'PATCH'], administrator=True)
@transaction.atomic
def admin_folder_rule_folders(request, identity):
    rows = FolderRule.objects.select_for_update() if request.method == 'PATCH' else FolderRule.objects
    rule = rows.filter(pk=identity).first()
    if rule is None:
        return JsonResponse({'message': '该规则不存在或已被删除'}, status=404)
    changed = None
    if request.method == 'PATCH':
        changed = folder_rules.apply_rule_folder_changes(rule, read_json(request))
        if changed['applied'] or changed['removed'] or changed['restored']:
            audit(request, 'folder_rule.manage_folders', rule.pk)
    payload = folder_rules.list_folders_for_rule(rule)
    if changed is not None:
        payload['changes'] = changed
    return JsonResponse(payload)


@endpoint(['POST'], administrator=True)
@transaction.atomic
def admin_folder_rule_duplicate(request, identity):
    rule = FolderRule.objects.select_for_update().filter(pk=identity).first()
    if rule is None:
        return JsonResponse({'message': '该规则不存在或已被删除'}, status=404)
    copy_rule = folder_rules.duplicate_rule(rule, created_by=request.user)
    audit(request, 'folder_rule.duplicate', copy_rule.pk)
    return JsonResponse({'item': folder_rules.rule_payload(copy_rule, folder_count=0)}, status=201)


@endpoint(['GET', 'PATCH'], administrator=True)
@transaction.atomic
def admin_folder_rule_assignment(request, identity):
    rows = LearningItem.active().select_related('folder_rule').filter(kind=LearningItem.Kind.FOLDER)
    if request.method == 'PATCH':
        rows = rows.select_for_update()
    item = rows.filter(pk=identity).first()
    if item is None:
        return JsonResponse({'message': '此文件夹已不存在'}, status=404)
    if request.method == 'PATCH':
        rule_mode, rule_obj = folder_rules.parse_folder_rule_assignment(read_json(request))
        item.rule_mode = rule_mode
        item.folder_rule = rule_obj
        item.save(update_fields=['rule_mode', 'folder_rule', 'updated_at'])
        audit(request, 'folder_rule.assign', item.pk)
    parent_effective = folder_rules.effective_folder_rule(item.parent)
    indicators = folder_rules.folder_rule_indicators(item, parent_effective=parent_effective)
    return JsonResponse({
        'id': str(item.pk),
        'name': item.name,
        'level': parent_effective['current_level'] + 1,
        'rule_mode': item.rule_mode,
        'folder_rule_id': str(item.folder_rule_id) if item.folder_rule_id else '',
        'inherited_rule': folder_rules.active_rule_payload(item.parent, effective=parent_effective),
        'available_rules': folder_rules.available_rule_choices(),
        **indicators,
    })


@never_cache
@endpoint(['GET', 'HEAD'], authenticated=True)
def download_welcome(request, identity, channel='default'):
    row, linked = accessible_download(request.user, 'welcome', str(identity))
    if channel not in ('default', 'baidu'):
        raise Http404()
    denial = download_policy.require_password(request, row, linked=linked)
    if denial is not None:
        return denial
    direct, baidu = welcome_targets(row)
    return external_download(direct if channel == 'default' else baidu)


@never_cache
@endpoint(['GET', 'HEAD'], authenticated=True)
def download_addin(request, slug, channel):
    row = published_resources(request.user).filter(slug=slug, builtin=True).first()
    if row is None or channel not in ('default', 'baidu', 'quark'):
        raise Http404()
    denial = download_policy.require_password(request, row)
    if denial is not None:
        return denial
    if channel == 'quark':
        return external_download(installer_channels(resource_data(row, public=True), slug).get(channel))
    return resource_download_response(row, channel)
