import base64
import copy
import hashlib
import io
import json
import re
import secrets
from datetime import timedelta
from functools import lru_cache
from urllib.parse import urlsplit
from uuid import uuid4

from django.conf import settings
from django.core.exceptions import ValidationError
from django.db import transaction
from django.utils import timezone
from django.utils.crypto import constant_time_compare, salted_hmac
from PIL import Image, ImageDraw, ImageFont

from site_core import GUIDE_ID, attach_tutorials, identify_guides, tutorial_directory

from .models import AuditEvent, Category, Resource, SiteSettings, Throttle, WelcomeDownload
from .tutorial_uploads import attach_uploaded_tutorials


def defaults():
    path = settings.SITE_ROOT / 'AA-Program/C3-XycabinSite_Configure.py'
    return load_defaults(path, path.stat().st_mtime_ns)


@lru_cache(maxsize=1)
def load_defaults(path, modified_at):
    from site_core import load, payload
    config = vars(load(path))
    return payload(config, settings.SITE_ROOT)


def display_brand(value):
    """Read older public labels using the current website name."""
    return value.replace('XyCabin', defaults()['site']['title'])


def system_settings():
    base = defaults()['site']
    initial = {'site_title': base['title'], 'site_intro': base['intro'], 'registration_enabled': True, 'session_hours': 24, 'email_verification_enabled': True}
    row = SiteSettings.objects.filter(key='main').first()
    data = {**initial, **(row.data if row else {})}
    data['site_title'] = display_brand(data['site_title'])
    if data['site_title'] in ('AuditCabin', 'XyCabin'):
        data['site_title'] = initial['site_title']
    if data['site_intro'] in (
        '从看清公式的每一条引用，到让文档跟随表格更新。两个加载项，一处完整的使用与开发指南。',
        '从看清公式的每一条引用，到让文档跟随表格同步更新\n从批量处理到减负提效，自动化的漫途，刚启新章',
    ):
        data['site_intro'] = initial['site_intro']
    data['site_intro'] = display_brand(data['site_intro'])
    return data


def user_data(user):
    return {'id': user.pk, 'username': user.username, 'email': user.email,
            'is_admin': user.is_staff, 'is_superuser': user.is_superuser,
            'role': 'superadmin' if user.is_superuser else 'admin' if user.is_staff else 'user',
            'registration_status': user.registration_status,
            'registration_reviewed': bool(user.registration_reviewed_at),
            'approval_email_sent': bool(user.approval_email_sent_at),
            'active': user.is_active, 'email_verified': user.email_verified,
            'created_at': user.date_joined.isoformat(), 'last_login': user.last_login.isoformat() if user.last_login else None}


def category_data(row):
    configured = next((item for item in defaults()['categories'] if item['id'] == row.slug), None)
    if configured and AuditEvent.objects.filter(target=row.slug, action__in=('category.create', 'category.update')).exists():
        configured = None
    values = configured or {'name': row.name, 'caption': row.caption, 'icon': row.icon}
    return {'id': row.slug, 'name': values['name'], 'caption': values['caption'], 'icon': values['icon'],
            'position': row.position, 'visible': row.visible, 'protected': row.protected}


def attachment_url(filename):
    if isinstance(filename, str) and re.fullmatch(r'[A-Za-z0-9][A-Za-z0-9._-]*\.(zip|exe)', filename):
        return '/downloads/' + filename
    return ''


def resource_data(row, *, public=False):
    data = copy.deepcopy(row.data)
    upload = getattr(row, 'submission', None)
    if upload:
        data['uploaded'] = True
        data['filename'] = upload.filename
        data['download_url'] = f'/downloads/resources/{row.slug}'
    else:
        base = defaults()
        configured = next((item for item in base['products'] + base['catalog'] if item['id'] == row.slug), None)
        if configured and not AuditEvent.objects.filter(target=row.slug, action__in=('resource.create', 'resource.update')).exists():
            data.update({key: copy.deepcopy(configured[key]) for key in (
                'name', 'summary', 'tagline', 'host', 'purpose', 'features', 'feature_guides', 'guides',
                'filename', 'author', 'license', 'download_url') if key in configured})
            if row.builtin:
                data['summary'] = configured['tagline']
                if data.get('download_url') is not None:
                    data['download_url'] = base['downloads'][row.slug]['baidu']
    if row.builtin:
        for version in data.get('versions', []):
            version['summary'] = display_brand(version['summary'])
    elif not upload:
        filename = data.get('filename', '')
        local_url = attachment_url(filename)
        url = data.get('download_url', '')
        # Older resources used an empty URL to select their local attachment.
        if local_url and (url == '' or (public and url == local_url)):
            path = settings.SITE_ROOT / 'build/preview/downloads' / filename
            data['download_url'] = local_url if path.is_file() else None
    data.update(id=row.slug, category=row.category.slug)
    identify_guides(data)
    if not public:
        for guide in data['guides']:
            guide['tutorial_directory'] = tutorial_directory(data, guide['id']).as_posix()
    return {**data,
            'position': row.position, 'visible': row.visible, 'builtin': row.builtin}


def welcome_download_data(row):
    return {'id': row.pk, 'resource_slug': row.resource_slug, 'category': row.category,
            'name': row.name, 'summary': row.summary, 'download_url': row.download_url,
            'position': row.position, 'visible': row.visible}


def published_resources():
    return Resource.objects.filter(visible=True, category__visible=True).select_related('category', 'submission')


def installer_channels(product, identity):
    if product.get('download_url') is None and 'download_url' in product:
        return {}
    channels = dict(defaults()['downloads'].get(identity, {}))
    if product.get('download_url'):
        channels['baidu'] = product['download_url']
    return channels


def public_site(packages=()):
    base = defaults()
    records = [resource_data(row, public=True) for row in published_resources()]
    config = system_settings()
    products = [next((r for r in records if r['id'] == p['id']), copy.deepcopy(p)) for p in base['products']]
    downloads = {}
    for p in products:
        identity = p['id']
        channels = {key: f'/downloads/addins/{identity}/{key}' for key, value in installer_channels(p, identity).items() if value}
        if identity in packages and ('download_url' not in p or p['download_url'] is not None):
            channels['default'] = f'/downloads/addins/{identity}/default'
        downloads[identity] = channels
        p.pop('download_url', None)
    visible_slugs = {item['id'] for item in records}
    welcome_downloads = [welcome_download_data(row) for row in WelcomeDownload.objects.filter(visible=True)
                         if not row.resource_slug or row.resource_slug in visible_slugs]
    for item in welcome_downloads:
        if item['download_url']:
            item['download_url'] = f"/downloads/welcome/{item['id']}"
    catalog = [r for r in records if not r['builtin']]
    for resource in catalog:
        if resource.get('download_url'):
            resource['download_url'] = f"/downloads/resources/{resource['id']}"
    for resource in products + catalog:
        attach_tutorials(settings.SITE_ROOT, resource)
    attach_uploaded_tutorials(catalog)
    return {'site': {**base['site'], 'title': config['site_title'], 'intro': config['site_intro']},
            'categories': [category_data(c) for c in Category.objects.filter(visible=True)],
            'products': products, 'catalog': catalog,
            'downloads': downloads, 'welcome_downloads': welcome_downloads,
            'registration_enabled': config['registration_enabled'], 'email_verification_enabled': config['email_verification_enabled']}


def read_json(request):
    try:
        value = json.loads(request.body or b'{}')
    except (ValueError, UnicodeDecodeError):
        raise ValidationError('请求数据不是有效 JSON')
    if not isinstance(value, dict):
        raise ValidationError('请求必须是对象')
    return value


def text(data, key, maximum=200, required=True):
    value = data.get(key, '')
    if not isinstance(value, str) or len(value) > maximum or (required and not value.strip()):
        raise ValidationError({key: '请填写有效内容（最多 %s 字符）' % maximum})
    return value.strip()


def flag(data, key, default=True):
    value = data.get(key, default)
    if type(value) is not bool:
        raise ValidationError({key: '须为开关值'})
    return value


def position(data):
    value = data.get('position', 0)
    if type(value) is not int or not 0 <= value <= 10000:
        raise ValidationError({'position': '排序须为 0–10000 的整数'})
    return value


def valid_slug(value):
    if not re.fullmatch(r'[a-z][a-z0-9_-]{0,63}', value):
        raise ValidationError({'id': '标识须以小写字母开头，仅含小写字母、数字、下划线或连字符'})
    return value


def safe_download(value):
    if not value:
        return ''
    try:
        parsed = urlsplit(value)
    except ValueError:
        raise ValidationError({'download_url': '下载地址须为有效的 HTTPS 链接'}) from None
    if parsed.scheme != 'https' or not parsed.hostname or parsed.username is not None or parsed.password is not None or re.search(r'[\s\x00-\x1f]', value):
        raise ValidationError({'download_url': '下载地址须为不含账号密码的 HTTPS 链接'})
    return value


def validate_resource(data, instance=None):
    slug = instance.slug if instance else valid_slug(text(data, 'id', 64))
    try:
        category = Category.objects.get(slug=text(data, 'category', 48))
    except Category.DoesNotExist:
        raise ValidationError({'category': '请选择有效分类'})
    visible = flag(data, 'visible')
    original = copy.deepcopy(instance.data) if instance else {}
    for key, maximum, required in [('name', 100, True), ('version', 40, True), ('summary', 400, True),
                                   ('purpose', 4000, True), ('author', 100, False), ('license', 400, False)]:
        original[key] = text(data, key, maximum, required)
    if not getattr(instance, 'submission', None):
        filename = text(data, 'filename', 160, False)
        local_url = attachment_url(filename)
        if filename and not local_url:
            raise ValidationError({'filename': '文件名只能是单一 ZIP 或 EXE 文件名'})
        url = text(data, 'download_url', 2000, False) if data.get('download_url') is not None else ''
        if not url:
            # None explicitly pauses downloads, even for resources with existing files or defaults.
            original['download_url'] = None
        elif (not instance or not instance.builtin) and url == local_url:
            original['download_url'] = local_url
        else:
            original['download_url'] = safe_download(url)
        original['filename'] = filename
    previous = resource_data(instance, public=True)['guides'] if instance else []
    cleaned = validate_guides(data.get('guides'), previous, existing=instance is not None)
    original['guides'] = cleaned
    if instance and instance.builtin:
        # Product versions/history remain sourced from the signed add-in configuration.
        original['version'] = instance.data['version']
        original['tagline'] = original['summary']
        if category.slug != 'addins' or not visible:
            raise ValidationError('内置加载项须保留在公开的加载项分类中')
        if any(i >= len(cleaned) for i in original.get('feature_guides', [])):
            original.pop('feature_guides', None)
    return slug, category, original, visible, position(data)


def validate_guides(guides, previous, *, existing=True):
    if not isinstance(guides, list) or not 1 <= len(guides) <= 80:
        raise ValidationError({'guides': '请保留 1–80 条功能说明'})
    titles = {guide['title']: guide['id'] for guide in previous}
    cleaned, seen = [], set()
    for index, g in enumerate(guides, 1):
        if not isinstance(g, dict):
            raise ValidationError({'guides': '功能说明格式错误'})
        steps = g.get('steps')
        if not isinstance(steps, list) or not 1 <= len(steps) <= 40 or any(not isinstance(s, str) or not s.strip() or len(s) > 3000 for s in steps):
            raise ValidationError({'guides': '每项功能需要 1–40 个非空步骤'})
        title = text(g, 'title', 150)
        identity = g.get('id')
        if identity is None:
            identity = titles.get(title)
            if not identity or identity in seen:
                identity = uuid4().hex if existing else f'{index:02d}'
        if not isinstance(identity, str) or not GUIDE_ID.fullmatch(identity) or identity in seen:
            raise ValidationError({'guides': '功能的教程标识无效或重复'})
        seen.add(identity)
        cleaned.append({'id': identity, 'title': title, 'summary': text(g, 'summary', 1000),
                        'note': text(g, 'note', 6000, False), 'steps': [s.strip() for s in steps]})
    return cleaned


def throttle(request, action, maximum, seconds):
    return throttle_key(action + ':' + request.META.get('REMOTE_ADDR', ''), maximum, seconds)


def throttle_key(identity, maximum, seconds):
    key = hashlib.sha256(identity.encode()).hexdigest()
    now = timezone.now()
    with transaction.atomic():
        row, _ = Throttle.objects.select_for_update().get_or_create(key=key, defaults={'expires_at': now + timedelta(seconds=seconds)})
        if row.expires_at <= now:
            row.count = 0
            row.expires_at = now + timedelta(seconds=seconds)
        row.count += 1
        row.save()
        return row.count <= maximum


def captcha_image(code):
    image = Image.new('RGB', (180, 64), '#edf2ff')
    draw = ImageDraw.Draw(image)
    for _ in range(5):
        draw.line([(secrets.randbelow(180), secrets.randbelow(64)), (secrets.randbelow(180), secrets.randbelow(64))], fill='#bacded', width=1)
    font = ImageFont.load_default(size=34)
    for i, c in enumerate(code):
        draw.text((16 + i * 40, 12 + secrets.randbelow(7)), c, font=font, fill='#234d9d', stroke_width=1)
    for _ in range(50):
        draw.point((secrets.randbelow(180), secrets.randbelow(64)), fill='#9fb8e9')
    output = io.BytesIO()
    image.save(output, format='PNG')
    return 'data:image/png;base64,' + base64.b64encode(output.getvalue()).decode('ascii')


def issue_captcha(request, purpose):
    code = ''.join(secrets.choice('ABCDEFGHJKLMNPQRSTUVWXYZ23456789') for _ in range(4))
    token = secrets.token_urlsafe(24)
    request.session['captcha_' + purpose] = {'id': token, 'digest': salted_hmac('xycaptcha', token + code).hexdigest(), 'expires': timezone.now().timestamp() + 300}
    return {'id': token, 'image': captcha_image(code), 'expires_in': 300}


def consume_captcha(request, purpose, data):
    return check_captcha(request, purpose, data, consume=True)


def check_captcha(request, purpose, data, consume=False, email=None):
    key = 'captcha_' + purpose
    challenge = request.session.get(key)
    code = data.get('captcha', '')
    token = data.get('captcha_id', '')
    if not challenge or not isinstance(code, str) or not isinstance(token, str) or len(code) > 12 or challenge['expires'] < timezone.now().timestamp() or not constant_time_compare(token, challenge['id']) or not constant_time_compare(salted_hmac('xycaptcha', token + code.strip().upper()).hexdigest(), challenge['digest']):
        request.session.pop(key, None)
        raise ValidationError({'captcha': '图形验证码不正确或已过期，请换图后重试'})
    if email and challenge.get('email', email) != email:
        request.session.pop(key, None)
        raise ValidationError({'captcha': '邮箱已变更，请换图后重新填写图形验证码'})
    if consume:
        request.session.pop(key, None)
    elif email:
        request.session[key] = {**challenge, 'email': email}
