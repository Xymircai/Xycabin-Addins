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

from site_core import GUIDE_ID, attach_tutorials, display_version, identify_guides, release_version, tutorial_directory

from .download_policy import permitted_resources, policy_indicators, visible_rows
from .models import AuditEvent, Category, Resource, SiteSettings, Throttle, WelcomeDownload
from .release_assets import registry, release_file
from .tutorial_uploads import attach_uploaded_tutorials

NAVIGATION_KEY = 'navigation_pane'
WEB_DIRECTORY_KEY = 'web_directory'
BUILTIN_NAVIGATION_CATEGORIES = frozenset({'addins', 'skills', 'tools'})
NAVIGATION_PAGES = frozenset({'welcome', 'learning', 'upload', 'team', 'feedback', 'links', 'admin'})
NON_CATALOG_CATEGORIES = ('addins', 'learning')
GROUPABLE_CATEGORIES = frozenset({'skills', 'tools'})


def navigation_key(slug):
    return slug if slug in BUILTIN_NAVIGATION_CATEGORIES else f'category/{slug}'


def hidden_navigation():
    saved = SiteSettings.objects.filter(key=NAVIGATION_KEY).values_list('data', flat=True).first() or {}
    return [key for key in saved.get('hidden', [])
            if key in NAVIGATION_PAGES or key in BUILTIN_NAVIGATION_CATEGORIES or key.startswith('category/')]


def navigation_selection(value):
    if not isinstance(value, list) or any(not isinstance(key, str) for key in value):
        raise ValidationError('请选择有效的导航窗格标签')
    categories = {navigation_key(slug) for slug in Category.objects.values_list('slug', flat=True)}
    if not set(value) <= categories | NAVIGATION_PAGES:
        raise ValidationError('导航窗格中的标签已变化，请刷新页面后重试')
    return sorted(set(value))


def web_directory_settings():
    saved = SiteSettings.objects.filter(key=WEB_DIRECTORY_KEY).values_list('data', flat=True).first() or {}
    return {'groups': saved.get('groups', defaults()['web_directory']), 'revision': saved.get('revision', 0)}


def defaults():
    path = settings.SITE_ROOT / 'AA-Program/C3-XycabinSite_Configure.py'
    return load_defaults(path, path.stat().st_mtime_ns)


@lru_cache(maxsize=1)
def load_defaults(path, modified_at):
    from site_core import load, payload
    config = vars(load(path))
    data = payload(config, settings.SITE_ROOT)
    # The online page serves these assets by URL. Keep only catalog metadata here.
    for scene in data['background']['scenes']:
        scene.pop('audio_base64', None)
    data.pop('media', None)
    for member in data.get('team_members', []):
        member.pop('photo', None)
    return data


def display_brand(value):
    """Read older public labels using the current website name."""
    return value.replace('XyCabin', defaults()['site']['title'])


def system_settings():
    base = defaults()['site']
    initial = {'site_title': base['title'], 'site_intro': base['intro'], 'registration_enabled': True, 'session_hours': 24, 'email_verification_enabled': True}
    row = SiteSettings.objects.filter(key='main').first()
    data = {**initial, **(row.data if row else {})}
    data.pop('domain_expiry_local', None)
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
    from .authority import rights
    return {'permissions': sorted(rights(user)), 'needs_activation': bool(user.activation_due),'id': user.pk, 'username': user.username, 'email': user.email,
            'is_admin': user.is_staff, 'is_superuser': user.is_superuser,
            'role': 'superadmin' if user.is_superuser else 'admin' if user.is_staff else 'user',
            'registration_status': user.registration_status,
            'registration_reviewed': bool(user.registration_reviewed_at),
            'approval_email_sent': bool(user.approval_email_sent_at),
            'nickname': user.first_name, 'active': user.is_active, 'email_verified': user.email_verified,
            'created_at': user.date_joined.isoformat(), 'last_login': user.last_login.isoformat() if user.last_login else None}


def category_data(row):
    configured = next((item for item in defaults()['categories'] if item['id'] == row.slug), None)
    if configured and AuditEvent.objects.filter(target=row.slug, action__in=('category.create', 'category.update')).exists():
        configured = None
    values = configured or {'name': row.name, 'caption': row.caption, 'icon': row.icon}
    result = {'id': row.slug, 'name': values['name'], 'caption': values['caption'], 'icon': values['icon'],
              'position': row.position, 'visible': row.visible, 'protected': row.protected}
    if row.slug in GROUPABLE_CATEGORIES:
        result['groups'] = [resource_group_data(group) for group in row.resource_groups.all()]
    return result


def resource_group_data(group):
    return {'id': group.pk, 'name': group.name, 'position': group.position}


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
        if configured:
            actions = set(AuditEvent.objects.filter(target=row.slug, action__in=(
                'resource.create', 'resource.update', 'resource.content.update',
            )).values_list('action', flat=True).distinct())
            if not actions:
                data.update({key: copy.deepcopy(configured[key]) for key in (
                    'name', 'summary', 'tagline', 'host', 'purpose', 'features', 'feature_guides', 'guides',
                    'author', 'license') if key in configured})
                if row.builtin:
                    data['summary'] = configured['tagline']
            if 'direct_download_url' not in data and actions <= {'resource.content.update'}:
                data.update({key: configured[key] for key in ('filename', 'download_url') if key in configured})
                if row.builtin and data.get('download_url') is not None:
                    data['download_url'] = base['downloads'][row.slug]['baidu']
            if (not row.builtin and data.get('version') in (None, '', '待补充')
                    and data.get('filename') == configured.get('filename')):
                data['version'] = configured.get('version') or data.get('version', '')
    if row.builtin:
        published = data.pop('published_versions', [])
        versions = {display_version(entry['version']): entry for entry in published + data.get('versions', [])}
        # A published note for a matching version takes precedence over the built-in history.
        versions.update({display_version(entry['version']): entry for entry in published})
        data['versions'] = list(versions.values())
        for version in data.get('versions', []):
            version['summary'] = display_brand(version['summary'])
    elif not upload:
        filename = data.get('filename', '')
        local_url = attachment_url(filename)
        url = data.get('download_url', '')
        # Older resources used an empty URL to select their local attachment.
        if local_url and (url == '' or (public and url == local_url)):
            path = settings.SITE_ROOT / 'AD-Temporary Space/build/preview/downloads' / filename
            data['download_url'] = local_url if path.is_file() else None
    for key in ('version', 'direct_download_version'):
        if key in data:
            data[key] = display_version(data[key])
    for item in data.get('versions', []):
        item['version'] = display_version(item['version'])
    data.update(id=row.slug, category=row.category.slug, group=row.group_id)
    identify_guides(data)
    if not public:
        for guide in data['guides']:
            guide['tutorial_directory'] = tutorial_directory(data, guide['id']).as_posix()
    data.update(position=row.position, visible=row.visible, builtin=row.builtin)
    if not public:
        direct, baidu = manual_download_urls(data)
        data.update(direct_download_url=direct, baidu_download_url=baidu,
                    audience=row.audience, updated_at=row.updated_at.isoformat(),
                    index_number=row.library_index, owner=upload.uploader_name if upload else '',
                    size=upload.size if upload else None)
        data.update(policy_indicators(row))
    return data


def welcome_download_data(row, *, linked_indicators=None):
    direct, baidu = welcome_targets(row)
    return {'id': row.pk, 'resource_slug': row.resource_slug, 'category': row.category,
            'name': row.name, 'summary': row.summary, 'download_url': direct,
            'baidu_download_url': baidu,
            'position': row.position, 'visible': row.visible,
            **policy_indicators(row, parent_indicators=linked_indicators)}


def managed_resources():
    return Resource.active().select_related('category', 'submission')


def published_resources(user=None):
    rows = managed_resources().filter(visible=True, category__visible=True)
    return permitted_resources(rows, user)


def installer_channels(product, identity):
    if product.get('download_url') is None and 'download_url' in product:
        return {}
    channels = dict(defaults()['downloads'].get(identity, {}))
    if product.get('download_url'):
        channels['baidu'] = product['download_url']
    return channels


def is_baidu(url):
    return bool(url and urlsplit(url).hostname in {'pan.baidu.com', 'yun.baidu.com'})


def manual_download_urls(resource):
    legacy = resource.get('download_url') or ''
    cloud = resource.get('builtin') or is_baidu(legacy)
    direct = resource.get('direct_download_url', '' if cloud or resource.get('uploaded') else legacy)
    baidu = resource.get('baidu_download_url', legacy if cloud else '')
    return direct, baidu


def download_targets(resource, synced=None, embedded=False):
    direct, baidu = manual_download_urls(resource)
    if not direct and resource.get('uploaded'):
        direct = resource['download_url']
    local = attachment_url(resource.get('filename'))
    if direct and direct == local and not (settings.SITE_ROOT / 'AD-Temporary Space/build/preview/downloads' / resource['filename']).is_file():
        direct = ''
    if not direct and synced and release_file(resource['id'], synced).is_file():
        direct = 'release'
    if not direct and embedded and (resource.get('download_url') is not None or 'direct_download_url' in resource):
        direct = 'embedded'
    return direct, baidu


def checked_version(value, key='version', *, previous=''):
    if not value or value == display_version(previous):
        return value
    if version := release_version(value):
        return version
    raise ValidationError({key: '请填写三段版本号，例如 1.0.1。'})


def installer_version(value):
    return display_version(release_version(value, legacy=True))


def enabled_installer_version(resource, target, synced, packages):
    if target == 'release':
        return installer_version(synced['tag'])
    if target == 'embedded':
        return installer_version(packages[resource['id']].get('version'))
    if target:
        return installer_version(resource.get('direct_download_version'))
    return ''


def current_download_version(resource, direct, baidu, synced, packages):
    override = resource.get('attachment_version')
    if override and (direct or baidu):
        return override
    if resource['builtin']:
        return enabled_installer_version(resource, direct, synced, packages)
    return display_version(synced['tag']) if direct == 'release' else resource.get('version', '')


def welcome_targets(row):
    if is_baidu(row.download_url) and not row.baidu_download_url:
        return '', row.download_url
    return row.download_url, row.baidu_download_url


def public_site(packages=(), user=None):
    base = defaults()
    records = []
    for row in published_resources(user).select_related('library_folder'):
        indicators = policy_indicators(row)
        records.append(dict(resource_data(row, public=True), download_protected=bool(indicators['download_status']),
                            **indicators))
    config = system_settings()
    active_products = {resource['id']: resource for resource in records if resource['builtin']}
    products = [active_products[p['id']] for p in base['products'] if p['id'] in active_products]
    downloads = {}
    releases = registry()
    for resource in records:
        identity = resource['id']
        synced = releases.get(identity)
        direct, baidu = download_targets(resource, synced, identity in packages)
        root = f'/downloads/resources/{identity}'
        channels = {}
        if direct:
            channels['default'] = root
        if baidu:
            channels['baidu'] = root + '/baidu'
        if direct or baidu:
            version = current_download_version(resource, direct, baidu, synced, packages)
            if direct == 'release':
                version = version or display_version(synced['tag'])
            if version:
                resource['download_version'] = version
        downloads[identity] = channels
        resource.pop('direct_download_url', None)
        resource.pop('baidu_download_url', None)
        if resource['builtin']:
            resource.pop('download_url', None)
        else:
            resource['download_url'] = channels.get('default')
    visible_resources = {item['id']: item for item in records}
    welcome_downloads = []
    for row in visible_rows(WelcomeDownload.objects.filter(visible=True), user):
        if row.resource_slug and row.resource_slug not in visible_resources:
            continue
        item = welcome_download_data(row, linked_indicators=visible_resources.get(row.resource_slug))
        direct, baidu = welcome_targets(row)
        root = f'/downloads/welcome/{row.pk}'
        item.update(download_url=root if direct else '', baidu_download_url=root + '/baidu' if baidu else '')
        welcome_downloads.append(item)
    catalog = [r for r in records if not r['builtin']]
    for resource in products + catalog:
        attach_tutorials(settings.SITE_ROOT, resource)
    attach_uploaded_tutorials(catalog)
    return {'site': {**base['site'], 'title': config['site_title'], 'intro': config['site_intro']},
            'categories': [category_data(c) for c in Category.objects.filter(visible=True).prefetch_related('resource_groups')],
            'products': products, 'catalog': catalog,
            'downloads': downloads, 'welcome_downloads': welcome_downloads, 'navigation_hidden': hidden_navigation(),
            'web_directory': web_directory_settings()['groups'],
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
    if not (instance and instance.builtin):
        original['version'] = checked_version(original['version'], previous=instance.data.get('version') if instance else '')
    update_resource_downloads(original, data, uploaded=bool(getattr(instance, 'submission', None)),
                              builtin=bool(instance and instance.builtin))
    previous = resource_data(instance, public=True)['guides'] if instance else []
    cleaned = validate_guides(data.get('guides'), previous, existing=instance is not None)
    original['guides'] = cleaned
    if instance and instance.builtin:
        # Installer version and published notes are managed by the attachment update workflow.
        original['version'] = instance.data['version']
        original['tagline'] = original['summary']
        if category.slug != 'addins' or not visible:
            raise ValidationError('内置加载项须保留在公开的加载项分类中')
        if any(i >= len(cleaned) for i in original.get('feature_guides', [])):
            original.pop('feature_guides', None)
    return slug, category, original, visible, position(data)


def update_resource_downloads(original, data, *, uploaded, builtin):
    old_source = (original.get('filename'), original.get('direct_download_url'))
    if not uploaded and 'filename' in data:
        filename = text(data, 'filename', 160, False)
        if filename and not attachment_url(filename):
            raise ValidationError({'filename': '文件名只能是单一 ZIP 或 EXE 文件名'})
        original['filename'] = filename
    local_url = '' if uploaded else attachment_url(original.get('filename'))

    def direct_url(key):
        url = text(data, key, 2000, False) if data.get(key) is not None else ''
        if local_url and url == local_url:
            return local_url
        if url.startswith('/downloads/') and not uploaded:
            raise ValidationError({key: '站内下载地址必须与下方的下载文件名对应，例如 /downloads/tool.zip。'})
        return safe_download(url)

    if 'direct_download_url' in data:
        original['direct_download_url'] = direct_url('direct_download_url')
        if not uploaded and not builtin and not is_baidu(original.get('download_url')):
            original['download_url'] = original['direct_download_url'] or None
    elif 'download_url' in data and not uploaded:
        original['download_url'] = direct_url('download_url') or None
        original.pop('direct_download_url', None)
    if 'baidu_download_url' in data:
        original['baidu_download_url'] = safe_baidu(text(data, 'baidu_download_url', 2000, False))
    if old_source != (original.get('filename'), original.get('direct_download_url')):
        original.pop('attachment_version', None)
    if builtin:
        old_version = original.get('direct_download_version', '')
        source = (original.get('filename'), original.get('direct_download_url'))
        if old_source != source or not source[1]:
            original.pop('direct_download_version', None)
        if 'direct_download_version' in data:
            value = text(data, 'direct_download_version', 43, False)
            if value and not source[1]:
                raise ValidationError({'direct_download_version': '请同时填写直接下载地址和三段版本号，例如 1.0.1。'})
            original['direct_download_version'] = checked_version(
                value, 'direct_download_version', previous=old_version if old_source == source else '')


def safe_baidu(value):
    safe_download(value)
    if value and not is_baidu(value):
        raise ValidationError({'baidu_download_url': '请填写百度网盘的 HTTPS 分享链接。'})
    return value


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
