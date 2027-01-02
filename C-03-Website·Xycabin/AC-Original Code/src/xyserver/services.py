import base64
import copy
import hashlib
import io
import json
import os
import tempfile
from contextlib import contextmanager
from pathlib import Path
import re
import secrets
from datetime import datetime, timedelta, timezone as tz
from functools import lru_cache
from time import monotonic
from urllib.parse import urlsplit
from uuid import uuid4

from django.conf import settings
from django.core.exceptions import ValidationError
from django.db import transaction
from django.utils import timezone
from django.utils.crypto import constant_time_compare, salted_hmac
from PIL import Image, ImageDraw, ImageFont

from site_core import extend_guides, GUIDE_ID, attach_tutorials, display_version, identify_guides, release_version, tutorial_directory

from .download_policy import permitted_resources, policy_indicators, visible_rows
from .models import (AuditEvent, Category, FolderInvoicePolicy, FolderRule, LearningItem, MailSettings,
                     Resource, SiteSettings, Throttle, User, WelcomeDownload)
from .release_assets import REGISTRY_KEY, release_details, release_file
from .site_startup import BRAND_NAME, LEGACY_BRANDS, display_brand
from .tutorial_uploads import attach_uploaded_tutorials

NAVIGATION_KEY = 'navigation_pane'
WEB_DIRECTORY_KEY = 'web_directory'
PROJECT_SHORTCUTS_KEY = 'project_shortcuts'
PROJECT_MODELS_KEY = 'project_models'
PROJECT_LIMIT_KEY = 'project_attachment_mib'
BRAND_ICONS = ('axis', 'ribbon', 'prism')
BUILTIN_NAVIGATION_CATEGORIES = frozenset({'addins', 'skills', 'tools'})
NAVIGATION_PAGES = frozenset({'welcome', 'learning', 'upload', 'team', 'feedback', 'links'})
NON_CATALOG_CATEGORIES = ('addins', 'learning')


def navigation_key(slug):
    return slug if slug in BUILTIN_NAVIGATION_CATEGORIES else f'category/{slug}'


def hidden_navigation(saved=None):
    if saved is None:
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


def directory_url(value):
    """Keep meaningful query and hash routes. Canonicalize the host and default ports."""
    from django.core.validators import URLValidator
    from urllib.parse import urlunsplit
    if not re.match(r'^https?://', value, re.I):
        value = 'https://' + value
    if re.search(r'[\\\s\x00-\x1f\x7f]', value) or len(value) > 2000:
        raise ValidationError('请输入有效的 HTTP 或 HTTPS 网址')
    try:
        URLValidator(schemes=['http', 'https'])(value)
        parts = urlsplit(value)
        if parts.username is not None or not parts.hostname or parts.port == 0:
            raise ValueError
        host = parts.hostname.rstrip('.').encode('idna').decode('ascii').lower()
        if ':' in host:
            host = '[' + host + ']'
        port = parts.port
        if port and (parts.scheme, port) not in {('http', 80), ('https', 443)}:
            host += f':{port}'
        result = urlunsplit((parts.scheme, host, parts.path or '/', parts.query, parts.fragment))
        if len(result) > 2000:
            raise ValueError
        return result
    except (ValueError, ValidationError) as exc:
        raise ValidationError('请输入有效的 HTTP 或 HTTPS 网址，不含账号和密码') from exc


def directory_link(raw, *, submitted=False):
    if not isinstance(raw, dict):
        raise ValidationError('网址信息格式有误')
    item = {'url': directory_url(text(raw, 'url', 2000)), 'name': text(raw, 'name', 80),
            'description': text(raw, 'description', 160, required=submitted)}
    badge = text(raw, 'badge', 2, required=False)
    if badge:
        item['badge'] = badge
    return item


def directory_groups(groups):
    if not isinstance(groups, list) or len(groups) > 24:
        raise ValidationError('网址导航最多支持 24 个标签页')
    result, names, seen = [], set(), set()
    for raw in groups:
        if not isinstance(raw, dict) or not isinstance(raw.get('links'), list):
            raise ValidationError('请选择有效的标签页')
        name = text(raw, 'name', 60)
        if name.casefold() in names:
            raise ValidationError('标签页名称不能重复')
        names.add(name.casefold())
        links = []
        if len(seen) + len(raw['links']) > 500:
            raise ValidationError('网址导航最多支持 500 个网址')
        for entry in raw['links']:
            item = directory_link(entry)
            if item['url'] in seen:
                raise ValidationError('同一网址只能收录一次')
            seen.add(item['url'])
            links.append(item)
        result.append({'name': name, 'links': links})
    return result


AGENT_DIRECTORY_ADDITIONS = (
    {'name': 'Claude', 'description': 'Anthropic AI 对话与编程助手', 'url': 'https://claude.ai/'},
    {'name': 'Qoder', 'description': 'Agentic AI 编程平台', 'url': 'https://qoder.com/'},
)


def web_directory_settings(saved=None):
    if saved is None:
        saved = SiteSettings.objects.filter(key=WEB_DIRECTORY_KEY).values_list('data', flat=True).first() or {}
    return {'groups': saved.get('groups', defaults()['web_directory']), 'revision': saved.get('revision', 0)}


def ensure_web_directory_entries(group_name='Agent 应用', entries=AGENT_DIRECTORY_ADDITIONS):
    """Idempotently append missing links to a web_directory group without touching existing entries."""
    from django.db import connection
    with transaction.atomic():
        if connection.vendor == 'sqlite':
            SiteSettings.objects.filter(pk=-1).update(data={})
        row, _ = SiteSettings.objects.select_for_update().get_or_create(key=WEB_DIRECTORY_KEY)
        current = web_directory_settings(row.data)
        groups = copy.deepcopy(current['groups'])
        existing = {directory_url(link['url']) for group in groups for link in group.get('links', [])}
        target = next((group for group in groups if group['name'].casefold() == group_name.casefold()), None)
        if target is None:
            target = {'name': group_name, 'links': []}
            groups.append(target)
        added = []
        for raw in entries:
            item = directory_link(raw)
            if item['url'] in existing:
                continue
            existing.add(item['url'])
            target['links'].append(item)
            added.append(item['name'])
        if not added:
            return added
        # Validate limits and uniqueness without rewriting older entries or badges.
        directory_groups(groups)
        row.data = {**row.data, 'groups': groups, 'revision': current['revision'] + 1}
        row.save(update_fields=['data'])
        return added


def defaults():
    path = settings.SITE_ROOT / 'AA-Program/C3-XycabinSite_Configure.py'
    return load_defaults(path, path.stat().st_mtime_ns)


@lru_cache(maxsize=1)
def load_defaults(path, modified_at):
    from site_core import load, payload
    config = vars(load(path))
    data = payload(config, settings.SITE_ROOT)
    # A server can keep its existing configuration when the site code is upgraded.
    if data['site']['title'] in LEGACY_BRANDS:
        data['site']['title'] = BRAND_NAME
    # The online page serves these assets by URL. Keep only catalog metadata here.
    for scene in data['background']['scenes']:
        scene.pop('audio_base64', None)
    data.pop('media', None)
    for member in data.get('team_members', []):
        member.pop('photo', None)
    return data


def brand_icon(data):
    value = data.get('brand_icon')
    return value if value in BRAND_ICONS else BRAND_ICONS[0]


def system_settings(saved=None):
    base = defaults()['site']
    initial = {'site_title': base['title'], 'site_intro': base['intro'], 'registration_enabled': True, 'session_hours': 24, 'email_verification_enabled': True}
    if saved is None:
        saved = SiteSettings.objects.filter(key='main').values_list('data', flat=True).first() or {}
    data = {**initial, **saved}
    data.pop('domain_expiry_local', None)
    data['brand_icon'] = brand_icon(data)
    if data['site_title'] in (*LEGACY_BRANDS, BRAND_NAME):
        data['site_title'] = initial['site_title']
    if data['site_intro'] in (
        '从看清公式的每一条引用，到让文档跟随表格更新。两个加载项，一处完整的使用与开发指南。',
        '从看清公式的每一条引用，到让文档跟随表格同步更新\n从批量处理到减负提效，自动化的漫途，刚启新章',
    ):
        data['site_intro'] = initial['site_intro']
    data['site_intro'] = display_brand(data['site_intro'])
    return data


def avatar_key(identity):
    return f'avatar:{identity}'


def avatar_url(identity, saved=None):
    key = avatar_key(identity)
    if saved is None:
        saved = dict(SiteSettings.objects.filter(key=key).values_list('key', 'data'))
    rev = saved.get(key, {}).get('revision')
    return f'/media/avatars/{identity}/{rev}' if rev else ''


def attach_people(items):
    """Resolve stable owner IDs in bulk. Never infer a user from a system label."""
    from .models import User
    ids = {item.get('owner_id') for item in items} - {None}
    if not ids:
        return
    profiles = User.objects.filter(pk__in=ids, removed_at__isnull=True).values_list('pk', 'first_name', 'username')
    saved = dict(SiteSettings.objects.filter(key__in=[avatar_key(pk) for pk in ids]).values_list('key', 'data'))
    people = {pk: {'id': pk, 'name': nickname or username, 'avatar': avatar_url(pk, saved)}
              for pk, nickname, username in profiles}
    for item in items:
        person = people.get(item.get('owner_id'))
        if person:
            item['person'] = person
            if 'owner' in item:
                item['owner'] = person['name']


def personal_data(user, saved=None):
    return {**user_data(user), 'avatar': avatar_url(user.pk, saved),
            'can_use_projects': user.can_use_projects}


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


CATEGORY_EDITS = frozenset(('category.create', 'category.update'))
RESOURCE_EDITS = frozenset(('resource.create', 'resource.update', 'resource.content.update'))


def catalog_edits(base):
    # Only configured entries use the fallback. A category and resource may share a slug.
    targets = {item['id'] for group in ('categories', 'products', 'catalog') for item in base[group]}
    rows = AuditEvent.objects.filter(target__in=targets, action__in=CATEGORY_EDITS | RESOURCE_EDITS)
    result = {}
    for slug, action in rows.values_list('target', 'action').distinct():
        result.setdefault(slug, set()).add(action)
    return result


def category_data(row, *, edits=None):
    configured = next((item for item in defaults()['categories'] if item['id'] == row.slug), None)
    if configured:
        edited = (AuditEvent.objects.filter(target=row.slug, action__in=CATEGORY_EDITS).exists()
                  if edits is None else not CATEGORY_EDITS.isdisjoint(edits.get(row.slug, ())))
        if edited:
            configured = None
    values = configured or {'name': row.name, 'caption': row.caption, 'icon': row.icon}
    result = {'id': row.slug, 'name': values['name'], 'caption': values['caption'], 'icon': values['icon'],
              'position': row.position, 'visible': row.visible, 'protected': row.protected}
    result['show_in_nav'] = row.slug in BUILTIN_NAVIGATION_CATEGORIES or row.show_in_nav
    return result


def attachment_url(filename):
    if isinstance(filename, str) and re.fullmatch(r'[A-Za-z0-9][A-Za-z0-9._-]*\.(zip|exe)', filename):
        return '/downloads/' + filename
    return ''


def resource_data(row, *, public=False, edits=None):
    data = copy.deepcopy(row.data)
    data.pop('tutorial_order', None)
    upload = getattr(row, 'submission', None)
    if upload:
        data['uploaded'] = True
        data['filename'] = upload.filename
        data['download_url'] = f'/downloads/resources/{row.slug}'
    else:
        base = defaults()
        configured = next((item for item in base['products'] + base['catalog'] if item['id'] == row.slug), None)
        if configured:
            if edits is None:
                actions = set(AuditEvent.objects.filter(target=row.slug, action__in=RESOURCE_EDITS)
                              .values_list('action', flat=True).distinct())
            else:
                actions = RESOURCE_EDITS.intersection(edits.get(row.slug, ()))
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
    data.update(id=row.slug, category=row.category.slug)
    identify_guides(data)
    if row.builtin and not data.pop('case_catalog_edited',False):
        extend_guides(data)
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
    if not direct and embedded and not resource.get("attachment_disabled") and (resource.get('download_url') is not None or 'direct_download_url' in resource):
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


@lru_cache(maxsize=2048)
def _static_tutorials(root, slug, category, identity, epoch):
    # Only immutable public metadata. Never cache a request, ORM object or grant.
    guide = {'id': identity, 'title': ''}
    attach_tutorials(root, {'id': slug, 'category': category, 'guides': [guide]})
    return tuple((item['kind'], item['src']) for item in guide.get('tutorials', ()))


def attach_catalog_tutorials(resource):
    # Out-of-band AB-Resource updates become visible within 30s. The file route
    # always checks current access and the live filesystem independently.
    epoch = int(monotonic() // 30)
    for guide in resource['guides']:
        items = _static_tutorials(settings.SITE_ROOT, resource['id'], resource['category'], guide['id'], epoch)
        if items:
            guide['tutorials'] = [{'kind': kind, 'src': url, 'alt': guide['title']} for kind, url in items]


def catalog_settings(*extra):
    keys = ('main', NAVIGATION_KEY, WEB_DIRECTORY_KEY, REGISTRY_KEY, *extra)
    rows = SiteSettings.objects.filter(key__in=keys).values_list('key', 'data')
    return {key: value or {} for key, value in rows}


def public_site(packages=(), user=None, *, saved=None):
    base = defaults()
    edits = catalog_edits(base)
    if saved is None:
        saved = catalog_settings()
    records = []
    for row in published_resources(user).select_related('library_folder'):
        indicators = policy_indicators(row)
        records.append(dict(resource_data(row, public=True, edits=edits), download_protected=bool(indicators['download_status']),
                            **indicators))
    config = system_settings(saved.get('main', {}))
    active_products = {resource['id']: resource for resource in records if resource['builtin']}
    products = [active_products[p['id']] for p in base['products'] if p['id'] in active_products]
    downloads = {}
    releases = saved.get(REGISTRY_KEY, {})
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
        if direct == 'release':
            resource['download_versions'] = [
                dict(item, url=root + '/versions/' + item['id'])
                for item in release_details(identity, synced, resource) if item['available']]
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
        attach_catalog_tutorials(resource)
    attach_uploaded_tutorials(products + catalog)
    return {'site': {**base['site'], 'title': config['site_title'], 'intro': config['site_intro'],
                     'brand_icon': config['brand_icon']},
            'categories': [category_data(c, edits=edits) for c in Category.objects.filter(visible=True)],
            'products': products, 'catalog': catalog,
            'downloads': downloads, 'welcome_downloads': welcome_downloads, 'navigation_hidden': hidden_navigation(saved.get(NAVIGATION_KEY, {})),
            'web_directory': web_directory_settings(saved.get(WEB_DIRECTORY_KEY, {}))['groups'],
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
    examples = {g['id']:g['example'] for g in previous if g.get('example')}
    for g in cleaned:
        if g['id'] in examples:
            g['example'] = examples[g['id']]
    if instance and instance.builtin:
        original['case_catalog_edited'] = True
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


# Configuration snapshots are server-signed JSON, never model dumps or file archives.
CONFIG_MODULES = {
    'site': '网站资料', 'login': '注册与登录', 'mail': '发信邮箱', 'formats': '投稿与附件',
    'navigation': '侧栏显示', 'web_directory': '网址导航', 'welcome': '主页推荐下载',
    'catalog': '分类与资源配置', 'folder_rules': '文件夹命名规则与策略', 'music': '音乐盒配置',
    'retention': '回收站保留期限', 'grant_templates': '管理员权限模板', 'invoice_settings': '发票策略与 OCR 配置',
}
_BACKUP_NAMES = {
    'auto': r'auto-[0-9]{8}-[0-9]{6}\.json',
    'manual': r'manual-[0-9]{8}-[0-9]{6}-[a-f0-9]{8}\.json',
    'pre-restore': r'pre-restore-latest\.json',
}
_BEIJING = tz(timedelta(hours=8))
_MAX_UPLOAD = 2 * 1024 * 1024
_MAIL_FIELDS = 'from_email from_name smtp_host smtp_port smtp_security smtp_username auth_code_encrypted'
_OCR_SECRETS = 'ak_encrypted sk_encrypted verify_ak_encrypted verify_sk_encrypted ak_hint verify_ak_hint'.split()
_POLICY = 'audience download_password'
_RESOURCE_FIELDS = ('name summary tagline host purpose features feature_guides guides author license '
                    'case_catalog_edited tutorial_order filename download_url direct_download_url '
                    'direct_download_version baidu_download_url version').split()


def config_backup_root():
    configured = os.environ.get('XYCABIN_CONFIG_BACKUP_DIR')
    if configured:
        return Path(configured)
    if settings.PRODUCTION:
        return Path('/var/backups/auditcabin-config')
    return settings.RUNTIME_ROOT / 'config-backups'


def _private_dir(path, create):
    if create:
        path.mkdir(mode=0o700, exist_ok=True)
    if (not path.is_absolute() or path.resolve() != path or path.is_symlink() or not path.is_dir()
            or not os.access(path, os.R_OK | os.W_OK | os.X_OK)
            or (os.name == 'posix' and (path.stat().st_uid != os.geteuid() or path.stat().st_mode & 0o077))):
        raise ValidationError('备份目录不可用，请检查路径、所有者和 0700 权限。')


@contextmanager
def _backup_store():
    root = config_backup_root()
    try:
        if not root.is_absolute() or root.resolve() != root:
            raise ValidationError('备份目录须使用绝对路径，不能使用符号链接。')
        _private_dir(root, not settings.PRODUCTION)
        lock = root / '.lock'
        if lock.is_symlink():
            raise ValidationError('备份锁路径无效')
        with os.fdopen(os.open(lock, os.O_CREAT | os.O_RDWR | getattr(os, 'O_NOFOLLOW', 0), 0o600), 'r+b') as f:
            if os.name == 'nt':
                import msvcrt
                msvcrt.locking(f.fileno(), msvcrt.LK_LOCK, 1)
            else:
                import fcntl
                fcntl.flock(f, fcntl.LOCK_EX)
            for area in _BACKUP_NAMES:
                _private_dir(root / area, True)
            yield root
    except OSError as exc:
        raise ValidationError('备份读写失败，请检查目录权限、磁盘空间及文件是否存在。') from exc


def _backup_path(root, area, name):
    if (not isinstance(area, str) or area not in _BACKUP_NAMES or not isinstance(name, str)
            or not re.fullmatch(_BACKUP_NAMES[area], name)):
        raise ValidationError('无效的备份文件名')
    path = root / area / name
    if path.is_symlink():
        raise ValidationError('不允许符号链接')
    return path


def _encoded(value):
    return json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(',', ':'), allow_nan=False).encode('utf-8')


def _seal(body):
    digest = hashlib.sha256(_encoded(body)).hexdigest()
    signature = salted_hmac('xycabin.config.v1', digest, algorithm='sha256').hexdigest()
    return {**body, 'sha256': digest, 'signature': signature}


def _make_snapshot(modules, note='', now=None):
    return _seal(dict(schema_version=1, created_at=(now or timezone.now()).astimezone(_BEIJING).isoformat(),
                      note=note, secrets_redacted=False, modules=modules))


def _write_snapshot(path, snapshot):
    _atomic_backup(path, _encoded(snapshot))


def _atomic_backup(path, raw):
    temp = None
    try:
        with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as stream:
            temp = Path(stream.name)
            stream.write(raw)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temp, path)
        if os.name == 'posix':
            fd = os.open(path.parent, os.O_RDONLY | os.O_DIRECTORY)
            try:
                os.fsync(fd)
            finally:
                os.close(fd)
    finally:
        if temp:
            temp.unlink(missing_ok=True)


def _auto_files(root):
    files = {}
    for path in (root / 'auto').iterdir():
        if re.fullmatch(_BACKUP_NAMES['auto'], path.name):
            try:
                day = datetime.strptime(path.stem, 'auto-%Y%m%d-%H%M%S').date()
            except ValueError:
                continue
            if path.is_symlink() or not path.is_file() or day in files:
                raise ValidationError('自动备份目录中存在异常或重复文件，请先检查。')
            files[day] = path
    return files


def prune_auto_backups(files, today):
    recent = today - timedelta(days=6)
    nodes = sorted((d for d in files if d < recent and d.day in (1, 15)), reverse=True)[:2]
    for day, path in files.items():
        if day < recent and day not in nodes:
            path.unlink()


def run_scheduled_config_backup(now=None):
    now = now or timezone.now()
    now = now.replace(tzinfo=_BEIJING) if now.tzinfo is None else now.astimezone(_BEIJING)
    today = now.date()
    with _backup_store() as root:
        files = _auto_files(root)
        if any(day > today for day in files):
            raise ValidationError('存在未来日期的备份，请核对系统时间。')
        if today not in files:
            path = root / 'auto' / now.strftime('auto-%Y%m%d-%H%M%S.json')
            with transaction.atomic():
                snapshot = _make_snapshot(_capture_config(), now=now)
            _validate_config(snapshot['modules'])
            _write_snapshot(path, snapshot)
            files[today] = path
        else:
            _parse_snapshot(files[today].read_bytes())
        prune_auto_backups(files, today)
        return files[today].name


def _pick(row, names):
    return {key: getattr(row, key) for key in names.split()}


def _with_policy(row, names):
    users = sorted((user.username, user.pk) for user in row.permitted_users.all())
    return {**_pick(row, names + ' ' + _POLICY), 'permitted_usernames': [name for name, pk in users],
            'permitted_ids': [pk for name, pk in users]}


def _capture_config():
    from . import invoice_ocr, music_library, project_files, project_graph, recycle, submissions
    keys = ['main', submissions.POLICY_KEY, NAVIGATION_KEY, WEB_DIRECTORY_KEY, PROJECT_SHORTCUTS_KEY, PROJECT_MODELS_KEY, PROJECT_LIMIT_KEY, 'account_retention',
            recycle.POLICY_KEY, 'grant_templates', music_library.KEY, 'invoice_budget', invoice_ocr.BAIDU_SETTINGS_KEY]
    saved = dict(SiteSettings.objects.filter(key__in=keys).values_list('key', 'data'))
    main = system_settings(saved.get('main', {}))
    mail = MailSettings.objects.filter(key='main').first() or MailSettings()
    categories = {str(c.pk): _pick(c, 'slug name caption icon position visible protected show_in_nav') for c in Category.objects.all()}
    resources = {}
    for row in Resource.active().prefetch_related('permitted_users'):
        data = {k: row.data[k] for k in _RESOURCE_FIELDS if k in row.data and not (row.builtin and k == 'version')}
        item = _with_policy(row, 'slug category_id library_index position visible builtin')
        resources[str(row.pk)] = dict(item, data=data, library_folder_id=str(row.library_folder_id or ''))
    welcome = {str(w.pk): _with_policy(w, 'resource_slug category name summary download_url baidu_download_url position visible')
               for w in WelcomeDownload.objects.prefetch_related('permitted_users')}
    rules = {str(r.pk): _pick(r, 'name description separator allowed_extensions fields') for r in FolderRule.objects.all()}
    folders = {}
    for folder in LearningItem.active().filter(kind='folder').prefetch_related('permitted_users'):
        folders[str(folder.pk)] = dict(_with_policy(folder, 'rule_mode'), folder_rule_id=str(folder.folder_rule_id or ''))
    policies = {}
    for p in FolderInvoicePolicy.objects.filter(folder__kind='folder', folder__trashed_at__isnull=True):
        # The legacy linked-folder scope has been retired (see invoice_policy.option).
        options = {k: v for k, v in p.options.items() if k != 'related'}
        if 'scope' in options and options['scope'] not in ('folder', 'site'):
            options['scope'] = 'folder'
        policies[str(p.folder_id)] = dict(options=options, grants=p.grants)
    music = saved.get(music_library.KEY, {})
    audio = music_library.audio_defaults(music)
    ocr = saved.get(invoice_ocr.BAIDU_SETTINGS_KEY, {})
    site = {k: main[k] for k in ('site_title', 'site_intro', 'brand_icon')}
    # Only the site-wide bindings belong in this archive. Maps and their contents are private.
    site[PROJECT_SHORTCUTS_KEY] = project_graph.shortcuts(saved.get(PROJECT_SHORTCUTS_KEY, project_graph.DEFAULT_SHORTCUTS))
    site[PROJECT_LIMIT_KEY] = saved.get(PROJECT_LIMIT_KEY, project_files.DEFAULT_MIB)
    site[PROJECT_MODELS_KEY] = saved.get(PROJECT_MODELS_KEY, project_graph.PRESETS)
    return {
        'site': site,
        'login': {k: main[k] for k in ('registration_enabled', 'email_verification_enabled', 'session_hours')},
        'mail': _pick(mail, _MAIL_FIELDS),
        'formats': submissions.submission_formats(),
        'navigation': {'hidden': hidden_navigation(saved.get(NAVIGATION_KEY, {}))},
        'web_directory': {'groups': web_directory_settings(saved.get(WEB_DIRECTORY_KEY, {}))['groups']},
        'welcome': welcome,
        'catalog': dict(categories=categories, resources=resources),
        'folder_rules': dict(rules=rules, folders=folders),
        'music': dict(defaults={k: audio[k] for k in ('background_volume', 'effects_volume', 'mode', 'autoplay')},
                      tracks=music.get('tracks', {}), removed=music.get('removed', [])),
        'retention': dict(accounts=saved.get('account_retention', {}).get('days', 30),
                          resources=saved.get(recycle.POLICY_KEY, {}).get('days', recycle.DEFAULT_DAYS)),
        'grant_templates': saved.get('grant_templates', {}),
        'invoice_settings': dict(budget=saved.get('invoice_budget', {}),
                                 ocr={k: ocr[k] for k in ['ocr_engine', 'separate_verify', *_OCR_SECRETS] if k in ocr},
                                 folders=policies),
    }



def _check_config(valid):
    if not valid:
        raise ValidationError('备份格式、字段或版本不符合要求。请使用本站下载的原始 JSON 文件。')


def _shape(data, fields, optional=()):
    _check_config(type(data) is dict and set(data) <= fields.keys() and fields.keys() - data.keys() <= set(optional))
    for key, value in data.items():
        allowed = fields[key]
        _check_config(type(value) in (allowed if isinstance(allowed, tuple) else (allowed,)))


def _validate_config(m):
    from . import authority, invoice_policy, music_library, project_files, project_graph, submissions
    _shape(m, dict.fromkeys(CONFIG_MODULES, dict))
    _shape(m['site'], dict(site_title=str, site_intro=str, brand_icon=str, project_shortcuts=dict, project_models=dict,
                           project_attachment_mib=int),
           ['brand_icon', PROJECT_SHORTCUTS_KEY, PROJECT_MODELS_KEY, PROJECT_LIMIT_KEY])
    if 'brand_icon' in m['site']:
        _check_config(m['site']['brand_icon'] in BRAND_ICONS)
    if PROJECT_SHORTCUTS_KEY in m['site']:
        project_graph.shortcuts(m['site'][PROJECT_SHORTCUTS_KEY])
    if PROJECT_LIMIT_KEY in m['site']:
        project_files.validate_limit(m['site'][PROJECT_LIMIT_KEY])
    if PROJECT_MODELS_KEY in m['site']:
        project_graph.presets(m['site'][PROJECT_MODELS_KEY])
    _shape(m['login'], dict(registration_enabled=bool, email_verification_enabled=bool, session_hours=int))
    _check_config(1 <= m['login']['session_hours'] <= 720)
    _shape(m['mail'], {**dict.fromkeys(_MAIL_FIELDS.split(), str), 'smtp_port': int}, ['auth_code_encrypted'])
    _check_config(1 <= m['mail']['smtp_port'] <= 65535 and m['mail']['smtp_security'] in ('ssl', 'starttls'))
    submissions.validate_submission_formats(m['formats'])
    _shape(m['navigation'], dict(hidden=list))
    _check_config(all(type(key) is str for key in m['navigation']['hidden']))
    _shape(m['web_directory'], dict(groups=list))
    directory_groups(m['web_directory']['groups'])
    _shape(m['retention'], dict(accounts=int, resources=int))
    _check_config(1 <= m['retention']['accounts'] <= 3650 and 1 <= m['retention']['resources'] <= 365)
    for keys in m['grant_templates'].values():
        authority.checked(keys)
    music = m['music']
    _shape(music, dict(defaults=dict, tracks=dict, removed=list))
    _shape(music['defaults'], dict(background_volume=int, effects_volume=int, mode=str, autoplay=bool))
    _check_config(music['defaults']['mode'] in music_library.PLAY_MODES and
                  all(0 <= music['defaults'][k] <= 100 for k in ('background_volume', 'effects_volume')))
    for key, track in music['tracks'].items():
        _shape(track, dict(id=str, name=str, description=str, enabled=bool, builtin=bool,
                           position=int, filename=str, file_key=str), ['file_key', 'filename'])
        _check_config(track['id'] == key and ('file_key' not in track or re.fullmatch('[a-f0-9]{32}', track['file_key'])))
    _check_config(all(type(key) is str for key in music['removed']))
    policy = dict(audience=str, download_password=str, permitted_usernames=list, permitted_ids=list)

    def check_policy(row, **fields):
        _shape(row, {**policy, **fields}, ['download_password'])
        _check_config(row['audience'] in ('all', 'admin', 'selected') and
                      len(row['permitted_usernames']) == len(row['permitted_ids']) and
                      all(type(x) is str for x in row['permitted_usernames']) and
                      all(type(x) is int for x in row['permitted_ids']))

    for row in m['welcome'].values():
        check_policy(row, resource_slug=str, category=str, name=str, summary=str, download_url=str,
                     baidu_download_url=str, position=int, visible=bool)
    catalog = m['catalog']
    _shape(catalog, dict(categories=dict, resources=dict))
    for row in catalog['categories'].values():
        _shape(row, dict(slug=str, name=str, caption=str, icon=str, position=int, visible=bool, protected=bool, show_in_nav=bool))
    field_types = dict.fromkeys(_RESOURCE_FIELDS, str)
    field_types.update(features=list, feature_guides=list, guides=list, case_catalog_edited=bool,
                       tutorial_order=dict, download_url=(str, type(None)), version=(str, type(None)))
    for row in catalog['resources'].values():
        check_policy(row, slug=str, category_id=int, library_index=str,
                     position=int, visible=bool, builtin=bool, data=dict, library_folder_id=str)
        _shape(row['data'], field_types, _RESOURCE_FIELDS)
    rules = m['folder_rules']
    _shape(rules, dict(rules=dict, folders=dict))
    for row in rules['rules'].values():
        _shape(row, dict(name=str, description=str, separator=str, allowed_extensions=list, fields=list))
    for row in rules['folders'].values():
        check_policy(row, rule_mode=str, folder_rule_id=str)
        _check_config(row['rule_mode'] in LearningItem.RuleMode.values)
    invoices = m['invoice_settings']
    _shape(invoices, dict(ocr=dict, budget=dict, folders=dict))
    ocr = dict(ocr_engine=str, separate_verify=bool, **dict.fromkeys(_OCR_SECRETS, str))
    _shape(invoices['ocr'], ocr, ocr)
    budget = dict(daily=int, budget=int, ocrPrice=str, verifyPrice=str)
    _shape(invoices['budget'], budget, budget)
    options = {k: type(v) for k, v in invoice_policy.DEFAULT.items()}
    for row in invoices['folders'].values():
        _shape(row, dict(options=dict, grants=dict))
        _shape(row['options'], options, options)
        for key, flags in row['grants'].items():
            if key == 'publication':
                _check_config(flags in ('inherit', 'direct', 'manual'))
            else:
                _check_config(key.isdecimal())
                _shape(flags, dict.fromkeys(authority.INVOICE_CAPS, bool), authority.INVOICE_CAPS)


def _parse_snapshot(raw):
    try:
        doc = json.loads(raw.decode('utf-8'))
        _shape(doc, dict(schema_version=int, created_at=str, note=str, secrets_redacted=bool,
                         modules=dict, sha256=str, signature=str))
        digest, signature = doc.pop('sha256'), doc.pop('signature')
        checked = _seal(doc)
        if not (constant_time_compare(digest, checked['sha256']) and
                constant_time_compare(signature, checked['signature'])):
            raise ValidationError('备份校验失败，文件已修改或本站密钥不匹配。')
        _check_config(doc['schema_version'] == 1)
        # Normalize legacy v1 only after authenticating the original bytes.
        catalog = doc['modules']['catalog']
        _check_config(type(catalog) is dict)
        catalog.pop('groups', None)
        catalog.pop('resource_groups', None)
        for row in catalog['categories'].values():
            row.setdefault('show_in_nav', False)
        for row in catalog['resources'].values():
            row.pop('group_id', None)
        _validate_config(doc['modules'])
        if doc['secrets_redacted']:
            for row, fields in _credential_rows(doc['modules']):
                _check_config(not set(fields).intersection(row))
        return _seal(doc)
    except (ValueError, TypeError, KeyError, AttributeError, RecursionError, OverflowError) as exc:
        raise ValidationError('备份内容无效，请选择本站导出的 UTF-8 JSON 文件。') from exc


def _credential_rows(m):
    yield m['mail'], ['auth_code_encrypted']
    yield m['invoice_settings']['ocr'], _OCR_SECRETS
    for rows in (m['welcome'], m['catalog']['resources'], m['folder_rules']['folders']):
        for row in rows.values():
            yield row, ['download_password']


def _redacted(doc):
    modules = copy.deepcopy(doc['modules'])
    for row, fields in _credential_rows(modules):
        for field in fields:
            row.pop(field, None)
    return _seal(dict(schema_version=1, created_at=doc['created_at'], note=doc['note'],
                      secrets_redacted=True, modules=modules))


def list_config_backups():
    result = dict(path=str(config_backup_root()), modules=CONFIG_MODULES, auto=[], manual=[], pre_restore=[])
    try:
        with _backup_store() as root:
            today = timezone.now().astimezone(_BEIJING).date()
            for area, pattern in _BACKUP_NAMES.items():
                rows = result[area.replace('-', '_')]
                for path in (root / area).iterdir():
                    if not re.fullmatch(pattern, path.name) or path.is_symlink() or not path.is_file():
                        continue
                    try:
                        doc = _parse_snapshot(path.read_bytes())
                        stamp = doc['created_at']
                        day = datetime.fromisoformat(stamp).date()
                        label = ''
                        if area == 'auto':
                            daily = day >= today - timedelta(days=6)
                            label = '最近 7 天日备' if daily else '历史日备'
                            if day.day in (1, 15):
                                label = ('日备 · ' if daily else '') + f'半月节点（{day.day} 日）'
                        rows.append(dict(filename=path.name, created_at=stamp, size=path.stat().st_size,
                                         label=label, note=doc['note']))
                    except (ValidationError, ValueError):
                        rows.append(dict(filename=path.name, created_at='', invalid=True))
                rows.sort(key=lambda row: row['created_at'], reverse=True)
        return dict(result, status='ready')
    except ValidationError as exc:
        return dict(result, status='unwritable' if config_backup_root().exists() else 'unconfigured',
                    message=exc.messages[0])


def manual_config_backup(actor, note):
    with _backup_store() as root:
        now = timezone.now().astimezone(_BEIJING)
        name = now.strftime('manual-%Y%m%d-%H%M%S-') + secrets.token_hex(4) + '.json'
        with transaction.atomic():
            doc = _make_snapshot(_capture_config(), note, now)
            _validate_config(doc['modules'])
            _write_snapshot(root / 'manual' / name, doc)
            AuditEvent.objects.create(actor=actor, action='config_backup.create', target=name)
        return name


def delete_config_backup(actor, area, name):
    if area != 'manual':
        raise ValidationError('只允许删除手动备份。')
    with _backup_store() as root:
        _backup_path(root, area, name).unlink()
        AuditEvent.objects.create(actor=actor, action='config_backup.delete', target=name)


def download_config_backup(actor, area, name, mode):
    with _backup_store() as root:
        doc = _parse_snapshot(_backup_path(root, area, name).read_bytes())
        if mode == 'full':
            AuditEvent.objects.create(actor=actor, action='config_backup.download_full', target=name)
        elif mode == 'redacted':
            doc = _redacted(doc)
        else:
            raise ValidationError('下载模式无效。')
        return _encoded(doc)



def _prepare_config(target, current, selected):
    """Resolve live references once for both preview and apply. Never recreate business objects."""
    from .music_library import music_path
    from .submissions import ATTACHMENT_LIMIT
    if 'site' in selected:
        # Preserve current settings when restoring snapshots that predate these features.
        for field in ('brand_icon', PROJECT_SHORTCUTS_KEY, PROJECT_LIMIT_KEY):
            target['site'].setdefault(field, current['site'][field])
        from . import project_graph
        site = target['site']
        site[PROJECT_SHORTCUTS_KEY] = project_graph.shortcuts(site[PROJECT_SHORTCUTS_KEY])
        site.setdefault(PROJECT_MODELS_KEY, project_graph.PRESETS)
    if 'formats' in selected:
        # Older signed snapshots predate the separate companion file limit.
        target['formats'].setdefault(ATTACHMENT_LIMIT, current['formats'][ATTACHMENT_LIMIT])
    skipped = []
    users = {name: pk for name, pk in User.objects.filter(removed_at__isnull=True).values_list('username', 'pk')}
    staff = {str(pk) for pk in User.objects.filter(is_staff=True, removed_at__isnull=True).values_list('pk', flat=True)}
    folders = current['folder_rules']['folders']

    def resolve_policy(row, existing):
        row.setdefault('download_password', existing.get('download_password', ''))
        active = []
        for name, pk in zip(row['permitted_usernames'], row['permitted_ids']):
            if users.get(name) == pk:
                active.append((name, pk))
            else:
                skipped.append(f'授权账号已移除或更名：{name}')
        row['permitted_usernames'] = [name for name, pk in active]
        row['permitted_ids'] = [pk for name, pk in active]

    if 'mail' in selected:
        mail, live = target['mail'], current['mail']
        if 'auth_code_encrypted' not in mail and live['auth_code_encrypted']:
            # Do not send a retained credential to a different SMTP endpoint.
            keys = ('smtp_host', 'smtp_username', 'smtp_port', 'smtp_security')
            if any(mail[k] != live[k] for k in keys):
                skipped.append('发信服务器或账号不同，已保留当前发信邮箱设置和授权码。')
                target['mail'] = live
        mail.setdefault('auth_code_encrypted', live['auth_code_encrypted'])
    if 'music' in selected:
        tracks = target['music']['tracks']
        live = current['music']['tracks']
        for key, track in list(tracks.items()):
            if track.get('file_key') and not music_path(track['file_key']).is_file():
                skipped.append('缺少音频文件：' + track['name'])
                del tracks[key]
                if key in live:
                    tracks[key] = live[key]
        for key, track in live.items():
            if not track['builtin']:
                tracks.setdefault(key, track)
    if 'catalog' in selected:
        catalog, live = target['catalog'], current['catalog']
        for key, row in list(catalog['categories'].items()):
            if key not in live['categories'] and any(c['slug'] == row['slug'] for c in live['categories'].values()):
                skipped.append('分类标识已重新使用：' + row['slug'])
                del catalog['categories'][key]
        for key, row in list(catalog['resources'].items()):
            existing = live['resources'].get(key)
            if (not existing or existing['slug'] != row['slug'] or
                    str(row['category_id']) not in catalog['categories']):
                skipped.append('资源已移除或分类缺失：' + row['slug'])
                del catalog['resources'][key]
                continue
            if row['library_folder_id'] and row['library_folder_id'] not in folders:
                skipped.append('资源关联文件夹已移除：' + row['slug'])
                row['library_folder_id'] = ''
            resolve_policy(row, existing)
        for section in catalog:
            catalog[section] = {**live[section], **catalog[section]}
    if 'welcome' in selected:
        available = {v['slug'] for v in current['catalog']['resources'].values()}
        for key, row in list(target['welcome'].items()):
            existing = current['welcome'].get(key)
            if not existing and 'download_password' not in row:
                skipped.append('推荐下载已删除，脱敏件无法确认原密码保护：' + (row['name'] or row['resource_slug']))
                del target['welcome'][key]
            elif row['resource_slug'] and row['resource_slug'] not in available:
                skipped.append('推荐资源已移除：' + row['resource_slug'])
                del target['welcome'][key]
                if existing:
                    target['welcome'][key] = existing
            else:
                resolve_policy(row, existing or {})
    if 'folder_rules' in selected:
        rules = target['folder_rules']
        rules['rules'] = {**current['folder_rules']['rules'], **rules['rules']}
        for key, row in list(rules['folders'].items()):
            if key not in folders:
                skipped.append('规则文件夹已移除：' + key)
                del rules['folders'][key]
                continue
            resolve_policy(row, folders[key])
            if row['folder_rule_id'] and row['folder_rule_id'] not in rules['rules']:
                skipped.append('缺少命名规则：' + key)
                rules['folders'][key] = folders[key]
        rules['folders'] = {**folders, **rules['folders']}
    if 'invoice_settings' in selected:
        invoice, live = target['invoice_settings'], current['invoice_settings']
        for key in _OCR_SECRETS:
            if key in live['ocr']:
                invoice['ocr'].setdefault(key, live['ocr'][key])
        for key, policy in list(invoice['folders'].items()):
            if key not in folders:
                skipped.append('发票文件夹已移除：' + key)
                del invoice['folders'][key]
                continue
            for uid in list(policy['grants']):
                if uid != 'publication' and uid not in staff:
                    skipped.append('发票授权管理员已移除：' + uid)
                    del policy['grants'][uid]
        invoice['folders'] = {**live['folders'], **invoice['folders']}
    return list(dict.fromkeys(skipped))


def _save_setting(key, value):
    SiteSettings.objects.update_or_create(key=key, defaults={'data': value})


def _save_policy(model, pk, row, extra=None):
    values = {k: v for k, v in row.items() if k not in ('permitted_usernames', 'permitted_ids')}
    if extra:
        values.update(extra)
    item, _ = model.objects.update_or_create(pk=pk, defaults=values)
    item.permitted_users.set(row['permitted_ids'])


def _changed_rows(target, live):
    for key, row in target.items():
        if row != live.get(key):
            yield key, row


def _restore_catalog(catalog, live, actor):
    for key, row in _changed_rows(catalog['categories'], live['categories']):
        Category.objects.update_or_create(pk=key, defaults=row)
        AuditEvent.objects.create(actor=actor, action='category.update', target=row['slug'])
    for key, row in _changed_rows(catalog['resources'], live['resources']):
        item = Resource.active().select_for_update().get(pk=key)
        # The release registry, published versions and attachment state belong to the live site.
        data = {k: v for k, v in item.data.items() if k not in _RESOURCE_FIELDS or (item.builtin and k == 'version')}
        data.update(row['data'])
        _save_policy(Resource, key, row, dict(data=data, library_folder_id=row['library_folder_id'] or None))
        if row['data'] != live['resources'][key]['data']:
            AuditEvent.objects.create(actor=actor, action='resource.update', target=row['slug'])


def _apply_config(target, live, selected, actor):
    from . import invoice_ocr, music_library, recycle, submissions
    changed = {k for k in selected if target[k] != live[k]}
    main_fields = {k: v for module in changed & {'site', 'login'} for k, v in target[module].items()
                   if k not in (PROJECT_SHORTCUTS_KEY, PROJECT_MODELS_KEY, PROJECT_LIMIT_KEY) and v != live[module][k]}
    if main_fields:
        main, _ = SiteSettings.objects.select_for_update().get_or_create(key='main')
        main.data.update(main_fields)
        main.save(update_fields=['data'])
    for field in (PROJECT_SHORTCUTS_KEY, PROJECT_MODELS_KEY, PROJECT_LIMIT_KEY):
        if 'site' in changed and target['site'][field] != live['site'][field]:
            _save_setting(field, target['site'][field])
    if 'mail' in changed:
        MailSettings.objects.update_or_create(key='main', defaults=target['mail'])
    for name, key in [('formats', submissions.POLICY_KEY), ('navigation', NAVIGATION_KEY),
                      ('grant_templates', 'grant_templates')]:
        if name in changed:
            _save_setting(key, target[name])
    if 'web_directory' in changed:
        revision = web_directory_settings()['revision'] + 1
        _save_setting(WEB_DIRECTORY_KEY, dict(target['web_directory'], revision=revision))
    if 'retention' in changed:
        _save_setting('account_retention', {'days': target['retention']['accounts']})
        _save_setting(recycle.POLICY_KEY, {'days': target['retention']['resources']})
    if 'music' in changed:
        music = copy.deepcopy(target['music'])
        music['defaults']['revision'] = music_library.audio_defaults()['revision'] + 1
        _save_setting(music_library.KEY, music)
    if 'catalog' in changed:
        _restore_catalog(target['catalog'], live['catalog'], actor)
    if 'welcome' in changed:
        WelcomeDownload.objects.filter(pk__in=live['welcome'].keys() - target['welcome'].keys()).delete()
        for key, row in _changed_rows(target['welcome'], live['welcome']):
            _save_policy(WelcomeDownload, key, row)
    if 'folder_rules' in changed:
        rules, old = target['folder_rules'], live['folder_rules']
        for key, row in _changed_rows(rules['rules'], old['rules']):
            FolderRule.objects.update_or_create(pk=key, defaults=dict(row, name_key=row['name'].strip().casefold()))
        for key, row in _changed_rows(rules['folders'], old['folders']):
            folder = LearningItem.active().select_for_update().get(pk=key, kind='folder')
            folder.rule_mode, folder.folder_rule_id = row['rule_mode'], row['folder_rule_id'] or None
            folder.audience, folder.download_password = row['audience'], row['download_password']
            folder.save(update_fields=['rule_mode', 'folder_rule', 'audience', 'download_password', 'updated_at'])
            folder.permitted_users.set(row['permitted_ids'])
    if 'invoice_settings' in changed:
        invoice = target['invoice_settings']
        _save_setting('invoice_budget', invoice['budget'])
        _save_setting(invoice_ocr.BAIDU_SETTINGS_KEY, invoice['ocr'])
        for key, row in _changed_rows(invoice['folders'], live['invoice_settings']['folders']):
            FolderInvoicePolicy.objects.update_or_create(folder_id=key, defaults=row)

        def clear_tokens():
            with invoice_ocr.LOCK:
                invoice_ocr.TOKENS.clear()
        transaction.on_commit(clear_tokens)


@contextmanager
def _restore_transaction(root):
    path = _backup_path(root, 'pre-restore', 'pre-restore-latest.json')
    previous = None
    replaced = False

    def protect(current):
        nonlocal previous, replaced
        if path.exists():
            previous = path.read_bytes()
        _write_snapshot(path, _make_snapshot(current))
        replaced = True

    try:
        with transaction.atomic():
            yield protect
    except Exception:
        # A failed restore (including a failed COMMIT) must not consume the previous undo point.
        if replaced and previous is not None:
            _atomic_backup(path, previous)
        raise


def preview_or_restore_config(actor, data, upload=None, *, restore=False):
    from django.db import connection
    from django.core.exceptions import PermissionDenied
    selected = data.get('modules') if restore else list(CONFIG_MODULES)
    if restore and data.get('confirm') != '恢复配置':
        raise ValidationError('请输入“恢复配置”确认操作。')
    if (type(selected) is not list or not selected or any(type(k) is not str or k not in CONFIG_MODULES for k in selected)
            or len(selected) != len(set(selected))):
        raise ValidationError('请选择要恢复的有效模块。')
    with _backup_store() as root:
        if upload is not None:
            if upload.size > _MAX_UPLOAD:
                raise ValidationError('上传的备份文件不能超过 2 MiB。')
            raw = upload.read(_MAX_UPLOAD + 1)
        else:
            raw = _backup_path(root, data.get('category'), data.get('filename')).read_bytes()
        doc = _parse_snapshot(raw)
        with _restore_transaction(root) as protect:
            if restore:
                if connection.vendor == 'sqlite':
                    # Reserve the writer before capturing the emergency copy.
                    SiteSettings.objects.filter(pk=-1).update(data={})
                if not User.objects.select_for_update().filter(pk=actor.pk, is_active=True, is_staff=True,
                                                               is_superuser=True, removed_at__isnull=True).exists():
                    raise PermissionDenied
            current = _capture_config()
            target = doc['modules']
            token = salted_hmac('xycabin.restore.v1', doc['sha256'] + hashlib.sha256(_encoded(current)).hexdigest(),
                                algorithm='sha256').hexdigest()
            skipped = _prepare_config(target, current, selected)
            if not restore:
                changes = []
                for key, label in CONFIG_MODULES.items():
                    diff = sorted(k for k in target[key].keys() | current[key].keys()
                                  if target[key].get(k) != current[key].get(k))
                    changes.append(dict(key=key, label=label, changed=bool(diff), fields=diff))
                return dict(modules=changes, skipped=skipped, preview_token=token,
                            removed_welcome=len(current['welcome'].keys() - target['welcome'].keys()),
                            secrets_redacted=doc['secrets_redacted'], created_at=doc['created_at'])
            if data.get('preview_token') and not constant_time_compare(data['preview_token'], token):
                raise ValidationError('备份或当前配置已变化，请重新预览。')
            _validate_config(current)
            protect(current)
            _apply_config(target, current, selected, actor)
            AuditEvent.objects.create(actor=actor, action='config_backup.restore',
                                      target=(doc['sha256'][:12] + ':' + ','.join(selected))[:100])
            return dict(restored=selected, skipped=skipped)

