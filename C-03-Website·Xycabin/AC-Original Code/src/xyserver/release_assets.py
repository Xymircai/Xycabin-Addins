import hashlib
import json
import logging
import os
import re
from datetime import datetime, timedelta, timezone
from http.client import HTTPException
from pathlib import Path
from tempfile import NamedTemporaryFile, TemporaryDirectory
from time import monotonic
from urllib.error import URLError
from urllib.parse import quote, urlsplit
from urllib.request import HTTPRedirectHandler, Request, build_opener

from django.conf import settings
from django.core.exceptions import ValidationError
from django.db import connection, transaction

from site_core import display_version, release_version

from .models import AuditEvent, Resource, SiteSettings

REPOSITORY = 'Xymircai/Xycabin-Addins'
RELEASE_ASSETS = {
    'word': 'WordUpdater_Setup.exe',
    'excel': 'Excel_Iterate_Setup.exe',
    'image-to-editable-ppt': 'image-to-editable-ppt-skill-v0.4.0.zip',
    'ppt-master': 'ppt-master-skill-v6.8.0.zip',
    'eas-login-helper': 'EasLoginHelper.exe',
}
REGISTRY_KEY = 'release_attachments'
MAX_BYTES = 250 * 1024 * 1024
GITHUB_HOSTS = {'api.github.com', 'github.com', 'release-assets.githubusercontent.com', 'objects.githubusercontent.com'}
LATEST_URL = f'https://api.github.com/repos/{REPOSITORY}/releases/latest'
MIRROR_MANIFEST = 'latest.json'
logger = logging.getLogger(__name__)
PUBLICATION_ZONE = timezone(timedelta(hours=8))


def github_url(url):
    parsed = urlsplit(url)
    if parsed.scheme != 'https' or parsed.netloc.lower() not in GITHUB_HOSTS:
        raise ValidationError('GitHub 返回了无效的附件地址。')
    return url


class GitHubRedirect(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return super().redirect_request(req, fp, code, msg, headers, github_url(newurl))


def open_github(url, accept):
    request = Request(github_url(url), headers={'Accept': accept, 'User-Agent': 'AuditCabin-release-sync'})
    return build_opener(GitHubRedirect()).open(request, timeout=12)


def registry():
    return SiteSettings.objects.filter(key=REGISTRY_KEY).values_list('data', flat=True).first() or {}


def release_file(slug, entry):
    directory = settings.RUNTIME_ROOT / 'release-downloads' / slug
    return directory / entry['sha256'] / entry['filename']


def publication_timestamp(value):
    """Return an aware publication timestamp in the website's fixed UTC+8 zone."""
    if isinstance(value, datetime):
        published = value
    elif isinstance(value, str) and value.strip():
        try:
            published = datetime.fromisoformat(value.strip().replace('Z', '+00:00'))
        except ValueError:
            return ''
    else:
        return ''
    if published.tzinfo is None:
        return ''
    return published.astimezone(PUBLICATION_ZONE).isoformat(timespec='seconds')


def release_mirror():
    return settings.RUNTIME_ROOT / 'release-mirror'


def mirror_item(entry):
    return Path('assets', entry['sha256'], entry['filename'])


def read_manifest(stream):
    data = json.loads(stream.read(2 * 1024 * 1024 + 1))
    if not isinstance(data, dict) or not isinstance(data.get('assets'), list):
        raise ValueError('invalid release manifest')
    return data


def latest_release():
    with open_github(LATEST_URL, 'application/vnd.github+json') as response:
        return read_manifest(response)


def asset_entry(latest, filename):
    asset = next((item for item in latest['assets'] if item.get('name') == filename), None)
    if asset is None:
        raise ValidationError(f'此发布版本未提供 {filename}。')
    size, digest = asset.get('size'), asset.get('digest') or ''
    if type(size) is not int or not 0 < size <= MAX_BYTES or not isinstance(digest, str) or not re.fullmatch(r'sha256:[0-9a-f]{64}', digest):
        raise ValidationError('Release 附件大小或 SHA-256 校验信息无效。')
    tag, release_id, asset_id = latest.get('tag_name'), latest.get('id'), asset.get('id')
    if (not isinstance(tag, str) or not 0 < len(tag) <= 200
            or type(release_id) is not int or release_id <= 0 or type(asset_id) is not int or asset_id <= 0):
        raise ValidationError('Release 版本或附件标识无效。')
    entry = {'tag': tag, 'filename': filename, 'sha256': digest[7:], 'size': size,
             'release_id': release_id, 'asset_id': asset_id}
    uploader = asset.get('uploader')
    if isinstance(uploader, dict) and isinstance(uploader.get('login'), str):
        entry['uploader'] = uploader['login'].strip()[:64]
    timestamp = latest.get('published_at')
    if isinstance(timestamp, str):
        try:
            published = datetime.fromisoformat(timestamp.replace('Z', '+00:00'))
            if published.tzinfo is not None:
                localized = published.astimezone(PUBLICATION_ZONE)
                entry['published_on'] = localized.date().isoformat()
                entry['published_at'] = localized.isoformat(timespec='seconds')
        except ValueError:
            pass
    return entry, asset


def open_release_asset(asset):
    url = asset['browser_download_url']
    if not url.startswith(f'https://github.com/{REPOSITORY}/releases/download/'):
        raise ValidationError('附件不属于已配置的 GitHub 项目。')
    return open_github(url, 'application/octet-stream')


def save_release_file(source, target, entry, deadline):
    staged = None
    try:
        target.parent.mkdir(parents=True, exist_ok=True)
        size = entry['size']
        total, checksum = 0, hashlib.sha256()
        with NamedTemporaryFile(dir=target.parent, prefix='.staging-', delete=False) as output:
            staged = Path(output.name)
            while chunk := source.read(128 * 1024):
                total += len(chunk)
                if total > size or monotonic() > deadline:
                    raise ValidationError('附件超过预期大小，或同步超时。')
                checksum.update(chunk)
                output.write(chunk)
        if total != size or checksum.hexdigest() != entry['sha256']:
            raise ValidationError('附件校验失败，当前下载文件未更新。')
        staged.replace(target)
    finally:
        if staged:
            staged.unlink(missing_ok=True)


def mirror_source():
    base = os.environ.get('XYCABIN_RELEASE_MIRROR_URL', '').strip().rstrip('/')
    if base:
        try:
            parsed = urlsplit(base)
        except ValueError as exc:
            raise ValidationError('发布镜像地址格式无效。') from exc
        if parsed.scheme != 'https' or not parsed.hostname or parsed.username or parsed.password or parsed.query or parsed.fragment:
            raise ValidationError('发布镜像须配置为受信的 HTTPS 目录地址。')
        return 'https-mirror', base
    directory = release_mirror()
    if (directory / MIRROR_MANIFEST).is_file():
        return 'local-mirror', directory
    return 'github', None


class MirrorRedirect(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        origin = urlsplit(req.full_url)
        target = urlsplit(newurl)
        if (origin.scheme, origin.netloc) != (target.scheme, target.netloc):
            raise ValidationError('发布镜像必须在同一个 HTTPS 域名提供文件。')
        return super().redirect_request(req, fp, code, msg, headers, newurl)


def open_mirror(base, relative):
    if isinstance(base, Path):
        return (base / relative).open('rb')
    url = base + '/' + quote(relative.as_posix())
    return build_opener(MirrorRedirect()).open(url, timeout=12)


def sync_release(slug, actor):
    filename = RELEASE_ASSETS.get(slug)
    if not filename or not Resource.active().filter(slug=slug, submission__isnull=True).exists():
        raise ValidationError('请选择支持 Release 同步的资源。')
    deadline = monotonic() + 100
    source, mirror = mirror_source()
    stage = '读取发布清单'
    try:
        if mirror:
            with open_mirror(mirror, Path(MIRROR_MANIFEST)) as response:
                latest = read_manifest(response)
            if latest.get('repository') != REPOSITORY:
                raise ValidationError('发布镜像与此网站配置的 GitHub 项目不一致。')
        else:
            latest = latest_release()
        entry, asset = asset_entry(latest, filename)
        entry['source'] = source
        stage = '下载和保存附件'
        with TemporaryDirectory(dir=settings.RUNTIME_ROOT) as work:
            staged = Path(work) / 'asset'
            with (open_mirror(mirror, mirror_item(entry)) if mirror else open_release_asset(asset)) as response:
                save_release_file(response, staged, entry, deadline)
            publish_release(slug, entry, actor, staged=staged)
    except (URLError, OSError, HTTPException, ValueError, TypeError, KeyError, AttributeError) as exc:
        logger.warning('Release sync failed for %s (%s, %s): %s', slug, source, stage, type(exc).__name__)
        label = '发布镜像' if mirror else 'GitHub'
        raise ValidationError(f'{label}：{stage}失败，当前下载文件未更新。') from exc

    return entry


def replace_release(slug, upload, version, actor, notes='', target=''):
    if slug not in RELEASE_ASSETS or not Resource.active().filter(slug=slug, submission__isnull=True).exists():
        raise ValidationError('请选择支持附件替换的资源。')
    filename = upload.name
    if (filename in ('', '.', '..') or len(filename.encode('utf-8')) > 255
            or any(char in '/\\' or ord(char) < 32 or ord(char) == 127 for char in filename)):
        raise ValidationError('文件名无效，请更名后重试。')
    if not 0 < upload.size <= MAX_BYTES:
        raise ValidationError('附件须为非空文件，单份最多 250 MB。')
    staged = None
    try:
        checksum = hashlib.sha256()
        with NamedTemporaryFile(dir=settings.RUNTIME_ROOT, prefix='.attachment-', delete=False) as stream:
            staged = Path(stream.name)
            for chunk in upload.chunks():
                checksum.update(chunk)
                stream.write(chunk)
        return publish_staged(slug, staged, filename, upload.size, checksum.hexdigest(), version, actor, notes, target)
    finally:
        if staged:
            staged.unlink(missing_ok=True)


def publish_staged(slug, staged, filename, size, digest, version, actor, notes, target):
    published_at = datetime.now(PUBLICATION_ZONE).isoformat(timespec='seconds')
    entry = {'tag': version, 'filename': filename, 'sha256': digest,
             'size': size, 'source': 'local-upload', 'uploader': actor.get_username(), 'uploader_id': actor.pk,
             'published_on': published_at[:10], 'published_at': published_at}
    publish_release(slug, entry, actor, notes=notes, staged=staged, target=target)
    return entry


def release_entries(current, data=None):
    """Keep the head readable by older manifests and single-version installations."""
    if not current:
        return []
    head = dict(current)
    older = head.pop('older', [])
    if data and data.get('attachment_version'):
        head['tag'] = data['attachment_version']
    return [head, *older]


def release_id(entry):
    # A replacement invalidates the old URL, even if it has the same version number.
    fields = [entry.get(k) for k in ('tag', 'filename', 'sha256', 'published_at', 'notes')]
    return hashlib.sha256(json.dumps(fields).encode()).hexdigest()[:32]


def release_order(entry):
    number = release_version(entry['tag'], legacy=True)
    parts = tuple(map(int, number.split('.'))) if number else (-1,)
    return parts, publication_timestamp(entry.get('published_at')) or entry.get('published_on', '')


def release_details(slug, current, data):
    history = {display_version(v['version']): v for v in [*data.get('versions', []), *data.get('published_versions', [])]}
    result = []
    for entry in release_entries(current, data):
        tag = display_version(entry['tag'])
        item = history.get(tag, {})
        path = release_file(slug, entry)
        available = path.is_file() and path.resolve() == path
        result.append(dict(id=release_id(entry), version=tag, filename=entry['filename'],
                           size=entry.get('size') or (path.stat().st_size if available else None),
                           published_at=entry.get('published_at') or entry.get('published_on') or item.get('published_at', ''),
                           notes=entry.get('notes') or item.get('summary', ''), available=available))
    return result


def _remove_unused(slug, expired):
    # Called after commit. Serialize with writers before rechecking shared content paths.
    with transaction.atomic():
        if connection.vendor == 'sqlite':
            # SQLite ignores select_for_update. Acquire its writer lock before checking references.
            SiteSettings.objects.filter(key=REGISTRY_KEY).update(key=REGISTRY_KEY)
        row = SiteSettings.objects.select_for_update().get(key=REGISTRY_KEY)
        keep = {release_file(slug, e) for e in release_entries(row.data.get(slug))}
        for path in expired - keep:
            if path.resolve() != path or not path.is_relative_to(settings.RUNTIME_ROOT / 'release-downloads' / slug):
                continue
            try:
                path.unlink(missing_ok=True)
            except OSError:
                logger.warning('Could not remove superseded attachment for %s', slug)
                continue
            try:
                path.parent.rmdir()
            except OSError:
                pass


@transaction.atomic
def publish_release(slug, entry, actor, *, notes='', staged=None, target='', delete=False):
    resource = Resource.active().select_for_update().filter(slug=slug, submission__isnull=True).first()
    if resource is None or slug not in RELEASE_ASSETS:
        raise ValidationError('资源已被移除或不支持更新附件。')
    row, _ = SiteSettings.objects.select_for_update().get_or_create(key=REGISTRY_KEY)
    old = release_entries(row.data.get(slug), resource.data)
    editing = next((v for v in old if release_id(v) == target), None)
    if (target or delete or entry is None) and editing is None:
        raise ValidationError('该版本已变更，请刷新后再试。')
    versions = [v for v in old if v is not editing]
    action = 'release.delete'
    if not delete:
        if entry is None:
            entry = dict(editing)
            action = 'release.notes'
        else:
            local = entry.get('source') == 'local-upload'
            action = 'release.replace' if local else 'release.sync'
            if not local and any('release_id' in v and (v['release_id'], v['asset_id']) >
                                 (entry['release_id'], entry['asset_id']) for v in old):
                raise ValidationError('另一次同步已发布了更新的附件。请刷新页面。')
        tag = display_version(entry['tag'])
        previous = next((v for v in versions if display_version(v['tag']) == tag), None)
        if previous and editing:
            raise ValidationError('版本号已存在，请选择对应版本替换。')
        versions = [v for v in versions if v is not previous]
        entry['notes'] = notes if action != 'release.sync' else (previous or {}).get('notes', notes)
        versions.append(entry)
        versions.sort(key=release_order, reverse=True)
        versions = versions[:3]
        if entry not in versions:
            raise ValidationError('该版本低于已上架的三个版本，未更改现有附件。')
    if resource.builtin:
        if old:
            prior = old[0]
            record_release_notes(resource, prior['tag'], '', prior.get('published_at') or resource.updated_at,
                                 prior.get('published_on'))
        if not delete:
            record_release_notes(resource, entry['tag'], notes, entry.get('published_at'), entry.get('published_on'))
        if versions and (delete or versions[0] is not entry):
            head = versions[0]
            record_release_notes(resource, head['tag'], '', head.get('published_at'), head.get('published_on'))
    resource.data.pop('attachment_version', None)
    if staged:
        resource.data['direct_download_url'] = ''
        resource.data.pop('direct_download_version', None)
    if versions:
        resource.data.pop('attachment_disabled', None)
        row.data[slug] = dict(versions[0], older=versions[1:])
        if not resource.builtin:
            resource.data['version'] = display_version(versions[0]['tag'])
    else:
        row.data.pop(slug, None)
        resource.data['attachment_disabled'] = True
    resource.save(update_fields=['data', 'updated_at'])
    row.save(update_fields=['data'])
    AuditEvent.objects.create(actor=actor, action=action, target=slug)
    if staged:
        path = release_file(slug, entry)
        if path.resolve() != path:
            raise ValidationError('附件存储路径异常。')
        path.parent.mkdir(parents=True, exist_ok=True)
        staged.replace(path)
    expired = {release_file(slug, v) for v in old} - {release_file(slug, v) for v in versions}
    if expired:
        transaction.on_commit(lambda: _remove_unused(slug, expired), robust=True)


def record_release_notes(resource, version, notes, published_at=None, published_on=None):
    """Keep release notes and publication metadata together without resetting older timestamps."""
    history = resource.data.get('published_versions', [])
    identity = display_version(version)
    existing = next((entry for entry in history if display_version(entry.get('version')) == identity), None)
    if existing is None and not notes and not published_at and not published_on:
        return
    if existing is not None:
        entry = dict(existing)
    else:
        configured = next((item for item in resource.data.get('versions', [])
                           if display_version(item.get('version')) == identity), {})
        entry = {'version': identity, 'summary': configured.get('summary', '')}
    if notes:
        entry['summary'] = notes
    precise = publication_timestamp(published_at)
    if precise:
        entry['published_at'] = precise
        entry['published_on'] = precise[:10]
    elif published_on:
        entry['published_on'] = published_on
    resource.data['published_versions'] = [
        entry, *(item for item in history if display_version(item.get('version')) != identity),
    ]
