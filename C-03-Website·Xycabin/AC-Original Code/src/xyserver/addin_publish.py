"""Device-signed deployment of the two built-in add-ins, independent of browser sessions."""
import base64
import json
from datetime import timedelta
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from time import monotonic, time

from cryptography.exceptions import InvalidSignature
from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PublicKey
from cryptography.hazmat.primitives.serialization import load_ssh_public_key
from django.conf import settings
from django.core.cache import cache
from django.core.exceptions import ValidationError
from django.db import IntegrityError, connection, transaction
from django.http import JsonResponse
from django.utils import timezone
from django.views.decorators.csrf import csrf_exempt

from site_core import display_version, release_version
from . import release_assets as assets
from .addin_protocol import BASE, SLUGS, WINDOW, digest, fingerprint, message
from .models import AuditEvent, Resource, SiteSettings, Throttle, User

# Public keys only. Additional devices must be enrolled via a reviewed website release.
DEVICES = (
    b'ssh-ed25519 AAAAC3NzaC1lZDI1NTE5AAAAICUjD4DT2anxR3xAY0g9RubGvigkDlAMR49+cPk4lMUv',
    b'ssh-ed25519 AAAAC3NzaC1lZDI1NTE5AAAAILGdeY+osmA4dupG8Jd/P4sfHiYXWcJFDCrerB2CZ1Cn',
)


def trusted_devices():
    keys = [load_ssh_public_key(value) for value in DEVICES]
    return {fingerprint(key): key for key in keys if isinstance(key, Ed25519PublicKey)}


def publisher():
    owners = User.objects.filter(is_active=True, is_superuser=True, is_staff=True,
                                 removed_at=None, activation_due=None, registration_status='approved')
    try:
        return owners.get()
    except (User.DoesNotExist, User.MultipleObjectsReturned):
        raise ValidationError('请核对网站发布人配置。')


def authenticate(request):
    headers = request.headers
    device = headers.get('X-Addin-Device', '')
    key = trusted_devices().get(device)
    envelope = headers.get('X-Addin-Request', '')
    if not key or not 1 <= len(envelope) <= 1024:
        raise ValueError
    signature = base64.b64decode(headers.get('X-Addin-Signature', ''), validate=True)
    key.verify(signature, message(request.method, request.path, envelope))
    data = json.loads(base64.b64decode(envelope, validate=True))
    if (not isinstance(data, dict) or set(data) != {'slug', 'version', 'mode', 'time', 'nonce',
                                                     'size', 'sha256', 'notes_size', 'notes_sha256'}
            or any(type(v) is not (int if k in ('size', 'notes_size', 'time') else str) for k, v in data.items())
            or abs(int(time()) - data['time']) > WINDOW
            or not re.fullmatch('[0-9a-f]{32}', data['nonce'])):
        raise ValueError
    # Claim before reading the body. The unique key also serializes concurrent replays.
    # Retain across the entire window, including requests dated 300 s in the future.
    now = timezone.now()
    with transaction.atomic():
        Throttle.objects.create(key='addin:' + data['nonce'], count=1,
                                expires_at=now + timedelta(seconds=2 * WINDOW + 1))
        Throttle.objects.filter(key__startswith='addin:', expires_at__lt=now).delete()
    return device, data


def entries(slug):
    resource = Resource.active().filter(builtin=True, slug=slug, submission__isnull=True).first()
    if resource is None:
        raise ValidationError('内置资源不可用。')
    return assets.release_entries(assets.registry().get(slug), resource.data)


def inventory(slug):
    result = []
    for entry in entries(slug):
        path = assets.release_file(slug, entry)
        available = path.is_file() and path.resolve() == path and path.stat().st_size == entry.get('size')
        result.append(dict(version=display_version(entry['tag']), filename=entry['filename'],
                           size=entry.get('size'), sha256=entry['sha256'], available=available,
                           notes=entry.get('notes', ''), published_at=entry.get('published_at', '')))
    return result


@transaction.atomic
def publish(device, meta, staged, notes):
    # Lock before checking the version so a concurrent create cannot become a replacement.
    slug, version, mode = meta['slug'], meta['version'], meta['mode']
    if connection.vendor == 'sqlite':
        SiteSettings.objects.filter(key=assets.REGISTRY_KEY).update(key=assets.REGISTRY_KEY)
    else:
        Resource.active().select_for_update().get(slug=slug, builtin=True)
    actor = publisher()
    old = entries(slug)
    existing = next((v for v in old if display_version(v['tag']) == version), None)
    if existing and mode == 'create':
        return 'skipped'
    if not existing and mode != 'create':
        raise ValidationError('指定版本尚未上架，不能覆盖。')
    target = assets.release_id(existing) if existing else ''
    if mode == 'notes-only':
        assets.publish_release(slug, None, actor, notes=notes, target=target)
    else:
        if not existing and old and assets.release_order({'tag': version})[0] < assets.release_order(old[0])[0]:
            raise ValidationError('线上已有更高版本，已停止发布。')
        assets.publish_staged(slug, staged, assets.RELEASE_ASSETS[slug], meta['size'], meta['sha256'],
                              version, actor, notes, target)
    AuditEvent.objects.create(actor=actor, action='release.automation.' + mode,
                              target=f'{slug}/{version}/{device}')
    return mode


def handle(request, slug, device, meta):
    n, size = meta['notes_size'], meta['size']
    if meta['slug'] != slug or str(n + size) != (request.META.get('CONTENT_LENGTH') or '0'):
        raise ValidationError('请求与签名不匹配。')
    if not slug:
        if meta['mode'] != 'status' or n or size or meta['version']:
            raise ValidationError('查询参数错误。')
        return JsonResponse({'releases': {key: inventory(key) for key in SLUGS}})
    version = meta['version']
    if (not version or len(version) > 17 or release_version(version) != version
            or any(str(int(part)) != part or int(part) > 65534 for part in version.split('.'))
            or meta['mode'] not in ('create', 'replace', 'notes-only') or not 0 < n <= 16000
            or not 0 <= size <= assets.MAX_BYTES or (size == 0) != (meta['mode'] == 'notes-only')
            or not re.fullmatch('[a-f0-9]{64}', meta['sha256'])):
        raise ValidationError('版本、模式或附件大小无效。')
    text = request.read(n)
    if len(text) != n or digest(text) != meta['notes_sha256']:
        raise ValidationError('更新说明校验失败。')
    notes = text.decode('utf8')
    if not notes.strip() or len(notes) > 4000 or '\0' in notes:
        raise ValidationError('请提供 1–4000 字的更新说明。')
    with TemporaryDirectory(dir=settings.RUNTIME_ROOT) as folder:
        staged = Path(folder) / 'installer'
        if size:
            assets.save_release_file(request, staged, meta, monotonic() + 180)
            with staged.open('rb') as stream:
                if stream.read(2) != b'MZ':
                    raise ValidationError('需要 Windows 安装包。')
        elif digest(b'') != meta['sha256']:
            raise ValidationError('仅修改说明时不得提交安装包。')
        result = publish(device, meta, staged, notes)
    return JsonResponse({'result': result, 'releases': {slug: inventory(slug)}})


@csrf_exempt
def automate(request, slug=''):
    if (slug and slug not in SLUGS) or request.path != (BASE + slug + '/' if slug else BASE):
        return JsonResponse({'message': '资源不存在。'}, status=404)
    if request.method != ('POST' if slug else 'GET') or request.GET:
        return JsonResponse({'message': '不支持的请求。'}, status=405)
    if settings.PRODUCTION and not request.is_secure():
        return JsonResponse({'message': '请使用 HTTPS。'}, status=403)
    bucket = 'addin-fail:' + digest(request.META.get('REMOTE_ADDR', '').encode())
    if cache.get(bucket, 0) >= 12:
        return JsonResponse({'message': '请稍后再试。'}, status=429)
    try:
        device, meta = authenticate(request)
    except (ValueError, InvalidSignature, IntegrityError):
        cache.add(bucket, 0, 60)
        try:
            cache.incr(bucket)
        except ValueError:
            cache.add(bucket, 1, 60)
        return JsonResponse({'message': '签名无效、已过期或请求已使用。'}, status=403)
    try:
        return handle(request, slug, device, meta)
    except ValidationError as exc:
        return JsonResponse({'message': exc.messages[0]}, status=400)
    except UnicodeDecodeError:
        return JsonResponse({'message': '更新说明编码无效。'}, status=400)
