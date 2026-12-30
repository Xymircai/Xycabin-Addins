"""Host usage and bounded cleanup for the administration panel."""
import logging
import os
import re
import shutil
import stat
from datetime import datetime, timedelta, timezone
from hashlib import sha256
from pathlib import Path
from urllib.parse import urlsplit

from django.conf import settings
from django.db import DatabaseError
from django.db.models import Exists, OuterRef

from . import aliyun_domain, lighthouse
from .learning import learning_path
from .models import LearningItem, Resource
from .release_assets import RELEASE_ASSETS
from . import file_attachments
from .recycle import owned_resource_files, purge_learning_item, purge_resource

logger = logging.getLogger(__name__)
TEMP_RETENTION = timedelta(days=2)


def abandoned_release_files(now):
    """Only inspect installer staging files in directories owned by this feature."""
    root = settings.RUNTIME_ROOT.resolve()
    cutoff = (now - TEMP_RETENTION).timestamp()
    directories = [(root, '.attachment-*')]
    for slug in RELEASE_ASSETS:
        releases = root / 'release-downloads' / slug
        if releases.is_dir() and releases.resolve() == releases:
            directories.extend((path, '.staging-*') for path in releases.iterdir()
                               if re.fullmatch(r'[0-9a-f]{64}', path.name))
    for directory, pattern in directories:
        if directory.resolve() != directory or not directory.is_dir():
            continue
        for path in directory.glob(pattern):
            try:
                info = path.lstat()
            except FileNotFoundError:
                continue
            if stat.S_ISREG(info.st_mode) and info.st_mtime < cutoff:
                yield path, info.st_size


def bytecode_cache_files():
    root = settings.SITE_ROOT.resolve()
    source = Path('AC-Original Code/src')
    for parent in (Path('AA-Program'), source, source / 'xyserver', source / 'xyserver/migrations',
                   source / 'xyserver/management', source / 'xyserver/management/commands'):
        directory = root / parent / '__pycache__'
        if directory.resolve() != directory:
            continue
        for path in directory.glob('*.pyc'):
            if not re.fullmatch(r'.+\.(?:cpython|pypy)-[0-9]+(?:\.opt-[0-9]+)?\.pyc', path.name):
                continue
            try:
                info = path.lstat()
            except FileNotFoundError:
                continue
            if stat.S_ISREG(info.st_mode):
                yield path, info.st_size


def cleanup_candidates(cutoff):
    for kind, candidates in (('temporary', abandoned_release_files(cutoff)), ('disk_cache', bytecode_cache_files())):
        for path, _ in candidates:
            try:
                info = path.lstat()
            except FileNotFoundError:
                continue
            if not stat.S_ISREG(info.st_mode):
                continue
            stamp = (info.st_dev, info.st_ino, info.st_size, info.st_mtime_ns)
            digest = sha256(f'{path}:{stamp}'.encode()).hexdigest()
            yield {'id': f'{kind}:{digest}', 'kind': kind, 'name': path.name, 'size': info.st_size}, path, stamp
    for row in Resource.objects.filter(purge_at__lte=cutoff).select_related('category', 'submission'):
        digest = f'resource:{row.pk}:{row.purge_at.isoformat()}'
        yield {'id': digest, 'kind': 'recycle', 'name': row.data.get('name') or row.slug,
               'location': row.category.name, 'size': file_total(owned_resource_files(row))}, row, None
    children = LearningItem.objects.filter(parent_id=OuterRef('pk'))
    for row in LearningItem.objects.filter(purge_at__lte=cutoff).filter(~Exists(children)):
        digest = f'learning:{row.pk}:{row.purge_at.isoformat()}'
        paths = (learning_path(row), *file_attachments.paths(row)) if row.kind == LearningItem.Kind.FILE else ()
        yield {'id': digest, 'kind': 'recycle', 'name': row.name, 'size': file_total(paths)}, row, None


def apply_cleanup(selected, candidates, cutoff):
    removed, failed, size = 0, 0, 0
    for item, target, stamp in candidates:
        if item['id'] not in selected:
            continue
        try:
            if item['kind'] == 'recycle':
                purge = purge_resource if isinstance(target, Resource) else purge_learning_item
                if not purge(target.pk, cutoff):
                    continue
            else:
                info = target.lstat()
                if (target.parent.resolve() != target.parent or not stat.S_ISREG(info.st_mode)
                        or (info.st_dev, info.st_ino, info.st_size, info.st_mtime_ns) != stamp):
                    continue
                target.unlink()
        except FileNotFoundError:
            continue
        except (DatabaseError, OSError):
            logger.warning('Could not remove cleanup candidate', exc_info=True)
            failed += 1
        else:
            removed += 1
            size += item['size'] or 0
    return {'removed': removed, 'failed': failed, 'skipped': len(selected) - removed - failed, 'bytes': size}


def disk_status():
    # The runtime may live on a separate mount from the Ubuntu system disk.
    try:
        usage = shutil.disk_usage(settings.RUNTIME_ROOT)
    except OSError:
        return None
    return {'total': usage.total, 'used': usage.used, 'available': usage.free}


def memory_status():
    if os.name == 'nt':
        # The local development preview runs on Windows.
        import ctypes
        from ctypes import wintypes

        class MemoryStatus(ctypes.Structure):
            _fields_ = [('length', wintypes.DWORD), ('load', wintypes.DWORD)] + [
                (name, ctypes.c_ulonglong) for name in
                ('total', 'available', 'page_total', 'page_available',
                 'virtual_total', 'virtual_available', 'extended_available')
            ]

        data = MemoryStatus(length=ctypes.sizeof(MemoryStatus))
        if ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(data)):
            return {'total': data.total, 'used': data.total - data.available, 'available': data.available,
                    'breakdown': {'combined': data.total - data.available, 'free': data.available}}
        return None
    fields = {'MemTotal', 'MemFree', 'MemAvailable', 'AnonPages', 'Shmem', 'Cached',
              'Buffers', 'SReclaimable', 'SUnreclaim', 'KernelStack', 'PageTables', 'SwapTotal', 'SwapFree'}
    values = {}
    try:
        for line in Path('/proc/meminfo').read_text(encoding='ascii').splitlines():
            key, _, value = line.partition(':')
            if key in fields:
                values[key] = int(value.split()[0]) * 1024
        total = values['MemTotal']
        free = values['MemFree']
        available = values['MemAvailable']
    except (OSError, ValueError, IndexError, KeyError):
        return None
    remaining = max(0, total - free)
    program = min(remaining, values.get('AnonPages', 0) + values.get('Shmem', 0))
    remaining -= program
    file_cache = max(0, values.get('Cached', 0) - values.get('Shmem', 0))
    reclaimable = min(remaining, file_cache + values.get('Buffers', 0) + values.get('SReclaimable', 0))
    remaining -= reclaimable
    kernel = min(remaining, sum(values.get(key, 0) for key in ('SUnreclaim', 'KernelStack', 'PageTables')))
    # MemAvailable includes the kernel's estimate of reclaimable pages.
    available = min(total, max(0, available))
    try:
        process = next(int(line.split()[1]) * 1024 for line in
                       Path('/proc/self/status').read_text(encoding='ascii').splitlines()
                       if line.startswith('VmRSS:'))
    except (OSError, StopIteration, ValueError, IndexError):
        process = None
    return {'total': total, 'used': total - free, 'available': available,
            'working': total - available, 'process_rss': process,
            'swap_used': max(0, values.get('SwapTotal', 0) - values.get('SwapFree', 0)),
            'swap_total': values.get('SwapTotal', 0), 'breakdown': {
        'program': program, 'cache': reclaimable, 'kernel': kernel, 'other': remaining - kernel, 'free': free,
    }}


def file_total(paths):
    total = 0
    try:
        for path in paths:
            try:
                total += path.stat().st_size
            except FileNotFoundError:
                continue
    except OSError:
        return None
    return total


def renewal_link(variable, fallback, domain):
    value = os.environ.get(variable, '').strip()
    try:
        parsed = urlsplit(value)
        if (parsed.scheme == 'https' and parsed.hostname
                and (parsed.hostname == domain or parsed.hostname.endswith('.' + domain))
                and not parsed.username and not parsed.password
                and not any(char.isspace() or char == chr(92) for char in value)):
            return value
    except ValueError:
        pass
    return fallback


def renewal_credentials(provider):
    prefix = f'XYCABIN_{provider.upper()}_RENEW_'
    username = os.environ.get(prefix + 'USERNAME', '')
    password = os.environ.get(prefix + 'PASSWORD', '')
    return {'username': username, 'password': password} if username and password else None


def status(panel):
    if panel == 'renewal':
        domain = aliyun_domain.expiry_status()
        manual = lighthouse.utc_date(os.environ.get('XYCABIN_DOMAIN_EXPIRES_AT', '').strip())
        if not domain.get('value') and manual:
            state = 'manual' if domain['state'] == 'not_configured' else 'fallback'
            domain = {**domain, 'state': state, 'value': manual.isoformat()}
        return {
            'domain_expiry': domain.get('value'),
            'domain_expiry_status': domain,
            'server_expiry': lighthouse.server_expiry_status(),
            'domain_url': renewal_link('XYCABIN_DOMAIN_RENEW_URL',
                                       'https://dc.console.aliyun.com/next/index?spm=5176.12818093_47.resourceCenter.1.57ea2cc9c0HwgD#/domain-list/all?type=',
                                       'aliyun.com'),
            'server_url': renewal_link('XYCABIN_SERVER_RENEW_URL', 'https://console.cloud.tencent.com/lighthouse/instance', 'cloud.tencent.com'),
        }
    return {
        'disk': disk_status(),
        'memory': memory_status(),
        'traffic': lighthouse.traffic_status(),
        'updated_at': datetime.now(timezone.utc).isoformat(),
    }
