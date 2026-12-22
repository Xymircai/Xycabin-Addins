"""Allocated space on the filesystem that contains the AuditCabin data."""
import json
from hashlib import sha256
import os
import socket
import re
import shutil
import stat
from collections import defaultdict, deque
from datetime import datetime, timezone
from pathlib import Path
from time import monotonic

from django.conf import settings
from django.core.cache import cache

from .models import LearningItem, Resource, SubmissionTutorial, UploadSubmission
from .release_assets import RELEASE_ASSETS
from .services import attachment_url

LIBRARIES = {'learning': 'learning', 'skills': 'skills', 'tools': 'tools', 'addins': 'wps'}
BUCKETS = ('learning', 'skills', 'tools', 'wps', 'music', 'database', 'uploads', 'website')


def library_bucket(slug):
    return LIBRARIES.get(slug, 'uploads')


def website_locations():
    site = settings.SITE_ROOT.resolve()
    runtime = settings.RUNTIME_ROOT.resolve()
    locations = {site: 'website', runtime: 'website', runtime / 'music': 'music'}
    for identity, slug in LearningItem.objects.filter(kind=LearningItem.Kind.FILE).order_by().values_list('pk', 'library').iterator():
        locations[runtime / 'learning' / f'{identity.hex}.blob'] = library_bucket(slug)
    for identity, source, current in UploadSubmission.objects.order_by().values_list(
            'pk', 'category__slug', 'resource__category__slug').iterator():
        locations[runtime / 'submissions' / f'{identity.hex}.blob'] = library_bucket(current or source)
    for identity, slug in SubmissionTutorial.objects.order_by().values_list('pk', 'resource__category__slug').iterator():
        locations[runtime / 'submission-tutorials' / f'{identity.hex}.blob'] = library_bucket(slug)
    for slug, category, data in Resource.objects.order_by().values_list('slug', 'category__slug', 'data').iterator():
        bucket = library_bucket(category)
        if slug in RELEASE_ASSETS:
            locations[runtime / 'release-downloads' / slug] = bucket
        filename = data.get('filename')
        if attachment_url(filename):
            locations.setdefault(site / 'AD-Temporary Space/build/preview/downloads' / filename, bucket)
    database = settings.DATABASES['default']
    if database['ENGINE'] == 'django.db.backends.sqlite3':
        name = str(database['NAME'])
        for suffix in ('', '-wal', '-shm', '-journal'):
            locations[Path(name + suffix).resolve()] = 'database'
    return locations


def mount_root(path):
    device = path.stat().st_dev
    while path.parent != path and path.parent.stat().st_dev == device:
        path = path.parent
    return path


def allocated_bytes(info):
    blocks = getattr(info, 'st_blocks', None)
    return blocks * 512 if blocks is not None else info.st_size


OTHER_PATHS = {
    '/usr': '系统程序与系统包', '/opt': '应用程序', '/etc': '系统配置', '/boot': '启动文件',
    '/tmp': '临时文件', '/var/tmp': '临时文件', '/var/log': '系统与服务日志',
    '/var/cache': '软件与系统缓存', '/var/backups': '系统备份', '/var/lib': '系统与服务数据',
    '/var/lib/docker': 'Docker 数据', '/var/lib/containerd': '容器运行时数据',
    '/var/lib/postgresql': 'PostgreSQL 数据', '/var/lib/mysql': 'MySQL 数据',
    '/home': '用户目录', '/root': '管理员目录', '/srv': '站点与服务文件', '/var/www': '站点与服务文件',
    '/tmp/auditcabin-site-update.*': '网站更新暂存目录',
    '/var/backups/auditcabin-website-before.*': '网站历史整站备份',
    '/var/backups/auditcabin-site-update': '网站更新回滚文件',
    '/var/lib/snapd': 'Snap 软件与版本', '/snap': 'Snap 挂载目录',
    '/var/lib/apt': '软件包索引', '/var/cache/apt': 'APT 下载缓存',
    '/var/log/journal': '系统日志归档', '/var': '其他系统数据',
    '/opt/auditcabin/venv': '网站 Python 环境', '/opt/auditcabin': '网站配套文件',
    '/opt/auditcabin/site': '其他网站文件', '/': '分区根目录及其他文件',
    '(deleted)': '已删除但进程仍占用',
}


def host_storage(command):
    """The Ubuntu helper returns sizes and opaque backup IDs, never file contents."""
    if os.name != 'posix' or not Path('/run/auditcabin-storage.sock').is_socket():
        return None
    try:
        with socket.socket(socket.AF_UNIX) as client:
            client.settimeout(17 if command == 'inventory' else 6)
            client.connect('/run/auditcabin-storage.sock')
            client.sendall(json.dumps(command).encode() + b'\n')
            with client.makefile('rb') as stream:
                data = json.loads(stream.readline(512000))
        if isinstance(data, dict) and not data.get('error'):
            return data
    except (OSError, ValueError):
        pass
    return None


def scan_volume(root, priority, locations, seconds=8, *, site_only=False):
    root_info = root.stat()
    device = root_info.st_dev
    deadline = monotonic() + seconds
    counts = defaultdict(int)
    unreadable = defaultdict(int)
    visited = {(device, root_info.st_ino)}
    if not site_only:
        counts['/'] = allocated_bytes(root_info)

    def walk(path, group, entry=None):
        relative = '/' + path.relative_to(root).as_posix()
        if group == '/tmp' and re.fullmatch(r'/tmp/auditcabin-site-update\.[A-Za-z0-9]+', relative):
            relative = '/tmp/auditcabin-site-update.*'
        group = locations.get(path, relative if group.startswith('/') and relative in OTHER_PATHS else group)
        yield
        try:
            info = entry.stat(follow_symlinks=False) if entry and os.name != 'nt' else path.lstat()
        except FileNotFoundError:
            return
        except OSError:
            unreadable[group] += 1
            return
        if info.st_dev != device or getattr(info, 'st_file_attributes', 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT:
            return
        directory = stat.S_ISDIR(info.st_mode)
        if directory or info.st_nlink > 1:
            identifier = (info.st_dev, info.st_ino)
            if identifier in visited:
                return
            visited.add(identifier)
        counts[group] += allocated_bytes(info)
        if directory:
            try:
                with os.scandir(path) as children:
                    for child in children:
                        yield from walk(Path(child.path), group, child)
            except FileNotFoundError:
                pass
            except OSError:
                unreadable[group] += 1

    def top_level():
        try:
            with os.scandir(root) as children:
                return [Path(child.path) for child in children]
        except OSError:
            unreadable['/'] += 1
            return []

    # Measure known site locations first, then alternate between top-level trees.
    # A large system directory should not consume the whole time budget.
    tasks = deque()
    for path in priority:
        if path != root and path.is_relative_to(root):
            tasks.append(('/' + path.relative_to(root).as_posix(), walk(path, 'website')))
    first_pass = monotonic() + seconds / 3
    while tasks and monotonic() < first_pass:
        _, iterator = tasks[0]
        if next(iterator, False) is False:
            tasks.popleft()

    for path in ([] if site_only else top_level()):
        label = '/' + path.name
        tasks.append((label, walk(path, label)))
    while tasks and monotonic() < deadline:
        label, iterator = tasks.popleft()
        for _ in range(64):
            if monotonic() >= deadline:
                tasks.append((label, iterator))
                break
            if next(iterator, False) is False:
                break
        else:
            tasks.append((label, iterator))
    pending = sorted({label for label, _ in tasks})
    for _, iterator in tasks:
        iterator.close()
    return counts, unreadable, pending


def inventory_key():
    roots = (str(settings.SITE_ROOT.resolve()), str(settings.RUNTIME_ROOT.resolve()))
    return 'disk-inventory:' + sha256(json.dumps(roots).encode()).hexdigest()


def invalidate():
    cache.delete(inventory_key())


def disk_breakdown():
    runtime = settings.RUNTIME_ROOT.resolve()
    site = settings.SITE_ROOT.resolve()
    volume = mount_root(runtime)
    key = inventory_key()
    if snapshot := cache.get(key):
        return snapshot
    if not cache.add(key + ':scan', True, 35):
        return {'state': 'scanning'}
    try:
        locations = website_locations()
        host = host_storage('inventory') if volume == Path('/') else None
        if host and (host.get('device') != runtime.stat().st_dev or str(site) not in host['groups']):
            host = None
        if host:
            counts, unreadable, pending = defaultdict(int), defaultdict(int), []
            groups = host['groups']
            roots = [site] if runtime.is_relative_to(site) else [runtime, site]
            for root in roots:
                measured, denied, delayed = scan_volume(volume, (root,), locations, seconds=3, site_only=True)
                parent = next((str(p) for p in (root, *root.parents) if str(p) in groups), '/')
                groups[parent] = max(0, groups[parent] - sum(measured.values()))
                for bucket, size in measured.items():
                    counts[bucket] += size
                unreadable.update(denied)
                pending.extend(delayed)
            counts.update(groups)
        else:
            counts, unreadable, pending = scan_volume(volume, (runtime, site), locations, seconds=6)
        capacity = shutil.disk_usage(runtime)
        remaining = capacity.used
        buckets, folders = {}, []
        for bucket in BUCKETS:
            size = min(counts.pop(bucket, 0), remaining)
            buckets[bucket] = size
            remaining -= size
        for path, size in sorted(counts.items(), key=lambda pair: (-pair[1], pair[0])):
            if size <= 0 or remaining == 0:
                continue
            measured = min(size, remaining)
            folders.append({'path': path, 'bytes': measured, 'category': OTHER_PATHS.get(path, '其他目录')})
            remaining -= measured
        result = {'state': 'ready', 'volume': str(volume), 'buckets': buckets,
                  'folders': folders, 'other_files': sum(folder['bytes'] for folder in folders),
                  'unattributed': remaining, 'available': capacity.free, 'used': capacity.used,
                  'total': capacity.total, 'reserved': max(0, capacity.total - capacity.used - capacity.free),
                  'host_scan': bool(host),
                  'partial': bool(pending or unreadable or (host and host.get('partial'))),
                  'pending_paths': pending[:12],
                  'unreadable_paths': sorted(unreadable)[:12],
                  'unreadable_count': sum(unreadable.values()),
                  'measured_at': datetime.now(timezone.utc).isoformat()}
        cache.set(key, result, 180)
        return result
    finally:
        cache.delete(key + ':scan')
