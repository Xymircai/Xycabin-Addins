"""Allocated space on the filesystem that contains the AuditCabin data."""
import os
import shutil
import stat
from collections import defaultdict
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


def scan_volume(root, priority, locations, seconds=5):
    device = root.stat().st_dev
    deadline = monotonic() + seconds
    counts = defaultdict(int)
    visited = set()
    skipped = 0
    partial = False

    def walk(path, group, info):
        nonlocal skipped, partial
        if monotonic() >= deadline:
            partial = True
            return
        if info.st_dev != device:
            return
        if getattr(info, 'st_file_attributes', 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT:
            return
        directory = stat.S_ISDIR(info.st_mode)
        if directory or info.st_nlink > 1:
            identifier = (info.st_dev, info.st_ino)
            if identifier in visited:
                return
            visited.add(identifier)
        group = locations.get(path, group)
        counts[group] += allocated_bytes(info)
        if directory:
            try:
                with os.scandir(path) as entries:
                    for entry in entries:
                        child = Path(entry.path)
                        bucket = group if path != root else child.relative_to(root).as_posix()
                        visit(child, bucket if path != root else '/' + bucket, entry)
                        if partial:
                            break
            except OSError:
                skipped += 1

    def visit(path, group, entry=None):
        nonlocal skipped
        try:
            info = entry.stat(follow_symlinks=False) if entry and os.name != 'nt' else path.lstat()
        except OSError:
            skipped += 1
            return
        walk(path, group, info)

    for path in priority:
        if path != root and path.is_relative_to(root):
            visit(path, 'website')
    visit(root, '/')
    return counts, skipped, partial


def inventory_key():
    return f'disk-inventory:{settings.SITE_ROOT.resolve()}:{settings.RUNTIME_ROOT.resolve()}'


def invalidate():
    cache.delete(inventory_key())


def disk_breakdown():
    runtime = settings.RUNTIME_ROOT.resolve()
    site = settings.SITE_ROOT.resolve()
    volume = mount_root(runtime)
    key = inventory_key()
    if snapshot := cache.get(key):
        return snapshot
    if not cache.add(key + ':scan', True, 15):
        return {'state': 'scanning'}
    try:
        locations = website_locations()
        counts, skipped, partial = scan_volume(volume, (runtime, site), locations)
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
            folders.append({'path': path, 'bytes': measured})
            remaining -= measured
        result = {'state': 'ready', 'volume': str(volume), 'buckets': buckets,
                  'folders': folders, 'other_files': sum(folder['bytes'] for folder in folders),
                  'unattributed': remaining, 'available': capacity.free, 'used': capacity.used,
                  'total': capacity.total, 'reserved': max(0, capacity.total - capacity.used - capacity.free),
                  'partial': partial or bool(skipped),
                  'measured_at': datetime.now(timezone.utc).isoformat()}
        cache.set(key, result, 180)
        return result
    finally:
        cache.delete(key + ':scan')
