"""Retain removed resources until the configured deadline, then purge owned files."""
import logging
import re
from datetime import timedelta
from threading import Event, Thread
from uuid import UUID

from django.conf import settings
from django.core.exceptions import ValidationError
from django.db import DatabaseError, close_old_connections, transaction
from django.db.models import Case, CharField, F, OuterRef, Q, Subquery, Value, When
from django.db.models.fields.json import KeyTextTransform
from django.db.models.functions import Cast, Coalesce, Concat
from django.utils import timezone

from . import file_attachments
from .learning import learning_path
from .models import AuditEvent, Category, LearningItem, Resource, SiteSettings, WelcomeDownload
from .release_assets import REGISTRY_KEY, RELEASE_ASSETS
from .services import attachment_url
from .submissions import storage_path
from .tutorial_uploads import tutorial_upload_path

POLICY_KEY = 'resource_recycle'
DEFAULT_DAYS = 7
logger = logging.getLogger(__name__)


def retention_days():
    policy = SiteSettings.objects.filter(key=POLICY_KEY).values_list('data', flat=True).first() or {}
    return policy.get('days', DEFAULT_DAYS)


def trash(item, actor):
    item.trashed_at = timezone.now()
    item.purge_at = item.trashed_at + timedelta(days=retention_days())
    item.trashed_by = actor
    item.save(update_fields=['trashed_at', 'purge_at', 'trashed_by'])


def restore(item):
    if item.purge_at <= timezone.now():
        raise ValidationError('该资源已到清理期限，无法恢复')
    item.trashed_at = item.purge_at = item.trashed_by = None
    item.save(update_fields=['trashed_at', 'purge_at', 'trashed_by'])


def item_data(item):
    return {'id': item.slug, 'name': item.data.get('name', item.slug), 'category': item.category.name,
            'deleted_by': item.trashed_by.username if item.trashed_by_id else '',
            'trashed_at': item.trashed_at.isoformat(), 'purge_at': item.purge_at.isoformat(),
            'can_restore': item.purge_at > timezone.now()}


RECYCLE_SORTS = {
    'name': 'label',
    'type': 'entry_type',
    'location': 'location',
    'deleted_by': 'deleted_by',
    'trashed_at': 'trashed_at',
    'purge_at': 'purge_at',
}


def listed_items(sort='trashed_at', direction='desc'):
    if sort not in RECYCLE_SORTS or direction not in ('asc', 'desc'):
        raise ValidationError('请选择有效的排序方式')
    columns = ('identity', 'entry_type', 'label', 'location', 'deleted_by', 'trashed_at', 'purge_at')
    resources = Resource.objects.filter(trashed_at__isnull=False).order_by().annotate(
        identity=F('slug'), entry_type=Value('resource'),
        label=Coalesce(KeyTextTransform('name', 'data'), 'slug', output_field=CharField()),
        location=F('category__name'), deleted_by=F('trashed_by__username'),
    ).values(*columns)
    category_name = Category.objects.filter(slug=OuterRef('library')).values('name')[:1]
    library_name = Case(When(library='learning', then=Value('启学指南')),
                        default=Coalesce(Subquery(category_name), F('library'), output_field=CharField()))
    learning = LearningItem.objects.filter(trashed_at__isnull=False).order_by().annotate(
        identity=Cast('pk', CharField()), entry_type=F('kind'), label=F('name'),
        location=Case(When(parent__isnull=True, then=library_name),
                      default=Concat(library_name, Value(' / '), 'parent__name')),
        deleted_by=F('trashed_by__username'),
    ).values(*columns)
    prefix = '-' if direction == 'desc' else ''
    return resources.union(learning, all=True).order_by(prefix + RECYCLE_SORTS[sort], '-trashed_at', 'entry_type', 'identity')


def list_entry(row):
    identity = row['identity'] if row['entry_type'] == 'resource' else str(UUID(row['identity']))
    return {'id': identity, 'type': row['entry_type'], 'name': row['label'],
            'category': row['location'], 'deleted_by': row['deleted_by'] or '',
            'trashed_at': row['trashed_at'].isoformat(), 'purge_at': row['purge_at'].isoformat(),
            'can_restore': row['purge_at'] > timezone.now()}


def unlink_file(path, root, anchor):
    # Validate the resolved parent so a substituted directory cannot redirect cleanup.
    expected = root.resolve()
    if not expected.is_relative_to(anchor.resolve()) or not path.parent.resolve().is_relative_to(expected):
        raise OSError(f'附件不在对应的服务器目录内：{path.name}')
    path.unlink(missing_ok=True)


def release_paths(slug):
    if slug not in RELEASE_ASSETS:
        return
    root = settings.RUNTIME_ROOT.resolve() / 'release-downloads' / slug
    if root.resolve() != root:
        return
    for directory in root.glob('*'):
        if directory.resolve() != directory or not directory.is_dir() or not re.fullmatch(r'[0-9a-f]{64}', directory.name):
            continue
        yield from (path for path in directory.iterdir() if path.is_file() and not path.name.startswith('.staging-'))


def delete_release_files(slug):
    if slug not in RELEASE_ASSETS:
        return
    root = settings.RUNTIME_ROOT / 'release-downloads'
    for path in release_paths(slug):
        unlink_file(path, root, settings.RUNTIME_ROOT)
    row = SiteSettings.objects.select_for_update().filter(key=REGISTRY_KEY).first()
    if row and slug in row.data:
        row.data.pop(slug)
        row.save(update_fields=['data'])


def local_attachment_to_delete(item):
    filename = item.data.get('filename') or ''
    url = attachment_url(filename)
    legacy_url = item.data.get('download_url') or ''
    direct_url = item.data.get('direct_download_url') or ''
    if not url or (url not in (legacy_url, direct_url) and (legacy_url or direct_url)):
        return ''
    used = Q(data__filename=filename) | Q(data__direct_download_url=url) | Q(data__download_url=url)
    if Resource.objects.exclude(pk=item.pk).filter(used).exists():
        return ''
    if WelcomeDownload.objects.exclude(resource_slug=item.slug).filter(download_url=url).exists():
        return ''
    return filename


def owned_resource_files(item):
    yield from file_attachments.paths(item)
    submission = getattr(item, 'submission', None)
    if submission:
        yield storage_path(submission)
    elif filename := local_attachment_to_delete(item):
        yield settings.SITE_ROOT / 'AD-Temporary Space/build/preview/downloads' / filename
    for identity in item.submission_tutorials.values_list('pk', flat=True):
        yield tutorial_upload_path(identity)
    yield from release_paths(item.slug)


@transaction.atomic
def purge_resource(identity, cutoff):
    item = Resource.objects.select_for_update().filter(pk=identity, purge_at__lte=cutoff).first()
    if not item:
        return False
    submission = getattr(item, 'submission', None)
    tutorial_ids = list(item.submission_tutorials.values_list('pk', flat=True))
    filename = local_attachment_to_delete(item) if submission is None else ''
    slug = item.slug
    from .invoice_jobs import purge_published
    purge_published(item)
    # Acquire the write lock before unlinking. On I/O error the rows roll back and the next run retries.
    WelcomeDownload.objects.filter(resource_slug=slug).delete()
    file_attachments.purge(item)
    item.delete()
    if submission:
        unlink_file(storage_path(submission), settings.RUNTIME_ROOT / 'submissions', settings.RUNTIME_ROOT)
        submission.delete()
    for tutorial_id in tutorial_ids:
        unlink_file(tutorial_upload_path(tutorial_id), settings.RUNTIME_ROOT / 'submission-tutorials', settings.RUNTIME_ROOT)
    if filename:
        directory = settings.SITE_ROOT / 'AD-Temporary Space/build/preview/downloads'
        unlink_file(directory / filename, directory, settings.SITE_ROOT)
    delete_release_files(slug)
    AuditEvent.objects.create(action='resource.purge', target=slug)
    return True


@transaction.atomic
def purge_learning_item(identity, cutoff):
    item = LearningItem.objects.select_for_update().filter(pk=identity, purge_at__lte=cutoff).first()
    if not item or item.children.exists():
        return False
    path = learning_path(item) if item.kind == LearningItem.Kind.FILE else None
    if item.kind == LearningItem.Kind.FILE:
        from .invoice_jobs import purge_published
        purge_published(item)
        file_attachments.purge(item)
    item.delete()
    if path:
        root = settings.RUNTIME_ROOT / 'learning'
        unlink_file(path, root, settings.RUNTIME_ROOT)
    AuditEvent.objects.create(action='learning.purge', target=identity)
    return True


def purge_expired(cutoff=None):
    cutoff = cutoff or timezone.now()
    removed = failed = 0
    for model, purge in ((Resource, purge_resource), (LearningItem, purge_learning_item)):
        ids = model.objects.filter(purge_at__lte=cutoff).values_list('pk', flat=True)
        if model is LearningItem:
            ids = ids.order_by('kind', 'purge_at')
        for identity in list(ids):
            try:
                if purge(identity, cutoff):
                    removed += 1
            except (DatabaseError, OSError):
                failed += 1
                logger.warning('Could not purge expired %s %s', model.__name__, identity, exc_info=True)
    return removed, failed


def cleanup_once():
    try:
        close_old_connections()
        purge_expired()
        from .console import expire_accounts
        from .models import VisitMark
        expire_accounts()
        VisitMark.objects.filter(expires__lte=int(timezone.now().timestamp()) // 1800).delete()
    except DatabaseError:
        logger.warning('Could not scan expired resources', exc_info=True)
    finally:
        close_old_connections()


def start_cleanup(interval=300):
    stop = Event()

    def run():
        while not stop.is_set():
            cleanup_once()
            stop.wait(interval)

    Thread(target=run, name='auditcabin-resource-cleanup', daemon=True).start()
    return stop
