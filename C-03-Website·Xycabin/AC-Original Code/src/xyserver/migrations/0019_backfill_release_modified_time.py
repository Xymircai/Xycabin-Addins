from django.db import migrations
from django.db.models import Max


def backfill_modified_time(apps, schema_editor):
    alias = schema_editor.connection.alias
    events = apps.get_model('xycabin', 'AuditEvent').objects.using(alias)
    resources = apps.get_model('xycabin', 'Resource').objects.using(alias)
    releases = events.filter(action__in=('release.replace', 'release.sync')).order_by()
    for entry in releases.values('target').annotate(published_at=Max('created_at')).iterator():
        resources.filter(slug=entry['target'], updated_at__lt=entry['published_at']).update(
            updated_at=entry['published_at'])


class Migration(migrations.Migration):
    dependencies = [('xycabin', '0018_expand_catalog_library_slug')]

    operations = [migrations.RunPython(backfill_modified_time, migrations.RunPython.noop)]
