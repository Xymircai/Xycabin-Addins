from django.db import migrations, models

from xyserver.learning_names import learning_name_sort_key


def backfill_name_sort_key(apps, schema_editor):
    model = apps.get_model('xycabin', 'LearningItem')
    rows = model.objects.using(schema_editor.connection.alias).order_by('pk')
    batch = []
    for item in rows.only('pk', 'name').iterator(chunk_size=500):
        item.name_sort_key = learning_name_sort_key(item.name)
        batch.append(item)
        if len(batch) == 500:
            rows.bulk_update(batch, ['name_sort_key'])
            batch.clear()
    if batch:
        rows.bulk_update(batch, ['name_sort_key'])


class Migration(migrations.Migration):
    dependencies = [('xycabin', '0012_learningitem_updated_at')]

    operations = [
        migrations.AddField(model_name='learningitem', name='name_sort_key',
                            field=models.TextField(default='', editable=False), preserve_default=False),
        migrations.RunPython(backfill_name_sort_key, migrations.RunPython.noop),
    ]
