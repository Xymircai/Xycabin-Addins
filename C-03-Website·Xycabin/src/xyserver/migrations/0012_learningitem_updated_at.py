from django.db import migrations, models


def preserve_creation_time(apps, schema_editor):
    item = apps.get_model('xycabin', 'LearningItem')
    item.objects.using(schema_editor.connection.alias).update(updated_at=models.F('created_at'))


class Migration(migrations.Migration):
    dependencies = [('xycabin', '0011_remove_learningitem_learning_item_unique_sibling_and_more')]

    operations = [
        migrations.AddField(model_name='learningitem', name='updated_at', field=models.DateTimeField(null=True)),
        migrations.RunPython(preserve_creation_time, migrations.RunPython.noop),
        migrations.AlterField(model_name='learningitem', name='updated_at', field=models.DateTimeField(auto_now=True)),
    ]
