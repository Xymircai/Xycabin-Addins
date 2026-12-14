from django.db import migrations, models


class Migration(migrations.Migration):
    dependencies = [('xycabin', '0013_learningitem_name_sort_key')]

    operations = [
        migrations.AddField(model_name='learningitem', name='index_number',
                            field=models.CharField(max_length=64, blank=True, default='')),
    ]
