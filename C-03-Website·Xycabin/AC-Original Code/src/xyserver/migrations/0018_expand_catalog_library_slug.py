from django.db import migrations, models


class Migration(migrations.Migration):
    dependencies = [('xycabin', '0017_download_policies')]

    operations = [
        migrations.AlterField(
            model_name='learningitem',
            name='library',
            field=models.CharField(default='learning', max_length=48),
        ),
    ]
