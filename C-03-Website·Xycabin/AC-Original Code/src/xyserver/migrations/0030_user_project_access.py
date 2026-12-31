from django.db import migrations, models


class Migration(migrations.Migration):
    dependencies = [('xycabin', '0029_project_model_presets')]
    operations = [
        migrations.AddField(
            model_name='user',
            name='project_access',
            field=models.BooleanField(default=False),
        ),
    ]
