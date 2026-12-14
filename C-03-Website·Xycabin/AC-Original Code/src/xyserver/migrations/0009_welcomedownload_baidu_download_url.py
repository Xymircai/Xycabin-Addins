from django.db import migrations, models


class Migration(migrations.Migration):
    dependencies = [('xycabin', '0008_learningitem_review_status_and_more')]

    operations = [
        migrations.AddField(
            model_name='welcomedownload', name='baidu_download_url',
            field=models.URLField(blank=True, max_length=2000),
        ),
    ]
