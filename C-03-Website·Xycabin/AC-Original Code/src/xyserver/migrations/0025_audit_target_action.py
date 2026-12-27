from django.db import migrations, models


class Migration(migrations.Migration):
    dependencies = [('xycabin', '0024_invoice_center')]
    operations = [
        migrations.AddIndex(
            model_name='auditevent',
            index=models.Index(fields=['target', 'action'], name='audit_target_action'),
        ),
    ]
