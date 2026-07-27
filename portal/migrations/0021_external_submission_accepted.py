from django.conf import settings
from django.db import migrations, models
import django.db.models.deletion


class Migration(migrations.Migration):

    dependencies = [
        migrations.swappable_dependency(settings.AUTH_USER_MODEL),
        ('portal', '0020_duty_final_locked'),
    ]

    operations = [
        migrations.AddField(
            model_name='externalregistrationsubmission',
            name='is_accepted',
            field=models.BooleanField(
                default=False,
                help_text='Accepted responses can be used for invitation letters and Excel export.',
            ),
        ),
        migrations.AddField(
            model_name='externalregistrationsubmission',
            name='accepted_at',
            field=models.DateTimeField(blank=True, null=True),
        ),
        migrations.AddField(
            model_name='externalregistrationsubmission',
            name='accepted_by',
            field=models.ForeignKey(
                blank=True,
                null=True,
                on_delete=django.db.models.deletion.SET_NULL,
                related_name='external_submissions_accepted',
                to=settings.AUTH_USER_MODEL,
            ),
        ),
    ]
