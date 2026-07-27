from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('portal', '0021_external_submission_accepted'),
    ]

    operations = [
        migrations.AddField(
            model_name='externalregistrationsubmission',
            name='is_verified',
            field=models.BooleanField(
                default=False,
                help_text='External examiner verified their registration details on their profile.',
            ),
        ),
        migrations.AddField(
            model_name='externalregistrationsubmission',
            name='verified_at',
            field=models.DateTimeField(blank=True, null=True),
        ),
    ]
