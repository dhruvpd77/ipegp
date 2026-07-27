from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('portal', '0022_external_submission_verified'),
    ]

    operations = [
        migrations.AddField(
            model_name='externalregistrationsubmission',
            name='profile_updated_at',
            field=models.DateTimeField(
                blank=True,
                help_text='Last time the examiner updated details from My Profile.',
                null=True,
            ),
        ),
    ]
