# Maximum GP group size, set per subject.

from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('portal', '0027_projectcase_description_extra_marks'),
    ]

    operations = [
        migrations.AddField(
            model_name='subject',
            name='max_group_members',
            field=models.PositiveIntegerField(
                default=3,
                help_text='Maximum students allowed in one GP group for this subject.',
            ),
        ),
    ]
