# Case 1 uses a separate project title per subject, same as the other cases.

from django.db import migrations

OLD_CASE1_DESCRIPTION = (
    'One combined project for all selected subjects. '
    'Enter a single project title used for every subject.'
)
NEW_CASE_DESCRIPTION = (
    'A different project for each subject. '
    'Enter a separate project title for every subject.'
)


def separate_case1_titles(apps, schema_editor):
    ProjectCase = apps.get_model('portal', 'ProjectCase')
    ProjectCase.objects.filter(description=OLD_CASE1_DESCRIPTION).update(
        description=NEW_CASE_DESCRIPTION,
    )


class Migration(migrations.Migration):

    dependencies = [
        ('portal', '0028_subject_max_group_members'),
    ]

    operations = [
        migrations.RunPython(separate_case1_titles, migrations.RunPython.noop),
    ]
