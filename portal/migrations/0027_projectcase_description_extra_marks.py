# Case description and extra-marks percentage, set from Case Management.

import re
from decimal import Decimal

from django.db import migrations, models


def seed_case_settings(apps, schema_editor):
    """Keep the current Case 1 bonus (5%) and the student-form wording until an admin edits them."""
    ProjectCase = apps.get_model('portal', 'ProjectCase')
    for case in ProjectCase.objects.all():
        name = re.sub(r'\s+', ' ', (case.name or '').strip().lower())
        changed = []
        if re.match(r'^case\s*1\b', name) or name == 'case1':
            if not (case.description or '').strip():
                case.description = (
                    'One combined project for all selected subjects. '
                    'Enter a single project title used for every subject.'
                )
                changed.append('description')
            if case.extra_marks_percent == 0:
                case.extra_marks_percent = Decimal('5')
                changed.append('extra_marks_percent')
        elif re.match(r'^case\s*2\b', name) or name == 'case2':
            if not (case.description or '').strip():
                case.description = (
                    'A different project for each subject. '
                    'Enter a separate project title for every subject.'
                )
                changed.append('description')
        if changed:
            case.save(update_fields=changed)


class Migration(migrations.Migration):

    dependencies = [
        ('portal', '0026_gp_invitation_letter'),
    ]

    operations = [
        migrations.AddField(
            model_name='projectcase',
            name='description',
            field=models.TextField(
                blank=True,
                help_text='Shown on the student GP project form when this case is listed or selected.',
            ),
        ),
        migrations.AddField(
            model_name='projectcase',
            name='extra_marks_percent',
            field=models.DecimalField(
                decimal_places=2,
                default=0,
                help_text='Extra marks added on each subject marksheet total, as a percentage of the program total.',
                max_digits=5,
            ),
        ),
        migrations.RunPython(seed_case_settings, migrations.RunPython.noop),
    ]
