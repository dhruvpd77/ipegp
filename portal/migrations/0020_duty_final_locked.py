from django.conf import settings
from django.db import migrations, models
import django.db.models.deletion


class Migration(migrations.Migration):

    dependencies = [
        migrations.swappable_dependency(settings.AUTH_USER_MODEL),
        ('portal', '0019_invitation_subject_scoped'),
    ]

    operations = [
        migrations.AddField(
            model_name='facultydutyassignment',
            name='final_locked',
            field=models.BooleanField(
                default=False,
                help_text='Admin Save and Final Lock — hides this duty from external faculty Marks Entry.',
            ),
        ),
        migrations.AddField(
            model_name='facultydutyassignment',
            name='final_locked_at',
            field=models.DateTimeField(blank=True, null=True),
        ),
        migrations.AddField(
            model_name='facultydutyassignment',
            name='final_locked_by',
            field=models.ForeignKey(
                blank=True,
                null=True,
                on_delete=django.db.models.deletion.SET_NULL,
                related_name='duty_final_locked',
                to=settings.AUTH_USER_MODEL,
            ),
        ),
        migrations.AddField(
            model_name='gpdutyassignment',
            name='final_locked',
            field=models.BooleanField(
                default=False,
                help_text='Admin Save and Final Lock — hides this duty from external faculty Marks Entry.',
            ),
        ),
        migrations.AddField(
            model_name='gpdutyassignment',
            name='final_locked_at',
            field=models.DateTimeField(blank=True, null=True),
        ),
        migrations.AddField(
            model_name='gpdutyassignment',
            name='final_locked_by',
            field=models.ForeignKey(
                blank=True,
                null=True,
                on_delete=django.db.models.deletion.SET_NULL,
                related_name='gp_duty_final_locked',
                to=settings.AUTH_USER_MODEL,
            ),
        ),
    ]
