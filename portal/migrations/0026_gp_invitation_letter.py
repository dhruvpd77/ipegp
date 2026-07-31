# Generated manually for GP Invitation Letter models.

from django.conf import settings
from django.db import migrations, models
import django.db.models.deletion


class Migration(migrations.Migration):

    dependencies = [
        ('portal', '0025_permanent_external_profile'),
    ]

    operations = [
        migrations.CreateModel(
            name='GPInvitationBatch',
            fields=[
                ('id', models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name='ID')),
                ('letter_date', models.CharField(help_text='Invitation date e.g. 21st March, 2023', max_length=100)),
                ('subject_line', models.CharField(default='Appointment as an External Examiner for conducting Project Examination of B.E. Semester-III-2023', max_length=400)),
                ('subject_name', models.CharField(help_text='Subject name shown on the letter (entered in form)', max_length=250)),
                ('exam_date', models.CharField(help_text='Exam date inside schedule box', max_length=100)),
                ('branch', models.CharField(default='CE/IT/CSD/AIML/AIDS/RAI/CSE', max_length=200)),
                ('exam_time', models.CharField(default='09:00 AM Onwards', max_length=100)),
                ('excel_file', models.FileField(blank=True, upload_to='gp_invitation_excels/')),
                ('created_at', models.DateTimeField(auto_now_add=True)),
                ('created_by', models.ForeignKey(blank=True, null=True, on_delete=django.db.models.deletion.SET_NULL, related_name='gp_invitation_batches_created', to=settings.AUTH_USER_MODEL)),
                ('department', models.ForeignKey(blank=True, null=True, on_delete=django.db.models.deletion.CASCADE, related_name='gp_invitation_batches', to='portal.department')),
            ],
            options={
                'ordering': ['-created_at'],
            },
        ),
        migrations.CreateModel(
            name='GPInvitationSignature',
            fields=[
                ('id', models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name='ID')),
                ('signature', models.ImageField(blank=True, upload_to='gp_invitation_signatures/')),
                ('advisor_title', models.CharField(default='Advisor', max_length=100)),
                ('advisor_name', models.CharField(default='(Mr Rohit Patel)', max_length=150)),
                ('updated_at', models.DateTimeField(auto_now=True)),
                ('department', models.OneToOneField(blank=True, null=True, on_delete=django.db.models.deletion.CASCADE, related_name='gp_invitation_signature', to='portal.department')),
                ('updated_by', models.ForeignKey(blank=True, null=True, on_delete=django.db.models.deletion.SET_NULL, related_name='gp_invitation_signatures_updated', to=settings.AUTH_USER_MODEL)),
            ],
            options={
                'verbose_name': 'GP Invitation Signature',
                'verbose_name_plural': 'GP Invitation Signatures',
            },
        ),
        migrations.CreateModel(
            name='GPInvitationFaculty',
            fields=[
                ('id', models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name='ID')),
                ('name', models.CharField(max_length=200)),
                ('designation', models.CharField(blank=True, max_length=200)),
                ('college_name', models.CharField(blank=True, max_length=300, verbose_name='Organization')),
                ('city_state', models.CharField(blank=True, max_length=200)),
                ('email', models.EmailField(blank=True, max_length=254)),
                ('sort_order', models.PositiveIntegerField(default=0)),
                ('batch', models.ForeignKey(on_delete=django.db.models.deletion.CASCADE, related_name='faculties', to='portal.gpinvitationbatch')),
            ],
            options={
                'ordering': ['sort_order', 'name'],
            },
        ),
    ]
