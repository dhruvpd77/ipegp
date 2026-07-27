# Generated manually for PermanentExternalProfile + backfill verified.

from django.db import migrations, models
import django.db.models.deletion


def backfill_permanent_profiles(apps, schema_editor):
    Submission = apps.get_model('portal', 'ExternalRegistrationSubmission')
    Permanent = apps.get_model('portal', 'PermanentExternalProfile')

    def norm(v):
        return (v or '').strip().lower()

    for sub in Submission.objects.filter(is_verified=True).iterator():
        data = sub.field_data or {}
        email = norm(data.get('email_address') or data.get('email'))
        if not email or '@' not in email:
            continue
        name = (data.get('examiner_name_bank') or data.get('examiner_name') or '').strip()
        college = (data.get('organization') or data.get('college_name') or '').strip()
        contact = (data.get('contact_no') or '').strip()
        designation = (data.get('designation') or '').strip()
        subject = (data.get('subject') or data.get('subject_name') or '').strip()
        photo = (data.get('photograph') or data.get('photo') or '').strip()
        passbook = (data.get('bank_passbook_photo') or '').strip()

        profile = Permanent.objects.filter(email__iexact=email).first()
        if not profile:
            Permanent.objects.create(
                email=email,
                name=name,
                college_name=college,
                contact_no=contact,
                designation=designation,
                subject=subject,
                field_data=data,
                photograph=photo,
                bank_passbook_photo=passbook,
                first_verified_at=sub.verified_at,
                last_verified_at=sub.verified_at,
                last_submission_id=sub.pk,
                times_registered=1,
            )
        else:
            profile.name = name or profile.name
            profile.college_name = college or profile.college_name
            profile.contact_no = contact or profile.contact_no
            profile.designation = designation or profile.designation
            profile.subject = subject or profile.subject
            profile.field_data = data or profile.field_data
            profile.photograph = photo or profile.photograph
            profile.bank_passbook_photo = passbook or profile.bank_passbook_photo
            profile.last_verified_at = sub.verified_at or profile.last_verified_at
            profile.last_submission_id = sub.pk
            if not profile.first_verified_at:
                profile.first_verified_at = sub.verified_at
            profile.save()


def noop_reverse(apps, schema_editor):
    pass


class Migration(migrations.Migration):

    dependencies = [
        ('portal', '0024_faculty_college_name'),
    ]

    operations = [
        migrations.CreateModel(
            name='PermanentExternalProfile',
            fields=[
                ('id', models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name='ID')),
                ('email', models.EmailField(db_index=True, max_length=254, unique=True)),
                ('name', models.CharField(blank=True, max_length=200)),
                ('college_name', models.CharField(blank=True, max_length=300)),
                ('contact_no', models.CharField(blank=True, max_length=30)),
                ('designation', models.CharField(blank=True, max_length=200)),
                ('subject', models.CharField(blank=True, max_length=200)),
                ('field_data', models.JSONField(blank=True, default=dict)),
                ('photograph', models.CharField(blank=True, max_length=500)),
                ('bank_passbook_photo', models.CharField(blank=True, max_length=500)),
                ('first_verified_at', models.DateTimeField(blank=True, null=True)),
                ('last_verified_at', models.DateTimeField(blank=True, null=True)),
                ('times_registered', models.PositiveIntegerField(default=1)),
                ('created_at', models.DateTimeField(auto_now_add=True)),
                ('updated_at', models.DateTimeField(auto_now=True)),
                ('last_submission', models.ForeignKey(
                    blank=True, null=True, on_delete=django.db.models.deletion.SET_NULL,
                    related_name='permanent_profiles', to='portal.externalregistrationsubmission',
                )),
            ],
            options={
                'verbose_name': 'Permanent External Profile',
                'verbose_name_plural': 'Permanent External Profiles',
                'ordering': ['name', 'email'],
            },
        ),
        migrations.RunPython(backfill_permanent_profiles, noop_reverse),
    ]
