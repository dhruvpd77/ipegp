import secrets

from django.contrib.auth.models import AbstractUser, BaseUserManager
from django.db import models
from django.utils import timezone


def generate_four_digit_password():
    """Generate a random 4-digit numeric password (1000–9999)."""
    return str(secrets.randbelow(9000) + 1000)


class UserManager(BaseUserManager):
    def create_user(self, username, password=None, **extra_fields):
        if not username:
            raise ValueError('Username is required')
        user = self.model(username=username, **extra_fields)
        user.set_password(password)
        user.save(using=self._db)
        return user

    def create_superuser(self, username, password=None, **extra_fields):
        extra_fields.setdefault('is_staff', True)
        extra_fields.setdefault('is_superuser', True)
        extra_fields.setdefault('role', 'SUPER_ADMIN')
        return self.create_user(username, password, **extra_fields)


class User(AbstractUser):
    objects = UserManager()
    class Role(models.TextChoices):
        SUPER_ADMIN = 'SUPER_ADMIN', 'Super Admin'
        SEMESTER_ADMIN = 'SEMESTER_ADMIN', 'Semester Admin'
        DEPARTMENT_ADMIN = 'DEPARTMENT_ADMIN', 'Department Admin'
        FACULTY = 'FACULTY', 'Faculty'
        STUDENT = 'STUDENT', 'Student'

    role = models.CharField(max_length=20, choices=Role.choices, default=Role.STUDENT)
    phone = models.CharField(max_length=15, blank=True)

    def __str__(self):
        return f"{self.username} ({self.get_role_display()})"


class Semester(models.Model):
    name = models.CharField(max_length=100)
    academic_year = models.CharField(max_length=20)
    is_active = models.BooleanField(default=True)
    created_by = models.ForeignKey(User, on_delete=models.SET_NULL, null=True, related_name='semesters_created')
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['-created_at']

    def __str__(self):
        return f"{self.name} ({self.academic_year})"


class SemesterAdminAssignment(models.Model):
    user = models.OneToOneField(User, on_delete=models.CASCADE, related_name='semester_admin_assignment')
    semester = models.ForeignKey(Semester, on_delete=models.CASCADE, related_name='admins')
    assigned_at = models.DateTimeField(auto_now_add=True)

    def __str__(self):
        return f"{self.user.username} - {self.semester.name}"


class Department(models.Model):
    name = models.CharField(max_length=100)
    code = models.CharField(max_length=20, blank=True)
    semester = models.ForeignKey(Semester, on_delete=models.CASCADE, related_name='departments')
    sheet_semester_label = models.CharField(
        max_length=150, blank=True,
        help_text='Displayed on attendance sheet e.g. III- ODD-2025',
    )
    sheet_department_label = models.CharField(
        max_length=150, blank=True,
        help_text='Displayed on attendance sheet e.g. SY- CE\\IT- 1',
    )
    gp_submission_deadline = models.DateTimeField(
        null=True, blank=True,
        help_text='After this date and time students cannot submit or edit GP projects.',
    )
    created_by = models.ForeignKey(User, on_delete=models.SET_NULL, null=True, related_name='departments_created')
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        unique_together = ['name', 'semester']
        ordering = ['name']

    def __str__(self):
        return f"{self.name} - {self.semester.name}"


class DepartmentAdminAssignment(models.Model):
    user = models.OneToOneField(User, on_delete=models.CASCADE, related_name='department_admin_assignment')
    department = models.ForeignKey(Department, on_delete=models.CASCADE, related_name='admins')
    assigned_at = models.DateTimeField(auto_now_add=True)

    def __str__(self):
        return f"{self.user.username} - {self.department.name}"


class Subject(models.Model):
    class SubjectType(models.TextChoices):
        THEORY = 'THEORY', 'Theory'
        PRACTICAL = 'PRACTICAL', 'Practical'

    name = models.CharField(max_length=150)
    code = models.CharField(max_length=20, blank=True)
    subject_type = models.CharField(
        max_length=10,
        choices=SubjectType.choices,
        default=SubjectType.THEORY,
    )
    semester = models.ForeignKey(Semester, on_delete=models.CASCADE, related_name='subjects')
    department = models.ForeignKey(
        Department, on_delete=models.CASCADE, null=True, blank=True,
        related_name='subjects',
        help_text='Leave blank for semester-wide subject'
    )
    max_marks_ipe = models.PositiveIntegerField(default=25)
    max_marks_gp = models.PositiveIntegerField(default=50)
    max_group_members = models.PositiveIntegerField(
        default=3,
        help_text='Maximum students allowed in one GP group for this subject.',
    )
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['name']

    def __str__(self):
        scope = self.department.name if self.department else 'All Departments'
        return f"{self.name} ({scope})"


class Faculty(models.Model):
    name = models.CharField(max_length=150)
    mentor_code = models.CharField(max_length=50, blank=True)
    email = models.EmailField(blank=True)
    phone = models.CharField(max_length=15, blank=True)
    college_name = models.CharField(
        max_length=300,
        blank=True,
        default='',
        help_text='College / organization (mainly for external examiners).',
    )
    department = models.ForeignKey(Department, on_delete=models.CASCADE, related_name='faculty_members')
    is_external = models.BooleanField(
        default=False,
        help_text='External examiner — may share login if matched to existing faculty.',
    )
    user = models.OneToOneField(User, on_delete=models.SET_NULL, null=True, blank=True, related_name='faculty_profile')
    credentials_generated = models.BooleanField(default=False)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        verbose_name_plural = 'Faculty'
        ordering = ['name']

    def __str__(self):
        return self.name

    @staticmethod
    def generate_password():
        return generate_four_digit_password()


class Student(models.Model):
    roll_no = models.CharField(max_length=20)
    name = models.CharField(max_length=150)
    enrollment_no = models.CharField(max_length=20, unique=True)
    branch = models.CharField(max_length=50)
    batch = models.CharField(max_length=20)
    mentor = models.CharField(max_length=100, blank=True)
    student_phone = models.CharField(max_length=15, blank=True)
    parent_contact = models.CharField(max_length=15, blank=True)
    department = models.ForeignKey(Department, on_delete=models.CASCADE, related_name='students')
    user = models.OneToOneField(User, on_delete=models.SET_NULL, null=True, blank=True, related_name='student_profile')
    credentials_generated = models.BooleanField(default=False)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['batch', 'roll_no']

    def __str__(self):
        return f"{self.name} ({self.enrollment_no})"

    @staticmethod
    def generate_password():
        return generate_four_digit_password()


class MarksheetTemplate(models.Model):
    class ExamType(models.TextChoices):
        IPE = 'IPE', 'IPE Marksheet'
        GP = 'GP', 'GP Marksheet'

    name = models.CharField(max_length=150)
    exam_type = models.CharField(max_length=5, choices=ExamType.choices)
    subject = models.ForeignKey(Subject, on_delete=models.CASCADE, related_name='marksheet_templates')
    semester = models.ForeignKey(
        Semester, on_delete=models.CASCADE, null=True, blank=True,
        related_name='marksheet_templates',
    )
    department = models.ForeignKey(
        Department, on_delete=models.CASCADE, null=True, blank=True,
        related_name='marksheet_templates',
        help_text='Leave blank for semester-wide template (all departments).',
    )
    template_file = models.FileField(upload_to='marksheet_templates/')
    schema = models.JSONField(default=dict, blank=True)
    created_by = models.ForeignKey(User, on_delete=models.SET_NULL, null=True)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['-created_at']

    def __str__(self):
        scope = self.department.name if self.department else 'All Departments'
        return f'{self.subject.name} - {self.exam_type} ({scope})'


class AttendanceSheetTemplate(models.Model):
    class ExamType(models.TextChoices):
        IPE = 'IPE', 'IPE Attendance Sheet'
        GP = 'GP', 'GP Attendance Sheet'

    name = models.CharField(max_length=150)
    exam_type = models.CharField(max_length=5, choices=ExamType.choices)
    semester = models.ForeignKey(Semester, on_delete=models.CASCADE, related_name='attendance_templates', null=True, blank=True)
    department = models.ForeignKey(Department, on_delete=models.CASCADE, null=True, blank=True, related_name='attendance_templates')
    template_file = models.FileField(upload_to='attendance_templates/')
    created_by = models.ForeignKey(User, on_delete=models.SET_NULL, null=True)
    created_at = models.DateTimeField(auto_now_add=True)

    def __str__(self):
        return f'{self.name} ({self.exam_type})'


class SubjectSyllabus(models.Model):
    """Subject-wise syllabus document (PDF / Word) for faculty."""
    subject = models.ForeignKey(Subject, on_delete=models.CASCADE, related_name='syllabi')
    semester = models.ForeignKey(Semester, on_delete=models.CASCADE, related_name='syllabi')
    department = models.ForeignKey(
        Department, on_delete=models.CASCADE, null=True, blank=True,
        related_name='syllabi',
        help_text='Leave blank for semester-wide (all departments).',
    )
    title = models.CharField(max_length=200, blank=True)
    file = models.FileField(upload_to='syllabus/')
    created_by = models.ForeignKey(User, on_delete=models.SET_NULL, null=True)
    is_active = models.BooleanField(default=True)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['subject__name', '-created_at']
        verbose_name_plural = 'Subject syllabi'

    def __str__(self):
        return f'{self.subject.name} Syllabus'

    @property
    def display_title(self):
        return self.title or f'{self.subject.name} Syllabus'

    @property
    def file_ext(self):
        name = (self.file.name or '').lower()
        if name.endswith('.pdf'):
            return 'PDF'
        if name.endswith('.docx'):
            return 'DOCX'
        if name.endswith('.doc'):
            return 'DOC'
        return 'FILE'


class SubjectPaper(models.Model):
    """Phase-wise IPE/GP question papers (PDF / Word) per subject."""
    subject = models.ForeignKey(Subject, on_delete=models.CASCADE, related_name='papers')
    semester = models.ForeignKey(Semester, on_delete=models.CASCADE, related_name='papers')
    department = models.ForeignKey(
        Department, on_delete=models.CASCADE, null=True, blank=True,
        related_name='papers',
        help_text='Leave blank for semester-wide (all departments).',
    )
    phase = models.PositiveSmallIntegerField(help_text='Paper phase e.g. 1, 2, 3')
    title = models.CharField(max_length=200, blank=True)
    file = models.FileField(upload_to='papers/')
    created_by = models.ForeignKey(User, on_delete=models.SET_NULL, null=True)
    is_active = models.BooleanField(default=True)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['subject__name', 'phase']
        unique_together = ['subject', 'semester', 'department', 'phase']

    def __str__(self):
        return f'{self.subject.name} — Phase {self.phase}'

    @property
    def display_title(self):
        return self.title or f'Phase {self.phase} — {self.subject.name}'

    @property
    def file_ext(self):
        name = (self.file.name or '').lower()
        if name.endswith('.pdf'):
            return 'PDF'
        if name.endswith('.docx'):
            return 'DOCX'
        if name.endswith('.doc'):
            return 'DOC'
        return 'FILE'


class FormTemplate(models.Model):
    name = models.CharField(max_length=150)
    semester = models.ForeignKey(Semester, on_delete=models.CASCADE, related_name='form_templates')
    department = models.ForeignKey(Department, on_delete=models.CASCADE, null=True, blank=True, related_name='form_templates')
    exam_type = models.CharField(max_length=10, choices=[('IPE', 'IPE'), ('GP', 'GP')], default='GP')
    uploaded_file = models.FileField(upload_to='form_templates/', blank=True)
    created_by = models.ForeignKey(User, on_delete=models.SET_NULL, null=True)
    created_at = models.DateTimeField(auto_now_add=True)

    def __str__(self):
        return f"{self.name} ({self.exam_type})"


class FormField(models.Model):
    class FieldScope(models.TextChoices):
        GROUP = 'GROUP', 'Group Information'
        MEMBER = 'MEMBER', 'Individual / Member Information'

    class FieldType(models.TextChoices):
        TEXT = 'text', 'Text'
        TEXTAREA = 'textarea', 'Textarea'
        NUMBER = 'number', 'Number'
        EMAIL = 'email', 'Email'
        YES_NO = 'yes_no', 'Yes / No'
        SELECT = 'select', 'Dropdown Select'

    template = models.ForeignKey(FormTemplate, on_delete=models.CASCADE, related_name='fields')
    field_name = models.CharField(max_length=150)
    field_label = models.CharField(max_length=200)
    field_scope = models.CharField(max_length=10, choices=FieldScope.choices, default=FieldScope.GROUP)
    field_type = models.CharField(max_length=20, choices=FieldType.choices, default=FieldType.TEXT)
    choices = models.TextField(blank=True, help_text='Comma-separated options for dropdown fields')
    is_required = models.BooleanField(default=True)
    order = models.PositiveIntegerField(default=0)

    class Meta:
        ordering = ['field_scope', 'order']

    def __str__(self):
        return f"{self.field_label} ({self.get_field_scope_display()})"

    def choice_list(self):
        return [c.strip() for c in self.choices.split(',') if c.strip()]


class ProjectCase(models.Model):
    """Selectable cases for GP project submissions."""
    name = models.CharField(max_length=150)
    description = models.TextField(
        blank=True,
        help_text='Shown on the student GP project form when this case is listed or selected.',
    )
    extra_marks_percent = models.DecimalField(
        max_digits=5,
        decimal_places=2,
        default=0,
        help_text='Extra marks added on each subject marksheet total, as a percentage of the program total.',
    )
    semester = models.ForeignKey(Semester, on_delete=models.CASCADE, related_name='project_cases')
    department = models.ForeignKey(Department, on_delete=models.CASCADE, null=True, blank=True, related_name='project_cases')
    is_active = models.BooleanField(default=True)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['name']

    def __str__(self):
        return self.name

    @property
    def extra_percent_label(self):
        """Whole-number percentage for display, or '' when no extra marks are set."""
        value = self.extra_marks_percent
        if value is None:
            return ''
        try:
            number = float(value)
        except (TypeError, ValueError):
            return ''
        if number <= 0:
            return ''
        if abs(number - round(number)) < 0.001:
            return str(int(round(number)))
        return f'{number:.2f}'.rstrip('0').rstrip('.')


class GPGroup(models.Model):
    name = models.CharField(max_length=150, verbose_name='Project Title')
    leader = models.ForeignKey(Student, on_delete=models.CASCADE, related_name='led_groups')
    members = models.ManyToManyField(Student, related_name='gp_groups')
    department = models.ForeignKey(Department, on_delete=models.CASCADE, related_name='gp_groups')
    subject = models.ForeignKey(Subject, on_delete=models.SET_NULL, null=True, blank=True)
    project_case = models.ForeignKey(ProjectCase, on_delete=models.SET_NULL, null=True, blank=True, related_name='groups')
    gender_diversity = models.CharField(max_length=5, blank=True, choices=[('Yes', 'Yes'), ('No', 'No')])
    religion_diversity = models.CharField(max_length=5, blank=True, choices=[('Yes', 'Yes'), ('No', 'No')])
    group_data = models.JSONField(default=dict, blank=True)
    linked_batch_id = models.UUIDField(null=True, blank=True, db_index=True)
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)
    is_submitted = models.BooleanField(default=False)

    def __str__(self):
        return self.name


class GPGroupMemberDetail(models.Model):
    group = models.ForeignKey(GPGroup, on_delete=models.CASCADE, related_name='member_details')
    student = models.ForeignKey(Student, on_delete=models.CASCADE, related_name='gp_member_details')
    gender = models.CharField(max_length=20, blank=True)
    region = models.CharField(max_length=100, blank=True, verbose_name='Area name')
    religion = models.CharField(max_length=50, blank=True)
    member_data = models.JSONField(default=dict, blank=True)

    class Meta:
        unique_together = [('group', 'student')]
        ordering = ['student__roll_no']

    def __str__(self):
        return f"{self.student.name} in {self.group.name}"


class GPGroupFormation(models.Model):
    """Saved GP group split configuration per department and subject selection."""
    department = models.ForeignKey(
        Department, on_delete=models.CASCADE, related_name='gp_formations',
    )
    subject_selection = models.CharField(max_length=200)
    batches_config = models.JSONField(default=dict, blank=True)
    updated_by = models.ForeignKey(
        User, on_delete=models.SET_NULL, null=True, blank=True,
        related_name='gp_formations_updated',
    )
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        unique_together = [('department', 'subject_selection')]
        ordering = ['department__name', 'subject_selection']

    def __str__(self):
        return f'{self.department.name} — {self.subject_selection}'


class FormSubmission(models.Model):
    group = models.ForeignKey(GPGroup, on_delete=models.CASCADE, null=True, blank=True, related_name='submissions')
    student = models.ForeignKey(Student, on_delete=models.CASCADE, null=True, blank=True, related_name='form_submissions')
    template = models.ForeignKey(FormTemplate, on_delete=models.CASCADE, related_name='submissions')
    field_data = models.JSONField(default=dict)
    submitted_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    def __str__(self):
        owner = self.group.name if self.group else self.student.name
        return f"{owner} - {self.template.name}"


class ExternalRegistrationForm(models.Model):
    """Public external examiner registration form — scoped to a semester."""
    title = models.CharField(max_length=200, default='External Examiner Registration')
    semester = models.ForeignKey(Semester, on_delete=models.CASCADE, related_name='external_forms')
    description = models.TextField(blank=True)
    is_active = models.BooleanField(default=True)
    created_by = models.ForeignKey(User, on_delete=models.SET_NULL, null=True, related_name='external_forms_created')
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ['-created_at']

    def __str__(self):
        status = 'Active' if self.is_active else 'Inactive'
        return f'{self.title} — {self.semester.name} ({status})'


class ExternalRegistrationField(models.Model):
    class FieldType(models.TextChoices):
        TEXT = 'text', 'Text'
        TEXTAREA = 'textarea', 'Textarea'
        NUMBER = 'number', 'Number'
        EMAIL = 'email', 'Email'
        DATE = 'date', 'Date'
        PHOTO = 'photo', 'Photograph'
        SELECT = 'select', 'Dropdown'

    form = models.ForeignKey(ExternalRegistrationForm, on_delete=models.CASCADE, related_name='fields')
    field_name = models.CharField(max_length=150)
    field_label = models.CharField(max_length=250)
    field_type = models.CharField(max_length=20, choices=FieldType.choices, default=FieldType.TEXT)
    choices = models.TextField(blank=True, help_text='Comma-separated options for dropdown fields')
    help_text = models.CharField(max_length=300, blank=True)
    is_required = models.BooleanField(default=True)
    order = models.PositiveIntegerField(default=0)

    class Meta:
        ordering = ['order', 'pk']

    def __str__(self):
        return self.field_label

    def choice_list(self):
        return [c.strip() for c in self.choices.split(',') if c.strip()]


class ExternalRegistrationSubmission(models.Model):
    form = models.ForeignKey(ExternalRegistrationForm, on_delete=models.CASCADE, related_name='submissions')
    field_data = models.JSONField(default=dict)
    submitted_at = models.DateTimeField(auto_now_add=True)
    is_accepted = models.BooleanField(
        default=False,
        help_text='Accepted responses can be used for invitation letters and Excel export.',
    )
    accepted_at = models.DateTimeField(null=True, blank=True)
    accepted_by = models.ForeignKey(
        User, on_delete=models.SET_NULL, null=True, blank=True,
        related_name='external_submissions_accepted',
    )
    is_verified = models.BooleanField(
        default=False,
        help_text='External examiner verified their registration details on their profile.',
    )
    verified_at = models.DateTimeField(null=True, blank=True)
    profile_updated_at = models.DateTimeField(
        null=True, blank=True,
        help_text='Last time the examiner updated details from My Profile.',
    )

    class Meta:
        ordering = ['-submitted_at']

    def __str__(self):
        name = self.field_data.get('examiner_name_bank') or self.field_data.get('examiner_name') or f'Submission #{self.pk}'
        return f'{name} — {self.form.semester.name}'

    def display_value(self, field_name):
        return self.field_data.get(field_name, '—')

    @property
    def display_name(self):
        data = self.field_data or {}
        return (data.get('examiner_name_bank') or data.get('examiner_name') or f'Submission #{self.pk}').strip()

    @property
    def display_college(self):
        data = self.field_data or {}
        return (data.get('organization') or data.get('college_name') or '').strip()

    @property
    def display_email(self):
        """Prefer Email Address (unique ID), then Email contact field."""
        data = self.field_data or {}
        return (data.get('email_address') or data.get('email') or '').strip()

    @property
    def display_contact(self):
        return ((self.field_data or {}).get('contact_no') or '').strip()

    @property
    def display_subject(self):
        data = self.field_data or {}
        return (
            data.get('subject')
            or data.get('subject_name')
            or data.get('preferred_subject')
            or ''
        ).strip()

    def as_invitation_row(self):
        """Map response fields to invitation letter Excel-style row."""
        data = self.field_data or {}
        return {
            'name': self.display_name,
            'designation': (data.get('designation') or '').strip(),
            'college_name': self.display_college,
            'city_state': (data.get('city_state') or data.get('address') or '').strip(),
            'email': self.display_email,
        }

    @property
    def photograph_path(self):
        data = self.field_data or {}
        return (data.get('photograph') or data.get('photo') or '').strip()

    @property
    def bank_passbook_path(self):
        return ((self.field_data or {}).get('bank_passbook_photo') or '').strip()

    def media_url(self, path):
        """Build /media/ URL from stored field_data path."""
        if not path:
            return ''
        clean = str(path).strip().lstrip('/')
        if clean.startswith('media/'):
            clean = clean[6:]
        return f'/media/{clean}'

    @property
    def photograph_url(self):
        return self.media_url(self.photograph_path)

    @property
    def bank_passbook_url(self):
        return self.media_url(self.bank_passbook_path)


class PermanentExternalProfile(models.Model):
    """
    Permanent store of verified external examiner details (unique by email).
    Used for History of External and returning-examiner prefill on Become External.
    """
    email = models.EmailField(unique=True, db_index=True)
    name = models.CharField(max_length=200, blank=True)
    college_name = models.CharField(max_length=300, blank=True)
    contact_no = models.CharField(max_length=30, blank=True)
    designation = models.CharField(max_length=200, blank=True)
    subject = models.CharField(max_length=200, blank=True)
    field_data = models.JSONField(default=dict, blank=True)
    photograph = models.CharField(max_length=500, blank=True)
    bank_passbook_photo = models.CharField(max_length=500, blank=True)
    first_verified_at = models.DateTimeField(null=True, blank=True)
    last_verified_at = models.DateTimeField(null=True, blank=True)
    last_submission = models.ForeignKey(
        ExternalRegistrationSubmission,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='permanent_profiles',
    )
    times_registered = models.PositiveIntegerField(default=1)
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ['name', 'email']
        verbose_name = 'Permanent External Profile'
        verbose_name_plural = 'Permanent External Profiles'

    def __str__(self):
        return f'{self.name or self.email} ({self.email})'

    def media_url(self, path):
        if not path:
            return ''
        clean = str(path).strip().lstrip('/')
        if clean.startswith('media/'):
            clean = clean[6:]
        return f'/media/{clean}'

    @property
    def photograph_url(self):
        return self.media_url(self.photograph or (self.field_data or {}).get('photograph', ''))

    @property
    def bank_passbook_url(self):
        return self.media_url(
            self.bank_passbook_photo or (self.field_data or {}).get('bank_passbook_photo', '')
        )

    @property
    def display_email(self):
        return self.email

    @property
    def display_name(self):
        return self.name or self.email

    @property
    def display_college(self):
        return self.college_name or (self.field_data or {}).get('organization', '')

    @property
    def display_contact(self):
        return self.contact_no or (self.field_data or {}).get('contact_no', '')

    @property
    def display_subject(self):
        return self.subject or (self.field_data or {}).get('subject', '')

    @property
    def display_designation(self):
        return self.designation or (self.field_data or {}).get('designation', '')


class FacultySubjectAssignment(models.Model):
    """Assign subject faculty per batch (e.g. DVP → A1 PYTHON-II)."""
    department = models.ForeignKey(Department, on_delete=models.CASCADE, related_name='subject_assignments')
    batch = models.CharField(max_length=20)
    subject = models.ForeignKey(Subject, on_delete=models.CASCADE, related_name='faculty_assignments')
    faculty = models.ForeignKey(Faculty, on_delete=models.CASCADE, related_name='subject_assignments')
    assigned_by = models.ForeignKey(User, on_delete=models.SET_NULL, null=True, related_name='subject_assignments_made')
    is_active = models.BooleanField(default=True)
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ['batch', 'subject__name']
        unique_together = ['department', 'batch', 'subject']

    def __str__(self):
        return f'{self.faculty.name} — {self.subject.name} / {self.batch}'


class DutyScheduleUpload(models.Model):
    """Uploaded IPE/GP duty schedule Excel."""
    department = models.ForeignKey(Department, on_delete=models.CASCADE, related_name='duty_uploads')
    schedule_file = models.FileField(upload_to='duty_schedules/')
    uploaded_by = models.ForeignKey(User, on_delete=models.SET_NULL, null=True)
    summary = models.JSONField(default=dict, blank=True)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['-created_at']

    def __str__(self):
        return f'Duty schedule — {self.department.name} ({self.created_at:%d %b %Y})'


class FacultyDutyAssignment(models.Model):
    """Assign faculty (internal or external) to conduct IPE/GP for a subject, batch, and date."""
    class ExamType(models.TextChoices):
        IPE = 'IPE', 'IPE'
        GP = 'GP', 'GP'

    class DutyRole(models.TextChoices):
        INTERNAL = 'INTERNAL', 'Internal'
        EXTERNAL = 'EXTERNAL', 'External'

    faculty = models.ForeignKey(Faculty, on_delete=models.CASCADE, related_name='duty_assignments')
    department = models.ForeignKey(Department, on_delete=models.CASCADE, related_name='duty_assignments')
    subject = models.ForeignKey(Subject, on_delete=models.CASCADE, related_name='duty_assignments')
    exam_type = models.CharField(max_length=5, choices=ExamType.choices)
    duty_role = models.CharField(max_length=10, choices=DutyRole.choices, default=DutyRole.INTERNAL)
    batch = models.CharField(max_length=20, help_text='Batch division e.g. A1')
    duty_date = models.DateField()
    time_slot = models.CharField(max_length=80, blank=True)
    room_no = models.CharField(max_length=50, blank=True)
    schedule_upload = models.ForeignKey(
        DutyScheduleUpload, on_delete=models.SET_NULL, null=True, blank=True,
        related_name='duties',
    )
    assigned_by = models.ForeignKey(User, on_delete=models.SET_NULL, null=True, related_name='duties_assigned')
    is_active = models.BooleanField(default=True)
    marks_locked = models.BooleanField(
        default=False,
        help_text='When set, faculty and department admin cannot edit marks.',
    )
    marks_saved_at = models.DateTimeField(null=True, blank=True)
    marks_locked_at = models.DateTimeField(null=True, blank=True)
    marks_locked_by = models.ForeignKey(
        User, on_delete=models.SET_NULL, null=True, blank=True,
        related_name='duty_marks_locked',
    )
    final_locked = models.BooleanField(
        default=False,
        help_text='Admin Save and Final Lock — hides this duty from external faculty Marks Entry.',
    )
    final_locked_at = models.DateTimeField(null=True, blank=True)
    final_locked_by = models.ForeignKey(
        User, on_delete=models.SET_NULL, null=True, blank=True,
        related_name='duty_final_locked',
    )
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['-duty_date', 'batch']
        unique_together = [
            'faculty', 'department', 'subject', 'exam_type', 'batch', 'duty_date', 'duty_role',
        ]

    def __str__(self):
        return (
            f'{self.faculty.name} ({self.get_duty_role_display()}) — '
            f'{self.exam_type} {self.subject.name} {self.batch} ({self.duty_date})'
        )


class GPDutyAssignment(models.Model):
    """GP duty per formation split — internal + external faculty on one row."""
    department = models.ForeignKey(Department, on_delete=models.CASCADE, related_name='gp_duty_assignments')
    subject_selection = models.CharField(max_length=200)
    subject = models.ForeignKey(Subject, on_delete=models.CASCADE, related_name='gp_duty_assignments')
    batch = models.CharField(max_length=20)
    split_index = models.PositiveSmallIntegerField()
    group_ids = models.JSONField(default=list, blank=True)
    internal_faculty = models.ForeignKey(
        Faculty, on_delete=models.SET_NULL, null=True, blank=True,
        related_name='gp_internal_duties',
    )
    internal_faculty_other = models.CharField(max_length=200, blank=True)
    external_faculty_name = models.CharField(max_length=200, blank=True)
    external_faculty = models.ForeignKey(
        Faculty, on_delete=models.SET_NULL, null=True, blank=True,
        related_name='gp_external_duties',
    )
    duty_date = models.DateField()
    room_no = models.CharField(max_length=50, blank=True)
    assigned_by = models.ForeignKey(
        User, on_delete=models.SET_NULL, null=True, blank=True,
        related_name='gp_duties_assigned',
    )
    marks_locked = models.BooleanField(
        default=False,
        help_text='When set, faculty cannot edit marks for this GP split duty.',
    )
    marks_saved_at = models.DateTimeField(null=True, blank=True)
    marks_locked_at = models.DateTimeField(null=True, blank=True)
    marks_locked_by = models.ForeignKey(
        User, on_delete=models.SET_NULL, null=True, blank=True,
        related_name='gp_duty_marks_locked',
    )
    final_locked = models.BooleanField(
        default=False,
        help_text='Admin Save and Final Lock — hides this duty from external faculty Marks Entry.',
    )
    final_locked_at = models.DateTimeField(null=True, blank=True)
    final_locked_by = models.ForeignKey(
        User, on_delete=models.SET_NULL, null=True, blank=True,
        related_name='gp_duty_final_locked',
    )
    is_active = models.BooleanField(default=True)
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ['-duty_date', 'batch', 'split_index']

    @property
    def split_display(self):
        gids = ', '.join(self.group_ids or [])
        return f'{self.batch} ({gids})' if gids else self.batch

    @property
    def internal_display_name(self):
        if self.internal_faculty_id:
            return self.internal_faculty.name
        return self.internal_faculty_other or '—'

    def __str__(self):
        return f'GP {self.split_display} — {self.internal_display_name} ({self.duty_date})'


class ExamSession(models.Model):
    class ExamType(models.TextChoices):
        IPE = 'IPE', 'Internal Practical Examination'
        GP = 'GP', 'Group Project Evaluation'

    name = models.CharField(max_length=150)
    exam_type = models.CharField(max_length=5, choices=ExamType.choices)
    subject = models.ForeignKey(Subject, on_delete=models.CASCADE, related_name='exam_sessions')
    department = models.ForeignKey(Department, on_delete=models.CASCADE, related_name='exam_sessions')
    date = models.DateField(null=True, blank=True)
    is_active = models.BooleanField(default=True)
    created_at = models.DateTimeField(auto_now_add=True)

    def __str__(self):
        return f"{self.name} - {self.exam_type}"


class MarkEntry(models.Model):
    student = models.ForeignKey(Student, on_delete=models.CASCADE, related_name='marks')
    exam_session = models.ForeignKey(
        ExamSession, on_delete=models.CASCADE, null=True, blank=True, related_name='marks',
    )
    duty_assignment = models.ForeignKey(
        FacultyDutyAssignment, on_delete=models.CASCADE, null=True, blank=True,
        related_name='mark_entries',
    )
    gp_duty_assignment = models.ForeignKey(
        'GPDutyAssignment', on_delete=models.CASCADE, null=True, blank=True,
        related_name='mark_entries',
    )
    marks_obtained = models.DecimalField(max_digits=5, decimal_places=2, default=0)
    mark_data = models.JSONField(default=dict, blank=True)
    remarks = models.CharField(max_length=255, blank=True)
    entered_by = models.ForeignKey(User, on_delete=models.SET_NULL, null=True, related_name='marks_entered')
    entered_at = models.DateTimeField(auto_now=True)

    class Meta:
        constraints = [
            models.UniqueConstraint(
                fields=['student', 'exam_session'],
                condition=models.Q(exam_session__isnull=False),
                name='unique_mark_per_exam_session',
            ),
            models.UniqueConstraint(
                fields=['student', 'duty_assignment'],
                condition=models.Q(duty_assignment__isnull=False),
                name='unique_mark_per_duty',
            ),
            models.UniqueConstraint(
                fields=['student', 'gp_duty_assignment'],
                condition=models.Q(gp_duty_assignment__isnull=False),
                name='unique_mark_per_gp_duty',
            ),
        ]

    def __str__(self):
        return f"{self.student.enrollment_no} - {self.marks_obtained}"


class GeneratedCredential(models.Model):
    user = models.ForeignKey(User, on_delete=models.CASCADE, related_name='credentials')
    plain_password = models.CharField(max_length=50)
    generated_by = models.ForeignKey(User, on_delete=models.SET_NULL, null=True, related_name='credentials_generated')
    generated_at = models.DateTimeField(default=timezone.now)

    def __str__(self):
        return f"{self.user.username}"


class IPEInvitationBatch(models.Model):
    """Common letter fields for a set of IPE external examiner invitation letters."""
    subject = models.ForeignKey(
        Subject, on_delete=models.CASCADE, null=True, blank=True,
        related_name='ipe_invitation_batches',
    )
    department = models.ForeignKey(
        Department, on_delete=models.CASCADE, null=True, blank=True,
        related_name='ipe_invitation_batches',
    )
    letter_date = models.CharField(max_length=100, help_text='e.g. 17 Feb. 2025')
    subject_line = models.CharField(
        max_length=400,
        default='Appointment as an External Examiner for conducting Internal Practical Examination of B.E. Semester-III',
    )
    subject_name = models.CharField(max_length=250)
    practical_date = models.CharField(max_length=100, help_text='e.g. 20 February 2025')
    branch = models.CharField(max_length=200, default='CE/IT/CSD/AIML/AIDS/RAI/CSE/CST/CSIT/CEA')
    exam_time = models.CharField(max_length=100, default='9:00 am onwards')
    excel_file = models.FileField(upload_to='invitation_excels/', blank=True)
    created_by = models.ForeignKey(
        User, on_delete=models.SET_NULL, null=True, blank=True,
        related_name='ipe_invitation_batches_created',
    )
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['-created_at']

    def __str__(self):
        label = self.subject.name if self.subject_id else self.subject_name
        return f'IPE Invite — {label} ({self.practical_date})'


class IPEInvitationSignature(models.Model):
    """Admin-managed signature for invitation letters (one per subject)."""
    subject = models.OneToOneField(
        Subject, on_delete=models.CASCADE, null=True, blank=True,
        related_name='ipe_invitation_signature',
    )
    signature = models.ImageField(upload_to='invitation_signatures/', blank=True)
    advisor_title = models.CharField(max_length=100, default='Advisor')
    advisor_name = models.CharField(max_length=150, default='(Mr Rohit Patel)')
    updated_by = models.ForeignKey(
        User, on_delete=models.SET_NULL, null=True, blank=True,
        related_name='ipe_invitation_signatures_updated',
    )
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        verbose_name = 'IPE Invitation Signature'
        verbose_name_plural = 'IPE Invitation Signatures'

    def __str__(self):
        subj = self.subject.name if self.subject_id else 'Global'
        return f'Signature — {subj} — {self.advisor_name}'

    @classmethod
    def get_for_subject(cls, subject):
        if not subject:
            return None
        obj, _ = cls.objects.get_or_create(subject=subject)
        return obj


class IPEInvitationFaculty(models.Model):
    """One external examiner row from the uploaded Excel."""
    batch = models.ForeignKey(IPEInvitationBatch, on_delete=models.CASCADE, related_name='faculties')
    name = models.CharField(max_length=200)
    designation = models.CharField(max_length=200, blank=True)
    college_name = models.CharField(max_length=300, blank=True)
    city_state = models.CharField(max_length=200, blank=True)
    email = models.EmailField(blank=True)
    sort_order = models.PositiveIntegerField(default=0)

    class Meta:
        ordering = ['sort_order', 'name']

    def __str__(self):
        return self.name

    @property
    def invite_filename(self):
        safe = ''.join(ch if ch.isalnum() or ch in (' ', '_', '-') else '' for ch in (self.name or 'EXTERNAL'))
        safe = ' '.join(safe.split()).upper() or 'EXTERNAL'
        return f'{safe}_INVITE LETTER.pdf'

    @property
    def thanks_filename(self):
        safe = ''.join(ch if ch.isalnum() or ch in (' ', '_', '-') else '' for ch in (self.name or 'EXTERNAL'))
        safe = ' '.join(safe.split()).upper() or 'EXTERNAL'
        return f'{safe}_THANK LETTER.pdf'


class GPInvitationBatch(models.Model):
    """Common letter fields for GP Project Examination invitation letters (no subject select)."""
    department = models.ForeignKey(
        Department, on_delete=models.CASCADE, null=True, blank=True,
        related_name='gp_invitation_batches',
    )
    letter_date = models.CharField(max_length=100, help_text='Invitation date e.g. 21st March, 2023')
    subject_line = models.CharField(
        max_length=400,
        default='Appointment as an External Examiner for conducting Project Examination of B.E. Semester-III-2023',
    )
    subject_name = models.CharField(
        max_length=250,
        help_text='Subject name shown on the letter (entered in form)',
    )
    exam_date = models.CharField(max_length=100, help_text='Exam date inside schedule box')
    branch = models.CharField(max_length=200, default='CE/IT/CSD/AIML/AIDS/RAI/CSE')
    exam_time = models.CharField(max_length=100, default='09:00 AM Onwards')
    excel_file = models.FileField(upload_to='gp_invitation_excels/', blank=True)
    created_by = models.ForeignKey(
        User, on_delete=models.SET_NULL, null=True, blank=True,
        related_name='gp_invitation_batches_created',
    )
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['-created_at']

    def __str__(self):
        return f'GP Invite — {self.subject_name} ({self.exam_date})'


class GPInvitationSignature(models.Model):
    """Advisor signature for GP invitation letters (one per department, or global)."""
    department = models.OneToOneField(
        Department, on_delete=models.CASCADE, null=True, blank=True,
        related_name='gp_invitation_signature',
    )
    signature = models.ImageField(upload_to='gp_invitation_signatures/', blank=True)
    advisor_title = models.CharField(max_length=100, default='Advisor')
    advisor_name = models.CharField(max_length=150, default='(Mr Rohit Patel)')
    updated_by = models.ForeignKey(
        User, on_delete=models.SET_NULL, null=True, blank=True,
        related_name='gp_invitation_signatures_updated',
    )
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        verbose_name = 'GP Invitation Signature'
        verbose_name_plural = 'GP Invitation Signatures'

    def __str__(self):
        label = self.department.name if self.department_id else 'Global'
        return f'GP Signature — {label} — {self.advisor_name}'

    @classmethod
    def get_for_department(cls, department):
        if department:
            obj, _ = cls.objects.get_or_create(department=department)
            return obj
        obj = cls.objects.filter(department__isnull=True).order_by('pk').first()
        if obj:
            return obj
        return cls.objects.create(department=None)


class GPInvitationFaculty(models.Model):
    """One external examiner row for a GP invitation batch."""
    batch = models.ForeignKey(GPInvitationBatch, on_delete=models.CASCADE, related_name='faculties')
    name = models.CharField(max_length=200)
    designation = models.CharField(max_length=200, blank=True)
    college_name = models.CharField(max_length=300, blank=True, verbose_name='Organization')
    city_state = models.CharField(max_length=200, blank=True)
    email = models.EmailField(blank=True)
    sort_order = models.PositiveIntegerField(default=0)

    class Meta:
        ordering = ['sort_order', 'name']

    def __str__(self):
        return self.name

    @property
    def invite_filename(self):
        safe = ''.join(ch if ch.isalnum() or ch in (' ', '_', '-') else '' for ch in (self.name or 'EXTERNAL'))
        safe = ' '.join(safe.split()).upper() or 'EXTERNAL'
        return f'{safe}_GP_INVITE LETTER.pdf'

    @property
    def thanks_filename(self):
        safe = ''.join(ch if ch.isalnum() or ch in (' ', '_', '-') else '' for ch in (self.name or 'EXTERNAL'))
        safe = ' '.join(safe.split()).upper() or 'EXTERNAL'
        return f'{safe}_GP_THANK LETTER.pdf'
