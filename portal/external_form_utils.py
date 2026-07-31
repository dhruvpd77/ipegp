"""External examiner registration form — field seeding and dynamic form builder."""
import io

from django import forms
from django.core.files.uploadedfile import UploadedFile

from .models import ExternalRegistrationField, ExternalRegistrationForm
from .gp_utils import slugify_field_name

DEFAULT_EXTERNAL_FIELDS = [
    ('SR.NO', 'sr_no', 'number', '', True, 1),
    ('Email Address', 'email_address', 'email', '', True, 2),
    ('Examiner Name As per Bank Account', 'examiner_name_bank', 'text', '', True, 3),
    (
        'Date (Available on both or either of the dates)',
        'available_date', 'date',
        'Select a date you are available for examination',
        True, 4,
    ),
    ('Your recent Photograph', 'photograph', 'photo', 'Upload a recent passport-size photograph', True, 5),
    ('Qualification', 'qualification', 'text', '', True, 6),
    ('Organization', 'organization', 'text', '', True, 7),
    ('Designation', 'designation', 'text', '', True, 8),
    ('Experience', 'experience', 'textarea', '', True, 9),
    ('Email', 'email', 'email', '', True, 10),
    ('Contact No', 'contact_no', 'text', '', True, 11),
    ('Bank Account Number', 'bank_account_number', 'text', '', True, 12),
    ('Bank Name', 'bank_name', 'text', '', True, 13),
    ('IFSC Code', 'ifsc_code', 'text', '', True, 14),
    ('Bank Branch', 'bank_branch', 'text', '', True, 15),
    (
        'Bank Passbook Photo',
        'bank_passbook_photo', 'photo',
        'Upload a clear photo of your bank passbook first page / cancelled cheque',
        True, 16,
    ),
    ('Address', 'address', 'textarea', '', True, 17),
    (
        'TA in KM (One Way)',
        'ta_km_one_way', 'number',
        'Travel allowance distance in KM (one way)',
        False, 18,
    ),
    (
        'Amount for TA (1KM = Rs 8)',
        'ta_amount', 'number',
        'Auto-calculated as KM × 8 if left blank',
        False, 19,
    ),
    ('Food (Reg/Jain)', 'food_preference', 'select', '', True, 20),
]


def seed_external_form_fields(reg_form):
    """Create default external examiner fields if form has none."""
    if reg_form.fields.exists():
        return 0
    created = 0
    for label, name, ftype, help_text, required, order in DEFAULT_EXTERNAL_FIELDS:
        choices = 'Regular,Jain' if name == 'food_preference' else ''
        ExternalRegistrationField.objects.create(
            form=reg_form,
            field_name=name,
            field_label=label,
            field_type=ftype,
            choices=choices,
            help_text=help_text,
            is_required=required,
            order=order,
        )
        created += 1
    return created


def ensure_bank_passbook_field(reg_form):
    """
    Ensure bank_passbook_photo exists on an existing registration form.
    Older forms were seeded without this field; My Profile / Become External need it.
    """
    if not reg_form:
        return False
    if reg_form.fields.filter(field_name='bank_passbook_photo').exists():
        return False
    anchor = (
        reg_form.fields.filter(field_name__in=['bank_branch', 'bank_name', 'bank_account_number'])
        .order_by('-order')
        .first()
    )
    order = (anchor.order + 1) if anchor else (reg_form.fields.count() + 1)
    # Shift later fields so passbook sits with bank details
    for fld in reg_form.fields.filter(order__gte=order).order_by('-order'):
        fld.order = fld.order + 1
        fld.save(update_fields=['order'])
    ExternalRegistrationField.objects.create(
        form=reg_form,
        field_name='bank_passbook_photo',
        field_label='Bank Passbook Photo',
        field_type=ExternalRegistrationField.FieldType.PHOTO,
        help_text='Upload a clear photo of your bank passbook first page / cancelled cheque',
        is_required=True,
        order=order,
    )
    return True


def _widget_for_external_field(field):
    attrs = {'class': 'form-control ext-input'}
    if field.field_type == ExternalRegistrationField.FieldType.TEXTAREA:
        return forms.Textarea(attrs={**attrs, 'rows': 3})
    if field.field_type == ExternalRegistrationField.FieldType.NUMBER:
        return forms.NumberInput(attrs=attrs)
    if field.field_type == ExternalRegistrationField.FieldType.DATE:
        return forms.DateInput(attrs={**attrs, 'type': 'date'})
    if field.field_type == ExternalRegistrationField.FieldType.EMAIL:
        return forms.EmailInput(attrs=attrs)
    if field.field_type == ExternalRegistrationField.FieldType.SELECT:
        choices = [('', '— Select —')] + [(c, c) for c in field.choice_list()]
        return forms.Select(attrs={'class': 'form-select ext-input'}, choices=choices)
    if field.field_type == ExternalRegistrationField.FieldType.PHOTO:
        return forms.ClearableFileInput(attrs={'class': 'form-control ext-input', 'accept': 'image/*'})
    return forms.TextInput(attrs=attrs)


def build_external_registration_form(reg_form, *, for_edit=False):
    """Build a Django Form class from ExternalRegistrationField definitions."""
    fields_dict = {}
    for field in reg_form.fields.all():
        widget = _widget_for_external_field(field)
        label = field.field_label
        help_text = field.help_text or None
        required = field.is_required
        # On profile edit, keep existing photo unless a new one is uploaded
        if for_edit and field.field_type == ExternalRegistrationField.FieldType.PHOTO:
            required = False
            help_text = (help_text or '') + (' Leave blank to keep current photo.' if help_text else 'Leave blank to keep current photo.')

        if field.field_type == ExternalRegistrationField.FieldType.PHOTO:
            fields_dict[field.field_name] = forms.ImageField(
                label=label, required=required, widget=widget, help_text=help_text or None,
            )
        elif field.field_type == ExternalRegistrationField.FieldType.NUMBER:
            fields_dict[field.field_name] = forms.DecimalField(
                label=label, required=required, widget=widget, help_text=help_text,
                min_value=0, decimal_places=2,
            )
        elif field.field_type == ExternalRegistrationField.FieldType.EMAIL:
            fields_dict[field.field_name] = forms.EmailField(
                label=label, required=required, widget=widget, help_text=help_text,
            )
        elif field.field_type == ExternalRegistrationField.FieldType.DATE:
            # Comma-separated choices → dropdown of allowed dates only
            date_options = field.choice_list()
            if date_options:
                choices = [('', '— Select date —')] + [(c, c) for c in date_options]
                fields_dict[field.field_name] = forms.ChoiceField(
                    label=label,
                    required=required,
                    choices=choices,
                    widget=forms.Select(attrs={'class': 'form-select ext-input'}),
                    help_text=help_text or 'Select one of the available dates',
                )
            else:
                fields_dict[field.field_name] = forms.DateField(
                    label=label, required=required, widget=widget, help_text=help_text,
                )
        elif field.field_type == ExternalRegistrationField.FieldType.SELECT:
            choices = [('', '— Select —')] + [(c, c) for c in field.choice_list()]
            fields_dict[field.field_name] = forms.ChoiceField(
                label=label, required=required, choices=choices,
                widget=forms.Select(attrs={'class': 'form-select ext-input'}),
                help_text=help_text,
            )
        else:
            fields_dict[field.field_name] = forms.CharField(
                label=label, required=required, widget=widget, help_text=help_text,
            )
    return type('ExternalRegistrationDynamicForm', (forms.Form,), fields_dict)


def save_external_submission(reg_form, cleaned_data, files, *, force_create=False):
    """
    Persist submission; store photo paths in field_data.
    Email is unique per form — same email updates the existing response;
    a different email creates a new entry.
    force_create=True always inserts a new response (returning examiner re-registration).
    """
    from django.core.files.storage import default_storage

    from .models import ExternalRegistrationSubmission

    data = {}
    photo_uploads = {}
    for field in reg_form.fields.all():
        key = field.field_name
        if field.field_type == ExternalRegistrationField.FieldType.PHOTO:
            upload = files.get(key) or cleaned_data.get(key)
            if upload and isinstance(upload, UploadedFile):
                photo_uploads[key] = upload
        else:
            val = cleaned_data.get(key)
            if val is not None:
                data[key] = str(val) if val != '' else ''

    if data.get('email') and not data.get('email_address'):
        data['email_address'] = data['email']

    if not data.get('ta_amount') and data.get('ta_km_one_way'):
        try:
            km = float(data['ta_km_one_way'])
            data['ta_amount'] = str(round(km * 8, 2))
        except (TypeError, ValueError):
            pass

    unique_email = (data.get('email_address') or data.get('email') or '').strip().lower()
    existing = None
    if not force_create and unique_email:
        existing = find_submission_by_unique_email(reg_form, unique_email)

    if existing:
        merged = dict(existing.field_data or {})
        for k, v in data.items():
            if v not in (None, ''):
                merged[k] = v
        for key, upload in photo_uploads.items():
            ext = upload.name.rsplit('.', 1)[-1] if '.' in upload.name else 'jpg'
            path = f'external_submissions/{existing.pk}_{key}.{ext}'
            merged[key] = default_storage.save(path, upload)
        # Keep photo paths from permanent profile if no new upload
        existing.field_data = merged
        existing.save(update_fields=['field_data'])
        return existing

    # Returning: copy prior photos into new row when no new file uploaded
    if force_create:
        profile = find_permanent_external_by_email(unique_email) if unique_email else None
        if profile:
            if not photo_uploads.get('photograph') and profile.photograph:
                data.setdefault('photograph', profile.photograph)
            if not photo_uploads.get('bank_passbook_photo') and profile.bank_passbook_photo:
                data.setdefault('bank_passbook_photo', profile.bank_passbook_photo)

    sub = ExternalRegistrationSubmission.objects.create(form=reg_form, field_data=data)
    for key, upload in photo_uploads.items():
        ext = upload.name.rsplit('.', 1)[-1] if '.' in upload.name else 'jpg'
        path = f'external_submissions/{sub.pk}_{key}.{ext}'
        data[key] = default_storage.save(path, upload)
    sub.field_data = data
    sub.save(update_fields=['field_data'])
    if unique_email and find_permanent_external_by_email(unique_email):
        sync_permanent_external_profile(sub, bump_times=True)
    return sub


def update_external_submission(submission, cleaned_data, files):
    """Update an existing registration from My Profile edits. Returns submission."""
    from django.core.files.storage import default_storage
    from django.utils import timezone

    data = dict(submission.field_data or {})
    photo_uploads = {}
    for field in submission.form.fields.all():
        key = field.field_name
        if field.field_type == ExternalRegistrationField.FieldType.PHOTO:
            upload = files.get(key) or cleaned_data.get(key)
            if upload and isinstance(upload, UploadedFile):
                photo_uploads[key] = upload
            # else keep existing path in data
        else:
            val = cleaned_data.get(key)
            if val is not None:
                data[key] = str(val) if val != '' else ''

    if not data.get('ta_amount') and data.get('ta_km_one_way'):
        try:
            km = float(data['ta_km_one_way'])
            data['ta_amount'] = str(round(km * 8, 2))
        except (TypeError, ValueError):
            pass

    for key, upload in photo_uploads.items():
        ext = upload.name.rsplit('.', 1)[-1] if '.' in upload.name else 'jpg'
        path = f'external_submissions/{submission.pk}_{key}.{ext}'
        data[key] = default_storage.save(path, upload)

    submission.field_data = data
    submission.profile_updated_at = timezone.now()
    submission.save(update_fields=['field_data', 'profile_updated_at'])
    if submission.is_verified:
        sync_permanent_external_profile(submission, bump_times=False)
    return submission


def _norm_email_value(value):
    return (value or '').strip().lower()


def find_permanent_external_by_email(email):
    """Lookup permanent verified external profile by email."""
    from .models import PermanentExternalProfile

    email = _norm_email_value(email)
    if not email or '@' not in email:
        return None
    return PermanentExternalProfile.objects.filter(email__iexact=email).first()


def find_verified_submission_by_email(email):
    """Fallback: latest verified submission matching email (before permanent store exists)."""
    from .models import ExternalRegistrationSubmission

    email = _norm_email_value(email)
    if not email:
        return None
    for sub in ExternalRegistrationSubmission.objects.filter(is_verified=True).select_related(
        'form', 'form__semester',
    ).order_by('-verified_at', '-submitted_at'):
        data = sub.field_data or {}
        candidates = {
            _norm_email_value(data.get('email_address')),
            _norm_email_value(data.get('email')),
            _norm_email_value(sub.display_email),
        }
        if email in candidates:
            return sub
    return None


def sync_permanent_external_profile(submission, *, bump_times=False):
    """
    Persist verified external details permanently (unique by email).
    Called when examiner verifies, or when a returning examiner re-submits.
    """
    from django.utils import timezone

    from .models import PermanentExternalProfile

    email = _norm_email_value(submission.display_email)
    if not email or '@' not in email:
        return None

    data = dict(submission.field_data or {})
    now = timezone.now()
    profile = PermanentExternalProfile.objects.filter(email__iexact=email).first()
    created = False
    if not profile:
        profile = PermanentExternalProfile(email=email)
        created = True
        profile.first_verified_at = submission.verified_at or now
        profile.times_registered = 1

    profile.name = submission.display_name
    profile.college_name = submission.display_college
    profile.contact_no = submission.display_contact
    profile.designation = (data.get('designation') or '').strip()
    profile.subject = submission.display_subject
    profile.field_data = data
    profile.photograph = (data.get('photograph') or data.get('photo') or '').strip()
    profile.bank_passbook_photo = (data.get('bank_passbook_photo') or '').strip()
    profile.last_verified_at = submission.verified_at or now
    profile.last_submission = submission
    if bump_times and not created:
        profile.times_registered = (profile.times_registered or 1) + 1
    if created and not profile.first_verified_at:
        profile.first_verified_at = now
    profile.save()
    return profile


def subject_choices_for_reg_form(reg_form):
    """Subject options for returning-examiner step (from form field or defaults)."""
    field = reg_form.fields.filter(field_name='subject').first()
    if field and field.choice_list():
        return field.choice_list()
    # Fallback common subjects
    return ['Python-2', 'FSD-2', 'Python', 'FSD']


def date_choices_for_reg_form(reg_form):
    field = reg_form.fields.filter(field_name='available_date').first()
    if field and field.choice_list():
        return field.choice_list()
    return []


def unique_field_name(form, label):
    base = slugify_field_name(label)
    name = base
    n = 1
    while form.fields.filter(field_name=name).exists():
        name = f'{base}_{n}'
        n += 1
    return name


def find_submission_for_external_faculty(faculty):
    """
    Match Become External registration to an external faculty by email
    (login username / faculty.email), preferably same semester as department.
    """
    from .models import ExternalRegistrationSubmission

    email = (getattr(faculty, 'email', None) or '').strip().lower()
    user = getattr(faculty, 'user', None)
    if (not email or '@' not in email) and user is not None:
        email = (user.username or user.email or '').strip().lower()
    if not email or '@' not in email:
        return None

    qs = ExternalRegistrationSubmission.objects.select_related('form', 'form__semester')
    semester = None
    if getattr(faculty, 'department_id', None) and faculty.department_id:
        semester = getattr(faculty.department, 'semester', None)
    if semester is not None:
        qs = qs.filter(form__semester=semester)

    matches = []
    for sub in qs.order_by('-is_accepted', '-submitted_at'):
        sub_email = (sub.display_email or '').strip().lower()
        if sub_email == email:
            matches.append(sub)
    if matches:
        return matches[0]

    # Fallback: any semester (same email)
    if semester is not None:
        for sub in ExternalRegistrationSubmission.objects.select_related(
            'form', 'form__semester',
        ).order_by('-is_accepted', '-submitted_at'):
            if (sub.display_email or '').strip().lower() == email:
                return sub
    return None


def build_accepted_externals_excel(submissions):
    """
    Colourful Excel of accepted external examiner responses.
    Returns (bytes, filename).
    """
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = 'Accepted Externals'

    headers = [
        'Sr No', 'Examiner Name', 'Designation', 'Organization / College',
        'Email', 'Contact No', 'Qualification', 'Experience',
        'Bank Account No', 'Bank Name', 'IFSC', 'Branch',
        'Address', 'Available Date', 'TA KM', 'TA Amount', 'Food',
        'Semester', 'Subject', 'Accepted At', 'Verified', 'Verified At', 'Profile Updated At',
    ]
    header_fill = PatternFill('solid', fgColor='0D2F4F')
    header_font = Font(name='Calibri', bold=True, color='FFFFFF', size=11)
    alt_fill = PatternFill('solid', fgColor='E8F5F3')
    name_fill = PatternFill('solid', fgColor='FFF4E5')
    thin = Border(
        left=Side(style='thin', color='B0BEC5'),
        right=Side(style='thin', color='B0BEC5'),
        top=Side(style='thin', color='B0BEC5'),
        bottom=Side(style='thin', color='B0BEC5'),
    )

    for col, label in enumerate(headers, start=1):
        cell = ws.cell(1, col, label)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    ws.row_dimensions[1].height = 28

    for idx, sub in enumerate(submissions, start=1):
        data = sub.field_data or {}
        values = [
            idx,
            sub.display_name,
            data.get('designation', ''),
            sub.display_college,
            sub.display_email,
            sub.display_contact,
            data.get('qualification', ''),
            data.get('experience', ''),
            data.get('bank_account_number', ''),
            data.get('bank_name', ''),
            data.get('ifsc_code', ''),
            data.get('bank_branch', ''),
            data.get('address', ''),
            data.get('available_date', ''),
            data.get('ta_km_one_way', ''),
            data.get('ta_amount', ''),
            data.get('food_preference', ''),
            data.get('semester', ''),
            sub.display_subject,
            sub.accepted_at.strftime('%d %b %Y %H:%M') if sub.accepted_at else '',
            'Yes' if sub.is_verified else 'No',
            sub.verified_at.strftime('%d %b %Y %H:%M') if sub.verified_at else '',
            sub.profile_updated_at.strftime('%d %b %Y %H:%M') if sub.profile_updated_at else '',
        ]
        row = idx + 1
        fill = alt_fill if idx % 2 == 0 else None
        for col, val in enumerate(values, start=1):
            cell = ws.cell(row, col, val if val not in (None, '') else '')
            cell.border = thin
            cell.alignment = Alignment(vertical='center', wrap_text=True)
            if fill:
                cell.fill = fill
            if col == 2:
                cell.fill = name_fill
                cell.font = Font(name='Calibri', bold=True, size=11)

    widths = [8, 28, 18, 28, 28, 14, 16, 22, 18, 18, 14, 16, 30, 14, 10, 12, 10, 12, 16, 18, 10, 18, 18]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f'A1:{get_column_letter(len(headers))}{max(len(submissions) + 1, 1)}'

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue(), 'Accepted_External_Examiners.xlsx'


def _norm_excel_header(value):
    text = ' '.join(str(value or '').replace('\n', ' ').split()).strip().lower()
    return text


# Google Form / Excel response headers → internal field names
# Matches files like: "2026 IPE FSD-2_Python-2 External details (Responses).xlsx"
EXTERNAL_EXCEL_HEADER_MAP = {
    'email address': 'email_address',
    'examiner name as per bank account': 'examiner_name_bank',
    'examiner name': 'examiner_name_bank',
    'date': 'available_date',
    'available date': 'available_date',
    'institute': 'organization',
    'institution': 'organization',
    'organization': 'organization',
    'organisation': 'organization',
    'college': 'organization',
    'college name': 'organization',
    'semester': 'semester',
    'subject': 'subject',
    'subject name': 'subject',
    'preferred subject': 'subject',
    'bank account number': 'bank_account_number',
    'bank name': 'bank_name',
    'ifsc code': 'ifsc_code',
    'ifsc': 'ifsc_code',
    'bank branch': 'bank_branch',
    'qualification': 'qualification',
    'designation': 'designation',
    'experience': 'experience',
    'email': 'email',
    'contact no': 'contact_no',
    'contact': 'contact_no',
    'phone': 'contact_no',
    'address': 'address',
    'food (reg/jain)': 'food_preference',
    'food': 'food_preference',
    'ta in km (one way)': 'ta_km_one_way',
    'ta in km': 'ta_km_one_way',
    'amount for ta': 'ta_amount',
}


def _ta_rate_from_header(header_key):
    """Parse rate from headers like '(1KM=Rs 12)' → 12. Default 8."""
    import re
    m = re.search(r'1\s*km\s*=\s*rs\.?\s*(\d+(?:\.\d+)?)', header_key or '', re.I)
    if m:
        try:
            return float(m.group(1))
        except (TypeError, ValueError):
            pass
    return 8.0


def _map_external_excel_headers(header_row):
    """Map column index → field_name. Prefer longer/more specific headers first."""
    mapping = {}
    used_fields = set()
    ta_rate = 8.0
    cells = []
    for idx, raw in enumerate(header_row):
        key = _norm_excel_header(raw)
        if not key:
            continue
        cells.append((idx, key, raw))
        if 'km' in key and 'rs' in key:
            ta_rate = _ta_rate_from_header(key)

    # Sort by header length desc so "email address" wins over "email"
    cells_sorted = sorted(cells, key=lambda x: len(x[1]), reverse=True)
    for idx, key, raw in cells_sorted:
        field = EXTERNAL_EXCEL_HEADER_MAP.get(key)
        if not field:
            # Mixed TA header: "TA in KM … Amount for TA … Enter one way KM" → KM
            if 'ta' in key and 'km' in key:
                field = 'ta_km_one_way'
            elif 'amount for ta' in key or ('ta' in key and 'amount' in key):
                field = 'ta_amount'
            elif key.startswith('email') and 'address' in key:
                field = 'email_address'
            elif key == 'email' or key.startswith('email '):
                field = 'email'
            elif 'institute' in key or 'institution' in key:
                field = 'organization'
            elif key.startswith('subject'):
                field = 'subject'
            elif 'semester' in key:
                field = 'semester'
            elif 'contact' in key or 'phone' in key or 'mobile' in key:
                field = 'contact_no'
        if field and field not in used_fields:
            mapping[idx] = field
            used_fields.add(field)
    return mapping, ta_rate


def _norm_email(value):
    return (value or '').strip().lower()


def unique_email_from_data(data):
    """
    Unique ID for a response: prefer Email Address (Google Form column),
    else fall back to Email. Name is ignored — same name + different email
    always means a separate entry.
    """
    data = data or {}
    ea = _norm_email(data.get('email_address'))
    if ea:
        return ea
    return _norm_email(data.get('email'))


def find_submission_by_unique_email(reg_form, unique_email):
    """Find existing response on this form with the same unique Email Address."""
    from .models import ExternalRegistrationSubmission

    unique_email = _norm_email(unique_email)
    if not unique_email:
        return None
    for sub in ExternalRegistrationSubmission.objects.filter(form=reg_form):
        if unique_email_from_data(sub.field_data or {}) == unique_email:
            return sub
    return None


def import_external_responses_excel(reg_form, uploaded_file):
    """
    Import Google-form style Excel into ExternalRegistrationSubmission rows.

    Unique key = Email Address (column A). Same address updates; a different
    address always creates a new entry — even if examiner name is identical.
    Photo is optional — examiners can upload later on profile.
    Returns dict: created, updated, skipped, errors.
    """
    from openpyxl import load_workbook

    from .models import ExternalRegistrationSubmission

    wb = load_workbook(uploaded_file, data_only=True)
    ws = wb.active
    if not ws or ws.max_row < 2:
        raise ValueError('Excel has no data rows.')

    header_row = [ws.cell(1, c).value for c in range(1, (ws.max_column or 1) + 1)]
    col_map, ta_rate = _map_external_excel_headers(header_row)
    if 'examiner_name_bank' not in col_map.values() and 'email_address' not in col_map.values() and 'email' not in col_map.values():
        raise ValueError(
            'Could not find required columns. Expected headers like '
            '"Email Address", "Examiner Name As per Bank Account", Institute, Subject, etc.'
        )

    created = updated = skipped = 0
    errors = []
    # unique email_address → submission pk (same file, same address → one row)
    seen_emails = {}

    # Pre-scan Email Address values in this sheet (unique IDs)
    sheet_unique_emails = set()
    for r in range(2, (ws.max_row or 1) + 1):
        for idx, field in col_map.items():
            if field != 'email_address':
                continue
            raw = ws.cell(r, idx + 1).value
            if raw is None:
                continue
            ea = _norm_email(str(raw).strip())
            if ea:
                sheet_unique_emails.add(ea)

    for r in range(2, (ws.max_row or 1) + 1):
        data = {}
        for idx, field in col_map.items():
            raw = ws.cell(r, idx + 1).value
            if raw is None:
                continue
            if hasattr(raw, 'strftime'):
                val = raw.strftime('%Y-%m-%d')
            else:
                val = str(raw).strip()
            if val:
                data[field] = val

        name = (data.get('examiner_name_bank') or '').strip()
        # Keep Email Address and Email as separate fields.
        # Only fill missing Email Address from Email when Address column is empty.
        if not data.get('email_address') and data.get('email'):
            data['email_address'] = data['email']

        unique_email = unique_email_from_data(data)
        if not name and not unique_email:
            continue
        if not name:
            errors.append(f'Row {r}: missing examiner name — skipped.')
            skipped += 1
            continue
        if not unique_email:
            errors.append(
                f'Row {r} ({name}): missing Email Address — skipped '
                f'(Email Address is the unique ID).'
            )
            skipped += 1
            continue

        # Contact "Email" column is often copy-pasted wrongly from another row.
        # Never let it override the unique Email Address, and drop it if it belongs
        # to a different person's Email Address in this sheet.
        contact = _norm_email(data.get('email'))
        if contact and contact != unique_email and contact in sheet_unique_emails:
            data['email'] = data['email_address']
        elif not data.get('email'):
            data['email'] = data['email_address']

        # Normalize subject / semester text
        if data.get('subject'):
            data['subject'] = str(data['subject']).strip()
        if data.get('semester') is not None:
            data['semester'] = str(data['semester']).strip()

        # TA: Excel usually has one-way KM; compute amount when missing
        if data.get('ta_km_one_way') and not data.get('ta_amount'):
            try:
                km = float(data['ta_km_one_way'])
                data['ta_amount'] = str(
                    int(km * ta_rate) if km * ta_rate == int(km * ta_rate) else round(km * ta_rate, 2)
                )
            except (TypeError, ValueError):
                pass

        data['import_source'] = 'excel'

        existing = None
        pk = seen_emails.get(unique_email)
        if pk:
            existing = ExternalRegistrationSubmission.objects.filter(pk=pk, form=reg_form).first()
        if not existing:
            existing = find_submission_by_unique_email(reg_form, unique_email)

        if existing:
            merged = dict(existing.field_data or {})
            for k, v in data.items():
                if v:
                    merged[k] = v
            # Always keep unique Email Address authoritative for listing
            merged['email_address'] = data['email_address']
            existing.field_data = merged
            existing.save(update_fields=['field_data'])
            updated += 1
            seen_emails[unique_email] = existing.pk
        else:
            sub = ExternalRegistrationSubmission.objects.create(form=reg_form, field_data=data)
            created += 1
            seen_emails[unique_email] = sub.pk

    return {
        'created': created,
        'updated': updated,
        'skipped': skipped,
        'errors': errors,
    }
