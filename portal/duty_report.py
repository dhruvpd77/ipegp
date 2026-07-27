"""Duty report generation — IPE/GP rows + colourful Excel export."""
import io
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from django.db.models import Q

from .models import FacultyDutyAssignment, GPDutyAssignment, Subject


def _fmt_ts(dt):
    if not dt:
        return ''
    if hasattr(dt, 'strftime'):
        return dt.strftime('%d %b %Y, %H:%M')
    return str(dt)


def _marks_status_fields(obj):
    entered = bool(getattr(obj, 'marks_saved_at', None) or getattr(obj, 'marks_locked', False))
    verified = bool(getattr(obj, 'marks_locked', False))
    final = bool(getattr(obj, 'final_locked', False))
    return {
        'marks_entered': 'Yes' if entered else 'No',
        'marks_entered_at': _fmt_ts(getattr(obj, 'marks_saved_at', None)),
        'verified_locked': 'Yes' if verified else 'No',
        'verified_locked_at': _fmt_ts(getattr(obj, 'marks_locked_at', None)),
        'final_locked': 'Yes' if final else 'No',
        'final_locked_at': _fmt_ts(getattr(obj, 'final_locked_at', None)),
    }


def _group_ipe_duties(duties):
    groups = {}
    order = []
    for duty in duties:
        key = (
            duty.duty_date,
            duty.subject_id,
            duty.exam_type,
            duty.batch,
            duty.time_slot or '',
            duty.room_no or '',
        )
        if key not in groups:
            groups[key] = {
                'exam_type': duty.exam_type,
                'subject_name': duty.subject.name if duty.subject_id else '',
                'batch': duty.batch,
                'duty_date': duty.duty_date,
                'time_slot': duty.time_slot or '',
                'room_no': duty.room_no or '',
                'internal_name': '',
                'external_name': '',
                'marks_src': None,
            }
            order.append(key)
        if duty.duty_role == FacultyDutyAssignment.DutyRole.INTERNAL:
            groups[key]['internal_name'] = duty.faculty.name if duty.faculty_id else ''
            if groups[key]['marks_src'] is None:
                groups[key]['marks_src'] = duty
        else:
            groups[key]['external_name'] = duty.faculty.name if duty.faculty_id else ''
            # Prefer external row marks status if present (often where marks are entered)
            groups[key]['marks_src'] = duty
    rows = []
    for key in order:
        g = groups[key]
        src = g.pop('marks_src')
        status = _marks_status_fields(src) if src else _marks_status_fields(
            type('X', (), {})(),
        )
        rows.append({
            'exam_type': g['exam_type'],
            'subject_name': g['subject_name'],
            'batch': g['batch'],
            'duty_date': g['duty_date'],
            'duty_date_display': g['duty_date'].strftime('%d %b %Y') if g['duty_date'] else '',
            'time_slot': g['time_slot'],
            'room_no': g['room_no'],
            'internal_name': g['internal_name'] or '—',
            'external_name': g['external_name'] or '—',
            **status,
        })
    return rows


def build_duty_report_rows(departments, exam_type='ALL', subject_id='ALL'):
    """
    departments: queryset or list of Department
    exam_type: 'IPE' | 'GP' | 'ALL'
    subject_id: pk or 'ALL'
    """
    dept_ids = [d.pk for d in departments]
    if not dept_ids:
        return []

    rows = []
    exam = (exam_type or 'ALL').upper()
    subj = str(subject_id or 'ALL')

    if exam in ('IPE', 'ALL'):
        ipe_qs = FacultyDutyAssignment.objects.filter(
            department_id__in=dept_ids,
            is_active=True,
            exam_type=FacultyDutyAssignment.ExamType.IPE,
        ).select_related('faculty', 'subject', 'department').order_by(
            'duty_date', 'subject__name', 'batch', 'time_slot',
        )
        if subj != 'ALL' and subj.isdigit():
            ipe_qs = ipe_qs.filter(subject_id=int(subj))
        rows.extend(_group_ipe_duties(list(ipe_qs)))

    if exam in ('GP', 'ALL'):
        gp_qs = GPDutyAssignment.objects.filter(
            department_id__in=dept_ids,
            is_active=True,
        ).select_related(
            'internal_faculty', 'external_faculty', 'subject', 'department',
        ).order_by('duty_date', 'subject__name', 'batch', 'split_index')
        if subj != 'ALL' and subj.isdigit():
            gp_qs = gp_qs.filter(subject_id=int(subj))

        for duty in gp_qs:
            status = _marks_status_fields(duty)
            external = ''
            if duty.external_faculty_id:
                external = duty.external_faculty.name
            elif duty.external_faculty_name:
                external = duty.external_faculty_name
            rows.append({
                'exam_type': 'GP',
                'subject_name': duty.subject.name if duty.subject_id else duty.subject_selection,
                'batch': f'{duty.batch} / Split {duty.split_index}',
                'duty_date': duty.duty_date,
                'duty_date_display': duty.duty_date.strftime('%d %b %Y') if duty.duty_date else '',
                'time_slot': '—',
                'room_no': duty.room_no or '',
                'internal_name': duty.internal_display_name or '—',
                'external_name': external or '—',
                **status,
            })

    rows.sort(key=lambda r: (r.get('duty_date') or datetime.min.date(), r.get('exam_type', ''), r.get('batch', '')))
    return rows


def subjects_for_report(departments, exam_type='ALL'):
    """Subjects available for the filter dropdown."""
    dept_list = list(departments)
    if not dept_list:
        return Subject.objects.none()
    semester_ids = {d.semester_id for d in dept_list if d.semester_id}
    dept_ids = [d.pk for d in dept_list]
    base = Subject.objects.filter(
        Q(department_id__in=dept_ids) | Q(department__isnull=True, semester_id__in=semester_ids)
    ).distinct().order_by('name')
    exam = (exam_type or 'ALL').upper()
    if exam == 'GP':
        used = list(GPDutyAssignment.objects.filter(
            department_id__in=dept_ids, is_active=True,
        ).values_list('subject_id', flat=True).distinct())
        if used:
            return Subject.objects.filter(pk__in=used).order_by('name')
    elif exam == 'IPE':
        used = list(FacultyDutyAssignment.objects.filter(
            department_id__in=dept_ids,
            is_active=True,
            exam_type=FacultyDutyAssignment.ExamType.IPE,
        ).values_list('subject_id', flat=True).distinct())
        if used:
            return Subject.objects.filter(pk__in=used).order_by('name')
    return base


def build_duty_report_excel(rows):
    """Colourful Excel of duty report rows. Returns (bytes, filename)."""
    wb = Workbook()
    ws = wb.active
    ws.title = 'Duty Report'

    headers = [
        'Sr No', 'Exam Type', 'Subject', 'Batch', 'Date', 'Time', 'Room',
        'Internal Faculty', 'External Faculty',
        'Marks Entered', 'Marks Entered At',
        'Verified & Locked', 'Verified & Locked At',
        'Final Locked', 'Final Locked At',
    ]
    header_fill = PatternFill('solid', fgColor='0D2F4F')
    header_font = Font(name='Calibri', bold=True, color='FFFFFF', size=11)
    alt_fill = PatternFill('solid', fgColor='E8F5F3')
    yes_fill = PatternFill('solid', fgColor='C8E6C9')
    no_fill = PatternFill('solid', fgColor='FFECB3')
    ipe_fill = PatternFill('solid', fgColor='BBDEFB')
    gp_fill = PatternFill('solid', fgColor='E1BEE7')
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
    ws.row_dimensions[1].height = 30

    for idx, row in enumerate(rows, start=1):
        values = [
            idx,
            row.get('exam_type', ''),
            row.get('subject_name', ''),
            row.get('batch', ''),
            row.get('duty_date_display', ''),
            row.get('time_slot', '') or '—',
            row.get('room_no', '') or '—',
            row.get('internal_name', ''),
            row.get('external_name', ''),
            row.get('marks_entered', 'No'),
            row.get('marks_entered_at', ''),
            row.get('verified_locked', 'No'),
            row.get('verified_locked_at', ''),
            row.get('final_locked', 'No'),
            row.get('final_locked_at', ''),
        ]
        r = idx + 1
        base_fill = alt_fill if idx % 2 == 0 else None
        for col, val in enumerate(values, start=1):
            cell = ws.cell(r, col, val if val not in (None, '') else '')
            cell.border = thin
            cell.alignment = Alignment(vertical='center', wrap_text=True)
            if base_fill:
                cell.fill = base_fill
            if col == 2:
                cell.fill = ipe_fill if str(val).upper() == 'IPE' else gp_fill
                cell.font = Font(name='Calibri', bold=True, size=11)
            if col in (10, 12, 14):
                cell.fill = yes_fill if str(val).upper() == 'YES' else no_fill
                cell.alignment = Alignment(horizontal='center', vertical='center')

    widths = [8, 12, 22, 16, 14, 16, 12, 24, 24, 14, 18, 16, 18, 12, 18]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'A2'
    if rows:
        ws.auto_filter.ref = f'A1:{get_column_letter(len(headers))}{len(rows) + 1}'

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue(), 'Duty_Report.xlsx'
