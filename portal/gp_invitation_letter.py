"""GP Project Examination invitation letter — Excel import + PDF (GP DOCX layout + LJU letterhead)."""
import io
import re
from pathlib import Path

from django.conf import settings
from django.http import HttpResponse
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    BaseDocTemplate, Frame, Image, KeepTogether, PageTemplate,
    Paragraph, Spacer, Table, TableStyle,
)

from .invitation_letter import (
    _draw_letterhead,
    _p,
    _salutation_name,
)


def _semester_phrase_from_subject_line(subject_line):
    """Build 'B.E Sem - III-2023' style phrase from the letter subject line."""
    text = str(subject_line or '')
    m = re.search(
        r'(?:Semester|Sem)[\s.\-]*([IVXLC]+|\d+)(?:[\s.\-]*(\d{4}))?',
        text,
        re.I,
    )
    if m:
        token = m.group(1).strip()
        sem = token.upper() if token.isalpha() else token
        year = m.group(2)
        if year:
            return f'B.E Sem - {sem}-{year}'
        return f'B.E Sem - {sem}'
    return 'B.E Sem - III'


def _styles():
    font = 'Times-Roman'
    bold = 'Times-Bold'
    return {
        'date': ParagraphStyle(
            'GPInviteDate', fontName=bold, fontSize=11, leading=14,
            alignment=TA_RIGHT, spaceAfter=8,
        ),
        'to_line': ParagraphStyle(
            'GPInviteTo', fontName=bold, fontSize=11, leading=14,
            alignment=TA_LEFT, spaceAfter=0,
        ),
        'name': ParagraphStyle(
            'GPInviteName', fontName=bold, fontSize=11, leading=14,
            alignment=TA_LEFT, spaceAfter=0,
        ),
        'sub': ParagraphStyle(
            'GPInviteSub', fontName=bold, fontSize=11, leading=14,
            alignment=TA_LEFT, spaceBefore=10, spaceAfter=8,
        ),
        'intro': ParagraphStyle(
            'GPInviteIntro', fontName=font, fontSize=11, leading=15,
            alignment=TA_JUSTIFY, spaceAfter=8,
        ),
        'subject_name': ParagraphStyle(
            'GPInviteSubjName', fontName=bold, fontSize=11, leading=14,
            alignment=TA_LEFT, spaceBefore=4, spaceAfter=8,
        ),
        'box': ParagraphStyle(
            'GPInviteBox', fontName=bold, fontSize=11, leading=15,
            alignment=TA_LEFT, spaceAfter=0,
        ),
        'term': ParagraphStyle(
            'GPInviteTerm', fontName=font, fontSize=10.5, leading=14,
            alignment=TA_JUSTIFY, spaceAfter=4, leftIndent=2,
        ),
        'term_bold': ParagraphStyle(
            'GPInviteTermBold', fontName=bold, fontSize=10.5, leading=14,
            alignment=TA_LEFT, spaceAfter=6, leftIndent=18,
        ),
        'sign': ParagraphStyle(
            'GPInviteSign', fontName=bold, fontSize=11, leading=14,
            alignment=TA_LEFT, spaceAfter=0,
        ),
        'sign_label': ParagraphStyle(
            'GPInviteSignLabel', fontName=bold, fontSize=11, leading=14,
            alignment=TA_LEFT, spaceBefore=10, spaceAfter=1,
        ),
        'sign_for': ParagraphStyle(
            'GPInviteSignFor', fontName=bold, fontSize=11, leading=14,
            alignment=TA_LEFT, spaceBefore=1, spaceAfter=2,
        ),
    }


GP_STATIC_TERMS = [
    (
        'Submit duly signed hand-written Marksheet, attendance report in a sealed envelope '
        'to Internal Examiner, before leaving exam centre.'
    ),
    'Also Prepare Marksheet Soft Copy as per the format available with Internal Examiner.',
    (
        'It is compulsory to follow Project exam order as per schedule. In case of any '
        'extreme/unavoidable circumstances, examiner has to take approval of HOD before start '
        'of Project / Viva Examination and at most 3 days after receiving this order.'
    ),
    (
        'Project Exams will be conducted as per Batch wise. You are entitled for Examination '
        'Remuneration and Transport Allowance as per prevailing Institute / Trust norms from '
        'exam centre.'
    ),
]

GP_REMUNERATION_LINE = 'Remuneration for Conducting Project Exam: Rs. 1000 per Batch'


def _resolve_gp_signature(batch=None):
    """Return (path_or_None, advisor_title, advisor_name) for GP letters."""
    title = 'Advisor'
    name = '(Mr Rohit Patel)'
    try:
        from .models import GPInvitationSignature
        sig = None
        if batch is not None and getattr(batch, 'department_id', None):
            sig = GPInvitationSignature.objects.filter(department_id=batch.department_id).first()
        if sig is None:
            sig = GPInvitationSignature.objects.filter(department__isnull=True).order_by('pk').first()
        if sig:
            title = sig.advisor_title or title
            name = sig.advisor_name or name
            if sig.signature:
                path = Path(sig.signature.path)
                if path.exists():
                    return path, title, name
    except Exception:
        pass
    fallback = Path(settings.BASE_DIR) / 'static' / 'images' / 'invite_letter' / 'signature.jpg'
    if fallback.exists():
        return fallback, title, name
    return None, title, name


def _schedule_box(batch, styles):
    """Bordered schedule box matching GP INVITATION LETTER.docx."""
    lines = [
        Paragraph(f'Date: {_p(batch.exam_date)}', styles['box']),
        Paragraph(f'Branch : {_p(batch.branch)}', styles['box']),
        Paragraph(f'Exam Time : {_p(batch.exam_time)}', styles['box']),
    ]
    inner = Table([[lines]], colWidths=[140 * mm])
    inner.setStyle(TableStyle([
        ('BOX', (0, 0), (-1, -1), 1, colors.black),
        ('LEFTPADDING', (0, 0), (-1, -1), 8),
        ('RIGHTPADDING', (0, 0), (-1, -1), 8),
        ('TOPPADDING', (0, 0), (-1, -1), 6),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
    ]))
    # Center the box on the page
    wrap = Table([[inner]], colWidths=[170 * mm])
    wrap.setStyle(TableStyle([
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('LEFTPADDING', (0, 0), (-1, -1), 0),
        ('RIGHTPADDING', (0, 0), (-1, -1), 0),
        ('TOPPADDING', (0, 0), (-1, -1), 0),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 0),
    ]))
    return wrap


def build_gp_invitation_pdf(batch, faculty):
    """Return PDF bytes for one GP invitation letter (GP DOCX + LJU letterhead)."""
    from reportlab.platypus.flowables import _listWrapOn

    buffer = io.BytesIO()
    page_w, page_h = A4
    top_margin = 42 * mm
    bottom_margin = 32 * mm
    left_margin = 20 * mm
    right_margin = 20 * mm
    frame_w = page_w - left_margin - right_margin
    frame_h = page_h - top_margin - bottom_margin

    frame = Frame(
        left_margin, bottom_margin, frame_w, frame_h,
        id='gp_body', showBoundary=0,
        leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0,
    )
    doc = BaseDocTemplate(
        buffer,
        pagesize=A4,
        title=faculty.invite_filename,
        leftMargin=left_margin,
        rightMargin=right_margin,
        topMargin=top_margin,
        bottomMargin=bottom_margin,
    )
    doc.addPageTemplates([
        PageTemplate(id='gp_letter', frames=[frame], onPage=_draw_letterhead),
    ])

    styles = _styles()
    body = []

    body.append(Paragraph(f'Date: {_p(batch.letter_date)}', styles['date']))
    body.append(Paragraph('To,', styles['to_line']))
    body.append(Paragraph(_p(_salutation_name(faculty.name)), styles['name']))
    if faculty.designation:
        body.append(Paragraph(_p(faculty.designation), styles['to_line']))
    if faculty.college_name:
        body.append(Paragraph(_p(faculty.college_name), styles['to_line']))
    if faculty.city_state:
        body.append(Paragraph(_p(faculty.city_state), styles['to_line']))

    body.append(Paragraph(f'Subject:  {_p(batch.subject_line)}', styles['sub']))

    sem_phrase = _semester_phrase_from_subject_line(batch.subject_line)
    body.append(Paragraph(
        'I am directed to inform that you are appointed as an external examiner to conduct '
        f'Project / viva examination of {_p(sem_phrase)} as per the following schedule:',
        styles['intro'],
    ))

    body.append(Paragraph(f'Subject Name : {_p(batch.subject_name)}', styles['subject_name']))
    body.append(_schedule_box(batch, styles))
    body.append(Spacer(1, 6 * mm))

    for i, text in enumerate(GP_STATIC_TERMS, start=1):
        body.append(Paragraph(f'<b>{i}.</b>  {_p(text)}', styles['term']))
    body.append(Paragraph(_p(GP_REMUNERATION_LINE), styles['term_bold']))

    sig_path, advisor_title, advisor_name = _resolve_gp_signature(batch)
    body.append(Paragraph(_p(advisor_title or 'Advisor'), styles['sign_label']))
    body.append(Paragraph('for', styles['sign_for']))
    if sig_path:
        try:
            body.append(Image(str(sig_path), width=28 * mm, height=16 * mm, hAlign='LEFT'))
        except Exception:
            pass
    body.append(Paragraph(_p(advisor_name or '(Mr Rohit Patel)'), styles['sign']))

    _w, block_h = _listWrapOn(body, frame_w, None)
    top_pad = max(0, (frame_h - block_h) / 2.0)
    if block_h > frame_h:
        doc.build(body)
    else:
        doc.build([Spacer(1, top_pad), KeepTogether(body)])
    return buffer.getvalue()


def gp_invitation_pdf_response(batch, faculty):
    pdf_bytes = build_gp_invitation_pdf(batch, faculty)
    response = HttpResponse(pdf_bytes, content_type='application/pdf')
    response['Content-Disposition'] = f'attachment; filename="{faculty.invite_filename}"'
    return response


def _gp_thanks_styles():
    font = 'Times-Roman'
    bold = 'Times-Bold'
    return {
        'date': ParagraphStyle(
            'GPThanksDate', fontName=bold, fontSize=12, leading=16,
            alignment=TA_RIGHT, spaceAfter=14,
        ),
        'to_line': ParagraphStyle(
            'GPThanksTo', fontName=font, fontSize=12, leading=15,
            alignment=TA_LEFT, spaceAfter=0,
        ),
        'name': ParagraphStyle(
            'GPThanksName', fontName=bold, fontSize=12, leading=15,
            alignment=TA_LEFT, spaceAfter=0,
        ),
        'conducted': ParagraphStyle(
            'GPThanksConducted', fontName=bold, fontSize=12, leading=16,
            alignment=TA_LEFT, spaceBefore=14, spaceAfter=10,
        ),
        'dear': ParagraphStyle(
            'GPThanksDear', fontName=font, fontSize=12, leading=16,
            alignment=TA_LEFT, spaceAfter=8,
        ),
        'body': ParagraphStyle(
            'GPThanksBody', fontName=font, fontSize=12, leading=17,
            alignment=TA_JUSTIFY, spaceAfter=10,
        ),
        'closing': ParagraphStyle(
            'GPThanksClosing', fontName=font, fontSize=12, leading=16,
            alignment=TA_LEFT, spaceBefore=4, spaceAfter=4,
        ),
        'sign': ParagraphStyle(
            'GPThanksSign', fontName=bold, fontSize=12, leading=15,
            alignment=TA_LEFT, spaceAfter=0,
        ),
    }


GP_THANKS_PARA_1 = (
    'LJIET is a forward-looking reputed engineering institution with an objective to provide '
    'excellence in higher education across the state of Gujarat.'
)
GP_THANKS_PARA_2 = (
    'We are highly thankful that you accepted our invitation and spared time from your busy '
    'schedule to come to our institute for evaluating Group Project / Viva Examination. It was '
    'indeed a very enriching experience for our students as well as faculties.'
)
GP_THANKS_PARA_3 = (
    'We look forward to continue our relationship and request you to give benefit of your '
    'expertise to our students from time to time.'
)


def build_gp_thanks_pdf(batch, faculty):
    """Thank-you letter for GP Project Examination (LJU letterhead)."""
    from reportlab.platypus.flowables import _listWrapOn

    buffer = io.BytesIO()
    page_w, page_h = A4
    top_margin = 42 * mm
    bottom_margin = 32 * mm
    left_margin = 20 * mm
    right_margin = 20 * mm
    frame_w = page_w - left_margin - right_margin
    frame_h = page_h - top_margin - bottom_margin

    frame = Frame(
        left_margin, bottom_margin, frame_w, frame_h,
        id='gp_thanks', showBoundary=0,
        leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0,
    )
    doc = BaseDocTemplate(
        buffer, pagesize=A4, title=faculty.thanks_filename,
        leftMargin=left_margin, rightMargin=right_margin,
        topMargin=top_margin, bottomMargin=bottom_margin,
    )
    doc.addPageTemplates([
        PageTemplate(id='gp_thanks', frames=[frame], onPage=_draw_letterhead),
    ])

    styles = _gp_thanks_styles()
    body = []
    letter_date = batch.exam_date or batch.letter_date
    body.append(Paragraph(f'Date: {_p(letter_date)}', styles['date']))
    body.append(Paragraph('To,', styles['to_line']))
    body.append(Paragraph(_p(_salutation_name(faculty.name)), styles['name']))
    if faculty.designation:
        body.append(Paragraph(_p(faculty.designation.rstrip(',') + ','), styles['to_line']))
    if faculty.college_name:
        body.append(Paragraph(_p(faculty.college_name.rstrip(',') + ','), styles['to_line']))
    if faculty.city_state:
        body.append(Paragraph(_p(faculty.city_state), styles['to_line']))

    body.append(Paragraph(
        f'Group Project / Viva Exam Conducted on: {_p(batch.exam_date)}',
        styles['conducted'],
    ))
    body.append(Paragraph('Dear Sir/Madam,', styles['dear']))
    body.append(Paragraph(_p(GP_THANKS_PARA_1), styles['body']))
    body.append(Paragraph(_p(GP_THANKS_PARA_2), styles['body']))
    body.append(Paragraph(_p(GP_THANKS_PARA_3), styles['body']))
    body.append(Paragraph('Thanking you,', styles['closing']))
    body.append(Paragraph('Yours truly,', styles['closing']))

    sig_path, advisor_title, advisor_name = _resolve_gp_signature(batch)
    if sig_path:
        try:
            body.append(Spacer(1, 2 * mm))
            body.append(Image(str(sig_path), width=28 * mm, height=18 * mm, hAlign='LEFT'))
        except Exception:
            pass
    body.append(Paragraph(_p(advisor_title or 'Advisor'), styles['sign']))
    body.append(Paragraph(_p(advisor_name or '(Mr. Rohit Patel)'), styles['sign']))

    _w, block_h = _listWrapOn(body, frame_w, None)
    top_pad = max(0, (frame_h - block_h) / 2.0)
    doc.build([Spacer(1, top_pad), KeepTogether(body)])
    return buffer.getvalue()


def gp_thanks_pdf_response(batch, faculty):
    pdf_bytes = build_gp_thanks_pdf(batch, faculty)
    response = HttpResponse(pdf_bytes, content_type='application/pdf')
    response['Content-Disposition'] = f'attachment; filename="{faculty.thanks_filename}"'
    return response
