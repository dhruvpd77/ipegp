"""Send GP Project Examination invitation emails (invitation PDF only)."""
from __future__ import annotations

from django.conf import settings
from django.core.mail import EmailMultiAlternatives
from django.utils.html import escape

from .gp_invitation_letter import build_gp_invitation_pdf
from .invitation_email import FROM_EMAIL, REPLY_TO, _safe_attachment_name


def build_gp_invitation_email_html(batch, faculty):
    """Professional HTML body for GP Project Examination invitation."""
    name = escape(faculty.name or 'Sir/Madam')
    subject_name = escape(batch.subject_name or 'Group Project')
    exam_date = escape(batch.exam_date or '—')
    exam_time = escape(batch.exam_time or '—')
    branch = escape(batch.branch or '—')
    letter_date = escape(batch.letter_date or '—')
    college = escape(faculty.college_name or '')
    designation = escape(faculty.designation or '')

    return f"""\
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>GP Invitation</title>
</head>
<body style="margin:0;padding:0;background:#f0f2f5;font-family:Segoe UI,Roboto,Helvetica,Arial,sans-serif;color:#1f2937;">
  <table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="background:#f0f2f5;padding:24px 12px;">
    <tr>
      <td align="center">
        <table role="presentation" width="640" cellspacing="0" cellpadding="0" style="max-width:640px;width:100%;background:#ffffff;border-radius:12px;overflow:hidden;box-shadow:0 8px 24px rgba(15,23,42,0.08);">
          <tr>
            <td style="background:linear-gradient(135deg,#0b3d5c 0%,#145a86 100%);padding:28px 32px;color:#ffffff;">
              <div style="font-size:13px;letter-spacing:0.08em;text-transform:uppercase;opacity:0.85;">L. J. University</div>
              <div style="font-size:22px;font-weight:700;margin-top:6px;line-height:1.3;">
                L. J. Institute of Engineering &amp; Technology
              </div>
              <div style="font-size:14px;margin-top:10px;opacity:0.92;">
                Group Project Examination — External Examiner Invitation
              </div>
            </td>
          </tr>
          <tr>
            <td style="padding:28px 32px 8px 32px;">
              <p style="margin:0 0 16px 0;font-size:16px;line-height:1.6;">
                Dear <strong>{name}</strong>,
              </p>
              <p style="margin:0 0 16px 0;font-size:15px;line-height:1.7;color:#374151;">
                Greetings from <strong>L. J. Institute of Engineering &amp; Technology</strong>.
                We are pleased to invite you as an <strong>External Examiner</strong> for conducting
                the <strong>Group Project / Viva Examination</strong> of our B.E. students.
              </p>
              <table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="margin:20px 0;border:1px solid #e5e7eb;border-radius:10px;overflow:hidden;">
                <tr>
                  <td colspan="2" style="background:#f8fafc;padding:12px 16px;font-weight:700;font-size:14px;color:#0b3d5c;border-bottom:1px solid #e5e7eb;">
                    Project Examination Details
                  </td>
                </tr>
                <tr>
                  <td style="padding:10px 16px;width:38%;font-size:13px;color:#6b7280;border-bottom:1px solid #f3f4f6;">Subject Name</td>
                  <td style="padding:10px 16px;font-size:14px;font-weight:600;border-bottom:1px solid #f3f4f6;">{subject_name}</td>
                </tr>
                <tr>
                  <td style="padding:10px 16px;font-size:13px;color:#6b7280;border-bottom:1px solid #f3f4f6;">Exam Date</td>
                  <td style="padding:10px 16px;font-size:14px;font-weight:600;border-bottom:1px solid #f3f4f6;">{exam_date}</td>
                </tr>
                <tr>
                  <td style="padding:10px 16px;font-size:13px;color:#6b7280;border-bottom:1px solid #f3f4f6;">Exam Time</td>
                  <td style="padding:10px 16px;font-size:14px;font-weight:600;border-bottom:1px solid #f3f4f6;">{exam_time}</td>
                </tr>
                <tr>
                  <td style="padding:10px 16px;font-size:13px;color:#6b7280;border-bottom:1px solid #f3f4f6;">Branch</td>
                  <td style="padding:10px 16px;font-size:14px;font-weight:600;border-bottom:1px solid #f3f4f6;">{branch}</td>
                </tr>
                <tr>
                  <td style="padding:10px 16px;font-size:13px;color:#6b7280;">Invitation Date</td>
                  <td style="padding:10px 16px;font-size:14px;font-weight:600;">{letter_date}</td>
                </tr>
              </table>
              {"<p style='margin:0 0 8px 0;font-size:14px;color:#4b5563;'><strong>Designation:</strong> " + designation + "</p>" if designation else ""}
              {"<p style='margin:0 0 12px 0;font-size:14px;color:#4b5563;'><strong>Organization:</strong> " + college + "</p>" if college else ""}
              <p style="margin:0 0 16px 0;font-size:15px;line-height:1.7;color:#374151;">
                Please find attached your official <strong>Invitation Letter</strong> (PDF) for the
                Group Project Examination. Kindly go through the schedule and terms mentioned in the letter.
              </p>
              <p style="margin:0 0 8px 0;font-size:15px;line-height:1.7;color:#374151;">
                We look forward to your kind presence and valuable evaluation of our students’ projects.
              </p>
              <p style="margin:24px 0 0 0;font-size:15px;line-height:1.6;">
                Warm regards,<br>
                <strong>GP Coordination Team</strong><br>
                L. J. Institute of Engineering &amp; Technology<br>
                <a href="mailto:ipeljiet@gmail.com" style="color:#145a86;text-decoration:none;">ipeljiet@gmail.com</a>
              </p>
            </td>
          </tr>
          <tr>
            <td style="padding:18px 32px 24px 32px;background:#f8fafc;border-top:1px solid #e5e7eb;font-size:12px;color:#6b7280;line-height:1.6;">
              This email was sent from the IPE/GP Portal of L. J. Institute of Engineering &amp; Technology.
              If you received this message in error, please ignore it or reply to this address.
            </td>
          </tr>
        </table>
      </td>
    </tr>
  </table>
</body>
</html>
"""


def build_gp_invitation_email_text(batch, faculty):
    name = faculty.name or 'Sir/Madam'
    subject_name = batch.subject_name or 'Group Project'
    return (
        f'Dear {name},\n\n'
        f'Greetings from L. J. Institute of Engineering & Technology.\n'
        f'You are invited as an External Examiner for the Group Project / Viva Examination.\n\n'
        f'Subject Name: {subject_name}\n'
        f'Exam Date: {batch.exam_date}\n'
        f'Exam Time: {batch.exam_time}\n'
        f'Branch: {batch.branch}\n\n'
        f'Please find attached your official Invitation Letter (PDF).\n\n'
        f'Warm regards,\n'
        f'GP Coordination Team\n'
        f'L. J. Institute of Engineering & Technology\n'
        f'ipeljiet@gmail.com\n'
    )


def send_gp_invitation_email(batch, faculty):
    """
    Send GP invitation email with invitation PDF only.
    Returns (ok: bool, message: str).
    """
    to_email = (faculty.email or '').strip()
    if not to_email:
        return False, 'No email address for this examiner.'

    if not getattr(settings, 'EMAIL_HOST_PASSWORD', ''):
        return (
            False,
            'Email is not configured. Set DJANGO_EMAIL_HOST_PASSWORD (Gmail App Password) for ipeljiet@gmail.com.',
        )

    subject_name = batch.subject_name or 'Group Project'
    mail_subject = (
        f'Invitation Letter — External Examiner for Group Project Examination '
        f'({subject_name}) | LJ Institute of Engineering and Technology'
    )

    email = EmailMultiAlternatives(
        subject=mail_subject,
        body=build_gp_invitation_email_text(batch, faculty),
        from_email=FROM_EMAIL,
        to=[to_email],
        reply_to=REPLY_TO,
    )
    email.attach_alternative(build_gp_invitation_email_html(batch, faculty), 'text/html')

    pdf_bytes = build_gp_invitation_pdf(batch, faculty)
    email.attach(
        _safe_attachment_name(faculty.invite_filename, 'GP_INVITE_LETTER.pdf'),
        pdf_bytes,
        'application/pdf',
    )

    email.send(fail_silently=False)
    return True, f'GP invitation email sent to {to_email} (invitation letter attached).'
