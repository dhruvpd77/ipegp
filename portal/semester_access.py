"""Semester active/inactive access rules for portal users."""
from .models import User


def get_user_semester(user):
    """Return the Semester linked to this user's profile, if any."""
    if not user or not getattr(user, 'is_authenticated', False):
        return None
    if user.role == User.Role.SEMESTER_ADMIN:
        try:
            return user.semester_admin_assignment.semester
        except Exception:
            return None
    if user.role == User.Role.DEPARTMENT_ADMIN:
        try:
            return user.department_admin_assignment.department.semester
        except Exception:
            return None
    if user.role == User.Role.FACULTY:
        try:
            return user.faculty_profile.department.semester
        except Exception:
            return None
    if user.role == User.Role.STUDENT:
        try:
            return user.student_profile.department.semester
        except Exception:
            return None
    return None


def is_portal_user_blocked_by_inactive_semester(user):
    """
    Block all semester-scoped users when their semester is inactive:
    semester admin, department admin, faculty (incl. external), and students.

    Super Admin / Django superuser stay active so they can re-activate the semester.
    """
    if not user or not getattr(user, 'is_authenticated', False):
        return False
    if user.is_superuser or user.role == User.Role.SUPER_ADMIN:
        return False
    if user.role not in (
        User.Role.SEMESTER_ADMIN,
        User.Role.DEPARTMENT_ADMIN,
        User.Role.FACULTY,
        User.Role.STUDENT,
    ):
        return False
    semester = get_user_semester(user)
    if semester is None:
        return False
    return not semester.is_active


def inactive_semester_login_message(user):
    """User-facing reason when login is refused due to inactive semester."""
    semester = get_user_semester(user)
    if semester is None:
        return (
            'Login is disabled because your academic semester is inactive. '
            'Please contact the institute administrator.'
        )
    return (
        f'Login is disabled because semester "{semester.name}" is inactive. '
        'All portal access for this semester is turned off until a Super Admin activates it again.'
    )


def can_manage_semester_status(user, semester):
    """
    Super Admin may always toggle.
    Semester Admin may deactivate their own active semester (only Super Admin can re-activate).
    """
    if user.is_superuser or user.role == User.Role.SUPER_ADMIN:
        return True
    if user.role == User.Role.SEMESTER_ADMIN:
        try:
            assigned = user.semester_admin_assignment.semester_id == semester.pk
        except Exception:
            return False
        if not assigned:
            return False
        # While active they may deactivate; while inactive they cannot log in / toggle.
        return bool(semester.is_active)
    return False
