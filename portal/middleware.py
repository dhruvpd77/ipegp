from django.contrib import messages
from django.contrib.auth import logout
from django.shortcuts import redirect

from .semester_access import (
    inactive_semester_login_message,
    is_portal_user_blocked_by_inactive_semester,
)


class SemesterAccessMiddleware:
    """
    When a semester is deactivated, kick out all related users and block portal use.
    Super Admin remains able to log in and activate the semester again.
    """

    ALLOWED_URL_NAMES = frozenset({
        'home',
        'login',
        'logout',
        'change_password',
        'semester_inactive',
    })

    def __init__(self, get_response):
        self.get_response = get_response

    def __call__(self, request):
        user = getattr(request, 'user', None)
        if user is not None and user.is_authenticated and is_portal_user_blocked_by_inactive_semester(user):
            match = getattr(request, 'resolver_match', None)
            url_name = match.url_name if match else None
            if url_name not in self.ALLOWED_URL_NAMES:
                msg = inactive_semester_login_message(user)
                logout(request)
                messages.error(request, msg)
                return redirect('portal:home')
        return self.get_response(request)
