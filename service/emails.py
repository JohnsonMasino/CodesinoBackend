from django.conf import settings
from django.urls import reverse

from core.mailer import send_email

# Client-facing email: sent from DEFAULT_FROM_EMAIL (noreply@codesinodev.com), with the logo.


def send_service_received_email(service_request):
    return send_email(
        to=service_request.email,
        subject="We've received your service request | Codesino Development",
        template="service/service_received.html",
        context={"service_request": service_request, "response_hours": settings.SERVICE_RESPONSE_HOURS},
    )


# Internal notice: sent from NOTICE_FROM_EMAIL, no logo. Reply-To is the client so the admin can just hit Reply.


def send_service_admin_alert(service_request):
    recipients = settings.ADMIN_NOTIFICATION_EMAILS
    if not recipients:
        return False
    admin_url = ""
    if settings.BACKEND_URL:
        admin_url = settings.BACKEND_URL + reverse("admin:service_servicerequest_change", args=[service_request.pk])
    return send_email(
        to=recipients,
        subject=f"New service request: {service_request.service or 'General'} from {service_request.name} "
                f"({service_request.reference})",
        template="service/service_admin_alert.html",
        context={
            "service_request": service_request,
            "admin_url": admin_url,
            "response_hours": settings.SERVICE_RESPONSE_HOURS,
        },
        from_email=settings.NOTICE_FROM_EMAIL,
        reply_to=service_request.email,
    )