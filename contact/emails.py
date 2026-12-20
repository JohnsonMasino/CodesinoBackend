from django.conf import settings
from django.urls import reverse

from core.mailer import send_email

# Visitor-facing email: sent from DEFAULT_FROM_EMAIL (noreply@codesinodev.com), from_email omitted on purpose.


def send_contact_received_email(contact):
    return send_email(
        to=contact.email,
        subject="We've received your request | Codesino Development",
        template="contact/contact_received.html",
        context={"contact": contact},
    )


# Internal notice: sent from NOTICE_FROM_EMAIL, Reply-To is the visitor so the admin can just hit Reply.


def send_contact_admin_alert(contact):
    recipients = settings.ADMIN_NOTIFICATION_EMAILS
    if not recipients:
        return False
    admin_url = ""
    if settings.BACKEND_URL:
        admin_url = settings.BACKEND_URL + reverse("admin:contact_contact_change", args=[contact.pk])
    return send_email(
        to=recipients,
        subject=f"New contact request from {contact.name} ({contact.reference})",
        template="contact/contact_admin_alert.html",
        context={"contact": contact, "admin_url": admin_url},
        from_email=settings.NOTICE_FROM_EMAIL,
        reply_to=contact.email,
    )