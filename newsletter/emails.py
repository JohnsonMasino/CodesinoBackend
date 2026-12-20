from django.conf import settings
from django.urls import reverse

from core.mailer import send_email

# Visitor-facing email: sent from DEFAULT_FROM_EMAIL (noreply@codesinodev.com), with the logo.


def build_unsubscribe_url(subscription):
    path = settings.FRONTEND_UNSUBSCRIBE_PATH
    if not path.startswith("/"):
        path = "/" + path
    return f"{settings.FRONTEND_URL}{path}?token={subscription.get_unsubscribe_token()}"


def send_subscription_welcome_email(subscription):
    return send_email(
        to=subscription.email,
        subject="You're subscribed | Codesino Development",
        template="newsletter/subscribed.html",
        context={"subscription": subscription, "unsubscribe_url": build_unsubscribe_url(subscription)},
    )


# Internal notice: sent from NOTICE_FROM_EMAIL, no logo.


def send_subscription_admin_alert(subscription, total_active=None):
    recipients = settings.ADMIN_NOTIFICATION_EMAILS
    if not recipients:
        return False
    admin_url = ""
    if settings.BACKEND_URL:
        admin_url = settings.BACKEND_URL + reverse("admin:newsletter_subscription_change", args=[subscription.pk])
    return send_email(
        to=recipients,
        subject=f"New newsletter subscriber: {subscription.email}",
        template="newsletter/subscription_admin_alert.html",
        context={"subscription": subscription, "admin_url": admin_url, "total_active": total_active},
        from_email=settings.NOTICE_FROM_EMAIL,
    )