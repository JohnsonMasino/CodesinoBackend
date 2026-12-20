import logging
import threading

from django.conf import settings
from django.db import connection, transaction
from django.utils import timezone

from . import emails
from .models import Contact

logger = logging.getLogger(__name__)


def _send_notifications(contact_id):
    """Sends the visitor receipt + admin alert and records when each one went out."""
    try:
        contact = Contact.objects.get(pk=contact_id)
        if emails.send_contact_received_email(contact):
            Contact.objects.filter(pk=contact_id).update(confirmation_sent_at=timezone.now())
        if emails.send_contact_admin_alert(contact):
            Contact.objects.filter(pk=contact_id).update(admin_notified_at=timezone.now())
    except Exception:  # never let mail problems surface to the visitor
        logger.exception("Contact notifications failed for contact %s", contact_id)
    finally:
        if settings.EMAIL_SEND_ASYNC:
            connection.close()  # release this thread's DB connection


def _dispatch(contact_id):
    if settings.EMAIL_SEND_ASYNC:
        threading.Thread(target=_send_notifications, args=(contact_id,), daemon=True).start()
    else:
        _send_notifications(contact_id)


def submit_contact(data, ip_address=None):
    contact = Contact.objects.create(
        name=data["name"].strip(),
        email=data["email"],
        subject=(data.get("subject") or "").strip(),
        message=data["message"].strip(),
        ip_address=ip_address,
    )
    transaction.on_commit(lambda: _dispatch(contact.pk))
    return contact