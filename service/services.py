import logging
import threading

from django.conf import settings
from django.db import connection, transaction
from django.utils import timezone

from . import emails
from .models import ServiceRequest

logger = logging.getLogger(__name__)


def _send_notifications(request_id):
    """Sends the client receipt + admin alert and records when each one went out."""
    try:
        service_request = ServiceRequest.objects.get(pk=request_id)
        if emails.send_service_received_email(service_request):
            ServiceRequest.objects.filter(pk=request_id).update(confirmation_sent_at=timezone.now())
        if emails.send_service_admin_alert(service_request):
            ServiceRequest.objects.filter(pk=request_id).update(admin_notified_at=timezone.now())
    except Exception:  # never let mail problems surface to the client
        logger.exception("Service request notifications failed for request %s", request_id)
    finally:
        if settings.EMAIL_SEND_ASYNC:
            connection.close()  # release this thread's DB connection


def _dispatch(request_id):
    if settings.EMAIL_SEND_ASYNC:
        threading.Thread(target=_send_notifications, args=(request_id,), daemon=True).start()
    else:
        _send_notifications(request_id)


def submit_service_request(data, ip_address=None):
    service_request = ServiceRequest.objects.create(
        name=data["name"].strip(),
        email=data["email"],
        phone=data.get("phone", ""),
        whatsapp=data.get("whatsapp", ""),
        preferred_contact=data.get("preferred_contact") or "email",
        service=data["service"].strip(),
        budget=(data.get("budget") or "").strip(),
        message=data["message"].strip(),
        ip_address=ip_address,
    )
    transaction.on_commit(lambda: _dispatch(service_request.pk))
    return service_request