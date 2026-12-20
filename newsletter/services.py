import logging
import threading

from django.conf import settings
from django.db import IntegrityError, connection, transaction
from django.utils import timezone

from core.exceptions import BusinessError

from . import emails
from .models import Subscription

logger = logging.getLogger(__name__)


def _send_notifications(subscription_id):
    """Sends the subscriber welcome + admin alert and records when each one went out."""
    try:
        subscription = Subscription.objects.get(pk=subscription_id)
        if emails.send_subscription_welcome_email(subscription):
            Subscription.objects.filter(pk=subscription_id).update(welcome_sent_at=timezone.now())
        total_active = Subscription.objects.filter(is_active=True).count()
        if emails.send_subscription_admin_alert(subscription, total_active=total_active):
            Subscription.objects.filter(pk=subscription_id).update(admin_notified_at=timezone.now())
    except Exception:  # never let mail problems surface to the visitor
        logger.exception("Newsletter notifications failed for subscription %s", subscription_id)
    finally:
        if settings.EMAIL_SEND_ASYNC:
            connection.close()  # release this thread's DB connection


def _dispatch(subscription_id):
    if settings.EMAIL_SEND_ASYNC:
        threading.Thread(target=_send_notifications, args=(subscription_id,), daemon=True).start()
    else:
        _send_notifications(subscription_id)


def subscribe(email, ip_address=None):
    """
    Idempotent. New address -> created + emails. Previously unsubscribed -> reactivated + emails.
    Already subscribed -> nothing happens (no second email), the caller still shows the same success message.
    """
    email = email.strip().lower()
    send = False
    with transaction.atomic():
        subscription = Subscription.objects.filter(email__iexact=email).first()
        if subscription is None:
            try:
                with transaction.atomic():
                    subscription = Subscription.objects.create(email=email, ip_address=ip_address)
                send = True
            except IntegrityError:  # two requests raced: the other one won
                subscription = Subscription.objects.get(email__iexact=email)
        elif not subscription.is_active:
            subscription.is_active = True
            subscription.unsubscribed_at = None
            subscription.welcome_sent_at = None
            subscription.save(update_fields=["is_active", "unsubscribed_at", "welcome_sent_at"])
            send = True
        if send:
            transaction.on_commit(lambda: _dispatch(subscription.pk))
    return subscription


def unsubscribe(token):
    """Idempotent: calling it again for an already unsubscribed address succeeds."""
    subscription = Subscription.objects.filter(unsubscribe_token=token).first()
    if subscription is None:
        raise BusinessError("invalid_token", "This unsubscribe link is not valid.", status=404)
    if subscription.is_active:
        subscription.is_active = False
        subscription.unsubscribed_at = timezone.now()
        subscription.save(update_fields=["is_active", "unsubscribed_at"])
    return subscription