import logging
import threading
import time
from datetime import timedelta

from django.conf import settings
from django.db import connection, transaction
from django.db.models import Q
from django.utils import timezone

from newsletter.models import Subscription

from . import emails
from .models import BlogPost, BlogSourceType, PostNotification

from newsletter.quota import remaining_today

logger = logging.getLogger(__name__)

LOCK_SECONDS = 120
CHUNK_SIZE = 10
MAX_ATTEMPTS = 3


def _background(fn, *args):
    """Runs fn in a daemon thread (EMAIL_SEND_ASYNC) or inline. Never raises."""
    def runner():
        try:
            fn(*args)
        except Exception:
            logger.exception("Blog background job failed: %s", getattr(fn, "__name__", fn))
        finally:
            if settings.EMAIL_SEND_ASYNC:
                connection.close()

    if settings.EMAIL_SEND_ASYNC:
        threading.Thread(target=runner, daemon=True).start()
    else:
        runner()


# --------------------------------------------------------------------------- admin notifications
def notify_post_failed(title, stage, error, user_label="", outcome=""):
    message = f"{type(error).__name__}: {error}"[:600] if isinstance(error, BaseException) else str(error)[:600]
    _background(emails.send_post_failed_admin_email, title, stage, message, user_label, outcome)


def _publish_jobs(post_id, subscriber_count, newsletter_queued):
    post = BlogPost.objects.get(pk=post_id)
    emails.send_post_published_admin_email(post, subscriber_count, newsletter_queued)
    if newsletter_queued:
        process_post_newsletter(post_id, None)


def on_manual_post_published(post):
    """Call once, when a manual post goes live for the first time. Runs after the DB transaction commits."""
    post_id = post.pk

    def go():
        current = BlogPost.objects.get(pk=post_id)
        subscribers = Subscription.objects.filter(is_active=True).count()
        queued = current.notify_subscribers and subscribers > 0
        if queued:
            BlogPost.objects.filter(pk=post_id, newsletter_requested_at__isnull=True).update(
                newsletter_requested_at=timezone.now()
            )
        _background(_publish_jobs, post_id, subscribers, queued)

    transaction.on_commit(go)


def queue_newsletter(post_id):
    """Admin action: (re)send to every active subscriber who has not received this post yet."""
    transaction.on_commit(lambda: _background(process_post_newsletter, post_id, None))


# --------------------------------------------------------------------------- newsletter sending
def _claim(post_id):
    now = timezone.now()
    updated = (
        BlogPost.objects.filter(pk=post_id, newsletter_completed_at__isnull=True)
        .filter(Q(newsletter_lock_until__isnull=True) | Q(newsletter_lock_until__lt=now))
        .update(newsletter_lock_until=now + timedelta(seconds=LOCK_SECONDS))
    )
    return updated == 1


def _pending(post):
    done = PostNotification.objects.filter(post=post).filter(
        Q(status=PostNotification.Status.SENT) | Q(attempts__gte=MAX_ATTEMPTS)
    ).values("subscription_id")
    return Subscription.objects.filter(is_active=True).exclude(pk__in=done)


def _remaining(post, attempted_ids):
    recent = PostNotification.objects.filter(
        post=post, status=PostNotification.Status.FAILED,
        updated_at__gte=timezone.now() - timedelta(hours=settings.NEWSLETTER_RETRY_HOURS),
    ).values("subscription_id")
    return _pending(post).exclude(pk__in=recent).exclude(pk__in=attempted_ids).order_by("pk")


def process_post_newsletter(post_id, max_seconds=None):
    """
    Sends the 'new post' email to subscribers who have not received it. Safe to call repeatedly:
    an atomic lock stops two workers sending at once, and each result is recorded per subscriber.
    """
    deadline = time.monotonic() + max_seconds if max_seconds else None
    if not _claim(post_id):
        return {"post_id": post_id, "claimed": False}

    sent = failed = 0
    attempted = set()
    completed = False
    try:
        post = BlogPost.objects.get(pk=post_id)
        if not post.is_published:
            return {"post_id": post_id, "claimed": True, "skipped": "post is not published"}

        while True:
            size = min(CHUNK_SIZE, remaining_today())
            batch = list(_remaining(post, attempted)[:size]) if size else []
            if not batch:
                completed = not _pending(post).exists()
                break
            for subscription in batch:
                attempted.add(subscription.pk)
                ok = emails.send_post_newsletter_email(post, subscription)
                record, _ = PostNotification.objects.get_or_create(post=post, subscription=subscription)
                record.attempts += 1
                record.status = PostNotification.Status.SENT if ok else PostNotification.Status.FAILED
                record.sent_at = timezone.now() if ok else record.sent_at
                record.save()
                sent += 1 if ok else 0
                failed += 0 if ok else 1
            BlogPost.objects.filter(pk=post_id).update(
                newsletter_lock_until=timezone.now() + timedelta(seconds=LOCK_SECONDS)
            )
            if deadline and time.monotonic() > deadline:
                break
    finally:
        fields = {"newsletter_lock_until": None}
        if completed:
            fields["newsletter_completed_at"] = timezone.now()
        BlogPost.objects.filter(pk=post_id).update(**fields)

    if completed:
        gave_up = PostNotification.objects.filter(post_id=post_id, attempts__gte=MAX_ATTEMPTS).exclude(
            status=PostNotification.Status.SENT
        ).count()
        if gave_up:
            notify_post_failed(
                post.title, "Newsletter delivery",
                f"{gave_up} subscriber email(s) failed after {MAX_ATTEMPTS} attempts.",
                outcome="The post is live. Check the Mailgun logs and the MAILGUN_* settings.",
            )
    return {"post_id": post_id, "claimed": True, "sent": sent, "failed": failed, "completed": completed}


def process_pending_newsletters(max_seconds=None):
    """Cron: continues every post whose newsletter was requested but is not finished."""
    deadline = time.monotonic() + max_seconds if max_seconds else None
    ids = list(
        BlogPost.objects.filter(
            source_type=BlogSourceType.MANUAL, newsletter_requested_at__isnull=False, newsletter_completed_at__isnull=True
        ).values_list("pk", flat=True)
    )
    results = []
    for post_id in ids:
        remaining = None
        if deadline:
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                break
        results.append(process_post_newsletter(post_id, remaining))
    return results