"""Creates the recurring drafts and sends due campaigns. Called by the send-newsletters cron."""
import logging
import time
from datetime import datetime, timedelta, timezone as dt_timezone

from django.conf import settings
from django.db.models import Q
from django.urls import reverse
from django.utils import timezone

from blog.models import BlogPost, BlogSourceType
from blog.utils import cloudinary_variant
from core.mailer import send_email

from .campaign_models import Campaign, CampaignDelivery
from .emails import build_unsubscribe_url
from .models import Subscription
from .quota import remaining_today

logger = logging.getLogger(__name__)

LOCK_SECONDS = 120
CHUNK_SIZE = 10
MAX_ATTEMPTS = 3
EXPIRE_DAYS = 7  # a monthly/digest not started this long after its date is dropped

THEMES = {
    1: "New year: help clients plan this year's digital projects.",
    2: "Spotlight: mobile apps. Consider a discount.",
    3: "Spotlight: websites. Consider a discount.",
    4: "Show a recent client project or case study.",
    5: "New feature or product we built.",
    6: "Mid-year check: website health and maintenance.",
    7: "Spotlight: automation and AI for small businesses.",
    8: "Behind the scenes: the team and how we work.",
    9: "Get your business ready for the end-of-year rush.",
    10: "Cybersecurity Awareness Month: practical safety tips.",
    11: "Black Friday offer on one service.",
    12: "Thank you, year in review and holiday hours.",
}


# ---------------------------------------------------------------- email
def send_campaign_email(campaign, to, unsubscribe_url, subject_prefix=""):
    offer_live = campaign.offer_text and (not campaign.offer_ends or campaign.offer_ends >= timezone.now().date())
    return send_email(
        to=to,
        subject=subject_prefix + campaign.subject,
        template="newsletter/campaign.html",
        context={
            "campaign": campaign,
            "image_url": cloudinary_variant(campaign.image, "c_fill,w_1072,h_560,q_auto,f_jpg") if campaign.image else "",
            "offer_live": offer_live,
            "posts": campaign.posts.filter(is_published=True).order_by("-source_type", "-published_at"),
            "unsubscribe_url": unsubscribe_url,
        },
        from_email=settings.NEWSLETTER_FROM_EMAIL,
        headers={"List-Unsubscribe": f"<{unsubscribe_url}>"},
    )


def _notify_admin(campaign, message):
    if not settings.ADMIN_NOTIFICATION_EMAILS:
        return
    admin_url = ""
    if settings.BACKEND_URL:
        admin_url = settings.BACKEND_URL + reverse("admin:newsletter_campaign_change", args=[campaign.pk])
    send_email(
        to=settings.ADMIN_NOTIFICATION_EMAILS,
        subject=f"Newsletter: {campaign}",
        template="newsletter/campaign_notice_admin.html",
        context={"campaign": campaign, "message": message, "admin_url": admin_url},
        from_email=settings.NOTICE_FROM_EMAIL,
    )


# ---------------------------------------------------------------- recurring drafts
def _at_8(year, month, day):
    return datetime(year, month, day, 8, 0, tzinfo=dt_timezone.utc)


def _digest_posts():
    now = timezone.now()
    live = BlogPost.objects.filter(is_published=True)
    ours = list(live.filter(source_type=BlogSourceType.MANUAL, published_at__gte=now - timedelta(days=30))
                .order_by("-published_at")[:3])
    news, seen = [], set()
    for post in live.filter(source_type=BlogSourceType.FETCHED, published_at__gte=now - timedelta(days=3)).order_by("-published_at"):
        if post.category not in seen and post.category != "world":
            seen.add(post.category)
            news.append(post)
        if len(news) == 5:
            break
    return ours + news


def prepare_campaigns():
    now = timezone.now()

    # Next month's welcome draft, from the 20th
    if now.day >= 20:
        year, month = (now.year + 1, 1) if now.month == 12 else (now.year, now.month + 1)
        campaign, _ = Campaign.objects.get_or_create(
            period=f"monthly:{year}-{month:02d}",
            defaults={"kind": Campaign.Kind.MONTHLY, "send_at": _at_8(year, month, 1), "notes": THEMES[month]},
        )
        if now.day >= 25 and campaign.status == Campaign.Status.DRAFT and not campaign.reminded_at:
            _notify_admin(campaign, "Next month's welcome email is still a draft. Write it and mark it Ready.")
            Campaign.objects.filter(pk=campaign.pk).update(reminded_at=now)

    # Digest, created on the 14th and sent on the 15th unless cancelled
    period = f"digest:{now.year}-{now.month:02d}"
    if now.day in (14, 15) and not Campaign.objects.filter(period=period).exists():
        posts = _digest_posts()
        if posts:
            label = f"{now:%B %Y}"
            campaign, created = Campaign.objects.get_or_create(
                period=period,
                defaults={
                    "kind": Campaign.Kind.DIGEST, "status": Campaign.Status.READY,
                    "send_at": _at_8(now.year, now.month, 15),
                    "subject": f"Tech digest: {label}", "headline": "What's new in tech",
                },
            )
            if created:
                campaign.posts.set(posts)
                _notify_admin(campaign, "The digest is scheduled for the 15th at 9:00 am. Edit or cancel it if needed.")

    # Never send a recurring email long after its date
    Campaign.objects.filter(
        kind__in=[Campaign.Kind.MONTHLY, Campaign.Kind.DIGEST],
        status__in=[Campaign.Status.DRAFT, Campaign.Status.READY],
        send_at__lt=now - timedelta(days=EXPIRE_DAYS),
    ).update(status=Campaign.Status.CANCELLED)


# ---------------------------------------------------------------- sending
def _pending(campaign):
    done = campaign.deliveries.filter(
        Q(status=CampaignDelivery.Status.SENT) | Q(attempts__gte=MAX_ATTEMPTS)
    ).values("subscription_id")
    return Subscription.objects.filter(is_active=True).exclude(pk__in=done)


def process_campaign(campaign_id, deadline=None):
    now = timezone.now()
    claimed = (
        Campaign.objects.filter(pk=campaign_id, status__in=[Campaign.Status.READY, Campaign.Status.SENDING])
        .filter(Q(lock_until__isnull=True) | Q(lock_until__lt=now))
        .update(lock_until=now + timedelta(seconds=LOCK_SECONDS), status=Campaign.Status.SENDING)
    )
    if not claimed:
        return {"campaign_id": campaign_id, "claimed": False}

    sent = failed = 0
    try:
        campaign = Campaign.objects.get(pk=campaign_id)
        while not deadline or time.monotonic() < deadline:
            # a failed address waits before it is retried
            recent = campaign.deliveries.filter(
                status=CampaignDelivery.Status.FAILED,
                updated_at__gte=timezone.now() - timedelta(hours=settings.NEWSLETTER_RETRY_HOURS),
            ).values("subscription_id")
            size = min(CHUNK_SIZE, remaining_today())
            batch = list(_pending(campaign).exclude(pk__in=recent).order_by("pk")[:size]) if size else []
            if not batch:
                break
            for subscription in batch:
                ok = send_campaign_email(campaign, subscription.email, build_unsubscribe_url(subscription))
                record, _ = CampaignDelivery.objects.get_or_create(campaign=campaign, subscription=subscription)
                record.attempts += 1
                record.status = CampaignDelivery.Status.SENT if ok else CampaignDelivery.Status.FAILED
                record.sent_at = timezone.now() if ok else None
                record.save()
                sent += bool(ok)
                failed += not ok
            Campaign.objects.filter(pk=campaign_id).update(
                lock_until=timezone.now() + timedelta(seconds=LOCK_SECONDS)
            )

        completed = not _pending(campaign).exists()
        if completed:
            Campaign.objects.filter(pk=campaign_id, status=Campaign.Status.SENDING).update(
                status=Campaign.Status.SENT, completed_at=timezone.now()
            )
            gave_up = campaign.deliveries.filter(status=CampaignDelivery.Status.FAILED).count()
            if gave_up:
                _notify_admin(campaign, f"{gave_up} email(s) failed after {MAX_ATTEMPTS} attempts. Check Mailgun.")
    finally:
        Campaign.objects.filter(pk=campaign_id).update(lock_until=None)
    return {"campaign_id": campaign_id, "claimed": True, "sent": sent, "failed": failed, "completed": completed}


def process_due_campaigns(max_seconds=None):
    deadline = time.monotonic() + max_seconds if max_seconds else None
    prepare_campaigns()
    due = Campaign.objects.filter(
        Q(status=Campaign.Status.SENDING) | Q(status=Campaign.Status.READY, send_at__lte=timezone.now())
    ).order_by("send_at")
    return [process_campaign(pk, deadline) for pk in list(due.values_list("pk", flat=True))]