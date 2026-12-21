"""One shared daily allowance for every bulk email (Mailgun Free: 100/day in total)."""
from datetime import timedelta

from django.conf import settings
from django.utils import timezone


def remaining_today():
    from blog.models import PostNotification

    from .campaign_models import CampaignDelivery

    since = timezone.now() - timedelta(hours=24)
    used = (
        PostNotification.objects.filter(sent_at__gte=since).count()
        + CampaignDelivery.objects.filter(sent_at__gte=since).count()
    )
    return max(settings.NEWSLETTER_DAILY_LIMIT - used, 0)