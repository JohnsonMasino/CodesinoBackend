from datetime import timedelta

from django.conf import settings
from django.db.models import Case, IntegerField, Q, Value, When
from django.db.models.functions import Coalesce
from django.utils import timezone

from .models import BlogPost, BlogSourceType


def public_posts(*, category=None, source=None, q=None, ordering="featured"):
    """
    Published posts. Default ordering "featured":
      1. our own (manual) posts from the last BLOG_MANUAL_PIN_DAYS days, and anything pinned, newest first
      2. everything else, newest first
    so a freshly published manual post is always at position 1 and stays in the first three.
    ordering="latest" is plain newest-first.
    """
    qs = BlogPost.objects.filter(is_published=True).annotate(sort_at=Coalesce("published_at", "created_at"))
    if category:
        qs = qs.filter(category=category)
    if source:
        qs = qs.filter(source_type=source)
    if q:
        qs = qs.filter(Q(title__icontains=q) | Q(excerpt__icontains=q) | Q(tags__icontains=q))

    if ordering == "latest":
        return qs.order_by("-sort_at", "-id")

    cutoff = timezone.now() - timedelta(days=settings.BLOG_MANUAL_PIN_DAYS)
    top = Q(is_pinned=True) | (Q(source_type=BlogSourceType.MANUAL) & Q(sort_at__gte=cutoff))
    return qs.annotate(
        priority=Case(When(top, then=Value(0)), default=Value(1), output_field=IntegerField())
    ).order_by("priority", "-sort_at", "-id")