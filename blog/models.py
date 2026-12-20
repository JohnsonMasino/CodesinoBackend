import secrets

from django.conf import settings
from django.db import models
from django.db.models.signals import post_delete
from django.dispatch import receiver
from django.utils import timezone
from django.utils.text import slugify

from .images import delete_image
from .utils import cloudinary_variant, make_excerpt, reading_time


class BlogCategory(models.TextChoices):
    TECH = "tech", "Technology"
    AI = "ai", "AI & Machine Learning"
    SOFTWARE = "software", "Software Development"
    CYBERSECURITY = "cybersecurity", "Cybersecurity"
    BLOCKCHAIN = "blockchain", "Blockchain & Crypto"
    FINANCE = "finance", "Finance & Economy"
    STOCKS = "stocks", "Stock Market"
    WORLD = "world", "World & Conflict"
    STARTUPS = "startups", "Startups & Business"
    COMPANY = "company", "Company News"


class BlogSourceType(models.TextChoices):
    MANUAL = "manual", "Written by us"
    FETCHED = "fetched", "Fetched news"


class BlogPost(models.Model):
    """
    One blog post. Two kinds, same shape:
      manual  - written in the admin, image uploaded to Cloudinary, newsletter sent when first published.
      fetched - pulled automatically from news sources (headline, short summary, image URL, link to the source).
    """

    # Existing columns (kept): title, image, content, created_at
    title = models.CharField(max_length=200)
    image = models.URLField(max_length=1000, blank=True, help_text="Cloudinary URL (filled automatically on upload).")
    content = models.TextField(blank=True, help_text="Full text. Plain text, blank line between paragraphs.")
    created_at = models.DateTimeField(auto_now_add=True)

    # New columns
    slug = models.SlugField(max_length=120, unique=True, null=True, blank=True, editable=False)
    excerpt = models.CharField(max_length=320, blank=True, help_text="Short preview. Created from the text if left empty.")
    image_public_id = models.CharField(max_length=255, blank=True, editable=False)
    category = models.CharField(max_length=20, choices=BlogCategory.choices, default=BlogCategory.TECH, db_index=True)
    source_type = models.CharField(
        max_length=10, choices=BlogSourceType.choices, default=BlogSourceType.MANUAL, db_index=True
    )
    source_name = models.CharField(max_length=100, blank=True, help_text="Publisher name (fetched) or our brand (manual).")
    source_url = models.URLField(max_length=1000, blank=True, help_text="Link to the original article (fetched posts).")
    external_id = models.CharField(max_length=64, unique=True, null=True, blank=True, editable=False)
    author = models.CharField(max_length=100, blank=True)
    tags = models.CharField(max_length=200, blank=True, help_text="Comma separated, e.g. AI, Python, Security")

    is_published = models.BooleanField(default=True, db_index=True)
    is_pinned = models.BooleanField(default=False, help_text="Keep at the top of the blog page.")
    notify_subscribers = models.BooleanField(
        default=True, help_text="Email newsletter subscribers when this post is first published."
    )
    published_at = models.DateTimeField(null=True, blank=True, db_index=True)
    updated_at = models.DateTimeField(auto_now=True)

    # Newsletter tracking (manual posts)
    newsletter_requested_at = models.DateTimeField(null=True, blank=True)
    newsletter_completed_at = models.DateTimeField(null=True, blank=True)
    newsletter_lock_until = models.DateTimeField(null=True, blank=True)

    class Meta:
        ordering = ("-created_at",)
        indexes = [
            models.Index(fields=["is_published", "-published_at"], name="blog_pub_idx"),
            models.Index(fields=["source_type", "-published_at"], name="blog_src_idx"),
        ]

    # ---- helpers -----------------------------------------------------------
    def _unique_slug(self):
        base = slugify(self.title)[:80] or "post"
        candidate = base
        while BlogPost.objects.filter(slug=candidate).exclude(pk=self.pk).exists():
            candidate = f"{base}-{secrets.token_hex(3)}"
        return candidate

    def save(self, *args, **kwargs):
        if self.source_type == BlogSourceType.MANUAL and not self.source_name:
            self.source_name = settings.BRAND_NAME
        if self.is_published and not self.published_at:
            self.published_at = timezone.now()
        if not self.excerpt:
            self.excerpt = make_excerpt(self.content or self.title)
        if not self.slug:
            self.slug = self._unique_slug()
        super().save(*args, **kwargs)

    @property
    def tag_list(self):
        return [t.strip() for t in self.tags.split(",") if t.strip()]

    @property
    def read_time_minutes(self):
        return reading_time(self.content)

    @property
    def public_url(self):
        path = settings.FRONTEND_BLOG_PATH if settings.FRONTEND_BLOG_PATH.startswith("/") else "/" + settings.FRONTEND_BLOG_PATH
        return f"{settings.FRONTEND_URL}{path}?post={self.slug or self.pk}"

    @property
    def image_thumbnail(self):
        return cloudinary_variant(self.image, "c_fill,w_640,h_360,q_auto,f_auto")

    @property
    def image_large(self):
        return cloudinary_variant(self.image, "c_limit,w_1600,q_auto,f_auto")

    @property
    def image_for_email(self):
        return cloudinary_variant(self.image, "c_fill,w_1072,h_560,q_auto,f_jpg")

    def __str__(self):
        return self.title


@receiver(post_delete, sender=BlogPost)
def _delete_cloudinary_image(sender, instance, **kwargs):
    delete_image(instance.image_public_id)


class PostNotification(models.Model):
    """Per-subscriber record of the 'new post' newsletter, so sending can resume and never duplicates."""

    class Status(models.TextChoices):
        SENT = "sent", "Sent"
        FAILED = "failed", "Failed"

    post = models.ForeignKey(BlogPost, on_delete=models.CASCADE, related_name="notifications")
    subscription = models.ForeignKey("newsletter.Subscription", on_delete=models.CASCADE, related_name="+")
    status = models.CharField(max_length=8, choices=Status.choices, default=Status.FAILED)
    attempts = models.PositiveSmallIntegerField(default=0)
    sent_at = models.DateTimeField(null=True, blank=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        constraints = [models.UniqueConstraint(fields=["post", "subscription"], name="blog_one_notice_per_subscriber")]

    def __str__(self):
        return f"{self.post_id} -> {self.subscription_id} ({self.status})"


class NewsSource(models.Model):
    """A feed the fetcher reads. Add, disable or fix feeds in the admin, no redeploy needed."""

    name = models.CharField(max_length=100)
    url = models.URLField(max_length=500, unique=True, help_text="RSS or Atom feed URL.")
    category = models.CharField(max_length=20, choices=BlogCategory.choices, default=BlogCategory.TECH)
    is_active = models.BooleanField(default=True)
    last_fetched_at = models.DateTimeField(null=True, blank=True)
    last_status = models.CharField(max_length=255, blank=True)

    class Meta:
        ordering = ("category", "name")

    def __str__(self):
        return self.name


class NewsFetchRun(models.Model):
    """Log of every fetch run (cron, automatic refresh or admin button)."""

    trigger = models.CharField(max_length=20, default="cron")
    started_at = models.DateTimeField(auto_now_add=True)
    finished_at = models.DateTimeField(null=True, blank=True)
    duration_seconds = models.FloatField(default=0)
    sources_ok = models.PositiveIntegerField(default=0)
    sources_failed = models.PositiveIntegerField(default=0)
    new_posts = models.PositiveIntegerField(default=0)
    pruned = models.PositiveIntegerField(default=0)
    gnews_topic = models.CharField(max_length=30, blank=True)
    errors = models.TextField(blank=True)

    class Meta:
        ordering = ("-started_at",)

    def __str__(self):
        return f"{self.started_at:%Y-%m-%d %H:%M} ({self.trigger}): +{self.new_posts}"