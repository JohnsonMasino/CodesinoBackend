from django.db import models


class Campaign(models.Model):
    """A newsletter that is not tied to one blog post."""

    class Kind(models.TextChoices):
        MONTHLY = "monthly", "Monthly welcome (1st)"
        ANNOUNCEMENT = "announcement", "Announcement"
        DIGEST = "digest", "Tech digest (15th)"

    class Status(models.TextChoices):
        DRAFT = "draft", "Draft"
        READY = "ready", "Ready (waiting for send time)"
        SENDING = "sending", "Sending"
        SENT = "sent", "Sent"
        CANCELLED = "cancelled", "Cancelled"

    kind = models.CharField(max_length=15, choices=Kind.choices, default=Kind.ANNOUNCEMENT)
    status = models.CharField(max_length=10, choices=Status.choices, default=Status.DRAFT, db_index=True)
    send_at = models.DateTimeField(null=True, blank=True, help_text="UTC. 08:00 UTC is 9:00 am in Nigeria.")
    notes = models.TextField(blank=True, help_text="Ideas for the writer. Never emailed.")

    subject = models.CharField(max_length=150, blank=True)
    headline = models.CharField(max_length=150, blank=True)
    body = models.TextField(blank=True, help_text="Plain text. Blank line between paragraphs.")
    image = models.URLField(max_length=1000, blank=True)
    image_public_id = models.CharField(max_length=255, blank=True, editable=False)
    offer_text = models.CharField(max_length=200, blank=True, help_text="e.g. 15% off website design")
    offer_ends = models.DateField(null=True, blank=True)
    button_text = models.CharField(max_length=40, blank=True)
    button_url = models.URLField(max_length=500, blank=True)
    posts = models.ManyToManyField("blog.BlogPost", blank=True, related_name="+")

    # "monthly:2027-01" / "digest:2027-01": stops the cron creating the same one twice
    period = models.CharField(max_length=20, unique=True, null=True, blank=True, editable=False)
    reminded_at = models.DateTimeField(null=True, blank=True, editable=False)
    lock_until = models.DateTimeField(null=True, blank=True, editable=False)
    completed_at = models.DateTimeField(null=True, blank=True, editable=False)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ("-created_at",)

    def missing_fields(self):
        if self.kind == self.Kind.DIGEST:
            needed = {"subject": self.subject, "headline": self.headline, "posts": self.pk and self.posts.exists()}
        else:
            needed = {"subject": self.subject, "headline": self.headline, "body": self.body.strip()}
        return [name for name, value in needed.items() if not value]

    def __str__(self):
        return self.subject or f"{self.get_kind_display()} ({self.period or 'draft'})"


class CampaignDelivery(models.Model):
    class Status(models.TextChoices):
        SENT = "sent", "Sent"
        FAILED = "failed", "Failed"

    campaign = models.ForeignKey(Campaign, on_delete=models.CASCADE, related_name="deliveries")
    subscription = models.ForeignKey("newsletter.Subscription", on_delete=models.CASCADE, related_name="+")
    status = models.CharField(max_length=8, choices=Status.choices, default=Status.FAILED)
    attempts = models.PositiveSmallIntegerField(default=0)
    sent_at = models.DateTimeField(null=True, blank=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        constraints = [models.UniqueConstraint(fields=["campaign", "subscription"], name="one_campaign_per_subscriber")]