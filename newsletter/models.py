import secrets

from django.db import models


class Subscription(models.Model):
    """
    A newsletter subscriber.

    Lifecycle:  subscribed (is_active=True) --(unsubscribe link / admin)--> unsubscribed (is_active=False)
                unsubscribed --(subscribes again)--> subscribed
    """

    email = models.EmailField(unique=True)
    is_active = models.BooleanField(default=True, db_index=True, help_text="Untick to stop sending newsletters.")
    # null (not blank) so rows created before this upgrade keep working with the unique constraint.
    # Created on demand by get_unsubscribe_token().
    unsubscribe_token = models.CharField(max_length=64, unique=True, null=True, blank=True, editable=False)
    ip_address = models.GenericIPAddressField(null=True, blank=True)

    # Email tracking
    welcome_sent_at = models.DateTimeField(null=True, blank=True, help_text="'You're subscribed' email.")
    admin_notified_at = models.DateTimeField(null=True, blank=True, help_text="Alert email sent to the admin(s).")
    unsubscribed_at = models.DateTimeField(null=True, blank=True)

    submitted_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ("-submitted_at",)

    def get_unsubscribe_token(self):
        """Returns the token, creating it the first time it is needed (old rows have none)."""
        if not self.unsubscribe_token:
            self.unsubscribe_token = secrets.token_urlsafe(32)
            self.save(update_fields=["unsubscribe_token"])
        return self.unsubscribe_token

    def __str__(self):
        return self.email

from .campaign_models import Campaign, CampaignDelivery  # noqa: E402,F401