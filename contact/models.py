from django.db import models

from core.utils import generate_reference


class ContactStatus(models.TextChoices):
    NEW = "new", "New"
    IN_PROGRESS = "in_progress", "In progress"
    RESOLVED = "resolved", "Resolved"


class Contact(models.Model):
    """
    A request submitted from the website contact form.

    Lifecycle:  new --(admin picks it up)--> in_progress --(admin replied)--> resolved
    """

    Status = ContactStatus

    # null (not blank) so rows created before this upgrade keep working with the unique constraint.
    reference = models.CharField(max_length=20, unique=True, null=True, blank=True, editable=False)
    name = models.CharField(max_length=100)
    email = models.EmailField()
    subject = models.CharField(max_length=150, blank=True)
    message = models.TextField()

    status = models.CharField(max_length=12, choices=ContactStatus.choices, default=ContactStatus.NEW, db_index=True)
    admin_note = models.TextField(blank=True, help_text="Internal note. Never shown to the visitor.")
    ip_address = models.GenericIPAddressField(null=True, blank=True)

    # Email tracking
    confirmation_sent_at = models.DateTimeField(null=True, blank=True, help_text="'We received your request' email.")
    admin_notified_at = models.DateTimeField(null=True, blank=True, help_text="Alert email sent to the admin(s).")
    responded_at = models.DateTimeField(null=True, blank=True, help_text="Set when the request is marked resolved.")

    submitted_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ("-submitted_at",)

    def save(self, *args, **kwargs):
        if not self.reference:
            reference = generate_reference("CT")
            while Contact.objects.filter(reference=reference).exists():
                reference = generate_reference("CT")
            self.reference = reference
        super().save(*args, **kwargs)

    def __str__(self):
        return f"{self.reference or self.pk}: {self.name} ({self.email})"