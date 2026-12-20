import re

from django.db import models

from core.utils import generate_reference


class ServiceRequestStatus(models.TextChoices):
    NEW = "new", "New"
    CONTACTED = "contacted", "Contacted"
    IN_PROGRESS = "in_progress", "In progress"
    COMPLETED = "completed", "Completed"
    CLOSED = "closed", "Closed"


class ContactMethod(models.TextChoices):
    EMAIL = "email", "Email"
    PHONE = "phone", "Phone call"
    WHATSAPP = "whatsapp", "WhatsApp"


class ServiceRequest(models.Model):
    """
    A client's request for one of our services, submitted from the website.

    Lifecycle:  new --(admin reaches out)--> contacted --> in_progress --> completed
                any status --> closed (not going ahead)
    """

    Status = ServiceRequestStatus
    ContactMethod = ContactMethod

    # null (not blank) so rows created before this upgrade keep working with the unique constraint.
    reference = models.CharField(max_length=20, unique=True, null=True, blank=True, editable=False)
    name = models.CharField(max_length=100)
    email = models.EmailField()
    phone = models.CharField(max_length=30, blank=True, help_text="Call line.")
    whatsapp = models.CharField(max_length=30, blank=True, help_text="WhatsApp line.")
    preferred_contact = models.CharField(max_length=10, choices=ContactMethod.choices, default=ContactMethod.EMAIL)
    service = models.CharField(max_length=150, blank=True, help_text="The service the client is requesting.")
    budget = models.CharField(max_length=50, blank=True)
    message = models.TextField(help_text="Project details.")

    status = models.CharField(
        max_length=12, choices=ServiceRequestStatus.choices, default=ServiceRequestStatus.NEW, db_index=True
    )
    admin_note = models.TextField(blank=True, help_text="Internal note. Never shown to the client.")
    ip_address = models.GenericIPAddressField(null=True, blank=True)

    # Email tracking
    confirmation_sent_at = models.DateTimeField(null=True, blank=True, help_text="'We received your request' email.")
    admin_notified_at = models.DateTimeField(null=True, blank=True, help_text="Alert email sent to the admin(s).")
    contacted_at = models.DateTimeField(null=True, blank=True, help_text="Set when the status first moves past 'new'.")

    submitted_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ("-submitted_at",)

    def save(self, *args, **kwargs):
        if not self.reference:
            reference = generate_reference("SR")
            while ServiceRequest.objects.filter(reference=reference).exists():
                reference = generate_reference("SR")
            self.reference = reference
        super().save(*args, **kwargs)

    @property
    def whatsapp_link(self):
        """wa.me link, only when the number includes a country code (starts with +)."""
        if self.whatsapp.startswith("+"):
            return "https://wa.me/" + re.sub(r"\D", "", self.whatsapp)
        return ""

    def __str__(self):
        return f"{self.reference or self.pk}: {self.name} - {self.service or 'service request'}"