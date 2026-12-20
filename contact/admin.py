from django.contrib import admin, messages
from django.utils import timezone
from django.utils.html import format_html

from . import emails
from .models import Contact, ContactStatus

_BADGE_COLORS = {
    ContactStatus.NEW: "#dc2626",
    ContactStatus.IN_PROGRESS: "#d97706",
    ContactStatus.RESOLVED: "#16a34a",
}


@admin.register(Contact)
class ContactAdmin(admin.ModelAdmin):
    list_display = ("reference", "name", "email", "short_subject", "status_badge", "confirmation_sent", "submitted_at")
    list_filter = ("status", "submitted_at")
    search_fields = ("reference", "name", "email", "subject", "message")
    ordering = ("-submitted_at",)
    date_hierarchy = "submitted_at"
    list_per_page = 25
    readonly_fields = (
        "reference", "name", "email", "subject", "message", "ip_address",
        "confirmation_sent_at", "admin_notified_at", "responded_at", "submitted_at",
    )
    fieldsets = (
        ("Request", {"fields": ("reference", "name", "email", "subject", "message", "submitted_at")}),
        ("Handling", {"fields": ("status", "admin_note", "responded_at")}),
        ("Emails & technical", {"fields": ("confirmation_sent_at", "admin_notified_at", "ip_address")}),
    )
    actions = ("mark_in_progress", "mark_resolved", "resend_confirmation")

    @admin.display(description="Subject")
    def short_subject(self, obj):
        return (obj.subject[:40] + "...") if len(obj.subject) > 40 else (obj.subject or "-")

    @admin.display(description="Status", ordering="status")
    def status_badge(self, obj):
        return format_html(
            '<span style="background:{};color:#fff;padding:2px 10px;border-radius:12px;font-size:11px;">{}</span>',
            _BADGE_COLORS.get(obj.status, "#6b7280"), obj.get_status_display(),
        )

    @admin.display(description="Receipt sent", boolean=True)
    def confirmation_sent(self, obj):
        return obj.confirmation_sent_at is not None

    def save_model(self, request, obj, form, change):
        if obj.status == ContactStatus.RESOLVED and not obj.responded_at:
            obj.responded_at = timezone.now()
        super().save_model(request, obj, form, change)

    @admin.action(description="Mark selected as in progress")
    def mark_in_progress(self, request, queryset):
        count = queryset.update(status=ContactStatus.IN_PROGRESS)
        self.message_user(request, f"{count} request(s) marked in progress.")

    @admin.action(description="Mark selected as resolved")
    def mark_resolved(self, request, queryset):
        count = queryset.update(status=ContactStatus.RESOLVED, responded_at=timezone.now())
        self.message_user(request, f"{count} request(s) marked resolved.")

    @admin.action(description="Resend 'request received' email")
    def resend_confirmation(self, request, queryset):
        sent = 0
        for contact in queryset:
            if emails.send_contact_received_email(contact):
                contact.confirmation_sent_at = timezone.now()
                contact.save(update_fields=["confirmation_sent_at"])
                sent += 1
        level = messages.SUCCESS if sent == queryset.count() else messages.WARNING
        self.message_user(request, f"Sent {sent} of {queryset.count()} email(s).", level=level)