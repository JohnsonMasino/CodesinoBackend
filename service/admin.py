from django.contrib import admin, messages
from django.utils import timezone
from django.utils.html import format_html

from . import emails
from .models import ServiceRequest, ServiceRequestStatus

_BADGE_COLORS = {
    ServiceRequestStatus.NEW: "#dc2626",
    ServiceRequestStatus.CONTACTED: "#d97706",
    ServiceRequestStatus.IN_PROGRESS: "#2563eb",
    ServiceRequestStatus.COMPLETED: "#16a34a",
    ServiceRequestStatus.CLOSED: "#6b7280",
}


@admin.register(ServiceRequest)
class ServiceRequestAdmin(admin.ModelAdmin):
    list_display = (
        "reference", "name", "service", "email", "phone", "whatsapp", "preferred_contact",
        "status_badge", "confirmation_sent", "submitted_at",
    )
    list_filter = ("status", "service", "preferred_contact", "submitted_at")
    search_fields = ("reference", "name", "email", "phone", "whatsapp", "service", "message")
    ordering = ("-submitted_at",)
    date_hierarchy = "submitted_at"
    list_per_page = 25
    readonly_fields = (
        "reference", "name", "email", "phone", "whatsapp", "preferred_contact", "service", "budget", "message",
        "ip_address", "confirmation_sent_at", "admin_notified_at", "contacted_at", "submitted_at", "whatsapp_chat",
    )
    fieldsets = (
        ("Client", {"fields": ("reference", "name", "email", "phone", "whatsapp", "whatsapp_chat", "preferred_contact")}),
        ("Request", {"fields": ("service", "budget", "message", "submitted_at")}),
        ("Handling", {"fields": ("status", "admin_note", "contacted_at")}),
        ("Emails & technical", {"fields": ("confirmation_sent_at", "admin_notified_at", "ip_address")}),
    )
    actions = ("mark_contacted", "mark_in_progress", "mark_completed", "resend_confirmation")

    @admin.display(description="Status", ordering="status")
    def status_badge(self, obj):
        return format_html(
            '<span style="background:{};color:#fff;padding:2px 10px;border-radius:12px;font-size:11px;">{}</span>',
            _BADGE_COLORS.get(obj.status, "#6b7280"), obj.get_status_display(),
        )

    @admin.display(description="Receipt sent", boolean=True)
    def confirmation_sent(self, obj):
        return obj.confirmation_sent_at is not None

    @admin.display(description="WhatsApp chat")
    def whatsapp_chat(self, obj):
        if obj.whatsapp_link:
            return format_html('<a href="{}" target="_blank" rel="noopener">Open chat with {}</a>', obj.whatsapp_link, obj.whatsapp)
        return "-"

    def save_model(self, request, obj, form, change):
        if obj.status != ServiceRequestStatus.NEW and not obj.contacted_at:
            obj.contacted_at = timezone.now()
        super().save_model(request, obj, form, change)

    def _set_status(self, request, queryset, status, label):
        now = timezone.now()
        count = queryset.update(status=status)
        queryset.filter(contacted_at__isnull=True).update(contacted_at=now)
        self.message_user(request, f"{count} request(s) marked {label}.")

    @admin.action(description="Mark selected as contacted")
    def mark_contacted(self, request, queryset):
        self._set_status(request, queryset, ServiceRequestStatus.CONTACTED, "contacted")

    @admin.action(description="Mark selected as in progress")
    def mark_in_progress(self, request, queryset):
        self._set_status(request, queryset, ServiceRequestStatus.IN_PROGRESS, "in progress")

    @admin.action(description="Mark selected as completed")
    def mark_completed(self, request, queryset):
        self._set_status(request, queryset, ServiceRequestStatus.COMPLETED, "completed")

    @admin.action(description="Resend 'request received' email")
    def resend_confirmation(self, request, queryset):
        sent = 0
        for service_request in queryset:
            if emails.send_service_received_email(service_request):
                service_request.confirmation_sent_at = timezone.now()
                service_request.save(update_fields=["confirmation_sent_at"])
                sent += 1
        level = messages.SUCCESS if sent == queryset.count() else messages.WARNING
        self.message_user(request, f"Sent {sent} of {queryset.count()} email(s).", level=level)