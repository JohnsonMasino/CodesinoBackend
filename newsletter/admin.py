from django.contrib import admin, messages
from django.utils import timezone
from django.utils.html import format_html

from . import emails
from .models import Subscription


@admin.register(Subscription)
class SubscriptionAdmin(admin.ModelAdmin):
    list_display = ("email", "status_badge", "welcome_sent", "submitted_at")
    list_filter = ("is_active", "submitted_at")
    search_fields = ("email",)
    ordering = ("-submitted_at",)
    date_hierarchy = "submitted_at"
    list_per_page = 50
    fieldsets = (
        ("Subscriber", {"fields": ("email", "is_active", "submitted_at", "unsubscribed_at")}),
        ("Emails & technical", {"fields": ("welcome_sent_at", "admin_notified_at", "ip_address")}),
    )
    actions = ("activate", "deactivate", "resend_welcome")

    def get_readonly_fields(self, request, obj=None):
        base = ("submitted_at", "unsubscribed_at", "welcome_sent_at", "admin_notified_at", "ip_address")
        return base + ("email",) if obj else base  # email can be typed when adding, not changed afterwards

    @admin.display(description="Status", ordering="is_active")
    def status_badge(self, obj):
        color, label = ("#16a34a", "Subscribed") if obj.is_active else ("#6b7280", "Unsubscribed")
        return format_html(
            '<span style="background:{};color:#fff;padding:2px 10px;border-radius:12px;font-size:11px;">{}</span>',
            color, label,
        )

    @admin.display(description="Welcome sent", boolean=True)
    def welcome_sent(self, obj):
        return obj.welcome_sent_at is not None

    def save_model(self, request, obj, form, change):
        if change and "is_active" in form.changed_data:
            obj.unsubscribed_at = None if obj.is_active else timezone.now()
        super().save_model(request, obj, form, change)

    @admin.action(description="Mark selected as subscribed")
    def activate(self, request, queryset):
        count = queryset.update(is_active=True, unsubscribed_at=None)
        self.message_user(request, f"{count} subscriber(s) reactivated.")

    @admin.action(description="Mark selected as unsubscribed")
    def deactivate(self, request, queryset):
        count = queryset.update(is_active=False, unsubscribed_at=timezone.now())
        self.message_user(request, f"{count} subscriber(s) unsubscribed.")

    @admin.action(description="Resend 'you're subscribed' email")
    def resend_welcome(self, request, queryset):
        sent = 0
        active = queryset.filter(is_active=True)
        for subscription in active:
            if emails.send_subscription_welcome_email(subscription):
                subscription.welcome_sent_at = timezone.now()
                subscription.save(update_fields=["welcome_sent_at"])
                sent += 1
        level = messages.SUCCESS if sent == active.count() else messages.WARNING
        self.message_user(request, f"Sent {sent} of {active.count()} email(s). Unsubscribed addresses are skipped.", level=level)

from . import campaign_admin  # noqa: E402,F401