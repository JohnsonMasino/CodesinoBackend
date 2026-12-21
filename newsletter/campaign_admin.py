from datetime import timedelta

from django import forms
from django.conf import settings
from django.contrib import admin, messages
from django.db.models import Q
from django.utils import timezone

from blog.images import delete_image, upload_post_image
from blog.models import BlogPost

from .campaign_models import Campaign, CampaignDelivery
from .campaigns import send_campaign_email


class CampaignForm(forms.ModelForm):
    image_upload = forms.ImageField(required=False, label="Upload image")

    class Meta:
        model = Campaign
        fields = "__all__"

    def clean_image_upload(self):
        upload = self.cleaned_data.get("image_upload")
        if upload and upload.size > settings.IMAGE_UPLOAD_MAX_MB * 1024 * 1024:
            raise forms.ValidationError(f"The maximum size is {settings.IMAGE_UPLOAD_MAX_MB} MB.")
        return upload

    def clean(self):
        data = super().clean()
        if bool(data.get("button_text")) != bool(data.get("button_url")):
            raise forms.ValidationError("Fill in both the button text and the button link, or neither.")
        return data


@admin.register(Campaign)
class CampaignAdmin(admin.ModelAdmin):
    form = CampaignForm
    list_display = ("__str__", "kind", "status", "send_at", "progress")
    list_filter = ("kind", "status")
    readonly_fields = ("status", "completed_at", "progress")
    filter_horizontal = ("posts",)
    actions = ("send_test", "mark_ready", "send_now", "cancel")
    fields = (
        "kind", "status", "send_at", "notes", "subject", "headline", "body", "image_upload", "image",
        "offer_text", "offer_ends", "button_text", "button_url", "posts", "progress", "completed_at",
    )

    def formfield_for_manytomany(self, db_field, request, **kwargs):
        if db_field.name == "posts":
            recent = timezone.now() - timedelta(days=30)
            kwargs["queryset"] = BlogPost.objects.filter(
                Q(published_at__gte=recent), is_published=True
            ).order_by("-published_at")
        return super().formfield_for_manytomany(db_field, request, **kwargs)

    def save_model(self, request, obj, form, change):
        upload = form.cleaned_data.get("image_upload")
        old_id = obj.image_public_id
        if upload:
            try:
                obj.image, obj.image_public_id = upload_post_image(upload)
            except Exception as exc:
                self.message_user(request, f"Image upload failed: {exc}", level=messages.ERROR)
        super().save_model(request, obj, form, change)
        if upload and old_id and old_id != obj.image_public_id:
            delete_image(old_id)

    @admin.display(description="Delivery")
    def progress(self, obj):
        if not obj.pk:
            return "-"
        sent = obj.deliveries.filter(status=CampaignDelivery.Status.SENT).count()
        failed = obj.deliveries.filter(status=CampaignDelivery.Status.FAILED).count()
        return f"{sent} sent, {failed} failed"

    @admin.action(description="1. Send a test to the admin email(s)")
    def send_test(self, request, queryset):
        if not settings.ADMIN_NOTIFICATION_EMAILS:
            self.message_user(request, "ADMIN_NOTIFICATION_EMAIL is not set.", level=messages.ERROR)
            return
        for campaign in queryset:
            ok = send_campaign_email(campaign, settings.ADMIN_NOTIFICATION_EMAILS, settings.FRONTEND_URL, "[TEST] ")
            self.message_user(request, f"Test {'sent' if ok else 'FAILED'}: {campaign}",
                              level=messages.SUCCESS if ok else messages.ERROR)

    def _queue(self, request, queryset, now=False):
        for campaign in queryset.filter(status__in=[Campaign.Status.DRAFT, Campaign.Status.CANCELLED]
                                        + ([Campaign.Status.READY] if now else [])):
            missing = campaign.missing_fields()
            if missing:
                self.message_user(request, f"{campaign}: fill in {', '.join(missing)}.", level=messages.ERROR)
                continue
            if now or not campaign.send_at:
                campaign.send_at = timezone.now()
            campaign.status = Campaign.Status.READY
            campaign.save(update_fields=["status", "send_at"])
            self.message_user(request, f"Queued: {campaign}")

    @admin.action(description="2. Mark ready (sends at its send time, or right away if none)")
    def mark_ready(self, request, queryset):
        self._queue(request, queryset)

    @admin.action(description="Send now (starts at the next cron run)")
    def send_now(self, request, queryset):
        self._queue(request, queryset, now=True)

    @admin.action(description="Cancel (also stops one that is sending)")
    def cancel(self, request, queryset):
        count = queryset.exclude(status=Campaign.Status.SENT).update(status=Campaign.Status.CANCELLED)
        self.message_user(request, f"{count} cancelled.")