import logging

from django import forms
from django.conf import settings
from django.contrib import admin, messages
from django.utils import timezone
from django.utils.html import format_html

from . import fetcher, services
from .images import delete_image, upload_post_image
from .models import BlogPost, BlogSourceType, NewsFetchRun, NewsSource, PostNotification

logger = logging.getLogger(__name__)


class BlogPostAdminForm(forms.ModelForm):
    image_upload = forms.ImageField(
        required=False,
        label="Upload image",
        help_text="Choose a picture from your computer or phone (JPG, PNG, WebP). It is uploaded to Cloudinary and "
                  "its link is saved automatically. Leave empty to keep the current image or paste a link below.",
    )

    class Meta:
        model = BlogPost
        fields = "__all__"
        widgets = {
            "excerpt": forms.Textarea(attrs={"rows": 3}),
            "content": forms.Textarea(attrs={"rows": 20}),
        }

    def clean_image_upload(self):
        upload = self.cleaned_data.get("image_upload")
        limit_mb = settings.IMAGE_UPLOAD_MAX_MB
        if upload and upload.size > limit_mb * 1024 * 1024:
            raise forms.ValidationError(f"The image is too large. The maximum size is {limit_mb} MB.")
        return upload

    def clean(self):
        data = super().clean()
        if self.instance.source_type == BlogSourceType.MANUAL:
            if not (data.get("content") or "").strip():
                self.add_error("content", "Write the post content.")
            if not (data.get("image_upload") or (data.get("image") or "").strip()):
                self.add_error("image_upload", "A post needs an image. Upload one or paste an image link.")
        return data


@admin.register(BlogPost)
class BlogPostAdmin(admin.ModelAdmin):
    form = BlogPostAdminForm
    list_display = ("thumb", "title", "category", "source_badge", "status_badge", "is_pinned", "published_at", "newsletter_state")
    list_display_links = ("thumb", "title")
    list_filter = ("source_type", "category", "is_published", "is_pinned")
    search_fields = ("title", "excerpt", "content", "source_name", "slug")
    ordering = ("-created_at",)
    list_per_page = 25
    readonly_fields = (
        "source_type", "slug", "external_id", "image_public_id", "image_preview", "published_at",
        "created_at", "updated_at", "newsletter_requested_at", "newsletter_completed_at", "newsletter_summary",
    )
    fieldsets = (
        ("Post", {"fields": ("title", "category", "excerpt", "content", "tags", "author")}),
        ("Image", {"fields": ("image_upload", "image", "image_preview")}),
        ("Publishing", {"fields": ("is_published", "is_pinned", "notify_subscribers", "published_at")}),
        ("Newsletter", {"fields": ("newsletter_summary", "newsletter_requested_at", "newsletter_completed_at")}),
        ("Source (fetched news)", {"fields": ("source_type", "source_name", "source_url"), "classes": ("collapse",)}),
        ("Technical", {"fields": ("slug", "external_id", "image_public_id", "created_at", "updated_at"),
                       "classes": ("collapse",)}),
    )
    actions = ("publish_selected", "unpublish_selected", "pin_selected", "unpin_selected", "send_newsletter_now")

    # ---- list columns ------------------------------------------------------
    @admin.display(description="Image")
    def thumb(self, obj):
        if obj.image_thumbnail:
            return format_html('<img src="{}" style="height:38px;width:64px;object-fit:cover;border-radius:6px;">', obj.image_thumbnail)
        return "-"

    @admin.display(description="Preview")
    def image_preview(self, obj):
        if obj.image_thumbnail:
            return format_html('<img src="{}" style="max-height:160px;border-radius:8px;">', obj.image_thumbnail)
        return "No image yet"

    @admin.display(description="Type", ordering="source_type")
    def source_badge(self, obj):
        color = "#7c3aed" if obj.source_type == BlogSourceType.MANUAL else "#0891b2"
        label = "Ours" if obj.source_type == BlogSourceType.MANUAL else (obj.source_name or "Fetched")
        return format_html('<span style="background:{};color:#fff;padding:2px 10px;border-radius:12px;font-size:11px;">{}</span>', color, label)

    @admin.display(description="Status", ordering="is_published")
    def status_badge(self, obj):
        color, label = ("#16a34a", "Live") if obj.is_published else ("#6b7280", "Draft")
        return format_html('<span style="background:{};color:#fff;padding:2px 10px;border-radius:12px;font-size:11px;">{}</span>', color, label)

    @admin.display(description="Newsletter")
    def newsletter_state(self, obj):
        if obj.source_type != BlogSourceType.MANUAL:
            return "-"
        if obj.newsletter_completed_at:
            return "Sent"
        return "Sending" if obj.newsletter_requested_at else "-"

    @admin.display(description="Newsletter result")
    def newsletter_summary(self, obj):
        if not obj.pk or not obj.newsletter_requested_at:
            return "Not sent"
        sent = obj.notifications.filter(status=PostNotification.Status.SENT).count()
        failed = obj.notifications.filter(status=PostNotification.Status.FAILED).count()
        state = "Completed" if obj.newsletter_completed_at else "In progress"
        return f"{state}: {sent} sent, {failed} failed"

    # ---- saving ------------------------------------------------------------
    def save_model(self, request, obj, form, change):
        is_manual = obj.source_type == BlogSourceType.MANUAL
        user_label = request.user.get_full_name() or request.user.get_username()
        upload = form.cleaned_data.get("image_upload")
        first_publish = obj.is_published and obj.published_at is None
        old_public_id = obj.image_public_id
        upload_error = None

        if is_manual and not obj.author:
            obj.author = user_label

        if upload:
            try:
                obj.image, obj.image_public_id = upload_post_image(upload)
            except Exception as exc:
                upload_error = exc
                logger.exception("Blog image upload failed")
                if not change:  # new post: do not publish a post whose image failed
                    obj.is_published = False
                    first_publish = False

        try:
            super().save_model(request, obj, form, change)
        except Exception as exc:
            logger.exception("Blog post save failed")
            services.notify_post_failed(
                obj.title, "Saving the post", exc, user_label, outcome="The post was NOT saved. Nothing went live."
            )
            raise

        if upload_error is not None:
            outcome = ("The post was saved as a DRAFT (not live). Open it, upload the image again and tick Published."
                       if not change else "The other changes were saved, the old image was kept.")
            services.notify_post_failed(obj.title, "Image upload to Cloudinary", upload_error, user_label, outcome)
            self.message_user(
                request, f"Image upload failed ({upload_error}). {outcome} The admin was emailed.", level=messages.ERROR
            )
        elif upload and old_public_id and old_public_id != obj.image_public_id:
            delete_image(old_public_id)  # remove the replaced picture from Cloudinary

        if is_manual and first_publish and obj.is_published:
            services.on_manual_post_published(obj)
            self.message_user(request, "Post is live. The admin was emailed and subscribers are being notified.")

    # ---- actions -----------------------------------------------------------
    @admin.action(description="Publish selected posts")
    def publish_selected(self, request, queryset):
        count = 0
        for post in queryset:
            first = post.published_at is None
            post.is_published = True
            post.save()  # sets published_at on first publish
            if first and post.source_type == BlogSourceType.MANUAL:
                services.on_manual_post_published(post)
            count += 1
        self.message_user(request, f"{count} post(s) published.")

    @admin.action(description="Unpublish selected posts (hide from the website)")
    def unpublish_selected(self, request, queryset):
        self.message_user(request, f"{queryset.update(is_published=False)} post(s) unpublished.")

    @admin.action(description="Pin selected posts to the top")
    def pin_selected(self, request, queryset):
        self.message_user(request, f"{queryset.update(is_pinned=True)} post(s) pinned.")

    @admin.action(description="Unpin selected posts")
    def unpin_selected(self, request, queryset):
        self.message_user(request, f"{queryset.update(is_pinned=False)} post(s) unpinned.")

    @admin.action(description="Send newsletter for selected posts (only to subscribers who have not got it)")
    def send_newsletter_now(self, request, queryset):
        queued = 0
        for post in queryset.filter(source_type=BlogSourceType.MANUAL, is_published=True):
            BlogPost.objects.filter(pk=post.pk).update(
                newsletter_requested_at=timezone.now(), newsletter_completed_at=None
            )
            services.queue_newsletter(post.pk)
            queued += 1
        self.message_user(request, f"Newsletter queued for {queued} post(s).")


@admin.register(NewsSource)
class NewsSourceAdmin(admin.ModelAdmin):
    list_display = ("name", "category", "is_active", "last_fetched_at", "last_status")
    list_editable = ("is_active",)
    list_filter = ("category", "is_active")
    search_fields = ("name", "url")
    readonly_fields = ("last_fetched_at", "last_status")
    actions = ("fetch_now",)

    @admin.action(description="Fetch news now (runs ALL active sources)")
    def fetch_now(self, request, queryset):
        result = fetcher.run_fetch(trigger="admin")
        if result.get("skipped"):
            self.message_user(request, result["reason"], level=messages.WARNING)
        else:
            self.message_user(
                request, f"Done: {result['new_posts']} new post(s), {result['sources_failed']} source(s) failed."
            )


@admin.register(NewsFetchRun)
class NewsFetchRunAdmin(admin.ModelAdmin):
    list_display = ("started_at", "trigger", "new_posts", "sources_ok", "sources_failed", "pruned", "duration_seconds")
    list_filter = ("trigger",)
    readonly_fields = [f.name for f in NewsFetchRun._meta.fields]

    def has_add_permission(self, request):
        return False

    def has_change_permission(self, request, obj=None):
        return False