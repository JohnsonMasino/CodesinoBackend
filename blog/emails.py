from django.conf import settings
from django.urls import reverse
from django.utils import timezone

from core.mailer import send_email
from newsletter.emails import build_unsubscribe_url

# Subscriber newsletter: with the logo. Admin notices: from NOTICE_FROM_EMAIL, no logo.


def send_post_newsletter_email(post, subscription):
    unsubscribe_url = build_unsubscribe_url(subscription)
    return send_email(
        to=subscription.email,
        subject=f"New on our blog: {post.title}",
        template="blog/post_newsletter.html",
        context={
            "post": post,
            "image_url": post.image_for_email,
            "read_more_url": post.public_url,
            "unsubscribe_url": unsubscribe_url,
        },
        from_email=settings.NEWSLETTER_FROM_EMAIL,
        headers={"List-Unsubscribe": f"<{unsubscribe_url}>"},
    )


def send_post_published_admin_email(post, subscriber_count, newsletter_queued):
    recipients = settings.ADMIN_NOTIFICATION_EMAILS
    if not recipients:
        return False
    admin_url = ""
    if settings.BACKEND_URL:
        admin_url = settings.BACKEND_URL + reverse("admin:blog_blogpost_change", args=[post.pk])
    if not post.image:
        image_note = "No image"
    elif post.image_public_id:
        image_note = "Uploaded to Cloudinary"
    else:
        image_note = "External image URL"
    return send_email(
        to=recipients,
        subject=f"Blog post published: {post.title}",
        template="blog/post_published_admin.html",
        context={
            "post": post,
            "admin_url": admin_url,
            "image_note": image_note,
            "subscriber_count": subscriber_count,
            "newsletter_queued": newsletter_queued,
        },
        from_email=settings.NOTICE_FROM_EMAIL,
    )


def send_post_failed_admin_email(title, stage, error, user_label="", outcome=""):
    recipients = settings.ADMIN_NOTIFICATION_EMAILS
    if not recipients:
        return False
    return send_email(
        to=recipients,
        subject=f"Blog post problem: {title or 'untitled'} ({stage})",
        template="blog/post_failed_admin.html",
        context={
            "title": title, "stage": stage, "error": error, "user_label": user_label,
            "outcome": outcome, "when": timezone.now(),
        },
        from_email=settings.NOTICE_FROM_EMAIL,
    )