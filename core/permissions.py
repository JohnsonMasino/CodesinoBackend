import hmac

from django.conf import settings
from rest_framework.permissions import BasePermission


class HasCronSecret(BasePermission):
    """Cron endpoints: the caller must send the X-Cron-Secret header. An empty CRON_SECRET_KEY refuses everything."""

    message = "Invalid or missing cron secret."

    def has_permission(self, request, view):
        secret = settings.CRON_SECRET_KEY
        provided = request.headers.get("X-Cron-Secret", "")
        return bool(secret) and hmac.compare_digest(provided.encode(), secret.encode())