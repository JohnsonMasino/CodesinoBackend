from rest_framework import serializers

from .models import Subscription


class SubscribeSerializer(serializers.Serializer):
    """What the frontend sends to subscribe."""

    email = serializers.EmailField(max_length=254)
    # Honeypot: hidden in the frontend. Humans leave it empty, bots fill it in.
    website = serializers.CharField(required=False, allow_blank=True, write_only=True, default="")

    def validate_email(self, value):
        return value.strip().lower()


class UnsubscribeSerializer(serializers.Serializer):
    """What the frontend sends from the /unsubscribe page."""

    token = serializers.CharField(max_length=64)


class SubscriptionSerializer(serializers.ModelSerializer):
    """What the API returns."""

    class Meta:
        model = Subscription
        fields = ("id", "email", "is_active", "submitted_at")
        read_only_fields = fields