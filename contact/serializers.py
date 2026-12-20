from rest_framework import serializers

from .models import Contact


class ContactCreateSerializer(serializers.Serializer):
    """What the frontend sends."""

    name = serializers.CharField(
        min_length=2, max_length=100,
        error_messages={"min_length": "Please enter your full name.", "blank": "Please enter your name."},
    )
    email = serializers.EmailField(max_length=254)
    subject = serializers.CharField(max_length=150, required=False, allow_blank=True, default="")
    message = serializers.CharField(
        min_length=10, max_length=5000,
        error_messages={"min_length": "Please tell us a little more (at least 10 characters)."},
    )
    # Honeypot: hidden in the frontend. Humans leave it empty, bots fill it in.
    website = serializers.CharField(required=False, allow_blank=True, write_only=True, default="")

    def validate_email(self, value):
        return value.strip().lower()


class ContactSerializer(serializers.ModelSerializer):
    """What the API returns."""

    class Meta:
        model = Contact
        fields = ("id", "reference", "name", "email", "subject", "message", "status", "submitted_at")
        read_only_fields = fields