import re

from rest_framework import serializers

from .models import ContactMethod, ServiceRequest


def _clean_phone(value):
    """Accepts +234 903 620 6457, 0903-620-6457, (0903) 620 6457, 00234... Returns digits with optional leading +."""
    value = (value or "").strip()
    if not value:
        return ""
    cleaned = re.sub(r"[\s\-().]", "", value)
    if cleaned.startswith("00"):
        cleaned = "+" + cleaned[2:]
    if not re.fullmatch(r"\+?\d{7,15}", cleaned):
        raise serializers.ValidationError("Enter a valid phone number, e.g. +2349036206457 or 09036206457.")
    return cleaned


class ServiceRequestCreateSerializer(serializers.Serializer):
    """What the frontend sends."""

    name = serializers.CharField(
        min_length=2, max_length=100,
        error_messages={"min_length": "Please enter your full name.", "blank": "Please enter your name."},
    )
    email = serializers.EmailField(max_length=254)
    phone = serializers.CharField(max_length=30, required=False, allow_blank=True, default="")
    whatsapp = serializers.CharField(max_length=30, required=False, allow_blank=True, default="")
    preferred_contact = serializers.ChoiceField(choices=ContactMethod.choices, required=False, default=ContactMethod.EMAIL)
    service = serializers.CharField(
        max_length=150, error_messages={"blank": "Please choose the service you need."},
    )
    budget = serializers.CharField(max_length=50, required=False, allow_blank=True, default="")
    message = serializers.CharField(
        min_length=10, max_length=3000,
        error_messages={"min_length": "Please describe your project a little more (at least 10 characters)."},
    )
    # Honeypot: hidden in the frontend. Humans leave it empty, bots fill it in.
    website = serializers.CharField(required=False, allow_blank=True, write_only=True, default="")

    def validate_email(self, value):
        return value.strip().lower()

    def validate_phone(self, value):
        return _clean_phone(value)

    def validate_whatsapp(self, value):
        return _clean_phone(value)

    def validate(self, attrs):
        phone, whatsapp = attrs.get("phone", ""), attrs.get("whatsapp", "")
        if not phone and not whatsapp:
            message = "Provide a phone number or a WhatsApp number so we can reach you."
            raise serializers.ValidationError({"phone": [message], "whatsapp": [message]})
        preferred = attrs.get("preferred_contact")
        if preferred == ContactMethod.PHONE and not phone:
            raise serializers.ValidationError({"phone": ["Add a phone number or choose another contact method."]})
        if preferred == ContactMethod.WHATSAPP and not whatsapp:
            raise serializers.ValidationError({"whatsapp": ["Add a WhatsApp number or choose another contact method."]})
        return attrs


class ServiceRequestSerializer(serializers.ModelSerializer):
    """What the API returns."""

    class Meta:
        model = ServiceRequest
        fields = (
            "id", "reference", "name", "email", "phone", "whatsapp", "preferred_contact",
            "service", "budget", "message", "status", "submitted_at",
        )
        read_only_fields = fields