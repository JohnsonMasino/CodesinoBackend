"""Helpers that render our {success, message, data} envelopes in Swagger."""
from drf_spectacular.utils import OpenApiExample, OpenApiResponse, inline_serializer
from rest_framework import serializers


def success_response_doc(name, description, example=None, message="Success"):
    serializer = inline_serializer(
        name=name,
        fields={
            "success": serializers.BooleanField(default=True),
            "message": serializers.CharField(default=message),
            "data": serializers.JSONField(),
        },
    )
    examples = [OpenApiExample(name, value=example, response_only=True)] if example is not None else []
    return OpenApiResponse(response=serializer, description=description, examples=examples)


def error_doc(description, *errors):
    """error_doc("Why", {"code": "x", "message": "...", "errors": {...}}, {...})  -> one example per code."""
    name = "".join(part.title() for part in errors[0]["code"].split("_")) + "Error"
    serializer = inline_serializer(
        name=name,
        fields={
            "success": serializers.BooleanField(default=False),
            "code": serializers.CharField(),
            "message": serializers.CharField(),
            "errors": serializers.JSONField(required=False),
            "data": serializers.JSONField(required=False),
        },
    )
    examples = [OpenApiExample(e["code"], value={"success": False, **e}, response_only=True) for e in errors]
    return OpenApiResponse(response=serializer, description=description, examples=examples)


VALIDATION = error_doc(
    "One or more fields are invalid.",
    {"code": "validation_error", "message": "Please correct the highlighted fields.",
     "errors": {"email": ["Enter a valid email address."]}},
)
THROTTLED = error_doc(
    "Too many requests from this IP. The `Retry-After` header says how many seconds to wait.",
    {"code": "throttled", "message": "Too many requests. Please try again in 1800 seconds."},
)
NOT_FOUND = error_doc("Not found.", {"code": "not_found", "message": "Not found."})