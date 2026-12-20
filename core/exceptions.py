import math

from rest_framework.exceptions import APIException, Throttled, ValidationError
from rest_framework.views import exception_handler as drf_exception_handler


class BusinessError(APIException):
    """Raise anywhere in a service: BusinessError("code", "Human message", status=409, data={...})."""

    def __init__(self, code, message, status=400, data=None, errors=None):
        self.status_code = status
        self.code = code
        self.message = message
        self.data = data
        self.errors = errors
        super().__init__(detail=message, code=code)


def custom_exception_handler(exc, context):
    """Turns every API error into {success: false, code, message, errors?, data?}."""
    response = drf_exception_handler(exc, context)
    if response is None:  # unhandled -> Django returns a 500
        return None

    if isinstance(exc, BusinessError):
        body = {"success": False, "code": exc.code, "message": exc.message}
        if exc.errors:
            body["errors"] = exc.errors
        if exc.data:
            body["data"] = exc.data
    elif isinstance(exc, ValidationError):
        errors = response.data if isinstance(response.data, dict) else {"non_field_errors": response.data}
        body = {
            "success": False,
            "code": "validation_error",
            "message": "Please correct the highlighted fields.",
            "errors": errors,
        }
    elif isinstance(exc, Throttled):
        wait = math.ceil(exc.wait) if exc.wait else None
        body = {
            "success": False,
            "code": "throttled",
            "message": f"Too many requests. Please try again in {wait} seconds." if wait
            else "Too many requests. Please try again later.",
        }
    else:
        detail = response.data.get("detail") if isinstance(response.data, dict) else None
        body = {
            "success": False,
            "code": getattr(exc, "default_code", "error"),
            "message": str(detail or "Something went wrong."),
        }

    response.data = body
    return response