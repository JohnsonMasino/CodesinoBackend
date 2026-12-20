import secrets

from rest_framework.throttling import BaseThrottle

_ALPHABET = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"  # no 0/O/1/I confusion


def generate_reference(prefix, length=8):
    """e.g. generate_reference("CT") -> 'CT-7K3M9XQA'"""
    return f"{prefix}-" + "".join(secrets.choice(_ALPHABET) for _ in range(length))


def get_client_ip(request):
    """Real client IP, honouring REST_FRAMEWORK['NUM_PROXIES'] (same logic the throttles use)."""
    return BaseThrottle().get_ident(request)