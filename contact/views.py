from drf_spectacular.utils import OpenApiExample, extend_schema
from rest_framework.permissions import AllowAny
from rest_framework.throttling import AnonRateThrottle
from rest_framework.views import APIView

from core.exceptions import custom_exception_handler
from core.openapi import THROTTLED, VALIDATION, success_response_doc
from core.responses import success_response
from core.utils import get_client_ip

from . import docs, services
from .serializers import ContactCreateSerializer, ContactSerializer

TAG = "Contact"
SUCCESS_MESSAGE = "Thank you! We've received your request and sent a confirmation to your email."


class ContactSubmitThrottle(AnonRateThrottle):
    scope = "contact_submit"  # rate: CONTACT_THROTTLE_RATE (default 10/hour per IP)


class ContactCreateView(APIView):
    authentication_classes = []
    permission_classes = [AllowAny]
    throttle_classes = [ContactSubmitThrottle]

    def get_exception_handler(self):
        return custom_exception_handler  # {success:false, code, message, errors}

    @extend_schema(
        tags=[TAG],
        summary="Submit the contact form",
        description=(
            "Saves a visitor's request and **automatically emails them** a confirmation that it was received and "
            "that an admin will follow up within 24 hours. The admin team is alerted too."
            + docs.CONTACT_GUIDE
        ),
        request=ContactCreateSerializer,
        examples=[OpenApiExample("Valid request", value=docs.CONTACT_REQUEST, request_only=True)],
        responses={
            201: success_response_doc(
                "ContactCreatedSuccess", "Request saved. Confirmation email queued.",
                example=docs.CONTACT_CREATED_EXAMPLE, message=SUCCESS_MESSAGE,
            ),
            400: VALIDATION,
            429: THROTTLED,
        },
    )
    def post(self, request):
        serializer = ContactCreateSerializer(data=request.data)
        serializer.is_valid(raise_exception=True)
        data = dict(serializer.validated_data)

        # Honeypot: pretend it worked, store nothing, send nothing.
        if data.pop("website", ""):
            return success_response(message=SUCCESS_MESSAGE, status=201)

        contact = services.submit_contact(data, ip_address=get_client_ip(request))
        return success_response(ContactSerializer(contact).data, message=SUCCESS_MESSAGE, status=201)