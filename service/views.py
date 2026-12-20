from drf_spectacular.utils import OpenApiExample, extend_schema
from rest_framework.permissions import AllowAny
from rest_framework.throttling import AnonRateThrottle
from rest_framework.views import APIView

from core.exceptions import custom_exception_handler
from core.openapi import THROTTLED, success_response_doc
from core.responses import success_response
from core.utils import get_client_ip

from . import docs, services
from .serializers import ServiceRequestCreateSerializer, ServiceRequestSerializer

TAG = "Service"
SUCCESS_MESSAGE = "Thank you! We've received your service request and sent a confirmation to your email."


class ServiceRequestThrottle(AnonRateThrottle):
    scope = "service_request_submit"  # rate: SERVICE_THROTTLE_RATE (default 10/hour per IP)


class ServiceRequestCreateView(APIView):
    authentication_classes = []
    permission_classes = [AllowAny]
    throttle_classes = [ServiceRequestThrottle]

    def get_exception_handler(self):
        return custom_exception_handler  # {success:false, code, message, errors}

    @extend_schema(
        tags=[TAG],
        summary="Request a service",
        description=(
            "Saves a client's service request and **automatically emails them** a confirmation (with the Codesino "
            "logo) saying that we will reach out within 12 hours, or they can message us on WhatsApp. "
            "The admin team is alerted too."
            + docs.SERVICE_GUIDE
        ),
        request=ServiceRequestCreateSerializer,
        examples=[OpenApiExample("Valid request", value=docs.SERVICE_REQUEST, request_only=True)],
        responses={
            201: success_response_doc(
                "ServiceRequestCreatedSuccess", "Request saved. Confirmation email queued.",
                example=docs.SERVICE_CREATED_EXAMPLE, message=SUCCESS_MESSAGE,
            ),
            400: docs.VALIDATION_DOC,
            429: THROTTLED,
        },
    )
    def post(self, request):
        serializer = ServiceRequestCreateSerializer(data=request.data)
        serializer.is_valid(raise_exception=True)
        data = dict(serializer.validated_data)

        # Honeypot: pretend it worked, store nothing, send nothing.
        if data.pop("website", ""):
            return success_response(message=SUCCESS_MESSAGE, status=201)

        service_request = services.submit_service_request(data, ip_address=get_client_ip(request))
        return success_response(ServiceRequestSerializer(service_request).data, message=SUCCESS_MESSAGE, status=201)