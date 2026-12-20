from drf_spectacular.utils import OpenApiExample, extend_schema
from rest_framework.permissions import AllowAny
from rest_framework.throttling import AnonRateThrottle
from rest_framework.views import APIView

from core.exceptions import custom_exception_handler
from core.openapi import NOT_FOUND, THROTTLED, VALIDATION, success_response_doc
from core.responses import success_response
from core.utils import get_client_ip

from . import docs, services
from .serializers import SubscribeSerializer, SubscriptionSerializer, UnsubscribeSerializer

TAG = "Newsletter"
SUBSCRIBE_MESSAGE = "Thanks for subscribing! We've sent a confirmation to your email."
UNSUBSCRIBE_MESSAGE = "You've been unsubscribed. You won't receive any more newsletters."


class SubscribeThrottle(AnonRateThrottle):
    scope = "newsletter_subscribe"  # rate: NEWSLETTER_THROTTLE_RATE (default 10/hour per IP)


class UnsubscribeThrottle(AnonRateThrottle):
    scope = "newsletter_unsubscribe"


class SubscribeView(APIView):
    authentication_classes = []
    permission_classes = [AllowAny]
    throttle_classes = [SubscribeThrottle]

    def get_exception_handler(self):
        return custom_exception_handler  # {success:false, code, message, errors}

    @extend_schema(
        tags=[TAG],
        summary="Subscribe to the newsletter",
        description=(
            "Adds the email to the newsletter list and **automatically emails the subscriber** a confirmation "
            "(with the Codesino logo). The admin team is alerted too."
            + docs.NEWSLETTER_GUIDE
        ),
        request=SubscribeSerializer,
        examples=[OpenApiExample("Valid request", value=docs.SUBSCRIBE_REQUEST, request_only=True)],
        responses={
            201: success_response_doc(
                "NewsletterSubscribedSuccess", "Subscribed. Confirmation email queued.",
                example=docs.SUBSCRIBED_EXAMPLE, message=SUBSCRIBE_MESSAGE,
            ),
            400: VALIDATION,
            429: THROTTLED,
        },
    )
    def post(self, request):
        serializer = SubscribeSerializer(data=request.data)
        serializer.is_valid(raise_exception=True)
        data = dict(serializer.validated_data)

        # Honeypot: pretend it worked, store nothing, send nothing.
        if data.pop("website", ""):
            return success_response(message=SUBSCRIBE_MESSAGE, status=201)

        subscription = services.subscribe(data["email"], ip_address=get_client_ip(request))
        return success_response(SubscriptionSerializer(subscription).data, message=SUBSCRIBE_MESSAGE, status=201)


class UnsubscribeView(APIView):
    authentication_classes = []
    permission_classes = [AllowAny]
    throttle_classes = [UnsubscribeThrottle]

    def get_exception_handler(self):
        return custom_exception_handler

    @extend_schema(
        tags=[TAG],
        summary="Unsubscribe from the newsletter",
        description=(
            "Called by your `/unsubscribe` page with the `token` taken from the link in the email "
            "(`/unsubscribe?token=...`). Safe to call twice: an address that is already unsubscribed also gets `200`."
        ),
        request=UnsubscribeSerializer,
        examples=[OpenApiExample("Valid request", value=docs.UNSUBSCRIBE_REQUEST, request_only=True)],
        responses={
            200: success_response_doc(
                "NewsletterUnsubscribedSuccess", "Unsubscribed.",
                example=docs.UNSUBSCRIBED_EXAMPLE, message=UNSUBSCRIBE_MESSAGE,
            ),
            400: VALIDATION,
            404: NOT_FOUND,
            429: THROTTLED,
        },
    )
    def post(self, request):
        serializer = UnsubscribeSerializer(data=request.data)
        serializer.is_valid(raise_exception=True)
        subscription = services.unsubscribe(serializer.validated_data["token"])
        return success_response(SubscriptionSerializer(subscription).data, message=UNSUBSCRIBE_MESSAGE)