from django.urls import path

from .views import ServiceRequestCreateView

urlpatterns = [
    path("services/", ServiceRequestCreateView.as_view(), name="service-request-create"),
]