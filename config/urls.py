from django.contrib import admin
from django.urls import include, path
from drf_spectacular.views import SpectacularAPIView, SpectacularRedocView, SpectacularSwaggerView
from django.http import HttpResponse

def health(request):
    return HttpResponse("ok")

urlpatterns = [
    path("health/", health),
    
    path("admin/", admin.site.urls),
    path("api/", include("contact.urls")),
    path("api/", include("service.urls")),
    path("api/", include("newsletter.urls")),
    path("api/blog/", include("blog.urls")),
    path("api/", include("agreement.urls")),

    # Docs
    path("api/schema/", SpectacularAPIView.as_view(), name="schema"),
    path("api/docs/", SpectacularSwaggerView.as_view(url_name="schema"), name="swagger-ui"),
    path("api/redoc/", SpectacularRedocView.as_view(url_name="schema"), name="redoc"),
]