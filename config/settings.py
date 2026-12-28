"""
config/settings.py  (Codesino Development)
Configuration comes from environment variables (.env locally, dashboard vars in production).
"""
import os
from pathlib import Path

import dj_database_url
from corsheaders.defaults import default_headers
from dotenv import load_dotenv

load_dotenv()

BASE_DIR = Path(__file__).resolve().parent.parent


# --------------------------------------------------------------------------- env helpers
def env_bool(name, default=False):
    value = os.environ.get(name)
    if value is None:
        return default
    return value.strip().lower() in {"1", "true", "yes", "on"}


def env_list(name, default=""):
    """Comma separated list. Tolerates quotes, e.g. "'a.com', 'b.com'"."""
    raw = os.environ.get(name, default).replace("'", "").replace('"', "")
    return [item.strip() for item in raw.split(",") if item.strip()]


# --------------------------------------------------------------------------- core
SECRET_KEY = os.environ.get("SECRET_KEY")
DEBUG = env_bool("DEBUG", False)
ALLOWED_HOSTS = env_list("ALLOWED_HOSTS")

CORS_ALLOWED_ORIGINS = env_list(
    "CORS_ALLOWED_ORIGINS",
    "http://localhost:3000,https://codesino.vercel.app,https://www.codesinodev.com,"
    "https://codesinodev.com,https://codesino.onrender.com",
)
CSRF_TRUSTED_ORIGINS = env_list(
    "CSRF_TRUSTED_ORIGINS",
    "https://codesinodev.com,https://www.codesinodev.com,https://codesino.onrender.com",
)
CORS_EXPOSE_HEADERS = ["Retry-After"]
CORS_ALLOW_HEADERS = list(default_headers) + ["idempotency-key"]

INSTALLED_APPS = [
    "jazzmin",  # must come before django.contrib.admin
    "django.contrib.admin",
    "django.contrib.auth",
    "django.contrib.contenttypes",
    "django.contrib.sessions",
    "django.contrib.messages",
    "django.contrib.staticfiles",

    # third party
    "rest_framework",
    "drf_spectacular",
    "corsheaders",

    # project apps
    "core",
    "contact",
    "service",
    "newsletter",
    "blog",
    "agreement",
]

MIDDLEWARE = [
    "django.middleware.security.SecurityMiddleware",
    "whitenoise.middleware.WhiteNoiseMiddleware",
    "corsheaders.middleware.CorsMiddleware",
    "django.contrib.sessions.middleware.SessionMiddleware",
    "django.middleware.common.CommonMiddleware",
    "django.middleware.csrf.CsrfViewMiddleware",
    "django.contrib.auth.middleware.AuthenticationMiddleware",
    "django.contrib.messages.middleware.MessageMiddleware",
    "django.middleware.clickjacking.XFrameOptionsMiddleware",
]

ROOT_URLCONF = "config.urls"
WSGI_APPLICATION = "config.wsgi.application"

TEMPLATES = [
    {
        "BACKEND": "django.template.backends.django.DjangoTemplates",
        "DIRS": [],
        "APP_DIRS": True,  # picks up <app>/templates/<app>/*.html
        "OPTIONS": {
            "context_processors": [
                "django.template.context_processors.request",
                "django.contrib.auth.context_processors.auth",
                "django.contrib.messages.context_processors.messages",
            ],
        },
    },
]

X_FRAME_OPTIONS = "SAMEORIGIN"

# --------------------------------------------------------------------------- database
DATABASES = {
    "default": dj_database_url.config(
        default=os.environ.get("DATABASE_URL"),
        conn_max_age=0,
        conn_health_checks=True,
    )
}

AUTH_PASSWORD_VALIDATORS = [
    {"NAME": "django.contrib.auth.password_validation.UserAttributeSimilarityValidator"},
    {"NAME": "django.contrib.auth.password_validation.MinimumLengthValidator"},
    {"NAME": "django.contrib.auth.password_validation.CommonPasswordValidator"},
    {"NAME": "django.contrib.auth.password_validation.NumericPasswordValidator"},
]

# --------------------------------------------------------------------------- i18n / time
LANGUAGE_CODE = "en-us"
TIME_ZONE = "UTC"
USE_I18N = True
USE_TZ = True

# --------------------------------------------------------------------------- static
STATIC_URL = "/static/"
STATIC_ROOT = BASE_DIR / "staticfiles"
STORAGES = {
    "default": {"BACKEND": "django.core.files.storage.FileSystemStorage"},
    "staticfiles": {"BACKEND": "whitenoise.storage.CompressedStaticFilesStorage"},
}
DEFAULT_AUTO_FIELD = "django.db.models.BigAutoField"

SUPPORT_WHATSAPP = os.environ.get("SUPPORT_WHATSAPP", "+2349036206457").strip()
WHATSAPP_URL = "https://wa.me/" + "".join(ch for ch in SUPPORT_WHATSAPP if ch.isdigit())
SERVICE_RESPONSE_HOURS = int(os.environ.get("SERVICE_RESPONSE_HOURS", 12))

# --------------------------------------------------------------------------- DRF / OpenAPI
# Views opt in to the {success, message, data} error envelope with
# `get_exception_handler` (see contact/views.py). We will switch it on globally once every app is upgraded.
REST_FRAMEWORK = {
    "DEFAULT_SCHEMA_CLASS": "drf_spectacular.openapi.AutoSchema",
    "DEFAULT_RENDERER_CLASSES": ["rest_framework.renderers.JSONRenderer"],
    # Number of reverse proxies in front of Django (Render = 1). Lets throttles see the real client IP.
    "NUM_PROXIES": int(os.environ.get("REST_NUM_PROXIES", 1)),
    "DEFAULT_THROTTLE_RATES": {
        "contact_submit": os.environ.get("CONTACT_THROTTLE_RATE", "10/hour"),
        "newsletter_subscribe": os.environ.get("NEWSLETTER_THROTTLE_RATE", "10/hour"),
        "newsletter_unsubscribe": "30/hour",
        "service_request_submit": os.environ.get("SERVICE_THROTTLE_RATE", "10/hour"),
        "blog_read": os.environ.get("BLOG_THROTTLE_RATE", "120/min"),
    },
}

SPECTACULAR_SETTINGS = {
    "TITLE": "Codesino Development API",
    "DESCRIPTION": (
        "Backend API for the Codesino Development website.\n\n"
        "Successful responses look like `{ \"success\": true, \"message\": \"...\", \"data\": ... }`. "
        "Errors look like `{ \"success\": false, \"code\": \"...\", \"message\": \"...\", \"errors\": {...} }`."
    ),
    "VERSION": "1.0.0",
    "SERVE_INCLUDE_SCHEMA": False,
    "COMPONENT_SPLIT_REQUEST": True,
    "TAGS": [{"name": n} for n in ["Contact", "Service", "Newsletter", "Blog", "Agreement", "Cron"]],
}

# --------------------------------------------------------------------------- branding / frontend
BRAND_NAME = os.environ.get("BRAND_NAME", "Codesino Development")
FRONTEND_URL = os.environ.get("FRONTEND_URL", "http://localhost:3000").split(",")[0].strip().rstrip("/")
BACKEND_URL = os.environ.get("BACKEND_URL", "").strip().rstrip("/")

# --------------------------------------------------------------------------- email (Mailgun HTTP API, not SMTP)
MAILGUN_API_KEY = os.environ.get("MAILGUN_API_KEY", "").strip()  # empty is OK locally when DEBUG=True
MAILGUN_DOMAIN = os.environ.get("MAILGUN_DOMAIN", "").strip()
MAILGUN_API_BASE_URL = os.environ.get("MAILGUN_API_BASE_URL", "https://api.mailgun.net/v3").strip().rstrip("/")
MAILGUN_TIMEOUT_SECONDS = int(os.environ.get("MAILGUN_TIMEOUT_SECONDS", 10))
DEFAULT_FROM_EMAIL = os.environ.get("DEFAULT_FROM_EMAIL", "Codesino Development <noreply@codesinodev.com>")
NOTICE_FROM_EMAIL = os.environ.get("NOTICE_FROM_EMAIL", "Codesino Development <notices@codesinodev.com>")
ADMIN_NOTIFICATION_EMAILS = env_list("ADMIN_NOTIFICATION_EMAIL")
SUPPORT_EMAIL = os.environ.get("SUPPORT_EMAIL", "").strip()
# True: emails are sent in a background thread so API responses stay fast. False: send inline.
EMAIL_SEND_ASYNC = env_bool("EMAIL_SEND_ASYNC", True)

EMAIL_LOGO_URL = os.environ.get(
    "EMAIL_LOGO_URL",
    "https://res.cloudinary.com/wtrfabni/image/upload/v1797766860/codesino_logo.png",
).strip()
FRONTEND_UNSUBSCRIBE_PATH = os.environ.get("FRONTEND_UNSUBSCRIBE_PATH", "/unsubscribe")


# --------------------------------------------------------------------------- cron
CRON_SECRET_KEY = os.environ.get("CRON_SECRET_KEY", "")  # empty => cron endpoints refuse everything

# --------------------------------------------------------------------------- blog
FRONTEND_BLOG_PATH = os.environ.get("FRONTEND_BLOG_PATH", "/blog")
NEWSLETTER_FROM_EMAIL = os.environ.get("NEWSLETTER_FROM_EMAIL", DEFAULT_FROM_EMAIL)

BLOG_FETCH_ENABLED = env_bool("BLOG_FETCH_ENABLED", True)
BLOG_AUTO_REFRESH = env_bool("BLOG_AUTO_REFRESH", True)
BLOG_STALE_MINUTES = int(os.environ.get("BLOG_STALE_MINUTES", 240))
BLOG_MAX_ARTICLE_AGE_DAYS = int(os.environ.get("BLOG_MAX_ARTICLE_AGE_DAYS", 3))
BLOG_FETCH_RETENTION_DAYS = int(os.environ.get("BLOG_FETCH_RETENTION_DAYS", 14))
BLOG_FETCH_MAX_PER_SOURCE = int(os.environ.get("BLOG_FETCH_MAX_PER_SOURCE", 8))
BLOG_FETCH_MAX_NEW_PER_RUN = int(os.environ.get("BLOG_FETCH_MAX_NEW_PER_RUN", 60))
BLOG_FETCH_TIMEOUT_SECONDS = int(os.environ.get("BLOG_FETCH_TIMEOUT_SECONDS", 8))
BLOG_FETCH_WORKERS = int(os.environ.get("BLOG_FETCH_WORKERS", 8))
BLOG_FETCHED_CONTENT_CHARS = int(os.environ.get("BLOG_FETCHED_CONTENT_CHARS", 600))
BLOG_MANUAL_PIN_DAYS = int(os.environ.get("BLOG_MANUAL_PIN_DAYS", 14))
BLOG_NEWSLETTER_RUN_SECONDS = int(os.environ.get("BLOG_NEWSLETTER_RUN_SECONDS", 20))
GNEWS_API_KEY = os.environ.get("GNEWS_API_KEY", "").strip()
GNEWS_MIN_INTERVAL_MINUTES = int(os.environ.get("GNEWS_MIN_INTERVAL_MINUTES", 30))
NEWSLETTER_DAILY_LIMIT = int(os.environ.get("NEWSLETTER_DAILY_LIMIT", 80))  # leaves 20 of 100 for other email
NEWSLETTER_RETRY_HOURS = int(os.environ.get("NEWSLETTER_RETRY_HOURS", 6))

# --------------------------------------------------------------------------- images (Cloudinary)
# Single "API environment variable":  CLOUDINARY_URL=cloudinary://<api_key>:<api_secret>@<cloud_name>
# The Cloudinary SDK reads os.environ when first imported, so CLOUDINARY_URL must be set before the import.
CLOUDINARY_URL = os.environ.get("CLOUDINARY_URL", "").strip()
if CLOUDINARY_URL:
    os.environ["CLOUDINARY_URL"] = CLOUDINARY_URL

import cloudinary  # noqa: E402  (must come after the os.environ line above)

cloudinary.config(secure=True)

CLOUDINARY_FOLDER_ROOT = os.environ.get("CLOUDINARY_FOLDER_ROOT", "CodesinoDevelopment").strip().strip("/")
CLOUDINARY_UPLOAD_TIMEOUT = int(os.environ.get("CLOUDINARY_UPLOAD_TIMEOUT", 60))
IMAGE_UPLOAD_MAX_MB = int(os.environ.get("IMAGE_UPLOAD_MAX_MB", 5))

# --------------------------------------------------------------------------- production hardening
if not DEBUG:
    SECURE_SSL_REDIRECT = True
    SESSION_COOKIE_SECURE = True
    CSRF_COOKIE_SECURE = True
    SECURE_HSTS_SECONDS = 31536000
    SECURE_PROXY_SSL_HEADER = ("HTTP_X_FORWARDED_PROTO", "https")  # Render sits behind a proxy

# --------------------------------------------------------------------------- logging
LOGGING = {
    "version": 1,
    "disable_existing_loggers": False,
    "formatters": {"simple": {"format": "[{levelname}] {asctime} {name}: {message}", "style": "{"}},
    "handlers": {"console": {"class": "logging.StreamHandler", "formatter": "simple"}},
    "root": {"handlers": ["console"], "level": "INFO"},
}

# ─── JAZZMIN ──────────────────────────────────────────────
JAZZMIN_SETTINGS = {
    "site_title": "Codesino Admin",
    "site_header": "Codesino Development",
    "site_brand": "Codesino Development",
    "welcome_sign": "Welcome to the Codesino Development Control Panel",
    "copyright": "Codesino Development",
    "search_model": ["contact.Contact"],
    "topmenu_links": [
        {"name": "Home", "url": "admin:index", "permissions": ["auth.view_user"]},
        {"name": "Site", "url": "https://www.codesinodev.com", "new_window": True},
        {"name": "API Docs", "url": "/api/docs/", "new_window": True},
    ],
    "show_sidebar": True,
    "navigation_expanded": True,
    "icons": {
        "auth": "fas fa-users-cog",
        "auth.User": "fas fa-user",
        "auth.Group": "fas fa-layer-group",
        "contact": "fas fa-inbox",
        "contact.Contact": "fas fa-envelope-open-text",
        "service": "fas fa-concierge-bell",
        "newsletter": "fas fa-newspaper",
        "blog": "fas fa-pen-nib",
        "agreement": "fas fa-file-signature",
        "blog.BlogPost": "fas fa-pen-nib",
        "blog.NewsSource": "fas fa-rss",
        "blog.NewsFetchRun": "fas fa-history",
    },
    "default_icon_parents": "fas fa-chevron-circle-right",
    "default_icon_children": "fas fa-circle",
    "related_modal_active": True,
    "use_google_fonts_cdn": True,
    "show_ui_builder": False,
    "changeform_format": "horizontal_tabs",
    "language_chooser": False,
}

JAZZMIN_UI_TWEAKS = {
    "navbar_small_text": False,
    "footer_small_text": False,
    "body_small_text": False,
    "brand_small_text": False,
    "brand_colour": "navbar-purple",
    "accent": "accent-purple",
    "navbar": "navbar-purple navbar-dark",
    "no_navbar_border": False,
    "navbar_fixed": True,
    "layout_boxed": False,
    "footer_fixed": False,
    "sidebar": "sidebar-dark-purple",
    "sidebar_nav_small_text": False,
    "sidebar_disable_expand": False,
    "sidebar_nav_child_indent": True,
    "sidebar_nav_compact_style": False,
    "sidebar_nav_legacy_style": False,
    "sidebar_nav_flat_style": False,
    "theme": "default",
    "default_theme_mode": "auto",
    "button_classes": {
        "primary": "btn-primary",
        "secondary": "btn-secondary",
        "info": "btn-info",
        "warning": "btn-warning",
        "danger": "btn-danger",
        "success": "btn-success",
    },
}