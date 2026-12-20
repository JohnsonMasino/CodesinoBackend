"""
Mailgun HTTP API mailer (no SMTP).

    send_email(to=..., subject=..., template="app/template.html", context={...})

* Returns True when Mailgun accepted the message, False otherwise. It never raises, so a mail problem
  can never break the user's request.
* With no MAILGUN_API_KEY and DEBUG=True the email is printed to the console instead.
* The sender defaults to DEFAULT_FROM_EMAIL (noreply@codesinodev.com).
"""
import logging
import re
from html import unescape

import requests
from django.conf import settings
from django.template.loader import render_to_string
from django.utils import timezone
from django.utils.html import strip_tags

logger = logging.getLogger(__name__)


def _html_to_text(html):
    """Plain-text alternative for clients that do not render HTML."""
    html = re.sub(r"(?is)<(style|head|script)\b.*?</\1>", "", html)
    html = re.sub(r"(?is)<div[^>]*display:\s*none.*?</div>", "", html)  # hidden preheader
    html = re.sub(r'(?is)<a\s[^>]*href="(?!mailto:)([^"]+)"[^>]*>(.*?)</a>', r"\2 (\1)", html)
    html = re.sub(r"(?i)<br\s*/?>|</p>|</tr>|</h[1-6]>|</div>|</li>", "\n", html)
    text = unescape(strip_tags(html))
    text = "\n".join(line.strip() for line in text.splitlines())
    return re.sub(r"\n{3,}", "\n\n", text).strip()


def send_email(*, to, subject, template, context=None, from_email=None, reply_to=None, headers=None):
    recipients = [to] if isinstance(to, str) else [r for r in (to or []) if r]
    if not recipients:
        logger.warning("send_email skipped (no recipients): %s", subject)
        return False

    ctx = {
        "BRAND_NAME": settings.BRAND_NAME,
        "FRONTEND_URL": settings.FRONTEND_URL,
        "SUPPORT_EMAIL": settings.SUPPORT_EMAIL,
        "SUPPORT_WHATSAPP": settings.SUPPORT_WHATSAPP,
        "WHATSAPP_URL": settings.WHATSAPP_URL,
        "LOGO_URL": settings.EMAIL_LOGO_URL,
        "YEAR": timezone.now().year,
        **(context or {}),
    }
    subject = " ".join(str(subject).split())  # single line, no header tricks
    html = render_to_string(template, ctx)
    text = _html_to_text(html)
    sender = from_email or settings.DEFAULT_FROM_EMAIL

    if not (settings.MAILGUN_API_KEY and settings.MAILGUN_DOMAIN):
        if settings.DEBUG:
            print(f"\n=== EMAIL (console) ===\nFrom: {sender}\nTo: {', '.join(recipients)}\n"
                  f"Subject: {subject}\n\n{text}\n=======================\n")
            return True
        logger.error("Mailgun is not configured (MAILGUN_API_KEY / MAILGUN_DOMAIN). Email not sent: %s", subject)
        return False

    data = {"from": sender, "to": recipients, "subject": subject, "text": text, "html": html}
    if reply_to:
        data["h:Reply-To"] = reply_to
    for name, value in (headers or {}).items():
        data[f"h:{name}"] = value

    try:
        response = requests.post(
            f"{settings.MAILGUN_API_BASE_URL}/{settings.MAILGUN_DOMAIN}/messages",
            auth=("api", settings.MAILGUN_API_KEY),
            data=data,
            timeout=settings.MAILGUN_TIMEOUT_SECONDS,
        )
        response.raise_for_status()
    except requests.RequestException as exc:
        body = getattr(getattr(exc, "response", None), "text", "")
        logger.error("Mailgun send failed (%s) to=%s: %s %s", subject, recipients, exc, body)
        return False

    logger.info("Email sent (%s) to=%s", subject, recipients)
    return True