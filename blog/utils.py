import re
from html import unescape

from django.utils.html import strip_tags


def clean_text(value):
    """HTML -> plain text on one line."""
    text = unescape(strip_tags(value or ""))
    return re.sub(r"\s+", " ", text).strip()


def truncate(text, limit):
    text = (text or "").strip()
    if len(text) <= limit:
        return text
    cut = text[: limit - 1].rsplit(" ", 1)[0].rstrip(" ,;:.-")
    return (cut or text[: limit - 1]) + "…"


def make_excerpt(content, limit=260):
    return truncate(clean_text(content), limit)


def reading_time(text):
    words = len((text or "").split())
    return max(1, round(words / 200))


def cloudinary_variant(url, transformation):
    """Inserts a Cloudinary transformation into a delivery URL. Other URLs are returned unchanged."""
    if url and "res.cloudinary.com" in url and "/image/upload/" in url:
        return url.replace("/image/upload/", f"/image/upload/{transformation}/", 1)
    return url