"""
Fetches live news and stores it as BlogPost rows (source_type="fetched").

run_fetch()          -> called by the cron endpoint, the admin button and the stale-refresh fallback.
refresh_if_stale()   -> called on blog list requests; refreshes in the background if nothing ran recently.
"""
import calendar
import hashlib
import logging
import re
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from concurrent.futures import TimeoutError as FuturesTimeout
from datetime import datetime, timedelta
from datetime import timezone as dt_timezone

import feedparser
import requests
from django.conf import settings
from django.db import IntegrityError, connection
from django.utils import timezone
from django.utils.dateparse import parse_datetime

from .models import BlogCategory, BlogPost, BlogSourceType, NewsFetchRun, NewsSource
from .sources import DEFAULT_SOURCES, GNEWS_TOPICS
from .utils import clean_text, truncate

logger = logging.getLogger(__name__)

USER_AGENT = "CodesinoBlogBot/1.0 (+https://www.codesinodev.com)"
OVERALL_TIMEOUT_SECONDS = 22  # stay below gunicorn's default 30s worker timeout
IMG_RE = re.compile(r'<img[^>]+src=["\']([^"\']+)["\']', re.I)
VALID_CATEGORIES = {value for value, _ in BlogCategory.choices}
_refresh_lock = threading.Lock()


# --------------------------------------------------------------------------- helpers
def ensure_default_sources():
    if NewsSource.objects.exists():
        return
    NewsSource.objects.bulk_create(
        [NewsSource(name=n, url=u, category=c) for n, u, c in DEFAULT_SOURCES], ignore_conflicts=True
    )


def _safe_error(exc):
    message = f"{type(exc).__name__}: {exc}"
    if settings.GNEWS_API_KEY:
        message = message.replace(settings.GNEWS_API_KEY, "***")  # never leak the key into logs / admin
    return message[:240]


def _clean_image(url):
    url = (url or "").strip()
    if url.startswith("//"):
        url = "https:" + url
    if url.startswith("http://"):
        url = "https://" + url[7:]  # avoid mixed content on an https site
    return url if url.startswith("https://") and len(url) <= 1000 else ""


def _extract_image(entry, html):
    for key in ("media_content", "media_thumbnail"):
        for media in entry.get(key) or []:
            kind = (media.get("medium") or media.get("type") or "image").lower()
            if kind.startswith("video") or kind.startswith("audio"):
                continue
            url = _clean_image(media.get("url"))
            if url:
                return url
    for link in entry.get("links") or []:
        if link.get("rel") == "enclosure" and (link.get("type") or "").startswith("image/"):
            url = _clean_image(link.get("href"))
            if url:
                return url
    match = IMG_RE.search(html or "")
    return _clean_image(match.group(1)) if match else ""


def _entry_datetime(entry):
    parsed = entry.get("published_parsed") or entry.get("updated_parsed")
    if parsed:
        return datetime.fromtimestamp(calendar.timegm(parsed), tz=dt_timezone.utc)
    return None


def _normalise_entry(entry, source_name, category):
    title = truncate(clean_text(entry.get("title")), 200)
    link = (entry.get("link") or "").strip()
    if not title or not link.startswith("http"):
        return None
    summary_html = entry.get("summary") or ""
    content_list = entry.get("content") or []
    full_html = content_list[0].get("value", "") if content_list else ""
    text = clean_text(summary_html or full_html)
    return {
        "title": title,
        "link": link[:1000],
        "text": truncate(text, settings.BLOG_FETCHED_CONTENT_CHARS),
        "image": _extract_image(entry, summary_html) or _extract_image({}, full_html),
        "published": _entry_datetime(entry),
        "source_name": source_name,
        "category": category,
    }


# --------------------------------------------------------------------------- network (no DB access: runs in threads)
def _fetch_feed(source):
    try:
        response = requests.get(
            source["url"],
            headers={"User-Agent": USER_AGENT,
                     "Accept": "application/rss+xml, application/atom+xml, application/xml, text/xml, */*"},
            timeout=settings.BLOG_FETCH_TIMEOUT_SECONDS,
        )
        response.raise_for_status()
        parsed = feedparser.parse(response.content)
        if not parsed.entries:
            return [], "No entries found (not a valid feed, or the feed is empty)."
        items = []
        for entry in parsed.entries[: settings.BLOG_FETCH_MAX_PER_SOURCE]:
            item = _normalise_entry(entry, source["name"], source["category"])
            if item:
                items.append(item)
        return items, None
    except Exception as exc:
        return [], _safe_error(exc)


def _fetch_gnews():
    """Optional extra source. Returns (items, topic_used, error). Uses at most one request per interval."""
    key = settings.GNEWS_API_KEY
    if not key:
        return [], "", None
    interval = timedelta(minutes=settings.GNEWS_MIN_INTERVAL_MINUTES)
    last = NewsFetchRun.objects.exclude(gnews_topic="").order_by("-started_at").first()
    if last and timezone.now() - last.started_at < interval:
        return [], "", None
    slot = int(time.time() // (settings.GNEWS_MIN_INTERVAL_MINUTES * 60))
    category, query = GNEWS_TOPICS[slot % len(GNEWS_TOPICS)]
    try:
        response = requests.get(
            "https://gnews.io/api/v4/search",
            params={"q": query, "lang": "en", "max": 10, "sortby": "publishedAt", "apikey": key},
            timeout=settings.BLOG_FETCH_TIMEOUT_SECONDS,
        )
        response.raise_for_status()
        items = []
        for article in response.json().get("articles", []):
            title = truncate(clean_text(article.get("title")), 200)
            link = (article.get("url") or "").strip()
            if not title or not link.startswith("http"):
                continue
            published = parse_datetime(article.get("publishedAt") or "")
            items.append({
                "title": title,
                "link": link[:1000],
                "text": truncate(clean_text(article.get("description") or article.get("content")),
                                 settings.BLOG_FETCHED_CONTENT_CHARS),
                "image": _clean_image(article.get("image")),
                "published": published,
                "source_name": ((article.get("source") or {}).get("name") or "GNews")[:100],
                "category": category,
            })
        return items, category, None
    except Exception as exc:
        return [], "", f"GNews: {_safe_error(exc)}"


# --------------------------------------------------------------------------- main entry points
def _interleave(lists):
    """Round-robin across sources so one busy feed cannot fill the whole run."""
    ordered = []
    for i in range(max((len(x) for x in lists), default=0)):
        for items in lists:
            if i < len(items):
                ordered.append(items[i])
    return ordered


def run_fetch(trigger="cron"):
    if not settings.BLOG_FETCH_ENABLED:
        return {"skipped": True, "reason": "BLOG_FETCH_ENABLED is false."}

    ensure_default_sources()
    run = NewsFetchRun.objects.create(trigger=trigger)  # created first so concurrent requests see a recent run
    started = time.monotonic()
    errors, per_source = [], []
    sources = list(NewsSource.objects.filter(is_active=True).values("id", "name", "url", "category"))

    pool = ThreadPoolExecutor(max_workers=settings.BLOG_FETCH_WORKERS)
    futures = {pool.submit(_fetch_feed, s): s for s in sources}
    finished = set()
    try:
        for future in as_completed(futures, timeout=OVERALL_TIMEOUT_SECONDS):
            finished.add(future)
            source = futures[future]
            items, error = future.result()
            status = f"ok, {len(items)} items" if not error else f"failed: {error}"
            NewsSource.objects.filter(pk=source["id"]).update(last_fetched_at=timezone.now(), last_status=status[:255])
            if error:
                errors.append(f"{source['name']}: {error}")
            else:
                per_source.append(items)
    except FuturesTimeout:
        slow = [futures[f]["name"] for f in futures if f not in finished]
        errors.append("Timed out waiting for: " + ", ".join(slow))
    finally:
        pool.shutdown(wait=False, cancel_futures=True)
    sources_ok = len(per_source)

    gnews_items, gnews_topic, gnews_error = _fetch_gnews()
    if gnews_error:
        errors.append(gnews_error)
    if gnews_items:
        per_source.append(gnews_items)

    new_posts = _ingest(_interleave(per_source))
    pruned = _prune()

    run.finished_at = timezone.now()
    run.duration_seconds = round(time.monotonic() - started, 2)
    run.sources_ok = sources_ok
    run.sources_failed = len(sources) - sources_ok
    run.new_posts = new_posts
    run.pruned = pruned
    run.gnews_topic = gnews_topic
    run.errors = "\n".join(errors)[:5000]
    run.save()

    return {
        "run_id": run.pk,
        "sources_ok": run.sources_ok,
        "sources_failed": run.sources_failed,
        "new_posts": new_posts,
        "pruned": pruned,
        "gnews_topic": gnews_topic or None,
        "duration_seconds": run.duration_seconds,
        "errors": errors[:5],
    }


def _ingest(items):
    now = timezone.now()
    max_age = timedelta(days=settings.BLOG_MAX_ARTICLE_AGE_DAYS)
    candidates = []
    for item in items:
        published = item["published"] or now
        if published > now:
            published = now
        if now - published > max_age:
            continue
        item["published"] = published
        item["external_id"] = hashlib.sha1(item["link"].encode()).hexdigest()
        candidates.append(item)

    existing = set(
        BlogPost.objects.filter(external_id__in=[c["external_id"] for c in candidates]).values_list("external_id", flat=True)
    )
    created = 0
    for item in candidates:
        if created >= settings.BLOG_FETCH_MAX_NEW_PER_RUN:
            break
        if item["external_id"] in existing:
            continue
        existing.add(item["external_id"])
        category = item["category"] if item["category"] in VALID_CATEGORIES else BlogCategory.TECH
        try:
            BlogPost.objects.create(
                title=item["title"],
                content=item["text"],
                excerpt=truncate(item["text"], 200) if item["text"] else item["title"],
                image=item["image"],
                category=category,
                source_type=BlogSourceType.FETCHED,
                source_name=item["source_name"],
                source_url=item["link"],
                external_id=item["external_id"],
                is_published=True,
                notify_subscribers=False,
                published_at=item["published"],
            )
            created += 1
        except IntegrityError:
            continue  # another worker inserted the same article first
    return created


def _prune():
    cutoff = timezone.now() - timedelta(days=settings.BLOG_FETCH_RETENTION_DAYS)
    deleted, _ = BlogPost.objects.filter(
        source_type=BlogSourceType.FETCHED, is_pinned=False, published_at__lt=cutoff
    ).delete()
    return deleted


def refresh_if_stale():
    """Fallback if the cron job is missing or late: refresh in the background, never block the visitor."""
    if not (settings.BLOG_FETCH_ENABLED and settings.BLOG_AUTO_REFRESH):
        return
    last = NewsFetchRun.objects.order_by("-started_at").values_list("started_at", flat=True).first()
    if last and timezone.now() - last < timedelta(minutes=settings.BLOG_STALE_MINUTES):
        return
    if not _refresh_lock.acquire(blocking=False):
        return

    def job():
        try:
            run_fetch(trigger="auto")
        except Exception:
            logger.exception("Automatic news refresh failed")
        finally:
            _refresh_lock.release()
            connection.close()

    threading.Thread(target=job, daemon=True).start()