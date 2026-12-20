"""OpenAPI guide + examples for the Blog endpoints (rendered as markdown in Swagger)."""
from core.openapi import error_doc

CRON_FORBIDDEN = error_doc(
    "Missing or wrong `X-Cron-Secret` header.",
    {"code": "permission_denied", "message": "Invalid or missing cron secret."},
)

BLOG_GUIDE = """

---
### Frontend notes: Blog (read this first)

**Two kinds of posts, one shape.** Every item has the same fields. `source_type` says where it came from:

| `source_type` | Meaning | How to show it |
|---|---|---|
| `manual` | Written by the Codesino team in the admin, image uploaded to Cloudinary. Important company news. | Show a "Codesino" / "Featured" badge. `content` is the complete article. |
| `fetched` | Live news pulled automatically from other publishers (tech, AI, software, cybersecurity, blockchain, finance, stocks, world events). | **Always show `source_name`** and a "Read full story" link to `source_url` (opens in a new tab). `content` is only a short summary. |

**Endpoints (all public, `GET`, no token)**

| Endpoint | Use |
|---|---|
| `GET /api/blog/posts/` | The blog page. Paginated. |
| `GET /api/blog/posts/{id or slug}/` | Full post for the popup, or for a shared link. |
| `GET /api/blog/categories/` | Filter tabs with post counts. |
| `GET /api/blog/sitemap/` | URLs of our own posts, for `sitemap.xml`. |

**Order of the list (important).** By default our own posts from the last 14 days, and anything pinned, come first, newest first. A newly published manual post is therefore always the **first** item, so keep the list order exactly as returned and do not re-sort on the client. Everything else follows, newest first. `?ordering=latest` gives plain newest-first.

**List query parameters**

| Parameter | Example | Notes |
|---|---|---|
| `category` | `blockchain` | One of the `value`s from `/api/blog/categories/`. |
| `source` | `manual` / `fetched` | Only our posts, or only live news. |
| `q` | `bitcoin` | Search in title, summary and tags. |
| `ordering` | `featured` (default) / `latest` | See above. |
| `include_content` | `true` | Adds the full `content` to every item, so the popup opens without a second request. |
| `page`, `page_size` | `2`, `12` | Default 12 per page, max 50. |

**Fields of a post**

| Field | Notes |
|---|---|
| `id`, `slug` | Use `slug` in links. `slug` can be `null` for very old posts: fall back to `id`. |
| `title` | Heading. |
| `excerpt` | Short preview for the card. |
| `content` | Full text (detail endpoint, or list with `include_content=true`). **Plain text**, paragraphs separated by a blank line. Split on `\\n\\n` and render each part as a `<p>`. Do not use `dangerouslySetInnerHTML`. |
| `image` | Full-size image URL (can be empty for some fetched posts). |
| `thumbnail` | 640x360 optimised version for cards. Use this in the list. |
| `image_large` | Detail only. Optimised wide image for the popup. |
| `category`, `category_label` | e.g. `blockchain` / `Blockchain & Crypto`. |
| `source_type`, `source_name`, `source_url` | See the table above. `source_url` is empty for manual posts. |
| `author`, `tags` | `tags` is an array of strings. |
| `is_pinned` | `true` for pinned posts. |
| `published_at` | UTC ISO-8601. Show it as "2 hours ago" or a date. |
| `read_time_minutes` | Estimated reading time. |
| `post_url` | Public link of the post on our site (`/blog?post=<slug>`). |

**The popup.** There is no `/blog/:id` page. Clicking **Read more** opens the popup, the cancel (X) icon closes it. Fill it from the list item when `include_content=true` was used, otherwise call `GET /api/blog/posts/{slug}/` and show a loader.

**Deep links (needed for Google and for the newsletter).** Emails and shared links point to `/blog?post=<slug>`. When the blog page loads and the `post` query parameter exists, open the popup for it with the detail endpoint. When the popup opens or closes you can update the address with `history.replaceState` so the link can be shared. On `404 not_found`, just show the normal list.

**Images.** Always give the `<img>` an `onError` fallback (a Codesino placeholder). Fetched images come from the publisher and can occasionally be missing or blocked.

**Freshness.** The server refreshes the news every 30 minutes. Re-request the list when the page opens and then every 5 minutes. Responses are cached for 60 seconds.

```js
const res = await fetch(`${API_URL}/api/blog/posts/?category=blockchain&page=1`);
const body = await res.json();
if (body.success) {
  const { results, next, count } = body.data;   // render results in the order received
}

// open a post from a shared link: /blog?post=my-post-slug
const slug = new URLSearchParams(location.search).get("post");
if (slug) {
  const r = await fetch(`${API_URL}/api/blog/posts/${slug}/`);
  const post = (await r.json()).data;            // open the popup with post
}
```

**Errors.** `404 not_found` (unknown post or page), `400 validation_error` (bad query parameter), `429 throttled` (show `message`, wait `Retry-After` seconds). Timestamps are UTC ISO-8601.

**For the admin team (not the frontend).** Posts are written in the Django admin (Blog > Blog posts). When a manual post is published for the first time, the admin gets an email, subscribers receive a newsletter card with a Read more link, and the post sits at the top of the list. Then request indexing of the new link in Google Search Console.
"""

_MANUAL_ITEM = {
    "id": 52, "slug": "codesino-launches-ai-powered-delivery-platform",
    "title": "Codesino launches an AI-powered delivery platform",
    "excerpt": "Our new platform helps logistics companies in West Africa track deliveries in real time.",
    "image": "https://res.cloudinary.com/wtrfabni/image/upload/v1797766860/codesino/blog/abc123.jpg",
    "thumbnail": "https://res.cloudinary.com/wtrfabni/image/upload/c_fill,w_640,h_360,q_auto,f_auto/v1797766860/codesino/blog/abc123.jpg",
    "category": "company", "category_label": "Company News",
    "source_type": "manual", "source_name": "Codesino Development", "source_url": "",
    "author": "Johnson Masino", "tags": ["AI", "Logistics"], "is_pinned": False,
    "published_at": "2026-12-20T09:30:00Z", "read_time_minutes": 4,
    "post_url": "https://www.codesinodev.com/blog?post=codesino-launches-ai-powered-delivery-platform",
}
_FETCHED_ITEM = {
    "id": 51, "slug": "bitcoin-climbs-above-100k-as-etf-inflows-surge",
    "title": "Bitcoin climbs as ETF inflows surge",
    "excerpt": "Bitcoin rose on Saturday as US spot ETFs recorded their largest weekly inflows in months...",
    "image": "https://cdn.example-news.com/images/bitcoin.jpg",
    "thumbnail": "https://cdn.example-news.com/images/bitcoin.jpg",
    "category": "blockchain", "category_label": "Blockchain & Crypto",
    "source_type": "fetched", "source_name": "CoinDesk",
    "source_url": "https://www.coindesk.com/markets/2026/12/20/bitcoin-climbs",
    "author": "", "tags": [], "is_pinned": False,
    "published_at": "2026-12-20T08:05:00Z", "read_time_minutes": 1,
    "post_url": "https://www.codesinodev.com/blog?post=bitcoin-climbs-above-100k-as-etf-inflows-surge",
}

LIST_EXAMPLE = {
    "success": True, "message": "Success",
    "data": {"count": 143, "total_pages": 12, "page": 1,
             "next": "https://codesino.onrender.com/api/blog/posts/?page=2", "previous": None,
             "results": [_MANUAL_ITEM, _FETCHED_ITEM]},
}
DETAIL_EXAMPLE = {
    "success": True, "message": "Success",
    "data": {**_MANUAL_ITEM,
             "content": "Today we are launching our new delivery platform.\n\nIt tracks every parcel in real time.",
             "image_large": "https://res.cloudinary.com/wtrfabni/image/upload/c_limit,w_1600,q_auto,f_auto/v1797766860/codesino/blog/abc123.jpg",
             "updated_at": "2026-12-20T09:45:00Z"},
}
CATEGORIES_EXAMPLE = {
    "success": True, "message": "Success",
    "data": {"total": 143, "categories": [
        {"value": "tech", "label": "Technology", "count": 31},
        {"value": "blockchain", "label": "Blockchain & Crypto", "count": 22},
        {"value": "company", "label": "Company News", "count": 4},
    ]},
}
SITEMAP_EXAMPLE = {
    "success": True, "message": "Success",
    "data": [{"url": _MANUAL_ITEM["post_url"], "title": _MANUAL_ITEM["title"], "image": _MANUAL_ITEM["image"],
              "lastmod": "2026-12-20T09:45:00Z"}],
}
CRON_FETCH_EXAMPLE = {
    "success": True, "message": "News fetch finished.",
    "data": {"run_id": 88, "sources_ok": 20, "sources_failed": 1, "new_posts": 14, "pruned": 6,
             "gnews_topic": None, "duration_seconds": 7.4, "errors": ["Decrypt: HTTPError: 403 Client Error"]},
}
CRON_NEWSLETTER_EXAMPLE = {
    "success": True, "message": "Processed pending newsletters.",
    "data": {"posts": [{"post_id": 52, "claimed": True, "sent": 40, "failed": 0, "completed": True}]},
}