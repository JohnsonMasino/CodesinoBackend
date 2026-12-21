from django.conf import settings
from django.db.models import Count
from drf_spectacular.utils import OpenApiExample, OpenApiParameter, extend_schema
from rest_framework.permissions import AllowAny
from rest_framework.throttling import AnonRateThrottle
from rest_framework.views import APIView

from core.exceptions import BusinessError, custom_exception_handler
from core.openapi import NOT_FOUND, THROTTLED, VALIDATION, success_response_doc
from core.pagination import StandardPagination
from core.permissions import HasCronSecret
from core.responses import success_response

from . import docs, fetcher, selectors, services
from .models import BlogCategory, BlogPost, BlogSourceType
from .serializers import BlogListFilterSerializer, BlogPostDetailSerializer, BlogPostListSerializer

from newsletter.campaigns import process_due_campaigns

TAG = "Blog"
PAGE_PARAMS = [
    OpenApiParameter("page", int, description="Page number (default 1)."),
    OpenApiParameter("page_size", int, description="Items per page (default 12, max 50)."),
]
CACHE = "public, max-age=60"


class BlogReadThrottle(AnonRateThrottle):
    scope = "blog_read"  # rate: BLOG_THROTTLE_RATE (default 120/min per IP)


class _PublicView(APIView):
    authentication_classes = []
    permission_classes = [AllowAny]
    throttle_classes = [BlogReadThrottle]

    def get_exception_handler(self):
        return custom_exception_handler


class BlogPostListView(_PublicView):
    @extend_schema(
        tags=[TAG], summary="List blog posts (live news + our own posts)",
        description=(
            "Paginated list of published posts. Our own posts come first, then live news, newest first. "
            "`source_type` tells them apart."
            + docs.BLOG_GUIDE
        ),
        parameters=[BlogListFilterSerializer, *PAGE_PARAMS],
        responses={
            200: success_response_doc("BlogPostListSuccess", "Paginated posts.", example=docs.LIST_EXAMPLE),
            400: VALIDATION, 404: NOT_FOUND, 429: THROTTLED,
        },
    )
    def get(self, request):
        filters = BlogListFilterSerializer(data=request.query_params)
        filters.is_valid(raise_exception=True)
        params = filters.validated_data

        fetcher.refresh_if_stale()  # background, never slows this request

        queryset = selectors.public_posts(
            category=params.get("category"), source=params.get("source"), q=params.get("q"),
            ordering=params.get("ordering", "featured"),
        )
        paginator = StandardPagination()
        page = paginator.paginate_queryset(queryset, request, view=self)
        serializer_class = BlogPostDetailSerializer if params.get("include_content") else BlogPostListSerializer
        response = paginator.get_paginated_response(serializer_class(page, many=True).data)
        response["Cache-Control"] = CACHE
        return response


class BlogPostDetailView(_PublicView):
    @extend_schema(
        tags=[TAG], summary="One post with its full content",
        description=(
            "`key` is the numeric `id` or the `slug`. Use it to fill the popup when the visitor clicks **Read more**, "
            "or to open a shared link (`/blog?post=<slug>`)."
        ),
        parameters=[OpenApiParameter("key", str, OpenApiParameter.PATH, description="Post id or slug.")],
        responses={
            200: success_response_doc("BlogPostDetailSuccess", "The post.", example=docs.DETAIL_EXAMPLE),
            404: NOT_FOUND, 429: THROTTLED,
        },
    )
    def get(self, request, key):
        queryset = BlogPost.objects.filter(is_published=True)
        post = queryset.filter(pk=int(key)).first() if key.isdigit() else queryset.filter(slug=key).first()
        if post is None:
            raise BusinessError("not_found", "Post not found.", status=404)
        response = success_response(BlogPostDetailSerializer(post).data)
        response["Cache-Control"] = CACHE
        return response


class BlogCategoryListView(_PublicView):
    @extend_schema(
        tags=[TAG], summary="Categories with post counts",
        description="Build the filter tabs from this. Send `value` as `?category=` to the list endpoint.",
        responses={200: success_response_doc("BlogCategoriesSuccess", "Categories.", example=docs.CATEGORIES_EXAMPLE),
                   429: THROTTLED},
    )
    def get(self, request):
        counts = dict(
            BlogPost.objects.filter(is_published=True).values_list("category").annotate(n=Count("id"))
        )
        data = {
            "total": sum(counts.values()),
            "categories": [
                {"value": value, "label": label, "count": counts.get(value, 0)} for value, label in BlogCategory.choices
            ],
        }
        response = success_response(data)
        response["Cache-Control"] = CACHE
        return response


class BlogSitemapView(_PublicView):
    @extend_schema(
        tags=[TAG], summary="URLs of our own posts (for the sitemap)",
        description=(
            "Lists the public URL of every post **written by us**, with its last-modified time. Use it when the "
            "frontend generates `sitemap.xml`, then submit the sitemap in Google Search Console."
        ),
        responses={200: success_response_doc("BlogSitemapSuccess", "Sitemap entries.", example=docs.SITEMAP_EXAMPLE),
                   429: THROTTLED},
    )
    def get(self, request):
        posts = BlogPost.objects.filter(is_published=True, source_type=BlogSourceType.MANUAL).order_by("-published_at")[:500]
        data = [
            {"url": p.public_url, "title": p.title, "image": p.image or None,
             "lastmod": (p.updated_at or p.created_at).isoformat().replace("+00:00", "Z")}
            for p in posts
        ]
        return success_response(data)


# --------------------------------------------------------------------------- cron
class _CronView(APIView):
    authentication_classes = []
    permission_classes = [HasCronSecret]
    throttle_classes = []

    def get_exception_handler(self):
        return custom_exception_handler


_CRON_HEADER = OpenApiParameter(
    "X-Cron-Secret", str, OpenApiParameter.HEADER, required=True, description="Shared secret (CRON_SECRET_KEY)."
)


class FetchNewsCronView(_CronView):
    @extend_schema(
        tags=["Cron"], auth=[], summary="Fetch the latest news",
        description=(
            "Reads every active news source (and GNews if a key is set), stores new articles and deletes old fetched "
            "ones. Safe to run repeatedly: articles are de-duplicated. **Schedule it every 30 minutes** "
            "(`*/30 * * * *`) with the `X-Cron-Secret` header. Takes about 5 to 20 seconds, so set the job's "
            "timeout to at least 60 seconds."
        ),
        request=None, parameters=[_CRON_HEADER],
        responses={
            200: success_response_doc("BlogFetchCronSuccess", "Summary of the run.", example=docs.CRON_FETCH_EXAMPLE,
                                      message="News fetch finished."),
            403: docs.CRON_FORBIDDEN,
        },
    )
    def post(self, request):
        return success_response(fetcher.run_fetch(trigger="cron"), message="News fetch finished.")


class SendNewslettersCronView(_CronView):
    @extend_schema(
        tags=["Cron"], auth=[], summary="Finish pending 'new post' newsletters",
        description=(
            "Normally the newsletter goes out right after a post is published. This continues any that did not "
            "finish (for example the server restarted mid-send). Already-sent subscribers are skipped. Schedule it "
            "every 10 minutes (`*/10 * * * *`) with the `X-Cron-Secret` header."
        ),
        request=None, parameters=[_CRON_HEADER],
        responses={
            200: success_response_doc("BlogNewsletterCronSuccess", "Summary of the run.",
                                      example=docs.CRON_NEWSLETTER_EXAMPLE, message="Processed pending newsletters."),
            403: docs.CRON_FORBIDDEN,
        },
    )
    def post(self, request):
        seconds = settings.BLOG_NEWSLETTER_RUN_SECONDS
        campaigns = process_due_campaigns(max_seconds=seconds)
        results = services.process_pending_newsletters(max_seconds=seconds)
        return success_response({"posts": results, "campaigns": campaigns}, message="Processed pending newsletters.")