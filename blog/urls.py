from django.urls import path

from .views import (
    BlogCategoryListView, BlogPostDetailView, BlogPostListView, BlogSitemapView,
    FetchNewsCronView, SendNewslettersCronView,
)

urlpatterns = [
    path("posts/", BlogPostListView.as_view(), name="blog-post-list"),
    path("posts/<str:key>/", BlogPostDetailView.as_view(), name="blog-post-detail"),
    path("categories/", BlogCategoryListView.as_view(), name="blog-categories"),
    path("sitemap/", BlogSitemapView.as_view(), name="blog-sitemap"),
    path("cron/fetch-news/", FetchNewsCronView.as_view(), name="blog-cron-fetch-news"),
    path("cron/send-newsletters/", SendNewslettersCronView.as_view(), name="blog-cron-send-newsletters"),
]