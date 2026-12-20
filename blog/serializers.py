from rest_framework import serializers

from .models import BlogCategory, BlogPost, BlogSourceType


class BlogListFilterSerializer(serializers.Serializer):
    """Query parameters of GET /api/blog/posts/."""

    category = serializers.ChoiceField(choices=BlogCategory.choices, required=False, help_text="Only this category.")
    source = serializers.ChoiceField(
        choices=BlogSourceType.choices, required=False,
        help_text="`manual` = written by us, `fetched` = live news from other publishers.",
    )
    q = serializers.CharField(required=False, max_length=100, help_text="Search in title, summary and tags.")
    ordering = serializers.ChoiceField(
        choices=[("featured", "featured"), ("latest", "latest")], default="featured", required=False,
        help_text="`featured` (default): our recent posts first. `latest`: newest first.",
    )
    include_content = serializers.BooleanField(
        default=False, required=False,
        help_text="`true` adds the full `content` to every item, so the popup can open without a second request.",
    )


class BlogPostListSerializer(serializers.ModelSerializer):
    category_label = serializers.CharField(source="get_category_display", read_only=True)
    thumbnail = serializers.SerializerMethodField()
    published_at = serializers.SerializerMethodField()
    read_time_minutes = serializers.SerializerMethodField()
    tags = serializers.SerializerMethodField()
    post_url = serializers.SerializerMethodField()

    class Meta:
        model = BlogPost
        fields = (
            "id", "slug", "title", "excerpt", "image", "thumbnail", "category", "category_label",
            "source_type", "source_name", "source_url", "author", "tags", "is_pinned",
            "published_at", "read_time_minutes", "post_url",
        )
        read_only_fields = fields

    def get_thumbnail(self, obj):
        return obj.image_thumbnail or None

    def get_published_at(self, obj):
        return (obj.published_at or obj.created_at).isoformat().replace("+00:00", "Z")

    def get_read_time_minutes(self, obj):
        return obj.read_time_minutes

    def get_tags(self, obj):
        return obj.tag_list

    def get_post_url(self, obj):
        return obj.public_url


class BlogPostDetailSerializer(BlogPostListSerializer):
    image_large = serializers.SerializerMethodField()
    updated_at = serializers.DateTimeField(read_only=True)

    class Meta(BlogPostListSerializer.Meta):
        fields = BlogPostListSerializer.Meta.fields + ("content", "image_large", "updated_at")
        read_only_fields = fields

    def get_image_large(self, obj):
        return obj.image_large or None