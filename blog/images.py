import logging

import cloudinary
import cloudinary.uploader
from django.conf import settings

logger = logging.getLogger(__name__)


class ImageUploadError(Exception):
    pass


def upload_post_image(file):
    """Uploads an image to Cloudinary (folder <CLOUDINARY_FOLDER_ROOT>/blog). Returns (secure_url, public_id)."""
    if not cloudinary.config().cloud_name:
        raise ImageUploadError("Cloudinary is not configured. Set CLOUDINARY_URL in the environment.")
    result = cloudinary.uploader.upload(
        file,
        folder=f"{settings.CLOUDINARY_FOLDER_ROOT}/blog",
        resource_type="image",
        unique_filename=True,
        overwrite=False,
        tags=["blog"],
        timeout=settings.CLOUDINARY_UPLOAD_TIMEOUT,
    )
    return result["secure_url"], result["public_id"]


def delete_image(public_id):
    """Best effort: a failed delete never breaks the request."""
    if not public_id:
        return
    try:
        cloudinary.uploader.destroy(public_id, resource_type="image", invalidate=True)
    except Exception:
        logger.warning("Could not delete Cloudinary image %s", public_id, exc_info=True)