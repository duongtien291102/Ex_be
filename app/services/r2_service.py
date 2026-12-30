from __future__ import annotations

import re
import uuid
from datetime import datetime, timezone
from functools import lru_cache

import boto3
from botocore.client import Config

from app.config import settings

MAX_UPLOAD_BYTES = 25 * 1024 * 1024  # 25 MB safety limit
ALLOWED_EXTENSIONS = {
    ".png",
    ".jpg",
    ".jpeg",
    ".webp",
    ".pdf",
    ".xlsx",
    ".xls",
    ".csv",
}


class R2NotConfiguredError(RuntimeError):
    pass


def _sanitize_filename(name: str) -> str:
    base = (name or "file").strip().replace("\\", "/").split("/")[-1]
    base = re.sub(r"[^a-zA-Z0-9._-]+", "_", base).strip("._")
    return base[:120] or "file"


def build_r2_key(original_filename: str, source_type: str = "document") -> str:
    safe_type = re.sub(r"[^a-z0-9_-]", "", (source_type or "document").lower()) or "document"
    now = datetime.now(timezone.utc)
    safe_name = _sanitize_filename(original_filename)
    return f"{safe_type}/{now.year}/{now.month:02d}/{uuid.uuid4().hex}_{safe_name}"


@lru_cache(maxsize=1)
def _get_client():
    if not settings.r2_configured:
        raise R2NotConfiguredError("Cloudflare R2 chưa được cấu hình.")
    return boto3.client(
        "s3",
        endpoint_url=settings.resolved_r2_endpoint,
        aws_access_key_id=settings.r2_access_key_id.strip(),
        aws_secret_access_key=settings.r2_secret_access_key.strip(),
        region_name="auto",
        config=Config(signature_version="s3v4"),
    )


def upload_bytes(data: bytes, r2_key: str, content_type: str = "application/octet-stream") -> None:
    client = _get_client()
    client.put_object(
        Bucket=settings.r2_bucket_name.strip(),
        Key=r2_key,
        Body=data,
        ContentType=content_type or "application/octet-stream",
    )


def presign_download_url(r2_key: str, original_filename: str, expires_seconds: int = 3600) -> str:
    client = _get_client()
    safe_name = _sanitize_filename(original_filename)
    return client.generate_presigned_url(
        ClientMethod="get_object",
        Params={
            "Bucket": settings.r2_bucket_name.strip(),
            "Key": r2_key,
            "ResponseContentDisposition": f'inline; filename="{safe_name}"',
        },
        ExpiresIn=expires_seconds,
    )


def delete_object(r2_key: str) -> None:
    client = _get_client()
    client.delete_object(Bucket=settings.r2_bucket_name.strip(), Key=r2_key)
