from __future__ import annotations

from pathlib import Path

from fastapi import APIRouter, Depends, File, Form, HTTPException, Query, UploadFile
from pydantic import BaseModel
from sqlalchemy.orm import Session

from app.config import settings
from app.database import get_db
from app.models import Quote, QuoteAttachment, User
from app.services.auth_service import get_current_user, log_audit
from app.services.r2_service import (
    ALLOWED_EXTENSIONS,
    MAX_UPLOAD_BYTES,
    R2NotConfiguredError,
    build_r2_key,
    delete_object,
    presign_download_url,
    upload_bytes,
)

router = APIRouter(prefix="/api/attachments", tags=["Attachments (Cloudflare R2)"])


class AttachmentOut(BaseModel):
    id: int
    quote_id: int | None
    original_filename: str
    content_type: str
    size_bytes: int
    source_type: str
    uploaded_by: str
    created_at: str
    download_url: str | None = None


def _serialize(att: QuoteAttachment, include_url: bool = False) -> AttachmentOut:
    url = None
    if include_url and settings.r2_configured:
        try:
            url = presign_download_url(att.r2_key, att.original_filename)
        except Exception:
            url = None
    return AttachmentOut(
        id=att.id,
        quote_id=att.quote_id,
        original_filename=att.original_filename,
        content_type=att.content_type,
        size_bytes=att.size_bytes,
        source_type=att.source_type,
        uploaded_by=att.uploader.username if att.uploader else "",
        created_at=att.created_at.isoformat() if att.created_at else "",
        download_url=url,
    )


def _assert_attachment_access(att: QuoteAttachment, user: User, db: Session) -> None:
    if user.role == "admin":
        return
    if att.uploaded_by_id == user.id:
        return
    if att.quote_id is not None:
        quote = db.query(Quote).filter(Quote.id == att.quote_id).first()
        if quote and quote.created_by_id == user.id:
            return
    raise HTTPException(status_code=403, detail="Bạn không có quyền truy cập file này.")


@router.post("/upload", response_model=AttachmentOut)
async def upload_attachment(
    file: UploadFile = File(...),
    source_type: str = Form("document"),
    quote_id: int | None = Form(None),
    db: Session = Depends(get_db),
    current_user: User = Depends(get_current_user),
):
    if not settings.r2_configured:
        raise HTTPException(status_code=503, detail="Cloudflare R2 chưa được cấu hình.")

    filename = (file.filename or "file").strip()
    ext = Path(filename).suffix.lower()
    if ext not in ALLOWED_EXTENSIONS:
        raise HTTPException(
            status_code=400,
            detail=f"Định dạng file không được hỗ trợ ({ext or 'unknown'}). Chỉ nhận: {', '.join(sorted(ALLOWED_EXTENSIONS))}.",
        )

    if quote_id is not None:
        quote = db.query(Quote).filter(Quote.id == quote_id).first()
        if not quote:
            raise HTTPException(status_code=404, detail="Không tìm thấy báo giá.")
        if current_user.role != "admin" and quote.created_by_id != current_user.id:
            raise HTTPException(status_code=403, detail="Bạn không có quyền gắn file vào báo giá này.")

    data = await file.read()
    if not data:
        raise HTTPException(status_code=400, detail="File rỗng.")
    if len(data) > MAX_UPLOAD_BYTES:
        raise HTTPException(status_code=413, detail="File vượt quá giới hạn 25 MB.")

    r2_key = build_r2_key(filename, source_type)
    content_type = file.content_type or "application/octet-stream"
    try:
        upload_bytes(data, r2_key, content_type)
    except R2NotConfiguredError as exc:
        raise HTTPException(status_code=503, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=502, detail=f"Tải file lên Cloudflare R2 thất bại: {exc}") from exc

    att = QuoteAttachment(
        quote_id=quote_id,
        uploaded_by_id=current_user.id,
        original_filename=filename[:255],
        content_type=content_type[:120],
        size_bytes=len(data),
        r2_key=r2_key,
        source_type=(source_type or "document")[:40],
    )
    db.add(att)
    db.commit()
    db.refresh(att)

    log_audit(
        db,
        user=current_user,
        action="UPLOAD_ATTACHMENT",
        detail=f"Lưu file '{att.original_filename}' ({att.size_bytes} bytes) lên R2",
        quote_id=quote_id,
    )
    return _serialize(att, include_url=True)


@router.get("", response_model=list[AttachmentOut])
def list_attachments(
    quote_id: int | None = Query(None),
    limit: int = Query(50, ge=1, le=200),
    db: Session = Depends(get_db),
    current_user: User = Depends(get_current_user),
):
    q = db.query(QuoteAttachment)
    if quote_id is not None:
        q = q.filter(QuoteAttachment.quote_id == quote_id)
    if current_user.role != "admin":
        q = q.filter(QuoteAttachment.uploaded_by_id == current_user.id)
    rows = q.order_by(QuoteAttachment.created_at.desc()).limit(limit).all()
    return [_serialize(r, include_url=False) for r in rows]


@router.get("/{attachment_id}/download-url")
def get_attachment_download_url(
    attachment_id: int,
    db: Session = Depends(get_db),
    current_user: User = Depends(get_current_user),
):
    att = db.query(QuoteAttachment).filter(QuoteAttachment.id == attachment_id).first()
    if not att:
        raise HTTPException(status_code=404, detail="Không tìm thấy file.")
    _assert_attachment_access(att, current_user, db)
    if not settings.r2_configured:
        raise HTTPException(status_code=503, detail="Cloudflare R2 chưa được cấu hình.")
    url = presign_download_url(att.r2_key, att.original_filename, expires_seconds=3600)
    return {"id": att.id, "original_filename": att.original_filename, "download_url": url, "expires_in": 3600}


@router.delete("/{attachment_id}")
def remove_attachment(
    attachment_id: int,
    db: Session = Depends(get_db),
    current_user: User = Depends(get_current_user),
):
    att = db.query(QuoteAttachment).filter(QuoteAttachment.id == attachment_id).first()
    if not att:
        raise HTTPException(status_code=404, detail="Không tìm thấy file.")
    _assert_attachment_access(att, current_user, db)

    if settings.r2_configured:
        try:
            delete_object(att.r2_key)
        except Exception:
            pass

    filename = att.original_filename
    quote_id = att.quote_id
    db.delete(att)
    db.commit()

    log_audit(
        db,
        user=current_user,
        action="DELETE_ATTACHMENT",
        detail=f"Xóa file '{filename}' khỏi R2",
        quote_id=quote_id,
    )
    return {"deleted": True, "id": attachment_id}
