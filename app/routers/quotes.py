import json
from collections import OrderedDict
from datetime import datetime, timezone

from fastapi import APIRouter, Depends, File, Form, HTTPException, Response, UploadFile
from sqlalchemy.orm import Session

from app.database import get_db
from app.models import PriceItem, Quote, QuoteItem, User
from app.schemas import (
    DraftQuoteItem,
    MessageParseRequest,
    ParseResponse,
    QuoteCreateRequest,
    QuoteItemOut,
    QuoteListItemOut,
    QuoteOut,
    QuoteReviewRequest,
    QuoteUpdateRequest,
    RecalculateRequest,
    RecalculateResponse,
)
from app.services.ai_service import (
    extract_items_from_documents,
    extract_items_from_message,
    extract_items_from_schematic,
)
from app.services.auth_service import get_current_user, log_audit, require_admin
from app.services.excel_service import export_quote_to_xlsx, fill_existing_workbook_xlsx
from app.services.matcher_service import match_extracted_items
from app.services.pricing_service import calculate_quote
from app.services.v6_pricing_service import generate_auto_accessories, get_or_create_pricing_config

router = APIRouter(prefix="/api/quotes", tags=["Quotes (Báo giá AI)"])


def _generate_quote_code(db: Session) -> str:
    prefix = f"BG-{datetime.now().strftime('%Y%m%d')}"
    count_today = db.query(Quote).filter(Quote.quote_code.like(f"{prefix}%")).count()
    return f"{prefix}-{count_today + 1:03d}"


def _ordered_sheet_names(items: list[DraftQuoteItem] | list[QuoteItem]) -> list[str]:
    ordered: OrderedDict[str, None] = OrderedDict()
    for it in items:
        s = (getattr(it, "sheet_name", None) or "Báo giá chính").strip() or "Báo giá chính"
        ordered[s] = None
    return list(ordered.keys()) or ["Báo giá chính"]


def _serialize_quote_out(quote: Quote) -> QuoteOut:
    return QuoteOut(
        id=quote.id,
        quote_code=quote.quote_code,
        title=quote.title,
        customer_name=quote.customer_name,
        customer_contact=quote.customer_contact,
        source_type=quote.source_type,
        raw_input=quote.raw_input,
        notes=quote.notes,
        discount_percent=quote.discount_percent,
        vat_percent=quote.vat_percent,
        subtotal=quote.subtotal,
        discount_amount=quote.discount_amount,
        vat_amount=quote.vat_amount,
        total_amount=quote.total_amount,
        review_status=quote.review_status,
        review_note=quote.review_note,
        created_by_name=quote.creator.full_name or quote.creator.username if quote.creator else "",
        updated_by_name=quote.updater.full_name or quote.updater.username if quote.updater else "",
        reviewed_by_name=quote.reviewer.full_name or quote.reviewer.username if quote.reviewer else "",
        reviewed_at=quote.reviewed_at,
        created_at=quote.created_at,
        updated_at=quote.updated_at,
        sheets=_ordered_sheet_names(quote.items),
        items=[QuoteItemOut.model_validate(it) for it in quote.items],
    )


def _assert_quote_access(quote: Quote, user: User) -> None:
    if user.role == "admin":
        return
    if quote.created_by_id != user.id:
        raise HTTPException(status_code=403, detail="Bạn chỉ được xem hoặc sửa bảng báo giá do mình tạo.")


@router.post("/parse-message", response_model=ParseResponse)
async def parse_message_quote(
    payload: MessageParseRequest,
    _user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
    """Luồng 1: Dán tin nhắn / danh sách số lượng từ khách -> Gemini bóc tách -> Khớp bảng giá -> Tính tiền."""
    raw_items, mode, provider, warning = await extract_items_from_message(
        payload.message, target_sheet=payload.target_sheet
    )
    catalog = db.query(PriceItem).all()
    pricing_cfg = get_or_create_pricing_config(db)
    matched = match_extracted_items(raw_items, catalog, default_sheet=payload.target_sheet, pricing_config=pricing_cfg)
    priced_items, summary = calculate_quote(
        matched,
        discount_percent=payload.discount_percent,
        vat_percent=payload.vat_percent,
    )
    return ParseResponse(
        mode=mode,  # type: ignore[arg-type]
        provider=provider,
        warning=warning,
        detected_sheets=_ordered_sheet_names(priced_items),
        items=priced_items,
        summary=summary,
    )


@router.post("/parse-schematic", response_model=ParseResponse)
async def parse_schematic_quote(
    file: UploadFile = File(...),
    target_sheet: str = Form(default="Sơ đồ nguyên lý"),
    extra_instructions: str = Form(default=""),
    discount_percent: float = Form(default=0.0),
    vat_percent: float = Form(default=10.0),
    _user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
    """Luồng 2: Tải lên sơ đồ nguyên lý (ảnh/PDF) -> Gemini Vision bóc tách thiết bị -> Khớp bảng giá sẵn."""
    if not file.filename:
        raise HTTPException(status_code=400, detail="Không tìm thấy tên file tải lên.")

    allowed_ext = (".png", ".jpg", ".jpeg", ".webp", ".pdf")
    if not file.filename.lower().endswith(allowed_ext):
        raise HTTPException(
            status_code=400,
            detail="Hiện hỗ trợ file sơ đồ nguyên lý dạng PNG, JPG, WEBP hoặc PDF.",
        )

    file_bytes = await file.read()
    if not file_bytes:
        raise HTTPException(status_code=400, detail="File tải lên bị rỗng.")

    raw_items, mode, provider, warning = await extract_items_from_schematic(
        file_bytes=file_bytes,
        filename=file.filename,
        content_type=file.content_type or "",
        target_sheet=target_sheet,
        extra_instructions=extra_instructions,
    )
    catalog = db.query(PriceItem).all()
    pricing_cfg = get_or_create_pricing_config(db)
    matched = match_extracted_items(raw_items, catalog, default_sheet=target_sheet, pricing_config=pricing_cfg)
    priced_items, summary = calculate_quote(
        matched,
        discount_percent=discount_percent,
        vat_percent=vat_percent,
    )
    return ParseResponse(
        mode=mode,  # type: ignore[arg-type]
        provider=provider,
        warning=warning,
        detected_sheets=_ordered_sheet_names(priced_items),
        items=priced_items,
        summary=summary,
    )


@router.post("/parse-document", response_model=ParseResponse)
async def parse_document_photos(
    files: list[UploadFile] = File(...),
    target_sheet: str = Form(default="Giấy tờ chụp"),
    extra_instructions: str = Form(default=""),
    discount_percent: float = Form(default=0.0),
    vat_percent: float = Form(default=10.0),
    _user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
    """Luồng 3: Chụp ảnh giấy tờ ngoài / phiếu viết tay / bảng kê giấy (1 hoặc nhiều ảnh) -> Gemini OCR -> Nhập vào Excel."""
    if not files:
        raise HTTPException(status_code=400, detail="Vui lòng chụp hoặc chọn ít nhất 1 ảnh giấy tờ.")

    allowed_ext = (".png", ".jpg", ".jpeg", ".webp", ".pdf", ".heic")
    file_payloads: list[tuple[bytes, str, str]] = []
    for f in files:
        fname = f.filename or "document.jpg"
        if not fname.lower().endswith(allowed_ext):
            raise HTTPException(status_code=400, detail=f"Định dạng file '{fname}' không được hỗ trợ.")
        content = await f.read()
        if content:
            file_payloads.append((content, fname, f.content_type or ""))

    if not file_payloads:
        raise HTTPException(status_code=400, detail="Các ảnh tải lên đều bị rỗng.")

    raw_items, mode, provider, warning = await extract_items_from_documents(
        files=file_payloads,
        target_sheet=target_sheet,
        extra_instructions=extra_instructions,
    )
    catalog = db.query(PriceItem).all()
    pricing_cfg = get_or_create_pricing_config(db)
    matched = match_extracted_items(raw_items, catalog, default_sheet=target_sheet, pricing_config=pricing_cfg)
    priced_items, summary = calculate_quote(
        matched,
        discount_percent=discount_percent,
        vat_percent=vat_percent,
    )
    return ParseResponse(
        mode=mode,  # type: ignore[arg-type]
        provider=provider,
        warning=warning,
        detected_sheets=_ordered_sheet_names(priced_items),
        items=priced_items,
        summary=summary,
    )


@router.post("/recalculate", response_model=RecalculateResponse)
def recalculate_draft(
    payload: RecalculateRequest,
    _user: User = Depends(get_current_user),
):
    items, summary = calculate_quote(
        payload.items,
        discount_percent=payload.discount_percent,
        vat_percent=payload.vat_percent,
    )
    return RecalculateResponse(items=items, summary=summary)


@router.post("/auto-accessories", response_model=RecalculateResponse)
def auto_accessories_endpoint(
    payload: RecalculateRequest,
    _user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
    """Tự động thêm dòng Nối (=SL/2.5*2, VAT 10%) và Ecu + bulong M6 (=SL_nối*6, VAT 8%) cho các dòng thang/máng cáp."""
    cfg = get_or_create_pricing_config(db)
    length_m = max((cfg.default_length_mm or 2500.0) / 1000.0, 0.5)
    with_acc = generate_auto_accessories(payload.items, default_length_m=length_m)
    items, summary = calculate_quote(
        with_acc,
        discount_percent=payload.discount_percent,
        vat_percent=payload.vat_percent,
    )
    return RecalculateResponse(items=items, summary=summary)


@router.post("/export-draft")
def export_draft_excel(
    payload: QuoteCreateRequest,
    _user: User = Depends(get_current_user),
):
    """Xuất file Excel báo giá (tự động hỗ trợ nhiều sheet + sheet TongHop khi >= 2 sheet)."""
    priced_items, summary = calculate_quote(
        payload.items,
        discount_percent=payload.discount_percent,
        vat_percent=payload.vat_percent,
    )
    quote_code = f"BG-NHAP-{datetime.now().strftime('%Y%m%d-%H%M')}"
    xlsx_bytes = export_quote_to_xlsx(
        quote_code=quote_code,
        title=payload.title,
        customer_name=payload.customer_name,
        customer_contact=payload.customer_contact,
        notes=payload.notes,
        items=priced_items,
        summary=summary,
    )
    return Response(
        content=xlsx_bytes,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{quote_code}.xlsx"'},
    )


@router.post("/fill-workbook")
async def fill_existing_excel_workbook(
    template_file: UploadFile = File(...),
    target_sheet: str = Form(default="NhapLieuAI"),
    write_mode: str = Form(default="new_sheet"),  # new_sheet | append_sheet
    quote_payload_json: str = Form(...),
    _user: User = Depends(get_current_user),
):
    """Đổ trực tiếp dữ liệu đã bóc tách vào file Excel nhiều sheet có sẵn của khách mà giữ nguyên các sheet khác."""
    if not template_file.filename or not template_file.filename.lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(status_code=400, detail="Vui lòng chọn file Excel đích định dạng .xlsx.")

    template_bytes = await template_file.read()
    try:
        payload = QuoteCreateRequest.model_validate(json.loads(quote_payload_json))
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Dữ liệu báo giá không hợp lệ: {exc}") from exc

    priced_items, _summary = calculate_quote(
        payload.items,
        discount_percent=payload.discount_percent,
        vat_percent=payload.vat_percent,
    )
    quote_code = f"BG-{datetime.now().strftime('%Y%m%d-%H%M')}"
    try:
        out_bytes = fill_existing_workbook_xlsx(
            template_bytes=template_bytes,
            target_sheet=target_sheet,
            write_mode=write_mode,
            quote_code=quote_code,
            title=payload.title,
            customer_name=payload.customer_name,
            customer_contact=payload.customer_contact,
            notes=payload.notes,
            items=priced_items,
            discount_percent=payload.discount_percent,
            vat_percent=payload.vat_percent,
        )
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Không thể ghi vào file Excel mẫu: {exc}") from exc

    base_name = template_file.filename.rsplit(".", 1)[0]
    return Response(
        content=out_bytes,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{base_name}-da-dien.xlsx"'},
    )


@router.post("", response_model=QuoteOut, status_code=201)
def save_quote(
    payload: QuoteCreateRequest,
    user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
    priced_items, summary = calculate_quote(
        payload.items,
        discount_percent=payload.discount_percent,
        vat_percent=payload.vat_percent,
    )
    quote = Quote(
        quote_code=_generate_quote_code(db),
        title=payload.title.strip() or "Bảng báo giá thiết bị",
        customer_name=payload.customer_name.strip(),
        customer_contact=payload.customer_contact.strip(),
        source_type=payload.source_type,
        raw_input=payload.raw_input,
        notes=payload.notes.strip(),
        discount_percent=summary.discount_percent,
        vat_percent=summary.vat_percent,
        subtotal=summary.subtotal,
        discount_amount=summary.discount_amount,
        vat_amount=summary.vat_amount,
        total_amount=summary.total_amount,
        created_by_id=user.id,
        updated_by_id=user.id,
        review_status="draft",
    )
    for idx, item in enumerate(priced_items, start=1):
        quote.items.append(
            QuoteItem(
                line_order=idx,
                sheet_name=(item.sheet_name or "Báo giá chính").strip() or "Báo giá chính",
                price_item_id=item.price_item_id,
                item_code=item.item_code,
                raw_text=item.raw_text,
                name=item.name,
                spec=item.spec,
                brand=item.brand,
                unit=item.unit,
                quantity=item.quantity,
                unit_price=item.unit_price,
                vat_rate=item.vat_rate if item.vat_rate is not None else summary.vat_percent,
                line_total=item.line_total,
                match_status=item.match_status,
                match_score=item.match_score,
                note=item.note,
            )
        )

    db.add(quote)
    db.flush()
    log_audit(
        db,
        user,
        "create_quote",
        f"Tạo báo giá {quote.quote_code} ({len(priced_items)} dòng, tổng {quote.total_amount:,.0f}đ)",
        quote_id=quote.id,
    )
    db.commit()
    db.refresh(quote)
    return _serialize_quote_out(quote)


@router.put("/{quote_id}", response_model=QuoteOut)
def update_quote(
    quote_id: int,
    payload: QuoteUpdateRequest,
    user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
    """Cập nhật báo giá đã lưu. Admin tổng có toàn quyền sửa mọi báo giá (kể cả khi đã duyệt hoặc nhập sai)."""
    quote = db.query(Quote).filter(Quote.id == quote_id).first()
    if not quote:
        raise HTTPException(status_code=404, detail="Không tìm thấy bảng báo giá.")

    _assert_quote_access(quote, user)
    if user.role != "admin" and quote.review_status == "approved":
        raise HTTPException(
            status_code=403,
            detail="Báo giá này đã được Admin tổng khóa duyệt. Liên hệ Admin tổng nếu cần sửa lại.",
        )

    priced_items, summary = calculate_quote(
        payload.items,
        discount_percent=payload.discount_percent,
        vat_percent=payload.vat_percent,
    )
    old_total = quote.total_amount

    quote.title = payload.title.strip() or quote.title
    quote.customer_name = payload.customer_name.strip()
    quote.customer_contact = payload.customer_contact.strip()
    quote.source_type = payload.source_type
    quote.raw_input = payload.raw_input
    quote.notes = payload.notes.strip()
    quote.discount_percent = summary.discount_percent
    quote.vat_percent = summary.vat_percent
    quote.subtotal = summary.subtotal
    quote.discount_amount = summary.discount_amount
    quote.vat_amount = summary.vat_amount
    quote.total_amount = summary.total_amount
    quote.updated_by_id = user.id

    if user.role == "admin":
        if payload.review_status is not None:
            quote.review_status = payload.review_status
            quote.reviewed_by_id = user.id
            quote.reviewed_at = datetime.now(timezone.utc)
        if payload.review_note is not None:
            quote.review_note = payload.review_note.strip()
    elif quote.review_status == "needs_fix":
        # Nhân viên đã sửa lại sau khi Admin yêu cầu sửa -> chuyển về chờ kiểm tra
        quote.review_status = "draft"

    quote.items.clear()
    db.flush()
    for idx, item in enumerate(priced_items, start=1):
        quote.items.append(
            QuoteItem(
                line_order=idx,
                sheet_name=(item.sheet_name or "Báo giá chính").strip() or "Báo giá chính",
                price_item_id=item.price_item_id,
                item_code=item.item_code,
                raw_text=item.raw_text,
                name=item.name,
                spec=item.spec,
                brand=item.brand,
                unit=item.unit,
                quantity=item.quantity,
                unit_price=item.unit_price,
                vat_rate=item.vat_rate if item.vat_rate is not None else summary.vat_percent,
                line_total=item.line_total,
                match_status=item.match_status,
                match_score=item.match_score,
                note=item.note,
            )
        )

    action_name = "admin_override" if (user.role == "admin" and quote.created_by_id != user.id) else "update_quote"
    log_audit(
        db,
        user,
        action_name,
        f"Sửa báo giá {quote.quote_code}: tổng tiền {old_total:,.0f}đ → {quote.total_amount:,.0f}đ ({len(priced_items)} dòng)",
        quote_id=quote.id,
    )
    db.commit()
    db.refresh(quote)
    return _serialize_quote_out(quote)


@router.patch("/{quote_id}/review", response_model=QuoteOut)
def review_quote_as_admin(
    quote_id: int,
    payload: QuoteReviewRequest,
    admin: User = Depends(require_admin),
    db: Session = Depends(get_db),
):
    """Admin tổng kiểm soát, phê duyệt hoặc trả lại yêu cầu sửa báo giá."""
    quote = db.query(Quote).filter(Quote.id == quote_id).first()
    if not quote:
        raise HTTPException(status_code=404, detail="Không tìm thấy bảng báo giá.")

    quote.review_status = payload.review_status
    quote.review_note = payload.review_note.strip()
    quote.reviewed_by_id = admin.id
    quote.reviewed_at = datetime.now(timezone.utc)
    log_audit(
        db,
        admin,
        "review_quote",
        f"Kiểm duyệt {quote.quote_code} → trạng thái '{payload.review_status}'"
        + (f" (ghi chú: {quote.review_note})" if quote.review_note else ""),
        quote_id=quote.id,
    )
    db.commit()
    db.refresh(quote)
    return _serialize_quote_out(quote)


@router.get("", response_model=list[QuoteListItemOut])
def list_quotes(
    user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
    query = db.query(Quote)
    if user.role != "admin":
        query = query.filter(Quote.created_by_id == user.id)
    quotes = query.order_by(Quote.updated_at.desc()).all()
    return [
        QuoteListItemOut(
            id=q.id,
            quote_code=q.quote_code,
            title=q.title,
            customer_name=q.customer_name,
            source_type=q.source_type,
            review_status=q.review_status,
            review_note=q.review_note,
            created_by_name=q.creator.full_name or q.creator.username if q.creator else "",
            sheet_count=len(_ordered_sheet_names(q.items)),
            total_amount=q.total_amount,
            item_count=len(q.items),
            created_at=q.created_at,
            updated_at=q.updated_at,
        )
        for q in quotes
    ]


@router.get("/{quote_id}", response_model=QuoteOut)
def get_quote_detail(
    quote_id: int,
    user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
    quote = db.query(Quote).filter(Quote.id == quote_id).first()
    if not quote:
        raise HTTPException(status_code=404, detail="Không tìm thấy bảng báo giá.")
    _assert_quote_access(quote, user)
    return _serialize_quote_out(quote)


@router.delete("/{quote_id}")
def delete_quote(
    quote_id: int,
    user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
    quote = db.query(Quote).filter(Quote.id == quote_id).first()
    if not quote:
        raise HTTPException(status_code=404, detail="Không tìm thấy bảng báo giá.")
    _assert_quote_access(quote, user)
    if user.role != "admin" and quote.review_status == "approved":
        raise HTTPException(status_code=403, detail="Không thể xóa báo giá đã được Admin tổng khóa duyệt.")
    code = quote.quote_code
    db.delete(quote)
    log_audit(db, user, "delete_quote", f"Xóa bảng báo giá {code}")
    db.commit()
    return {"deleted": True, "id": quote_id}


@router.get("/{quote_id}/export")
def export_saved_quote(
    quote_id: int,
    user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
    quote = db.query(Quote).filter(Quote.id == quote_id).first()
    if not quote:
        raise HTTPException(status_code=404, detail="Không tìm thấy bảng báo giá.")
    _assert_quote_access(quote, user)

    draft_items = [
        DraftQuoteItem(
            sheet_name=item.sheet_name or "Báo giá chính",
            price_item_id=item.price_item_id,
            item_code=item.item_code,
            raw_text=item.raw_text,
            name=item.name,
            spec=item.spec,
            brand=item.brand,
            unit=item.unit,
            quantity=item.quantity,
            unit_price=item.unit_price,
            vat_rate=item.vat_rate,
            line_total=item.line_total,
            match_status=item.match_status if item.match_status in ("exact", "suggested", "unmatched") else "unmatched",
            match_score=item.match_score,
            note=item.note,
        )
        for item in quote.items
    ]
    priced_items, summary = calculate_quote(
        draft_items,
        discount_percent=quote.discount_percent,
        vat_percent=quote.vat_percent,
    )
    xlsx_bytes = export_quote_to_xlsx(
        quote_code=quote.quote_code,
        title=quote.title,
        customer_name=quote.customer_name,
        customer_contact=quote.customer_contact,
        notes=quote.notes,
        items=priced_items,
        summary=summary,
    )
    return Response(
        content=xlsx_bytes,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{quote.quote_code}.xlsx"'},
    )
