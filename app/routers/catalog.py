import json
from fastapi import APIRouter, Depends, File, Form, HTTPException, Query, Response, UploadFile
from sqlalchemy import or_
from sqlalchemy.orm import Session

from app.database import get_db
from app.models import PriceItem, User
from app.schemas import ExcelInspectResponse, PriceItemCreate, PriceItemOut, PriceItemUpdate
from app.services.auth_service import get_current_user, log_audit
from app.services.excel_service import (
    build_catalog_template_xlsx,
    inspect_xlsx_sheets,
    parse_catalog_xlsx,
)

router = APIRouter(prefix="/api/catalog", tags=["Catalog (Bảng kê giá)"])

DEFAULT_SAMPLE_CATALOG = [
    {
        "code": "SCH-MCCB-3P100",
        "name": "MCCB 3P 100A 25kA",
        "spec": "3P 100A 25kA",
        "brand": "Schneider",
        "category": "Thiết bị đóng cắt",
        "unit": "Cái",
        "unit_price": 1450000,
        "aliases": "cb khoi 3p 100a, aptomat khoi 100a, mccb tong 100a",
    },
    {
        "code": "SCH-MCCB-3P250",
        "name": "MCCB 3P 250A 36kA",
        "spec": "3P 250A 36kA",
        "brand": "Schneider",
        "category": "Thiết bị đóng cắt",
        "unit": "Cái",
        "unit_price": 3250000,
        "aliases": "cb khoi 250a, aptomat 3p 250a",
    },
    {
        "code": "SCH-MCB-1P16",
        "name": "MCB 1P 16A 6kA",
        "spec": "1P 16A 6kA",
        "brand": "Schneider",
        "category": "Thiết bị đóng cắt",
        "unit": "Cái",
        "unit_price": 95000,
        "aliases": "cb tep 1p 16a, at 1p 16a, cb 1p 16a",
    },
    {
        "code": "SCH-MCB-2P32",
        "name": "MCB 2P 32A 6kA",
        "spec": "2P 32A 6kA",
        "brand": "Schneider",
        "category": "Thiết bị đóng cắt",
        "unit": "Cái",
        "unit_price": 235000,
        "aliases": "cb tep 2p 32a, at 2p 32a, cb 2p 32a",
    },
    {
        "code": "SCH-MCB-3P32",
        "name": "MCB 3P 32A 6kA",
        "spec": "3P 32A 6kA",
        "brand": "Schneider",
        "category": "Thiết bị đóng cắt",
        "unit": "Cái",
        "unit_price": 365000,
        "aliases": "cb tep 3p 32a, at 3p 32a, cb 3p 32a",
    },
    {
        "code": "SCH-MCB-3P63",
        "name": "MCB 3P 63A 6kA",
        "spec": "3P 63A 6kA",
        "brand": "Schneider",
        "category": "Thiết bị đóng cắt",
        "unit": "Cái",
        "unit_price": 485000,
        "aliases": "cb 3p 63a, at 3p 63a",
    },
    {
        "code": "SCH-KDT-32A",
        "name": "Contactor 3P 32A 220V",
        "spec": "3P 32A 220V",
        "brand": "Schneider",
        "category": "Điều khiển",
        "unit": "Cái",
        "unit_price": 680000,
        "aliases": "khoi dong tu 32a, kdt 32a, cong tac to 32a",
    },
    {
        "code": "SCH-RN-2332",
        "name": "Rơ le nhiệt 23-32A",
        "spec": "23-32A",
        "brand": "Schneider",
        "category": "Điều khiển",
        "unit": "Cái",
        "unit_price": 420000,
        "aliases": "role nhiet 23-32a, relay nhiet 32a, rơ le quá tải",
    },
    {
        "code": "IDEC-DEN-220",
        "name": "Đèn báo pha LED Ø22",
        "spec": "220V Đỏ/Vàng/Xanh",
        "brand": "IDEC",
        "category": "Phụ kiện tủ điện",
        "unit": "Cái",
        "unit_price": 45000,
        "aliases": "den bao pha, den led 220v, den bao tu dien",
    },
    {
        "code": "SELEC-VM-3P",
        "name": "Đồng hồ đo Vôn/Ampe đa năng",
        "spec": "96x96mm 3 pha",
        "brand": "Selec",
        "category": "Đo lường",
        "unit": "Cái",
        "unit_price": 790000,
        "aliases": "dong ho von ampe, dong ho da nang, volt ampe",
    },
    {
        "code": "EMIC-TI-100",
        "name": "Biến dòng đo lường TI 100/5A",
        "spec": "100/5A Class 0.5",
        "brand": "EMIC",
        "category": "Đo lường",
        "unit": "Cái",
        "unit_price": 185000,
        "aliases": "bien dong ti 100/5a, ct 100/5a",
    },
    {
        "code": "VN-VT-800600",
        "name": "Vỏ tủ điện 800x600x250",
        "spec": "800x600x250 dày 1.5mm",
        "brand": "Việt Nam",
        "category": "Vỏ tủ & Phụ kiện",
        "unit": "Vỏ",
        "unit_price": 1850000,
        "aliases": "vo tu 800x600, vo tu dien son tinh dien 800x600",
    },
    {
        "code": "VN-PK-TUDIEN",
        "name": "Vật tư phụ & nhân công lắp ráp tủ",
        "spec": "Thanh cái đồng, dây đấu nối, đầu cos, máng nhựa",
        "brand": "Việt Nam",
        "category": "Vỏ tủ & Phụ kiện",
        "unit": "Bộ",
        "unit_price": 1200000,
        "aliases": "vat tu phu, nhan cong lap rap, dau noi tu dien",
    },
]


def seed_default_catalog_if_empty(db: Session) -> int:
    if db.query(PriceItem).count() > 0:
        return 0
    for row in DEFAULT_SAMPLE_CATALOG:
        db.add(PriceItem(**row))
    db.commit()
    return len(DEFAULT_SAMPLE_CATALOG)


@router.get("", response_model=list[PriceItemOut])
def list_catalog(
    q: str = Query(default="", description="Tìm theo mã, tên, thông số, hãng"),
    category: str = Query(default="", description="Lọc theo danh mục"),
    _user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
    query = db.query(PriceItem)
    if q.strip():
        pattern = f"%{q.strip()}%"
        query = query.filter(
            or_(
                PriceItem.code.ilike(pattern),
                PriceItem.name.ilike(pattern),
                PriceItem.spec.ilike(pattern),
                PriceItem.brand.ilike(pattern),
                PriceItem.aliases.ilike(pattern),
            )
        )
    if category.strip():
        query = query.filter(PriceItem.category == category.strip())
    return query.order_by(PriceItem.category.asc(), PriceItem.name.asc()).all()


@router.post("", response_model=PriceItemOut, status_code=201)
def create_catalog_item(
    payload: PriceItemCreate,
    user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
    exists = db.query(PriceItem).filter(PriceItem.code == payload.code.strip()).first()
    if exists:
        raise HTTPException(status_code=409, detail=f"Mã vật tư '{payload.code}' đã tồn tại.")

    item = PriceItem(**payload.model_dump())
    db.add(item)
    log_audit(db, user, "create_catalog", f"Thêm mã vật tư '{payload.code}' ({payload.name}) giá {payload.unit_price:,.0f}đ")
    db.commit()
    db.refresh(item)
    return item


@router.put("/{item_id}", response_model=PriceItemOut)
def update_catalog_item(
    item_id: int,
    payload: PriceItemUpdate,
    user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
    item = db.query(PriceItem).filter(PriceItem.id == item_id).first()
    if not item:
        raise HTTPException(status_code=404, detail="Không tìm thấy vật tư trong bảng giá.")

    updates = payload.model_dump(exclude_unset=True)
    if "code" in updates and updates["code"] != item.code:
        conflict = db.query(PriceItem).filter(PriceItem.code == updates["code"]).first()
        if conflict:
            raise HTTPException(status_code=409, detail=f"Mã vật tư '{updates['code']}' đã tồn tại.")

    for key, val in updates.items():
        setattr(item, key, val)

    log_audit(db, user, "update_catalog", f"Cập nhật mã vật tư '{item.code}' (đơn giá: {item.unit_price:,.0f}đ)")
    db.commit()
    db.refresh(item)
    return item


@router.delete("/{item_id}")
def delete_catalog_item(
    item_id: int,
    user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
    if user.role != "admin":
        raise HTTPException(status_code=403, detail="Chỉ tài khoản Admin tổng mới được xóa mã khỏi bảng giá chuẩn.")
    item = db.query(PriceItem).filter(PriceItem.id == item_id).first()
    if not item:
        raise HTTPException(status_code=404, detail="Không tìm thấy vật tư trong bảng giá.")
    code = item.code
    db.delete(item)
    log_audit(db, user, "delete_catalog", f"Xóa mã vật tư '{code}' khỏi kho bảng giá")
    db.commit()
    return {"deleted": True, "id": item_id}


@router.get("/template")
def download_catalog_template(_user: User = Depends(get_current_user)):
    xlsx_bytes = build_catalog_template_xlsx()
    return Response(
        content=xlsx_bytes,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="mau-bang-ke-gia-nhieu-sheet.xlsx"'},
    )


@router.post("/inspect-excel", response_model=ExcelInspectResponse)
async def inspect_excel_sheets(
    file: UploadFile = File(...),
    _user: User = Depends(get_current_user),
):
    """Kiểm tra danh sách toàn bộ sheet trong file Excel nhiều sheet trước khi import hoặc đổ dữ liệu."""
    if not file.filename or not file.filename.lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(status_code=400, detail="Vui lòng chọn file Excel định dạng .xlsx.")
    content = await file.read()
    try:
        sheets = inspect_xlsx_sheets(content)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Không đọc được file Excel: {exc}") from exc
    return ExcelInspectResponse(filename=file.filename, sheets=sheets)


@router.post("/import")
async def import_catalog_excel(
    file: UploadFile = File(...),
    sheets_json: str = Form(default=""),
    user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
    if not file.filename or not file.filename.lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(status_code=400, detail="Vui lòng tải lên file Excel định dạng .xlsx.")

    selected_sheets: list[str] | None = None
    if sheets_json.strip():
        try:
            parsed = json.loads(sheets_json)
            if isinstance(parsed, list) and parsed:
                selected_sheets = [str(s) for s in parsed]
        except Exception:
            selected_sheets = None

    content = await file.read()
    try:
        rows, processed_sheets = parse_catalog_xlsx(content, sheet_names=selected_sheets)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Không đọc được file Excel: {exc}") from exc

    if not rows:
        raise HTTPException(status_code=400, detail="Các sheet đã chọn không có dòng dữ liệu hợp lệ.")

    created = 0
    updated = 0
    for row in rows:
        existing = db.query(PriceItem).filter(PriceItem.code == row["code"]).first()
        if existing:
            for k, v in row.items():
                setattr(existing, k, v)
            updated += 1
        else:
            db.add(PriceItem(**row))
            created += 1

    log_audit(
        db,
        user,
        "import_catalog",
        f"Import Excel '{file.filename}' ({len(processed_sheets)} sheet: {', '.join(processed_sheets)}): +{created} mới, ~{updated} cập nhật",
    )
    db.commit()
    return {
        "created": created,
        "updated": updated,
        "total_processed": created + updated,
        "processed_sheets": processed_sheets,
    }
