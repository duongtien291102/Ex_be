import re
import unicodedata
from rapidfuzz import fuzz

from app.models import PriceItem
from app.schemas import DraftQuoteItem, MatchSuggestion


def normalize_text(text: str) -> str:
    """Chuẩn hóa tiếng Việt không dấu và ký tự kỹ thuật để so khớp thiết bị chính xác."""
    if not text:
        return ""
    value = text.replace("đ", "d").replace("Đ", "D")
    value = unicodedata.normalize("NFD", value)
    value = "".join(ch for ch in value if unicodedata.category(ch) != "Mn")
    value = value.lower()
    value = re.sub(r"[^a-z0-9]+", " ", value)
    return re.sub(r"\s+", " ", value).strip()


def _extract_spec_tokens(norm_text: str) -> set[str]:
    """Trích xuất các thông số kỹ thuật quan trọng như 3p, 100a, 25ka, 220v, 800x600."""
    return set(re.findall(r"\b\d+(?:p|a|ka|v|w|kw|mm|x\d+(?:x\d+)?)\b", norm_text))


def _score_candidate(query_norm: str, query_specs: set[str], item: PriceItem) -> float:
    combined = " ".join(filter(None, [item.code, item.name, item.spec, item.brand, item.aliases]))
    cand_norm = normalize_text(combined)
    if not query_norm or not cand_norm:
        return 0.0

    code_norm = normalize_text(item.code)
    if code_norm and code_norm in query_norm.split():
        return 98.0

    token_set = fuzz.token_set_ratio(query_norm, cand_norm)
    token_sort = fuzz.token_sort_ratio(query_norm, cand_norm)
    partial = fuzz.partial_ratio(query_norm, cand_norm)
    base_score = 0.5 * token_set + 0.3 * token_sort + 0.2 * partial

    cand_specs = _extract_spec_tokens(cand_norm)
    if query_specs and cand_specs:
        matched_specs = query_specs.intersection(cand_specs)
        mismatched_specs = query_specs - cand_specs
        if matched_specs:
            base_score = min(100.0, base_score + 6.0 * len(matched_specs))
        if mismatched_specs:
            base_score = max(0.0, base_score - 12.0 * len(mismatched_specs))

    return round(base_score, 1)


def match_extracted_items(
    raw_items: list[dict],
    catalog: list[PriceItem],
    default_sheet: str = "Báo giá chính",
    pricing_config: object | None = None,
) -> list[DraftQuoteItem]:
    """Khớp danh sách thiết bị với Kho giá và tự động tính đơn giá bằng công thức Bao_gia_v6.0 (Máng/Thang/Phụ kiện/Vỏ tủ)."""
    from app.services.v6_pricing_service import resolve_v6_pricing_for_raw_items

    v6_map = resolve_v6_pricing_for_raw_items(raw_items, pricing_config) if pricing_config is not None else {}
    results: list[DraftQuoteItem] = []

    for idx, raw in enumerate(raw_items):
        sheet_name = str(raw.get("sheet_name") or default_sheet).strip() or default_sheet
        raw_name = str(raw.get("name") or "").strip()
        raw_spec = str(raw.get("spec") or "").strip()
        raw_brand = str(raw.get("brand") or "").strip()
        raw_unit = str(raw.get("unit") or "Cái").strip() or "Cái"
        raw_text = str(raw.get("raw_text") or f"{raw_name} {raw_spec}".strip()).strip()
        note = str(raw.get("note") or "").strip()

        try:
            qty = float(raw.get("quantity") or 1)
            if qty <= 0:
                qty = 1.0
        except (TypeError, ValueError):
            qty = 1.0

        explicit_price: float | None = None
        if raw.get("unit_price") not in (None, "", 0, "0"):
            try:
                val = float(str(raw["unit_price"]).replace(",", "").replace(".", "").strip())
                if val > 0:
                    explicit_price = val
            except (TypeError, ValueError):
                explicit_price = None

        query_str = " ".join(filter(None, [raw_name, raw_spec, raw_brand]))
        query_norm = normalize_text(query_str)
        query_specs = _extract_spec_tokens(query_norm)

        scored: list[tuple[float, PriceItem]] = []
        for item in catalog:
            score = _score_candidate(query_norm, query_specs, item)
            if score >= 38.0:
                scored.append((score, item))

        scored.sort(key=lambda pair: pair[0], reverse=True)
        top_matches = scored[:3]

        suggestions = [
            MatchSuggestion(
                price_item_id=item.id,
                code=item.code,
                name=item.name,
                spec=item.spec,
                brand=item.brand,
                unit=item.unit,
                unit_price=item.unit_price,
                score=score,
            )
            for score, item in top_matches
        ]

        # Nếu sản phẩm thuộc diện tính công thức Bao_gia_v6.0 (Máng/Thang/Phụ kiện/Vỏ tủ/Combo nối+ốc) và không có mã khớp tuyệt đối >= 97 trong kho
        v6_hit = v6_map.get(idx)
        if v6_hit and explicit_price is None and (not top_matches or top_matches[0][0] < 97.0):
            results.append(
                DraftQuoteItem(
                    sheet_name=sheet_name,
                    price_item_id=None,
                    item_code=v6_hit.code,
                    raw_text=raw_text,
                    name=raw_name or raw_text,
                    spec=raw_spec,
                    brand=raw_brand or "Cơ điện Tuấn Anh",
                    unit=raw_unit or v6_hit.recommended_unit or "Cái",
                    quantity=qty,
                    unit_price=v6_hit.unit_price,
                    vat_rate=v6_hit.vat_rate,
                    line_total=round(qty * v6_hit.unit_price, 2),
                    match_status="exact",
                    match_score=96.0,
                    note=f"{note} | {v6_hit.note}".strip(" |") if note else v6_hit.note,
                    suggestions=suggestions,
                )
            )
            continue

        if top_matches and top_matches[0][0] >= 78.0:
            best_score, best = top_matches[0]
            price_to_use = explicit_price if explicit_price is not None else best.unit_price
            inferred_vat = 8.0 if best.code.startswith("OC-") else None
            results.append(
                DraftQuoteItem(
                    sheet_name=sheet_name,
                    price_item_id=best.id,
                    item_code=best.code,
                    raw_text=raw_text,
                    name=best.name,
                    spec=best.spec or raw_spec,
                    brand=best.brand or raw_brand,
                    unit=best.unit or raw_unit,
                    quantity=qty,
                    unit_price=price_to_use,
                    vat_rate=inferred_vat,
                    line_total=round(qty * price_to_use, 2),
                    match_status="exact",
                    match_score=best_score,
                    note=note,
                    suggestions=suggestions,
                )
            )
        elif top_matches and top_matches[0][0] >= 52.0:
            best_score, best = top_matches[0]
            price_to_use = explicit_price if explicit_price is not None else best.unit_price
            results.append(
                DraftQuoteItem(
                    sheet_name=sheet_name,
                    price_item_id=best.id,
                    item_code=best.code,
                    raw_text=raw_text,
                    name=best.name,
                    spec=best.spec or raw_spec,
                    brand=best.brand or raw_brand,
                    unit=best.unit or raw_unit,
                    quantity=qty,
                    unit_price=price_to_use,
                    line_total=round(qty * price_to_use, 2),
                    match_status="suggested",
                    match_score=best_score,
                    note=note or "Cần kiểm tra lại mã gợi ý",
                    suggestions=suggestions,
                )
            )
        else:
            best_score = top_matches[0][0] if top_matches else 0.0
            price_to_use = explicit_price if explicit_price is not None else 0.0
            results.append(
                DraftQuoteItem(
                    sheet_name=sheet_name,
                    price_item_id=None,
                    item_code="",
                    raw_text=raw_text,
                    name=raw_name or raw_text or "Thiết bị chưa rõ tên",
                    spec=raw_spec,
                    brand=raw_brand,
                    unit=raw_unit,
                    quantity=qty,
                    unit_price=price_to_use,
                    line_total=round(qty * price_to_use, 2),
                    match_status="suggested" if explicit_price is not None else "unmatched",
                    match_score=best_score,
                    note=note
                    or (
                        "Đọc đơn giá trực tiếp từ giấy tờ — chưa có trong kho"
                        if explicit_price is not None
                        else "Chưa có trong bảng giá — vui lòng nhập đơn giá"
                    ),
                    suggestions=suggestions,
                )
            )

    return results
