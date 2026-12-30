import base64
import io
import json
import re
from typing import Any

import httpx
from PIL import Image

from app.config import settings

MESSAGE_SYSTEM_PROMPT = """Bạn là kỹ sư bóc tách khối lượng báo giá thiết bị điện / M&E / vật tư công nghiệp.
Hãy đọc tin nhắn yêu cầu của khách hàng và trả về JSON hợp lệ theo đúng cấu trúc:
{
  "items": [
    {
      "sheet_name": "tên hạng mục / sheet nếu khách chia nhóm (ví dụ: Tủ tổng MSB, Tủ tầng 1), nếu không chia nhóm để trống",
      "raw_text": "đoạn gốc khách nhắn",
      "name": "tên thiết bị chuẩn hóa ngắn gọn",
      "spec": "thông số kỹ thuật (ví dụ: 3P 100A 25kA, 2P 32A, 800x600x250...)",
      "brand": "hãng sản xuất nếu có (Schneider, LS, Mitsubishi, ABB...)",
      "unit": "đơn vị tính (Cái, Bộ, Mét, Cuộn... mặc định Cái)",
      "quantity": 1,
      "note": "ghi chú thêm nếu có"
    }
  ]
}
Quy tắc:
- KHÔNG tự bịa giá tiền.
- Giữ chính xác số lượng và thông số kỹ thuật khách nêu.
- Chỉ trả về JSON thuần, không bọc markdown."""

SCHEMATIC_SYSTEM_PROMPT = """Bạn là kỹ sư điện chuyên đọc sơ đồ nguyên lý (Single-Line Diagram / Schematic tủ điện / M&E) để bóc tách bảng kê khối lượng vật tư (BOQ/BOM).
Hãy quan sát thật kỹ toàn bộ sơ đồ nguyên lý được đính kèm, liệt kê đầy đủ từng loại thiết bị, gộp số lượng chính xác nếu trùng loại, và trả về JSON hợp lệ theo đúng cấu trúc:
{
  "items": [
    {
      "sheet_name": "tên tủ hoặc phân khu nếu bản vẽ có nhiều tủ/trang (nếu không để trống)",
      "raw_text": "ký hiệu hoặc nhãn đọc được trên bản vẽ",
      "name": "tên thiết bị (ví dụ: MCCB, MCB, Contactor, Rơ le nhiệt, Biến dòng TI, Đèn báo pha, Đồng hồ Vôn/Ampe, Nút nhấn...)",
      "spec": "thông số kỹ thuật đọc được cạnh ký hiệu (ví dụ: 3P 100A 25kA, 1P 16A, 32A 220V...)",
      "brand": "hãng nếu ghi trên bản vẽ",
      "unit": "Cái",
      "quantity": 1,
      "note": "vị trí/nhánh trên sơ đồ hoặc ghi chú nếu chữ mờ cần kiểm tra lại"
    }
  ]
}
Quy tắc:
- Đếm kỹ từng nhánh và tổng hợp đúng số lượng.
- Nếu thông số mờ hoặc không chắc chắn, ghi rõ vào trường "note" để kỹ sư rà lại.
- KHÔNG tự bịa đơn giá.
- Chỉ trả về JSON thuần, không bọc markdown."""

DOCUMENT_SYSTEM_PROMPT = """Bạn là chuyên gia OCR & nhập liệu Excel từ ảnh chụp giấy tờ thực tế (phiếu đặt hàng, giấy viết tay, bảng kê vật tư in sẵn, hóa đơn, phiếu xuất kho, bảng báo giá giấy).
Hãy đọc thật chính xác từng dòng bảng biểu/danh sách trên tất cả các ảnh chụp đính kèm và xuất JSON hợp lệ để đổ thẳng vào Excel:
{
  "items": [
    {
      "sheet_name": "tên nhóm / bảng / tờ giấy nếu có nhiều bảng hoặc nhiều trang khác nhau (nếu chỉ có 1 bảng để trống)",
      "raw_text": "nguyên văn dòng chữ đọc được trên giấy",
      "name": "tên hàng hóa / vật tư / thiết bị",
      "spec": "quy cách / thông số kỹ thuật nếu có",
      "brand": "hãng / xuất xứ nếu có",
      "unit": "đơn vị tính (Cái, Bộ, Mét, Cuộn... mặc định Cái)",
      "quantity": 1,
      "unit_price": null,
      "note": "ghi chú hoặc cảnh báo nếu chữ viết tay khó đọc cần kiểm tra lại"
    }
  ]
}
Quy tắc:
- Nếu trên giấy tờ CÓ ghi đơn giá từng dòng, điền đúng con số (VNĐ dạng số nguyên, không dấu chấm/phẩy) vào "unit_price". Nếu KHÔNG có đơn giá trên giấy thì để null để hệ thống tự tra kho bảng giá.
- Nếu chữ viết tay bị mờ/nhòe/nghi ngờ sai số lượng, ghi rõ vào "note" để người dùng hoặc Admin kiểm tra lại.
- KHÔNG bỏ sót dòng nào trong bảng.
- Chỉ trả về JSON thuần, không bọc markdown."""


def _extract_json_payload(text: str) -> dict[str, Any]:
    cleaned = text.strip()
    fence_match = re.search(r"```(?:json)?\s*(\{.*?\})\s*```", cleaned, flags=re.DOTALL)
    if fence_match:
        cleaned = fence_match.group(1)
    else:
        start = cleaned.find("{")
        end = cleaned.rfind("}")
        if start != -1 and end != -1 and end > start:
            cleaned = cleaned[start : end + 1]
    return json.loads(cleaned)


def _pdf_to_png_images(pdf_bytes: bytes, max_pages: int = 4) -> list[bytes]:
    import pypdfium2 as pdfium

    pdf = pdfium.PdfDocument(pdf_bytes)
    images: list[bytes] = []
    page_count = min(len(pdf), max_pages)
    for page_idx in range(page_count):
        page = pdf[page_idx]
        bitmap = page.render(scale=2.0)
        pil_image = bitmap.to_pil()
        buf = io.BytesIO()
        pil_image.save(buf, format="PNG")
        images.append(buf.getvalue())
    return images


def _normalize_image_bytes(file_bytes: bytes, content_type: str) -> tuple[list[bytes], str]:
    if content_type == "application/pdf" or file_bytes[:4] == b"%PDF":
        return _pdf_to_png_images(file_bytes, max_pages=4), "image/png"

    img = Image.open(io.BytesIO(file_bytes))
    if img.mode not in ("RGB", "RGBA"):
        img = img.convert("RGB")
    # Giới hạn chiều lớn nhất 2200px để giữ độ nét chữ mà gửi API nhanh
    max_side = 2200
    if max(img.size) > max_side:
        img.thumbnail((max_side, max_side), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return [buf.getvalue()], "image/png"


async def _call_gemini(prompt: str, images: list[tuple[bytes, str]] | None = None) -> dict[str, Any]:
    parts: list[dict[str, Any]] = [{"text": prompt}]
    if images:
        for img_bytes, mime in images:
            parts.append(
                {
                    "inline_data": {
                        "mime_type": mime,
                        "data": base64.b64encode(img_bytes).decode("ascii"),
                    }
                }
            )

    payload = {
        "contents": [{"role": "user", "parts": parts}],
        "generationConfig": {
            "temperature": 0.1,
            "responseMimeType": "application/json",
        },
    }
    headers = {
        "Content-Type": "application/json",
        "x-goog-api-key": settings.gemini_api_key.strip(),
    }

    candidate_models = [settings.gemini_model]
    if "gemini-3.5-flash-lite" not in candidate_models:
        candidate_models.append("gemini-3.5-flash-lite")

    last_exc: Exception | None = None
    async with httpx.AsyncClient(timeout=90.0) as client:
        for model_name in candidate_models:
            url = f"https://generativelanguage.googleapis.com/v1beta/models/{model_name}:generateContent"
            resp = await client.post(url, headers=headers, json=payload)
            if resp.status_code in (404, 503) and model_name != candidate_models[-1]:
                last_exc = httpx.HTTPStatusError(
                    f"Model {model_name} unavailable ({resp.status_code})",
                    request=resp.request,
                    response=resp,
                )
                continue
            resp.raise_for_status()
            data = resp.json()
            text = data["candidates"][0]["content"]["parts"][0]["text"]
            return _extract_json_payload(text)

    if last_exc:
        raise last_exc
    raise RuntimeError("Không thể gọi Gemini API.")


async def _call_openai(system_prompt: str, user_text: str, images: list[tuple[bytes, str]] | None = None) -> dict[str, Any]:
    url = "https://api.openai.com/v1/chat/completions"
    user_content: list[dict[str, Any]] = [{"type": "text", "text": user_text}]
    if images:
        for img_bytes, mime in images:
            b64 = base64.b64encode(img_bytes).decode("ascii")
            user_content.append(
                {
                    "type": "image_url",
                    "image_url": {"url": f"data:{mime};base64,{b64}", "detail": "high"},
                }
            )

    payload = {
        "model": settings.openai_model,
        "temperature": 0.1,
        "response_format": {"type": "json_object"},
        "messages": [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_content},
        ],
    }
    headers = {
        "Authorization": f"Bearer {settings.openai_api_key.strip()}",
        "Content-Type": "application/json",
    }
    async with httpx.AsyncClient(timeout=90.0) as client:
        resp = await client.post(url, headers=headers, json=payload)
        resp.raise_for_status()
        data = resp.json()

    text = data["choices"][0]["message"]["content"]
    return _extract_json_payload(text)


# ---------- Fallback local parsers ----------
KNOWN_BRANDS = ["schneider", "ls", "mitsubishi", "abb", "siemens", "chint", "hyundai", "cadivi", "idec", "omron"]
UNIT_PATTERN = r"(?:cái|cai|bộ|bo|chiếc|chiec|con|mét|met|m|cuộn|cuon|cây|cay|tủ|tu|vỏ|vo|pcs|set)"


def _fallback_parse_message(message: str, default_sheet: str) -> list[dict[str, Any]]:
    raw_lines = [line.strip() for line in message.splitlines() if line.strip()]
    current_sheet = default_sheet
    segments: list[tuple[str, str]] = []

    for line in raw_lines:
        # Nhận diện tiêu đề nhóm / sheet như "[Tủ tầng 1]" hoặc "Sheet: Tủ MSB"
        sheet_hdr = re.match(r"^(?:\[([^\]]+)\]|(?:sheet|tủ|hạng mục)\s*[:\-]\s*(.+))$", line, flags=re.IGNORECASE)
        if sheet_hdr and not re.search(r"\b\d+\s*(?:cái|bộ|con|mcb|mccb)\b", line, flags=re.IGNORECASE):
            current_sheet = (sheet_hdr.group(1) or sheet_hdr.group(2) or default_sheet).strip()
            continue

        if ":" in line and len(line.split(":", 1)[0]) < 35 and not re.search(r"\d", line.split(":", 1)[0]):
            line = line.split(":", 1)[1].strip()
        if not line:
            continue
        parts = [p.strip() for p in re.split(r"[;,\n]+", line) if p.strip()]
        for p in parts:
            segments.append((current_sheet, p))

    items: list[dict[str, Any]] = []
    for sheet_name, seg in segments:
        clean = re.sub(r"^(?:[\-\*\•\+]\s*|\d+[\.\)]\s+)", "", seg).strip()
        if len(clean) < 2:
            continue

        qty = 1.0
        unit = "Cái"
        body = clean

        m_leading = re.match(
            rf"^(\d+(?:[.,]\d+)?)\s*(?:({UNIT_PATTERN})\b)?\s+(.+)$",
            clean,
            flags=re.IGNORECASE,
        )
        m_trailing = re.search(
            rf"(?:\bx\s*|\*\s*|sl\s*[:=]?\s*|số lượng\s*[:=]?\s*)(\d+(?:[.,]\d+)?)\s*({UNIT_PATTERN})?\s*$",
            clean,
            flags=re.IGNORECASE,
        )

        if m_trailing:
            qty = float(m_trailing.group(1).replace(",", "."))
            if m_trailing.group(2):
                unit = m_trailing.group(2).capitalize()
            body = clean[: m_trailing.start()].strip(" -:,")
        elif m_leading:
            qty = float(m_leading.group(1).replace(",", "."))
            if m_leading.group(2):
                unit = m_leading.group(2).capitalize()
            body = m_leading.group(3).strip()

        brand = ""
        for b in KNOWN_BRANDS:
            if re.search(rf"\b{b}\b", body, flags=re.IGNORECASE):
                brand = b.upper() if len(b) <= 3 else b.capitalize()
                break

        spec_tokens = re.findall(r"\b\d+(?:P|A|kA|V|W|kW|mm2?|x\d+(?:x\d+)?)\b", body, flags=re.IGNORECASE)
        spec = " ".join(spec_tokens)

        items.append(
            {
                "sheet_name": sheet_name,
                "raw_text": seg,
                "name": body,
                "spec": spec,
                "brand": brand,
                "unit": unit,
                "quantity": qty,
                "note": "",
            }
        )

    return items


def _fallback_parse_schematic(filename: str, target_sheet: str) -> list[dict[str, Any]]:
    return [
        {
            "sheet_name": target_sheet,
            "raw_text": f"[{filename}] Q1 - MCCB tổng 3P 100A 25kA",
            "name": "MCCB 3P 100A 25kA",
            "spec": "3P 100A 25kA",
            "brand": "Schneider",
            "unit": "Cái",
            "quantity": 1,
            "note": "Demo (chưa gắn GEMINI_API_KEY) — nhánh tổng Q1",
        },
        {
            "sheet_name": target_sheet,
            "raw_text": f"[{filename}] CB1..CB6 - MCB 1P 16A 6kA",
            "name": "MCB 1P 16A 6kA",
            "spec": "1P 16A 6kA",
            "brand": "Schneider",
            "unit": "Cái",
            "quantity": 6,
            "note": "Demo — 6 nhánh chiếu sáng / ổ cắm",
        },
        {
            "sheet_name": target_sheet,
            "raw_text": f"[{filename}] CB7..CB9 - MCB 3P 32A 6kA",
            "name": "MCB 3P 32A 6kA",
            "spec": "3P 32A 6kA",
            "brand": "Schneider",
            "unit": "Cái",
            "quantity": 3,
            "note": "Demo — 3 nhánh động lực",
        },
        {
            "sheet_name": target_sheet,
            "raw_text": f"[{filename}] K1..K3 - Contactor 3P 32A 220V",
            "name": "Contactor 3P 32A",
            "spec": "3P 32A 220V",
            "brand": "Schneider",
            "unit": "Cái",
            "quantity": 3,
            "note": "Demo — khởi động từ điều khiển motor",
        },
        {
            "sheet_name": target_sheet,
            "raw_text": f"[{filename}] RN1..RN3 - Rơ le nhiệt 23-32A",
            "name": "Rơ le nhiệt 23-32A",
            "spec": "23-32A",
            "brand": "Schneider",
            "unit": "Cái",
            "quantity": 3,
            "note": "Demo — bảo vệ quá tải",
        },
        {
            "sheet_name": target_sheet,
            "raw_text": f"[{filename}] H1..H3 - Đèn báo pha Ø22 220V",
            "name": "Đèn báo pha LED Ø22",
            "spec": "220V Đỏ/Vàng/Xanh",
            "brand": "IDEC",
            "unit": "Cái",
            "quantity": 3,
            "note": "Demo — báo pha R-S-T",
        },
        {
            "sheet_name": target_sheet,
            "raw_text": f"[{filename}] Vỏ tủ điện sơn tĩnh điện 800x600x250",
            "name": "Vỏ tủ điện 800x600x250",
            "spec": "800x600x250 dày 1.5mm",
            "brand": "Việt Nam",
            "unit": "Vỏ",
            "quantity": 1,
            "note": "Demo — vỏ tủ phân phối",
        },
    ]


def _fallback_parse_documents(filenames: list[str], target_sheet: str) -> list[dict[str, Any]]:
    label = ", ".join(filenames[:2])
    return [
        {
            "sheet_name": target_sheet,
            "raw_text": f"[Giấy tờ: {label}] Dòng 1: MCCB 3P 250A 36kA - SL 2",
            "name": "MCCB 3P 250A 36kA",
            "spec": "3P 250A 36kA",
            "brand": "Schneider",
            "unit": "Cái",
            "quantity": 2,
            "unit_price": None,
            "note": "Demo OCR giấy tờ (gắn GEMINI_API_KEY để đọc ảnh chụp thật)",
        },
        {
            "sheet_name": target_sheet,
            "raw_text": f"[Giấy tờ: {label}] Dòng 2: MCB 3P 63A - SL 4",
            "name": "MCB 3P 63A 6kA",
            "spec": "3P 63A 6kA",
            "brand": "Schneider",
            "unit": "Cái",
            "quantity": 4,
            "unit_price": None,
            "note": "Demo OCR giấy tờ",
        },
        {
            "sheet_name": target_sheet,
            "raw_text": f"[Giấy tờ: {label}] Dòng 3: Biến dòng TI 100/5A - SL 3",
            "name": "Biến dòng đo lường TI 100/5A",
            "spec": "100/5A",
            "brand": "EMIC",
            "unit": "Cái",
            "quantity": 3,
            "unit_price": None,
            "note": "Demo OCR giấy tờ",
        },
        {
            "sheet_name": target_sheet,
            "raw_text": f"[Giấy tờ: {label}] Dòng 4: Đồng hồ Vôn/Ampe đa năng - SL 1",
            "name": "Đồng hồ đo Vôn/Ampe đa năng",
            "spec": "96x96mm 3 pha",
            "brand": "Selec",
            "unit": "Cái",
            "quantity": 1,
            "unit_price": None,
            "note": "Demo OCR giấy tờ",
        },
    ]


async def extract_items_from_message(
    message: str, target_sheet: str = "Báo giá chính"
) -> tuple[list[dict[str, Any]], str, str, str | None]:
    provider = settings.active_ai_provider
    if provider == "gemini":
        try:
            prompt = f"{MESSAGE_SYSTEM_PROMPT}\n\nSheet mặc định: {target_sheet}\nTin nhắn khách hàng:\n{message}"
            parsed = await _call_gemini(prompt)
            return parsed.get("items", []), "ai", f"gemini ({settings.gemini_model})", None
        except Exception as exc:
            return (
                _fallback_parse_message(message, target_sheet),
                "fallback",
                "local-parser",
                f"Gọi Gemini API gặp lỗi ({exc}); tạm dùng bộ phân tích cục bộ.",
            )

    if provider == "openai":
        try:
            parsed = await _call_openai(MESSAGE_SYSTEM_PROMPT, f"Tin nhắn khách hàng:\n{message}")
            return parsed.get("items", []), "ai", f"openai ({settings.openai_model})", None
        except Exception as exc:
            return (
                _fallback_parse_message(message, target_sheet),
                "fallback",
                "local-parser",
                f"Gọi OpenAI API gặp lỗi ({exc}); tạm dùng bộ phân tích cục bộ.",
            )

    return (
        _fallback_parse_message(message, target_sheet),
        "fallback",
        "local-parser",
        "Chưa gắn GEMINI_API_KEY — đang dùng bộ phân tích cục bộ để kiểm thử luồng.",
    )


async def extract_items_from_schematic(
    file_bytes: bytes,
    filename: str,
    content_type: str,
    target_sheet: str = "Sơ đồ nguyên lý",
    extra_instructions: str = "",
) -> tuple[list[dict[str, Any]], str, str, str | None]:
    provider = settings.active_ai_provider
    if not provider:
        return (
            _fallback_parse_schematic(filename, target_sheet),
            "fallback",
            "schematic-demo",
            "Chưa gắn GEMINI_API_KEY — đang hiển thị kết quả mẫu cho sơ đồ nguyên lý.",
        )

    img_list, mime = _normalize_image_bytes(file_bytes, content_type)
    images_payload = [(img, mime) for img in img_list]
    user_hint = (
        f"Tên file bản vẽ: {filename}. Sheet đích mặc định: {target_sheet}.\n"
        + (f"Lưu ý thêm từ người dùng: {extra_instructions}\n" if extra_instructions.strip() else "")
        + "Hãy bóc tách toàn bộ thiết bị trên sơ đồ nguyên lý."
    )

    if provider == "gemini":
        try:
            prompt = f"{SCHEMATIC_SYSTEM_PROMPT}\n\n{user_hint}"
            parsed = await _call_gemini(prompt, images=images_payload)
            return parsed.get("items", []), "ai", f"gemini ({settings.gemini_model})", None
        except Exception as exc:
            return (
                _fallback_parse_schematic(filename, target_sheet),
                "fallback",
                "schematic-demo",
                f"Gọi Gemini Vision API gặp lỗi ({exc}); tạm hiển thị kết quả mẫu.",
            )

    try:
        parsed = await _call_openai(SCHEMATIC_SYSTEM_PROMPT, user_hint, images=images_payload)
        return parsed.get("items", []), "ai", f"openai ({settings.openai_model})", None
    except Exception as exc:
        return (
            _fallback_parse_schematic(filename, target_sheet),
            "fallback",
            "schematic-demo",
            f"Gọi OpenAI Vision API gặp lỗi ({exc}); tạm hiển thị kết quả mẫu.",
        )


async def extract_items_from_documents(
    files: list[tuple[bytes, str, str]],
    target_sheet: str = "Giấy tờ chụp",
    extra_instructions: str = "",
) -> tuple[list[dict[str, Any]], str, str, str | None]:
    """Đọc 1 hoặc nhiều ảnh chụp giấy tờ / phiếu viết tay / PDF bằng Gemini Vision để nhập vào Excel."""
    filenames = [f[1] for f in files]
    provider = settings.active_ai_provider
    if not provider:
        return (
            _fallback_parse_documents(filenames, target_sheet),
            "fallback",
            "document-demo",
            "Chưa gắn GEMINI_API_KEY — đang hiển thị dữ liệu mẫu cho ảnh chụp giấy tờ.",
        )

    images_payload: list[tuple[bytes, str]] = []
    for f_bytes, _fname, ctype in files:
        imgs, mime = _normalize_image_bytes(f_bytes, ctype)
        for img in imgs:
            images_payload.append((img, mime))

    user_hint = (
        f"Danh sách ảnh giấy tờ đính kèm: {', '.join(filenames)}. Sheet đích mặc định: {target_sheet}.\n"
        + (f"Yêu cầu bổ sung: {extra_instructions}\n" if extra_instructions.strip() else "")
        + "Hãy đọc chính xác từng dòng hàng hóa/vật tư, số lượng, đơn giá (nếu có trên giấy) để nhập vào Excel."
    )

    if provider == "gemini":
        try:
            prompt = f"{DOCUMENT_SYSTEM_PROMPT}\n\n{user_hint}"
            parsed = await _call_gemini(prompt, images=images_payload)
            return parsed.get("items", []), "ai", f"gemini ({settings.gemini_model})", None
        except Exception as exc:
            return (
                _fallback_parse_documents(filenames, target_sheet),
                "fallback",
                "document-demo",
                f"Gọi Gemini OCR gặp lỗi ({exc}); tạm hiển thị kết quả mẫu.",
            )

    try:
        parsed = await _call_openai(DOCUMENT_SYSTEM_PROMPT, user_hint, images=images_payload)
        return parsed.get("items", []), "ai", f"openai ({settings.openai_model})", None
    except Exception as exc:
        return (
            _fallback_parse_documents(filenames, target_sheet),
            "fallback",
            "document-demo",
            f"Gọi OpenAI OCR gặp lỗi ({exc}); tạm hiển thị kết quả mẫu.",
        )
