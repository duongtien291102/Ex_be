import math
import re
from dataclasses import dataclass
from typing import Any

from sqlalchemy.orm import Session

from app.models import PricingConfig
from app.services.matcher_service import normalize_text


def _roundup_hundred(val: float) -> int:
    """Tương đương Excel ROUNDUP(x, -2)."""
    return int(math.ceil(val / 100.0) * 100)


def _round_hundred(val: float) -> int:
    """Tương đương Excel ROUND(x, -2)."""
    return int(round(val, -2))


def _roundup_ten_thousand(val: float) -> int:
    """Tương đương Excel ROUNDUP(x, -4) trong sheet Tính vỏ tủ (V6.0)."""
    return int(math.ceil(val / 10000.0) * 10000)


def get_or_create_pricing_config(db: Session) -> PricingConfig:
    cfg = db.query(PricingConfig).first()
    if not cfg:
        cfg = PricingConfig()
        db.add(cfg)
        db.commit()
        db.refresh(cfg)
    return cfg


# ---------- Công thức chuẩn xác 100% theo Bao_gia_v6.0_-_2021_(1).xlsm ----------

def calc_mc_straight(
    w: float,
    h: float,
    t: float,
    l: float = 2500.0,
    has_cover: bool = True,
    price_per_kg: float = 23000.0,
    density: float = 7.85,
) -> dict[str, float]:
    t2 = 10.0 if w < 100 else 12.0
    t3 = float(round(h - t * 2))
    t4 = float(round(w - t * 2))
    p_body = t2 + t3 + t4 + t3 + t2
    wt_body = (l / 1000.0) * (p_body / 1000.0) * t * density
    price_body = _roundup_hundred(wt_body * price_per_kg)

    wt_cover = 0.0
    price_cover = 0
    if has_cover:
        n1 = 12.0 if w < 600 else 15.0
        n2 = w + 2.0
        p_cover = n1 + n2 + n1
        wt_cover = (l / 1000.0) * (p_cover / 1000.0) * t * density
        price_cover = _roundup_hundred(wt_cover * price_per_kg)

    total_set = price_body + price_cover
    length_m = l / 1000.0
    return {
        "unit_price_per_m": round(total_set / length_m, 0),
        "unit_price_per_set": float(total_set),
        "weight_per_m": round((wt_body + wt_cover) / length_m, 3),
        "weight_per_set": round(wt_body + wt_cover, 3),
    }


def calc_mc_fitting(
    fitting_type: str,  # L | T | X | UD
    w: float,
    h: float,
    t: float,
    has_cover: bool = True,
    price_per_kg: float = 30000.0,
    density: float = 7.85,
) -> dict[str, float]:
    t2 = 10.0 if w < 100 else 12.0
    t3 = float(round(h - t * 2))
    t4 = float(round(w - t * 2))
    n1 = 12.0 if w < 600 else 15.0
    n2 = w + 2.0

    o32 = 106.0 if w < 400 else 141.0
    o33 = 85.0
    o34 = 160.0 if w < 400 else 185.0
    o35 = 160.0 if w < 400 else 185.0
    o36 = 276.0 if w < 400 else 311.0
    o37 = 441.0 if w < 400 else 476.0
    o38 = 0.022787 if w < 400 else 0.029224
    o39 = 0.019084 if w < 400 else 0.025027
    o40 = 0.022787 if w < 400 else 0.029225

    wall_w = t2 + t3
    short_l = o33 + o32 + o33
    wt_short_1 = (wall_w / 1000.0) * (short_l / 1000.0) * density * t
    ft = fitting_type.upper()

    if ft == "L":
        bot_a = ((w + o34) / 1000.0) * ((w + o34) / 1000.0) - o38
        long_a = (wall_w / 1000.0) * ((w + o34 + w + o34) / 1000.0)
        body_wt = (bot_a + long_a) * density * t + wt_short_1
        cov_a = ((n1 + w + o34) / 1000.0) * ((n1 + w + o34) / 1000.0) - o39
        cov_wt = cov_a * density * t if has_cover else 0.0
    elif ft == "T":
        bot_a = ((w + o34 * 2) / 1000.0) * ((w + o34) / 1000.0) - o38 * 2
        long_a = (wall_w / 1000.0) * ((w + o34 * 2) / 1000.0)
        body_wt = (bot_a + long_a) * density * t + wt_short_1 * 2
        cov_a = ((w + o34 * 2) / 1000.0) * ((w + o34 + n1) / 1000.0) - o39 * 2
        cov_wt = cov_a * density * t if has_cover else 0.0
    elif ft == "X":
        bot_a = ((w + o34 * 2) / 1000.0) * ((w + o34 * 2) / 1000.0) - o38 * 4
        body_wt = bot_a * density * t + wt_short_1 * 4
        cov_a = ((w + o34 * 2) / 1000.0) * ((w + o34 * 2) / 1000.0) - o39 * 4
        cov_wt = cov_a * density * t if has_cover else 0.0
    else:  # UD (Co lên / Co xuống)
        bot_a = (t4 / 1000.0) * (o36 / 1000.0)
        side_w = t3 + t2 + o35
        side_a = (side_w / 1000.0) * (side_w / 1000.0) - o40
        body_wt = (bot_a + side_a * 2) * density * t
        cov_a = ((n1 + n2 + n1) / 1000.0) * (o37 / 1000.0)
        cov_wt = cov_a * density * t if has_cover else 0.0

    price = _round_hundred(body_wt * price_per_kg) + (_round_hundred(cov_wt * price_per_kg) if has_cover else 0)
    return {"unit_price": float(price), "weight_kg": round(body_wt + cov_wt, 3)}


def calc_tc_straight(
    w: float,
    h: float,
    t: float,
    l: float = 2500.0,
    has_cover: bool = False,
    price_per_kg: float = 22000.0,
    cover_price_per_kg: float = 22000.0,
    density: float = 7.85,
) -> dict[str, float]:
    rung_count = 8 if w <= 300 else 9
    t2 = 15.0 if w < 600 else 20.0
    t3 = float(round(h - t * 2))
    p_side = t2 + t3 + t2
    wt_side = (l / 1000.0) * (p_side / 1000.0) * 2 * t * density
    p_side_vnd = _roundup_hundred(wt_side * price_per_kg)

    h1 = 10.0 if w >= 800 else 0.0
    h2 = 15.0 if w < 600 else 20.0
    h3 = 55.0 if w >= 800 else 50.0
    p_rung = h1 + h2 + h3 + h2 + h1
    rung_len = max(w - t * 2 - 2, 10.0)
    wt_rung = (rung_len / 1000.0) * (p_rung / 1000.0) * rung_count * t * density
    p_rung_vnd = _roundup_hundred(wt_rung * price_per_kg)

    wt_cover = 0.0
    p_cover_vnd = 0
    if has_cover:
        n1 = 12.0 if w < 600 else 15.0
        n2 = w + 2.0
        p_cov = n1 + n2 + n1
        wt_cover = (l / 1000.0) * (p_cov / 1000.0) * t * density
        p_cover_vnd = _roundup_hundred(wt_cover * cover_price_per_kg)

    total_set = p_side_vnd + p_rung_vnd + p_cover_vnd
    length_m = l / 1000.0
    return {
        "unit_price_per_m": round(total_set / length_m, 0),
        "unit_price_per_set": float(total_set),
        "weight_per_m": round((wt_side + wt_rung + wt_cover) / length_m, 3),
        "weight_per_set": round(wt_side + wt_rung + wt_cover, 3),
    }


def calc_tc_fitting(
    fitting_type: str,  # L | T | X | UD
    w: float,
    h: float,
    t: float,
    has_cover: bool = False,
    price_per_kg: float = 35000.0,
    density: float = 7.85,
) -> dict[str, float]:
    t2 = 15.0 if w < 600 else 20.0
    t3 = float(round(h - t * 2))
    wall_w = t2 + t3 + t2
    h1 = 10.0 if w >= 800 else 0.0
    h2 = 15.0 if w < 600 else 20.0
    h3 = 55.0 if w >= 800 else 50.0
    rung_w = h1 + h2 + h3 + h2 + h1

    o3 = 106.0 if w < 400 else 141.0
    o4 = 130.0
    o5 = 205.0 if w < 400 else 230.0
    o6 = 190.0 if w < 400 else 215.0
    o7 = 528.0 if w < 400 else 563.0
    o8 = 0.034593 if w < 400 else 0.042821
    n1 = 12.0 if w < 600 else 15.0
    n2 = w + 2.0

    wt_short_1 = (wall_w / 1000.0) * ((o4 + o3 + o4) / 1000.0) * density * t
    wt_rung_1 = (rung_w / 1000.0) * (w / 1000.0) * density * t
    ft = fitting_type.upper()

    if ft == "L":
        long_wt = (wall_w / 1000.0) * ((w + o5 + w + o5) / 1000.0) * density * t
        rungs = (w - 100.0) / 120.0 + 3.0
        body_wt = long_wt + wt_short_1 + wt_rung_1 * rungs
        cov_wt = (((w + o5 + n1) / 1000.0) * ((w + o5 + n1) / 1000.0) - o8) * density * t if has_cover else 0.0
    elif ft == "T":
        long_wt = (wall_w / 1000.0) * ((w + o5 * 2) / 1000.0) * density * t
        rungs = (w - 100.0) / 120.0 + 3.0
        body_wt = long_wt + wt_short_1 * 2 + wt_rung_1 * rungs
        cov_wt = (((w + o5 * 2) / 1000.0) * ((w + o5 + n1) / 1000.0) - o8 * 2) * density * t if has_cover else 0.0
    elif ft == "X":
        rungs = (w - 100.0) / 110.0 + 6.0
        body_wt = wt_short_1 * 4 + wt_rung_1 * rungs
        cov_wt = (((w + o5 * 2) / 1000.0) * ((w + o5 * 2) / 1000.0) - o8 * 4) * density * t if has_cover else 0.0
    else:  # UD
        side_w = wall_w + o6
        side_wt = (((side_w / 1000.0) * (side_w / 1000.0) - o8) * 2) * density * t
        rungs = 2.0 if w < 400 else 3.0
        body_wt = side_wt + wt_rung_1 * rungs
        cov_wt = (((n1 + n2 + n1) / 1000.0) * (o7 / 1000.0)) * density * t if has_cover else 0.0

    price = _round_hundred(body_wt * price_per_kg) + (_round_hundred(cov_wt * price_per_kg) if has_cover else 0)
    return {"unit_price": float(price), "weight_kg": round(body_wt + cov_wt, 3)}


def calc_enclosure_vt(
    h: float,
    w: float,
    d: float,
    t: float = 1.5,
    two_doors: bool = False,
    outdoor: bool = False,
    has_panel: bool = True,
    price_per_kg: float = 45000.0,
    density: float = 7.85,
) -> dict[str, float]:
    """Ước tính khối lượng và đơn giá vỏ tủ điện theo quy chuẩn tôn gấp v6.0."""
    # Diện tích 6 mặt vỏ tủ + mép gấp (~12%)
    body_area_m2 = (2 * (h * d) + 2 * (w * d) + (h * w) * 2) / 1_000_000.0 * 1.12
    inner_door_m2 = ((h - 60) * (w - 60)) / 1_000_000.0 * 1.08 if two_doors else 0.0
    panel_m2 = ((h - 80) * (w - 80)) / 1_000_000.0 * 1.06 if has_panel else 0.0
    roof_m2 = ((w + 60) * (d + 80)) / 1_000_000.0 * 1.15 if outdoor else 0.0

    total_wt = (body_area_m2 + inner_door_m2 + panel_m2 + roof_m2) * t * density
    price = _roundup_ten_thousand(total_wt * price_per_kg)
    return {"unit_price": float(price), "weight_kg": round(total_wt, 2)}


# ---------- Bảng giá Bulong / Ecu / Long đen / Thanh ren từ sheet OC ----------
OC_FASTENER_CATALOG = [
    {"code": "OC-BL-M6x15", "name": "Bulong M6x15 mạ kẽm", "spec": "M6x15", "brand": "Việt Nam", "category": "Bulong - Ốc vít (OC)", "unit": "Cái", "unit_price": 150, "aliases": "bulong m6, bu long m6x15, oc m6"},
    {"code": "OC-BL-M6x20", "name": "Bulong M6x20 mạ kẽm", "spec": "M6x20", "brand": "Việt Nam", "category": "Bulong - Ốc vít (OC)", "unit": "Cái", "unit_price": 165, "aliases": "bulong m6x20"},
    {"code": "OC-BL-M8x15", "name": "Bulong M8x15 mạ kẽm", "spec": "M8x15", "brand": "Việt Nam", "category": "Bulong - Ốc vít (OC)", "unit": "Cái", "unit_price": 275, "aliases": "bulong m8, bu long m8x15"},
    {"code": "OC-BL-M8x20", "name": "Bulong M8x20 mạ kẽm", "spec": "M8x20", "brand": "Việt Nam", "category": "Bulong - Ốc vít (OC)", "unit": "Cái", "unit_price": 300, "aliases": "bulong m8x20"},
    {"code": "OC-BL-M10x25", "name": "Bulong cổ vuông M10x25", "spec": "M10x25", "brand": "Việt Nam", "category": "Bulong - Ốc vít (OC)", "unit": "Cái", "unit_price": 800, "aliases": "bulong co vuong 10x25"},
    {"code": "OC-ECU-M6", "name": "Ecu - Đai ốc M6 mạ kẽm", "spec": "M6", "brand": "Việt Nam", "category": "Bulong - Ốc vít (OC)", "unit": "Cái", "unit_price": 60, "aliases": "ecu m6, dai oc m6"},
    {"code": "OC-ECU-M8", "name": "Ecu - Đai ốc M8 mạ kẽm", "spec": "M8", "brand": "Việt Nam", "category": "Bulong - Ốc vít (OC)", "unit": "Cái", "unit_price": 125, "aliases": "ecu m8, dai oc m8"},
    {"code": "OC-ECU-M10", "name": "Ecu - Đai ốc M10 mạ kẽm", "spec": "M10", "brand": "Việt Nam", "category": "Bulong - Ốc vít (OC)", "unit": "Cái", "unit_price": 260, "aliases": "ecu m10, dai oc m10"},
    {"code": "OC-BO-M6", "name": "Ecu + bulong M6 mạ kẽm", "spec": "Bộ M6", "brand": "Việt Nam", "category": "Bulong - Ốc vít (OC)", "unit": "Bộ", "unit_price": 700, "aliases": "ecu + bulong, ecu bulong m6, bo oc m6"},
    {"code": "OC-LD-M6", "name": "Long đen phẳng M6 mạ kẽm", "spec": "M6", "brand": "Việt Nam", "category": "Bulong - Ốc vít (OC)", "unit": "Cái", "unit_price": 50, "aliases": "long den m6"},
    {"code": "OC-LD-M8", "name": "Long đen phẳng M8 mạ kẽm", "spec": "M8", "brand": "Việt Nam", "category": "Bulong - Ốc vít (OC)", "unit": "Cái", "unit_price": 80, "aliases": "long den m8"},
    {"code": "OC-LD-M10", "name": "Long đen phẳng M10 mạ kẽm", "spec": "M10", "brand": "Việt Nam", "category": "Bulong - Ốc vít (OC)", "unit": "Cái", "unit_price": 100, "aliases": "long den m10"},
    {"code": "OC-TR-M8-1M", "name": "Thanh ren mạ M8 (1m)", "spec": "M8 x 1m", "brand": "Việt Nam", "category": "Bulong - Ốc vít (OC)", "unit": "Cây", "unit_price": 5250, "aliases": "thanh ren m8, ty ren m8"},
    {"code": "OC-TR-M10-1M", "name": "Thanh ren mạ M10 (1m)", "spec": "M10 x 1m", "brand": "Việt Nam", "category": "Bulong - Ốc vít (OC)", "unit": "Cây", "unit_price": 7900, "aliases": "thanh ren m10, ty ren m10"},
    {"code": "PK-NOI-H100", "name": "Thanh nối máng H100", "spec": "H100", "brand": "Cơ điện Tuấn Anh", "category": "Phụ kiện thang máng", "unit": "Cái", "unit_price": 10000, "aliases": "noi h100, thanh noi mang, noi mang 100x100"},
    {"code": "PK-NOI-H100-BO", "name": "Thanh nối máng + 6 Ecu + bulong M6", "spec": "Nối cho máng H100", "brand": "Cơ điện Tuấn Anh", "category": "Phụ kiện thang máng", "unit": "Cái", "unit_price": 14200, "aliases": "thanh noi mang + 6 ecu + bulong m6, thanh noi mang kem bulong"},
]


# ---------- Bộ nhận diện thông số & tự tính giá v6.0 cho từng dòng bóc tách ----------

@dataclass
class V6PriceResult:
    code: str
    unit_price: float
    note: str
    recommended_unit: str | None = None
    vat_rate: float | None = None


def _default_thickness(w: float, h: float) -> float:
    s = w + h
    if s <= 150:
        return 1.0
    if s <= 300:
        return 1.2
    if s <= 600:
        return 1.5
    return 2.0


def _detect_surface_multiplier(norm: str, cfg: PricingConfig) -> tuple[float, str]:
    if "inox" in norm or "sus304" in norm or "sus 304" in norm:
        return cfg.inox_multiplier, "Inox"
    if "nhung nong" in norm or "ma kem nhung" in norm or "hdg" in norm:
        return cfg.hot_dip_galv_multiplier, "Mạ kẽm nhúng nóng"
    return 1.0, "Sơn tĩnh điện"


def _parse_dimensions(norm: str) -> tuple[float | None, float | None, float | None, float | None]:
    """Trích xuất W, H, D (nếu là vỏ tủ) và độ dày t (mm) từ chuỗi mô tả thiết bị."""
    t_val: float | None = None

    # Tìm độ dày rõ ràng: "day 1.5mm", "t=1.2", "dày 1mm", "1.5ly"
    m_thick = re.search(r"(?:day|do day|ton|t\s*=)\s*(\d+(?:[.,]\d+)?)\s*(?:mm|ly|li)?", norm)
    if m_thick:
        cand = float(m_thick.group(1).replace(",", "."))
        if 0.5 <= cand <= 5.0:
            t_val = cand

    # 3 kích thước: 200x100x1.5 hoặc 800x600x250
    m3 = re.search(r"(\d+(?:[.,]\d+)?)\s*[x\*]\s*(\d+(?:[.,]\d+)?)\s*[x\*]\s*(\d+(?:[.,]\d+)?)", norm)
    if m3:
        a = float(m3.group(1).replace(",", "."))
        b = float(m3.group(2).replace(",", "."))
        c = float(m3.group(3).replace(",", "."))
        if c <= 5.0:
            return a, b, None, (t_val or c)
        return a, b, c, t_val

    # 2 kích thước: 100x100
    m2 = re.search(r"(\d+(?:[.,]\d+)?)\s*[x\*]\s*(\d+(?:[.,]\d+)?)", norm)
    if m2:
        a = float(m2.group(1).replace(",", "."))
        b = float(m2.group(2).replace(",", "."))
        return a, b, None, t_val

    return None, None, None, t_val


def _detect_fitting_type(norm: str) -> str | None:
    if any(k in norm for k in ("co len", "co xuong", "len xuong", "cut len", "cut xuong")):
        return "UD"
    if any(k in norm for k in ("nga tu", "chu thap", "giao 4", "thap mang", "thap thang")):
        return "X"
    if any(k in norm for k in ("nga ba", "te mang", "te thang", "chu t", "te kt")) or re.search(r"\bte\b", norm):
        return "T"
    if any(k in norm for k in ("co ngang", "cut ngang", "cut goc", "co 90", "cut 90", "co l", "cut l")):
        return "L"
    return None


def resolve_v6_pricing_for_raw_items(
    raw_items: list[dict[str, Any]],
    cfg: PricingConfig,
) -> dict[int, V6PriceResult]:
    """
    Phân tích toàn bộ danh sách dòng vừa bóc tách để tính đơn giá tự động theo Bao_gia_v6.0.
    Tự động kế thừa độ dày (t), trạng thái có nắp (has_cover) và bề mặt từ dòng máng/thang thẳng cùng kích thước
    trong cùng đơn hàng (ví dụ: dòng 1 ghi '100x100 dày 1mm kèm nắp', các dòng co/tê phía dưới tự kế thừa).
    """
    context_by_size: dict[tuple[str, float, float], dict[str, Any]] = {}
    parsed_meta: list[dict[str, Any]] = []

    # Pass 1: Thu thập ngữ cảnh từ các dòng máng/thang thẳng
    for idx, raw in enumerate(raw_items):
        text = " ".join(str(raw.get(k) or "") for k in ("name", "spec", "raw_text", "note"))
        norm = normalize_text(text)
        w, h, d, t = _parse_dimensions(norm)
        fitting = _detect_fitting_type(norm)
        surf_mult, surf_label = _detect_surface_multiplier(norm, cfg)

        has_cover: bool | None = None
        if any(k in norm for k in ("khong nap", "ko nap", "k nap")):
            has_cover = False
        elif any(k in norm for k in ("co nap", "kem nap", "gom nap", "bao gom nap")):
            has_cover = True

        # Bỏ qua thanh nối / bulong / ecu (để khớp kho bảng giá OC)
        is_fastener_or_splice = any(
            k in norm for k in ("thanh noi", "noi mang", "noi h", "ecu", "bulong", "bu long", "long den", "thanh ren", "ty ren")
        )

        kind: str | None = None
        if not is_fastener_or_splice:
            if "vo tu" in norm or "tu dien" in norm:
                kind = "VT"
            elif "thang cap" in norm or "thang kt" in norm or ("thang" in norm and w and h):
                kind = "TC"
            elif "mang cap" in norm or "mang kt" in norm or ("mang" in norm and w and h):
                kind = "MC"

        if kind in ("MC", "TC") and fitting is None and w and h:
            context_by_size[(kind, w, h)] = {
                "t": t,
                "has_cover": has_cover,
                "surf_mult": surf_mult,
                "surf_label": surf_label,
            }

        parsed_meta.append(
            {
                "idx": idx,
                "norm": norm,
                "kind": kind,
                "fitting": fitting,
                "w": w,
                "h": h,
                "d": d,
                "t": t,
                "has_cover": has_cover,
                "surf_mult": surf_mult,
                "surf_label": surf_label,
                "unit": str(raw.get("unit") or "").strip().lower(),
            }
        )

    # Pass 2: Tính giá chi tiết từng dòng
    results: dict[int, V6PriceResult] = {}
    for meta in parsed_meta:
        idx = meta["idx"]
        norm = meta["norm"]
        kind = meta["kind"]
        w, h, d = meta["w"], meta["h"], meta["d"]

        # Nhận diện combo Thanh nối + 6 Ecu + bulong M6 (như dòng 5 photo-3.jpg) hoặc bộ Ecu + bulong (VAT 8%)
        has_splice = any(k in norm for k in ("thanh noi", "noi mang", "noi thang", "noi h"))
        has_bolt = any(k in norm for k in ("ecu", "bulong", "bu long", "bulon"))
        if has_splice and has_bolt:
            m_bolt_cnt = re.search(r"(\d+)\s*(?:ecu|bulon|bu\s*long)", norm)
            bolt_cnt = int(m_bolt_cnt.group(1)) if m_bolt_cnt else 6
            combo_price = 10000.0 + bolt_cnt * 700.0
            results[idx] = V6PriceResult(
                code="PK-NOI-H100-BO",
                unit_price=combo_price,
                note=f"Combo Thanh nối (10,000đ) + {bolt_cnt} bộ Ecu+bulong M6 ({bolt_cnt}×700đ)",
                recommended_unit="Cái",
                vat_rate=10.0,
            )
            continue
        if has_bolt and not has_splice and ("ecu" in norm and ("bulon" in norm or "bu long" in norm)):
            results[idx] = V6PriceResult(
                code="OC-BO-M6",
                unit_price=700.0,
                note="Bảng giá OC (v6.0): Bộ Ecu + bulong M6 mạ kẽm (VAT 8%)",
                recommended_unit="Bộ",
                vat_rate=8.0,
            )
            continue

        if not kind or not w or not h:
            continue

        ctx = context_by_size.get((kind, w, h), {})
        t = meta["t"] or ctx.get("t") or _default_thickness(w, h)
        surf_mult = meta["surf_mult"] if meta["surf_mult"] != 1.0 else ctx.get("surf_mult", 1.0)
        surf_label = meta["surf_label"] if meta["surf_mult"] != 1.0 else ctx.get("surf_label", "Sơn tĩnh điện")

        if kind == "MC":
            has_cover = meta["has_cover"] if meta["has_cover"] is not None else ctx.get("has_cover", True)
            cover_txt = "có nắp" if has_cover else "không nắp"
            if meta["fitting"]:
                ft = meta["fitting"]
                rate = cfg.mc_fitting_per_kg * surf_mult
                res = calc_mc_fitting(ft, w, h, t, has_cover=has_cover, price_per_kg=rate, density=cfg.steel_density)
                results[idx] = V6PriceResult(
                    code=f"MC-{ft}-{int(w)}x{int(h)}x{t:g}",
                    unit_price=res["unit_price"],
                    note=f"Công thức v6.0: Phụ kiện máng ({ft}) {int(w)}×{int(h)}×{t:g}mm {cover_txt} ({surf_label}, {res['weight_kg']}kg @ {rate:,.0f}đ/kg)",
                    recommended_unit="Cái",
                    vat_rate=10.0,
                )
            else:
                rate = cfg.mc_per_kg * surf_mult
                res = calc_mc_straight(
                    w, h, t, l=cfg.default_length_mm, has_cover=has_cover, price_per_kg=rate, density=cfg.steel_density
                )
                is_per_set = meta["unit"] in ("cây", "cay", "bộ", "bo")
                unit_price = res["unit_price_per_set"] if is_per_set else res["unit_price_per_m"]
                results[idx] = V6PriceResult(
                    code=f"MC-{int(w)}x{int(h)}x{t:g}",
                    unit_price=unit_price,
                    note=f"Công thức v6.0: Máng cáp {int(w)}×{int(h)}×{t:g}mm {cover_txt} ({surf_label}, {res['weight_per_m']}kg/m @ {rate:,.0f}đ/kg)",
                    recommended_unit="Cây" if is_per_set else "m",
                    vat_rate=10.0,
                )

        elif kind == "TC":
            has_cover = meta["has_cover"] if meta["has_cover"] is not None else ctx.get("has_cover", False)
            cover_txt = "có nắp" if has_cover else "không nắp"
            if meta["fitting"]:
                ft = meta["fitting"]
                rate = cfg.tc_fitting_per_kg * surf_mult
                res = calc_tc_fitting(ft, w, h, t, has_cover=has_cover, price_per_kg=rate, density=cfg.steel_density)
                results[idx] = V6PriceResult(
                    code=f"TC-{ft}-{int(w)}x{int(h)}x{t:g}",
                    unit_price=res["unit_price"],
                    note=f"Công thức v6.0: Phụ kiện thang ({ft}) {int(w)}×{int(h)}×{t:g}mm {cover_txt} ({surf_label}, {res['weight_kg']}kg @ {rate:,.0f}đ/kg)",
                    recommended_unit="Cái",
                    vat_rate=10.0,
                )
            else:
                rate = cfg.tc_per_kg * surf_mult
                cov_rate = cfg.tc_cover_per_kg * surf_mult
                res = calc_tc_straight(
                    w,
                    h,
                    t,
                    l=cfg.default_length_mm,
                    has_cover=has_cover,
                    price_per_kg=rate,
                    cover_price_per_kg=cov_rate,
                    density=cfg.steel_density,
                )
                is_per_set = meta["unit"] in ("cây", "cay", "bộ", "bo")
                unit_price = res["unit_price_per_set"] if is_per_set else res["unit_price_per_m"]
                results[idx] = V6PriceResult(
                    code=f"TC-{int(w)}x{int(h)}x{t:g}",
                    unit_price=unit_price,
                    note=f"Công thức v6.0: Thang cáp {int(w)}×{int(h)}×{t:g}mm {cover_txt} ({surf_label}, {res['weight_per_m']}kg/m @ {rate:,.0f}đ/kg)",
                    recommended_unit="Cây" if is_per_set else "m",
                    vat_rate=10.0,
                )

        elif kind == "VT" and d:
            rate = cfg.vt_per_kg * surf_mult
            two_doors = "2 lop" in meta["norm"] or "2 canh" in meta["norm"]
            outdoor = "ngoai troi" in meta["norm"]
            res = calc_enclosure_vt(
                h=w,
                w=h,
                d=d,
                t=t,
                two_doors=two_doors,
                outdoor=outdoor,
                price_per_kg=rate,
                density=cfg.steel_density,
            )
            results[idx] = V6PriceResult(
                code=f"VT-{int(w)}x{int(h)}x{int(d)}x{t:g}",
                unit_price=res["unit_price"],
                note=f"Công thức v6.0: Vỏ tủ {int(w)}×{int(h)}×{int(d)}×{t:g}mm ({surf_label}, ~{res['weight_kg']}kg @ {rate:,.0f}đ/kg)",
                recommended_unit="Vỏ",
                vat_rate=10.0,
            )

    return results


def generate_auto_accessories(items: list[Any], default_length_m: float = 2.5) -> list[Any]:
    """
    Tự động sinh dòng phụ kiện Thanh nối (=SL/2.5*2, VAT 10%) và Ecu + bulong M6 (=SL_nối*6, VAT 8%)
    theo đúng quy chuẩn mẫu báo giá Cơ điện Tuấn Anh cho các sheet có máng/thang thẳng nhưng chưa có thanh nối.
    """
    from app.schemas import DraftQuoteItem

    parsed_items = [it if isinstance(it, DraftQuoteItem) else DraftQuoteItem.model_validate(it) for it in items]
    sheets_with_splice: set[str] = set()
    for it in parsed_items:
        norm = normalize_text(f"{it.name} {it.spec}")
        if any(k in norm for k in ("thanh noi", "noi h", "noi mang", "noi thang")):
            sheets_with_splice.add(it.sheet_name)

    output: list[DraftQuoteItem] = []
    splice_by_sheet_h: dict[tuple[str, int], int] = {}

    for it in parsed_items:
        output.append(it)
        if it.sheet_name in sheets_with_splice:
            continue
        norm = normalize_text(f"{it.name} {it.spec} {it.item_code}")
        is_tray_or_ladder = any(k in norm for k in ("mang cap", "thang cap", "mc ", "tc "))
        is_fitting = _detect_fitting_type(norm) is not None
        if is_tray_or_ladder and not is_fitting:
            _w, h, _d, _t = _parse_dimensions(norm)
            h_int = int(h) if h else 100
            unit_norm = normalize_text(it.unit)
            meters = it.quantity * default_length_m if unit_norm in ("cay", "bo") else it.quantity
            splice_qty = max(int(math.ceil(meters / default_length_m) * 2), 2)
            key = (it.sheet_name, h_int)
            splice_by_sheet_h[key] = splice_by_sheet_h.get(key, 0) + splice_qty

    for (sheet_name, h_int), total_splices in splice_by_sheet_h.items():
        bolts_qty = total_splices * 6
        output.append(
            DraftQuoteItem(
                sheet_name=sheet_name,
                price_item_id=None,
                item_code=f"PK-NOI-H{h_int}",
                raw_text="Tự sinh theo mét dài thang/máng",
                name=f"Nối H{h_int}",
                spec=f"H{h_int}",
                brand="Cơ điện Tuấn Anh",
                unit="Cái",
                quantity=float(total_splices),
                unit_price=10000.0,
                vat_rate=10.0,
                line_total=float(total_splices * 10000),
                match_status="exact",
                match_score=100.0,
                note="Tự tính: =SL_máng / 2.5 × 2",
            )
        )
        output.append(
            DraftQuoteItem(
                sheet_name=sheet_name,
                price_item_id=None,
                item_code="OC-BO-M6",
                raw_text="Tự sinh theo số lượng thanh nối",
                name="Ecu + bulong",
                spec="M6 mạ kẽm",
                brand="Việt Nam",
                unit="Bộ",
                quantity=float(bolts_qty),
                unit_price=700.0,
                vat_rate=8.0,
                line_total=float(bolts_qty * 700),
                match_status="exact",
                match_score=100.0,
                note="Tự tính: =SL_nối × 6 (Thuế GTGT 8%)",
            )
        )

    return output
