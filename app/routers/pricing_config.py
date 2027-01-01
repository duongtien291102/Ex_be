from typing import Literal
from fastapi import APIRouter, Depends
from pydantic import BaseModel, ConfigDict, Field
from sqlalchemy.orm import Session

from app.database import get_db
from app.models import PriceItem, User
from app.services.auth_service import get_current_user, log_audit, require_admin
from app.services.v6_pricing_service import (
    OC_FASTENER_CATALOG,
    calc_enclosure_vt,
    calc_mc_fitting,
    calc_mc_straight,
    calc_tc_fitting,
    calc_tc_straight,
    get_or_create_pricing_config,
)

router = APIRouter(prefix="/api/pricing-config", tags=["Bao_gia_v6.0 Engine"])


class PricingConfigOut(BaseModel):
    mc_per_kg: float
    mc_fitting_per_kg: float
    tc_per_kg: float
    tc_cover_per_kg: float
    tc_fitting_per_kg: float
    vt_per_kg: float
    hot_dip_galv_multiplier: float
    inox_multiplier: float
    default_length_mm: float
    steel_density: float
    sender_contact_name: str
    sender_phone: str

    model_config = ConfigDict(from_attributes=True)


class PricingConfigUpdate(BaseModel):
    mc_per_kg: float | None = Field(default=None, gt=0)
    mc_fitting_per_kg: float | None = Field(default=None, gt=0)
    tc_per_kg: float | None = Field(default=None, gt=0)
    tc_cover_per_kg: float | None = Field(default=None, gt=0)
    tc_fitting_per_kg: float | None = Field(default=None, gt=0)
    vt_per_kg: float | None = Field(default=None, gt=0)
    hot_dip_galv_multiplier: float | None = Field(default=None, gt=0)
    inox_multiplier: float | None = Field(default=None, gt=0)
    default_length_mm: float | None = Field(default=None, gt=0)
    sender_contact_name: str | None = None
    sender_phone: str | None = None


class V6CalcRequest(BaseModel):
    product_type: Literal["MC", "TC", "VT"]
    fitting: Literal["straight", "L", "T", "X", "UD"] = "straight"
    width_mm: float = Field(..., gt=0)
    height_mm: float = Field(..., gt=0)
    depth_mm: float = Field(default=250.0, gt=0)
    thickness_mm: float = Field(default=1.2, gt=0)
    length_mm: float = Field(default=2500.0, gt=0)
    has_cover: bool = True
    surface: Literal["painted", "hot_dip_galv", "inox"] = "painted"
    two_doors: bool = False
    outdoor: bool = False


@router.get("", response_model=PricingConfigOut)
def get_pricing_config(
    _user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
    return get_or_create_pricing_config(db)


@router.put("", response_model=PricingConfigOut)
def update_pricing_config(
    payload: PricingConfigUpdate,
    admin: User = Depends(require_admin),
    db: Session = Depends(get_db),
):
    cfg = get_or_create_pricing_config(db)
    updates = payload.model_dump(exclude_unset=True)
    for k, v in updates.items():
        setattr(cfg, k, v)
    log_audit(db, admin, "update_pricing_config", f"Cập nhật đơn giá gia công v6.0: {updates}")
    db.commit()
    db.refresh(cfg)
    return cfg


@router.post("/calculate")
def calculate_v6_item(
    payload: V6CalcRequest,
    _user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
    cfg = get_or_create_pricing_config(db)
    mult = (
        cfg.hot_dip_galv_multiplier
        if payload.surface == "hot_dip_galv"
        else cfg.inox_multiplier
        if payload.surface == "inox"
        else 1.0
    )

    if payload.product_type == "MC":
        if payload.fitting == "straight":
            return calc_mc_straight(
                w=payload.width_mm,
                h=payload.height_mm,
                t=payload.thickness_mm,
                l=payload.length_mm,
                has_cover=payload.has_cover,
                price_per_kg=cfg.mc_per_kg * mult,
                density=cfg.steel_density,
            )
        return calc_mc_fitting(
            fitting_type=payload.fitting,
            w=payload.width_mm,
            h=payload.height_mm,
            t=payload.thickness_mm,
            has_cover=payload.has_cover,
            price_per_kg=cfg.mc_fitting_per_kg * mult,
            density=cfg.steel_density,
        )

    if payload.product_type == "TC":
        if payload.fitting == "straight":
            return calc_tc_straight(
                w=payload.width_mm,
                h=payload.height_mm,
                t=payload.thickness_mm,
                l=payload.length_mm,
                has_cover=payload.has_cover,
                price_per_kg=cfg.tc_per_kg * mult,
                cover_price_per_kg=cfg.tc_cover_per_kg * mult,
                density=cfg.steel_density,
            )
        return calc_tc_fitting(
            fitting_type=payload.fitting,
            w=payload.width_mm,
            h=payload.height_mm,
            t=payload.thickness_mm,
            has_cover=payload.has_cover,
            price_per_kg=cfg.tc_fitting_per_kg * mult,
            density=cfg.steel_density,
        )

    return calc_enclosure_vt(
        h=payload.height_mm,
        w=payload.width_mm,
        d=payload.depth_mm,
        t=payload.thickness_mm,
        two_doors=payload.two_doors,
        outdoor=payload.outdoor,
        price_per_kg=cfg.vt_per_kg * mult,
        density=cfg.steel_density,
    )


@router.post("/seed-oc")
def seed_oc_fasteners(
    admin: User = Depends(require_admin),
    db: Session = Depends(get_db),
):
    """Nạp toàn bộ bảng giá Bulong/Ecu/Long đen/Thanh ren/Thanh nối từ sheet OC (Bao_gia_v6.0) vào Kho giá."""
    created = 0
    updated = 0
    for row in OC_FASTENER_CATALOG:
        existing = db.query(PriceItem).filter(PriceItem.code == row["code"]).first()
        if existing:
            for k, v in row.items():
                setattr(existing, k, v)
            updated += 1
        else:
            db.add(PriceItem(**row))
            created += 1
    log_audit(db, admin, "seed_oc_catalog", f"Nạp bảng giá OC (v6.0): +{created} mới, ~{updated} cập nhật")
    db.commit()
    return {"created": created, "updated": updated, "total": created + updated}
