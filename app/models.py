from datetime import datetime, timezone
from sqlalchemy import Boolean, DateTime, Float, ForeignKey, Integer, String, Text
from sqlalchemy.orm import Mapped, mapped_column, relationship

from app.database import Base


def utcnow() -> datetime:
    return datetime.now(timezone.utc)


class User(Base):
    """Tài khoản đăng nhập hệ thống (admin tổng và nhân viên/khách)."""

    __tablename__ = "users"

    id: Mapped[int] = mapped_column(Integer, primary_key=True, index=True)
    username: Mapped[str] = mapped_column(String(80), unique=True, index=True)
    full_name: Mapped[str] = mapped_column(String(160), default="")
    role: Mapped[str] = mapped_column(String(20), default="staff")  # admin | staff
    password_hash: Mapped[str] = mapped_column(String(255))
    is_active: Mapped[bool] = mapped_column(Boolean, default=True)
    created_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=utcnow)


class PriceItem(Base):
    """Bảng kê đơn giá vật tư / thiết bị do khách cập nhật sẵn."""

    __tablename__ = "price_items"

    id: Mapped[int] = mapped_column(Integer, primary_key=True, index=True)
    code: Mapped[str] = mapped_column(String(80), unique=True, index=True)
    name: Mapped[str] = mapped_column(String(255), index=True)
    spec: Mapped[str] = mapped_column(String(255), default="")
    brand: Mapped[str] = mapped_column(String(120), default="")
    category: Mapped[str] = mapped_column(String(120), default="Thiết bị đóng cắt")
    unit: Mapped[str] = mapped_column(String(40), default="Cái")
    unit_price: Mapped[float] = mapped_column(Float, default=0.0)
    aliases: Mapped[str] = mapped_column(Text, default="")
    updated_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=utcnow, onupdate=utcnow)


class Quote(Base):
    """Lịch sử bảng báo giá (hỗ trợ nhiều sheet và quy trình kiểm soát bởi Admin tổng)."""

    __tablename__ = "quotes"

    id: Mapped[int] = mapped_column(Integer, primary_key=True, index=True)
    quote_code: Mapped[str] = mapped_column(String(64), unique=True, index=True)
    title: Mapped[str] = mapped_column(String(255), default="Bảng báo giá thiết bị")
    customer_name: Mapped[str] = mapped_column(String(255), default="")
    customer_contact: Mapped[str] = mapped_column(String(255), default="")
    source_type: Mapped[str] = mapped_column(String(40), default="message")  # message | schematic | document
    raw_input: Mapped[str] = mapped_column(Text, default="")
    notes: Mapped[str] = mapped_column(Text, default="")
    discount_percent: Mapped[float] = mapped_column(Float, default=0.0)
    vat_percent: Mapped[float] = mapped_column(Float, default=10.0)
    subtotal: Mapped[float] = mapped_column(Float, default=0.0)
    discount_amount: Mapped[float] = mapped_column(Float, default=0.0)
    vat_amount: Mapped[float] = mapped_column(Float, default=0.0)
    total_amount: Mapped[float] = mapped_column(Float, default=0.0)

    # Phân quyền & Kiểm soát bởi Admin tổng
    created_by_id: Mapped[int | None] = mapped_column(Integer, ForeignKey("users.id"), nullable=True)
    updated_by_id: Mapped[int | None] = mapped_column(Integer, ForeignKey("users.id"), nullable=True)
    review_status: Mapped[str] = mapped_column(String(30), default="draft")  # draft | approved | needs_fix
    review_note: Mapped[str] = mapped_column(Text, default="")
    reviewed_by_id: Mapped[int | None] = mapped_column(Integer, ForeignKey("users.id"), nullable=True)
    reviewed_at: Mapped[datetime | None] = mapped_column(DateTime(timezone=True), nullable=True)

    created_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=utcnow)
    updated_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=utcnow, onupdate=utcnow)

    creator: Mapped["User | None"] = relationship("User", foreign_keys=[created_by_id])
    updater: Mapped["User | None"] = relationship("User", foreign_keys=[updated_by_id])
    reviewer: Mapped["User | None"] = relationship("User", foreign_keys=[reviewed_by_id])

    items: Mapped[list["QuoteItem"]] = relationship(
        "QuoteItem", back_populates="quote", cascade="all, delete-orphan", order_by="QuoteItem.line_order"
    )


class QuoteItem(Base):
    """Chi tiết từng dòng vật tư trong một bảng báo giá (gắn với tên sheet cụ thể)."""

    __tablename__ = "quote_items"

    id: Mapped[int] = mapped_column(Integer, primary_key=True, index=True)
    quote_id: Mapped[int] = mapped_column(Integer, ForeignKey("quotes.id", ondelete="CASCADE"), index=True)
    line_order: Mapped[int] = mapped_column(Integer, default=1)
    sheet_name: Mapped[str] = mapped_column(String(80), default="Báo giá chính")
    price_item_id: Mapped[int | None] = mapped_column(Integer, nullable=True)
    item_code: Mapped[str] = mapped_column(String(80), default="")
    raw_text: Mapped[str] = mapped_column(String(255), default="")
    name: Mapped[str] = mapped_column(String(255))
    spec: Mapped[str] = mapped_column(String(255), default="")
    brand: Mapped[str] = mapped_column(String(120), default="")
    unit: Mapped[str] = mapped_column(String(40), default="Cái")
    quantity: Mapped[float] = mapped_column(Float, default=1.0)
    unit_price: Mapped[float] = mapped_column(Float, default=0.0)
    vat_rate: Mapped[float] = mapped_column(Float, default=10.0)
    line_total: Mapped[float] = mapped_column(Float, default=0.0)
    match_status: Mapped[str] = mapped_column(String(20), default="unmatched")  # exact | suggested | unmatched
    match_score: Mapped[float] = mapped_column(Float, default=0.0)
    note: Mapped[str] = mapped_column(String(255), default="")

    quote: Mapped["Quote"] = relationship("Quote", back_populates="items")


class AuditLog(Base):
    """Nhật ký kiểm soát: ghi lại ai tạo, ai sửa báo giá, duyệt/yêu cầu sửa lại."""

    __tablename__ = "audit_logs"

    id: Mapped[int] = mapped_column(Integer, primary_key=True, index=True)
    quote_id: Mapped[int | None] = mapped_column(Integer, ForeignKey("quotes.id", ondelete="SET NULL"), nullable=True)
    user_id: Mapped[int | None] = mapped_column(Integer, ForeignKey("users.id", ondelete="SET NULL"), nullable=True)
    username: Mapped[str] = mapped_column(String(80), default="")
    action: Mapped[str] = mapped_column(String(60), index=True)
    detail: Mapped[str] = mapped_column(Text, default="")
    created_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=utcnow)


class QuoteAttachment(Base):
    """Metadata file gốc lưu trên Cloudflare R2 (không lưu nội dung file trên VPS/SQLite)."""

    __tablename__ = "quote_attachments"

    id: Mapped[int] = mapped_column(Integer, primary_key=True, index=True)
    quote_id: Mapped[int | None] = mapped_column(Integer, ForeignKey("quotes.id", ondelete="SET NULL"), nullable=True, index=True)
    uploaded_by_id: Mapped[int | None] = mapped_column(Integer, ForeignKey("users.id", ondelete="SET NULL"), nullable=True)
    original_filename: Mapped[str] = mapped_column(String(255))
    content_type: Mapped[str] = mapped_column(String(120), default="application/octet-stream")
    size_bytes: Mapped[int] = mapped_column(Integer, default=0)
    r2_key: Mapped[str] = mapped_column(String(512), unique=True, index=True)
    source_type: Mapped[str] = mapped_column(String(40), default="document")  # schematic | document | excel_template | catalog_excel | other
    created_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=utcnow)

    uploader: Mapped["User | None"] = relationship("User", foreign_keys=[uploaded_by_id])


class PricingConfig(Base):
    """Cấu hình đơn giá gia công vnđ/kg theo công thức Bao_gia_v6.0 và thông tin liên hệ mẫu báo giá."""

    __tablename__ = "pricing_configs"

    id: Mapped[int] = mapped_column(Integer, primary_key=True, index=True)
    mc_per_kg: Mapped[float] = mapped_column(Float, default=23000.0)
    mc_fitting_per_kg: Mapped[float] = mapped_column(Float, default=30000.0)
    tc_per_kg: Mapped[float] = mapped_column(Float, default=22000.0)
    tc_cover_per_kg: Mapped[float] = mapped_column(Float, default=22000.0)
    tc_fitting_per_kg: Mapped[float] = mapped_column(Float, default=35000.0)
    vt_per_kg: Mapped[float] = mapped_column(Float, default=45000.0)
    hot_dip_galv_multiplier: Mapped[float] = mapped_column(Float, default=1.35)
    inox_multiplier: Mapped[float] = mapped_column(Float, default=2.8)
    default_length_mm: Mapped[float] = mapped_column(Float, default=2500.0)
    steel_density: Mapped[float] = mapped_column(Float, default=7.85)
    sender_contact_name: Mapped[str] = mapped_column(String(120), default="Mr. Bình")
    sender_phone: Mapped[str] = mapped_column(String(60), default="0335 773 880")
    updated_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=utcnow, onupdate=utcnow)
