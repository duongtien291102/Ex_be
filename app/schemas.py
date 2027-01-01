from datetime import datetime
from typing import Literal
from pydantic import BaseModel, ConfigDict, Field


# ---------- Auth & Users ----------
class LoginRequest(BaseModel):
    username: str = Field(..., min_length=1)
    password: str = Field(..., min_length=1)


class UserOut(BaseModel):
    id: int
    username: str
    full_name: str
    role: Literal["admin", "staff"]
    is_active: bool
    created_at: datetime

    model_config = ConfigDict(from_attributes=True)


class LoginResponse(BaseModel):
    access_token: str
    token_type: str = "bearer"
    user: UserOut


class UserCreateRequest(BaseModel):
    username: str = Field(..., min_length=3, max_length=80)
    full_name: str = Field(..., min_length=1, max_length=160)
    password: str = Field(..., min_length=6, max_length=128)
    role: Literal["admin", "staff"] = "staff"


class UserUpdateRequest(BaseModel):
    full_name: str | None = None
    role: Literal["admin", "staff"] | None = None
    is_active: bool | None = None
    new_password: str | None = Field(default=None, min_length=6, max_length=128)


class ChangePasswordRequest(BaseModel):
    current_password: str = Field(..., min_length=1)
    new_password: str = Field(..., min_length=6, max_length=128)


class AuditLogOut(BaseModel):
    id: int
    quote_id: int | None
    user_id: int | None
    username: str
    action: str
    detail: str
    created_at: datetime

    model_config = ConfigDict(from_attributes=True)


# ---------- Catalog / Price List ----------
class PriceItemBase(BaseModel):
    code: str = Field(..., min_length=1, max_length=80)
    name: str = Field(..., min_length=1, max_length=255)
    spec: str = ""
    brand: str = ""
    category: str = "Thiết bị đóng cắt"
    unit: str = "Cái"
    unit_price: float = Field(default=0.0, ge=0)
    aliases: str = ""


class PriceItemCreate(PriceItemBase):
    pass


class PriceItemUpdate(BaseModel):
    code: str | None = None
    name: str | None = None
    spec: str | None = None
    brand: str | None = None
    category: str | None = None
    unit: str | None = None
    unit_price: float | None = Field(default=None, ge=0)
    aliases: str | None = None


class PriceItemOut(PriceItemBase):
    id: int
    updated_at: datetime

    model_config = ConfigDict(from_attributes=True)


# ---------- Excel Inspection ----------
class ExcelSheetInfo(BaseModel):
    name: str
    row_count: int
    col_count: int
    preview_headers: list[str] = Field(default_factory=list)


class ExcelInspectResponse(BaseModel):
    filename: str
    sheets: list[ExcelSheetInfo]


# ---------- AI Parsing & Matching ----------
class MatchSuggestion(BaseModel):
    price_item_id: int
    code: str
    name: str
    spec: str
    brand: str
    unit: str
    unit_price: float
    score: float


class DraftQuoteItem(BaseModel):
    sheet_name: str = "Báo giá chính"
    price_item_id: int | None = None
    item_code: str = ""
    raw_text: str = ""
    name: str
    spec: str = ""
    brand: str = ""
    unit: str = "Cái"
    quantity: float = Field(default=1.0, gt=0)
    unit_price: float = Field(default=0.0, ge=0)
    vat_rate: float | None = Field(default=None, ge=0, le=100)
    line_total: float = 0.0
    match_status: Literal["exact", "suggested", "unmatched"] = "unmatched"
    match_score: float = 0.0
    note: str = ""
    suggestions: list[MatchSuggestion] = Field(default_factory=list)


class QuoteSummaryNumbers(BaseModel):
    subtotal: float
    discount_percent: float
    discount_amount: float
    vat_percent: float
    vat8_amount: float = 0.0
    vat10_amount: float = 0.0
    vat_amount: float
    total_amount: float


class MessageParseRequest(BaseModel):
    message: str = Field(..., min_length=1)
    target_sheet: str = "Báo giá chính"
    discount_percent: float = Field(default=0.0, ge=0, le=100)
    vat_percent: float = Field(default=10.0, ge=0, le=100)


class ParseResponse(BaseModel):
    mode: Literal["ai", "fallback"]
    provider: str
    warning: str | None = None
    detected_sheets: list[str] = Field(default_factory=list)
    items: list[DraftQuoteItem]
    summary: QuoteSummaryNumbers


class RecalculateRequest(BaseModel):
    items: list[DraftQuoteItem]
    discount_percent: float = Field(default=0.0, ge=0, le=100)
    vat_percent: float = Field(default=10.0, ge=0, le=100)


class RecalculateResponse(BaseModel):
    items: list[DraftQuoteItem]
    summary: QuoteSummaryNumbers


# ---------- Saved Quotes ----------
class QuoteCreateRequest(BaseModel):
    title: str = "Bảng báo giá thiết bị"
    customer_name: str = ""
    customer_contact: str = ""
    source_type: Literal["message", "schematic", "document"] = "message"
    raw_input: str = ""
    notes: str = ""
    discount_percent: float = Field(default=0.0, ge=0, le=100)
    vat_percent: float = Field(default=10.0, ge=0, le=100)
    items: list[DraftQuoteItem] = Field(..., min_length=1)


class QuoteUpdateRequest(QuoteCreateRequest):
    review_status: Literal["draft", "approved", "needs_fix"] | None = None
    review_note: str | None = None


class QuoteReviewRequest(BaseModel):
    review_status: Literal["draft", "approved", "needs_fix"]
    review_note: str = ""


class QuoteItemOut(BaseModel):
    id: int
    line_order: int
    sheet_name: str
    price_item_id: int | None
    item_code: str
    raw_text: str
    name: str
    spec: str
    brand: str
    unit: str
    quantity: float
    unit_price: float
    vat_rate: float = 10.0
    line_total: float
    match_status: str
    match_score: float
    note: str

    model_config = ConfigDict(from_attributes=True)


class QuoteOut(BaseModel):
    id: int
    quote_code: str
    title: str
    customer_name: str
    customer_contact: str
    source_type: str
    raw_input: str
    notes: str
    discount_percent: float
    vat_percent: float
    subtotal: float
    discount_amount: float
    vat_amount: float
    total_amount: float
    review_status: str
    review_note: str
    created_by_name: str = ""
    updated_by_name: str = ""
    reviewed_by_name: str = ""
    reviewed_at: datetime | None = None
    created_at: datetime
    updated_at: datetime
    sheets: list[str] = Field(default_factory=list)
    items: list[QuoteItemOut] = Field(default_factory=list)


class QuoteListItemOut(BaseModel):
    id: int
    quote_code: str
    title: str
    customer_name: str
    source_type: str
    review_status: str
    review_note: str
    created_by_name: str
    sheet_count: int
    total_amount: float
    item_count: int
    created_at: datetime
    updated_at: datetime
