from app.schemas import DraftQuoteItem, QuoteSummaryNumbers


def calculate_quote(
    items: list[DraftQuoteItem],
    discount_percent: float = 0.0,
    vat_percent: float = 10.0,
) -> tuple[list[DraftQuoteItem], QuoteSummaryNumbers]:
    """Tính toán đơn giá, thành tiền, chiết khấu và VAT hoàn toàn bằng công thức cứng (không qua AI)."""
    updated_items: list[DraftQuoteItem] = []
    subtotal = 0.0

    for item in items:
        qty = max(float(item.quantity or 0), 0.0)
        price = max(float(item.unit_price or 0), 0.0)
        line_total = round(qty * price, 2)
        subtotal += line_total
        updated_items.append(
            item.model_copy(
                update={
                    "quantity": qty,
                    "unit_price": price,
                    "line_total": line_total,
                }
            )
        )

    subtotal = round(subtotal, 2)
    discount_pct = min(max(float(discount_percent or 0), 0.0), 100.0)
    vat_pct = min(max(float(vat_percent or 0), 0.0), 100.0)

    discount_amount = round(subtotal * (discount_pct / 100.0), 2)
    taxable_amount = max(subtotal - discount_amount, 0.0)
    vat_amount = round(taxable_amount * (vat_pct / 100.0), 2)
    total_amount = round(taxable_amount + vat_amount, 2)

    summary = QuoteSummaryNumbers(
        subtotal=subtotal,
        discount_percent=discount_pct,
        discount_amount=discount_amount,
        vat_percent=vat_pct,
        vat_amount=vat_amount,
        total_amount=total_amount,
    )
    return updated_items, summary
