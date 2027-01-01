from app.schemas import DraftQuoteItem, QuoteSummaryNumbers


def calculate_quote(
    items: list[DraftQuoteItem],
    discount_percent: float = 0.0,
    vat_percent: float = 10.0,
) -> tuple[list[DraftQuoteItem], QuoteSummaryNumbers]:
    """
    Tính toán đơn giá, thành tiền, chiết khấu và thuế GTGT kép (8% & 10% trên từng dòng)
    hoàn toàn bằng công thức cứng (không qua AI).
    """
    updated_items: list[DraftQuoteItem] = []
    subtotal = 0.0
    discount_pct = min(max(float(discount_percent or 0), 0.0), 100.0)
    default_vat_pct = min(max(float(vat_percent if vat_percent is not None else 10.0), 0.0), 100.0)
    discount_factor = 1.0 - (discount_pct / 100.0)

    vat8_raw = 0.0
    vat10_raw = 0.0

    for item in items:
        qty = max(float(item.quantity or 0), 0.0)
        price = max(float(item.unit_price or 0), 0.0)
        item_vat = (
            min(max(float(item.vat_rate), 0.0), 100.0)
            if item.vat_rate is not None
            else default_vat_pct
        )
        line_total = round(qty * price, 2)
        subtotal += line_total

        taxable_line = line_total * discount_factor
        if abs(item_vat - 8.0) < 0.01:
            vat8_raw += taxable_line * 0.08
        elif item_vat > 0:
            vat10_raw += taxable_line * (item_vat / 100.0)

        updated_items.append(
            item.model_copy(
                update={
                    "quantity": qty,
                    "unit_price": price,
                    "vat_rate": item_vat,
                    "line_total": line_total,
                }
            )
        )

    subtotal = round(subtotal, 2)
    discount_amount = round(subtotal * (discount_pct / 100.0), 2)
    taxable_amount = max(subtotal - discount_amount, 0.0)
    vat8_amount = round(vat8_raw, 0)
    vat10_amount = round(vat10_raw, 0)
    vat_amount = round(vat8_amount + vat10_amount, 2)
    total_amount = round(taxable_amount + vat_amount, 2)

    summary = QuoteSummaryNumbers(
        subtotal=subtotal,
        discount_percent=discount_pct,
        discount_amount=discount_amount,
        vat_percent=default_vat_pct,
        vat8_amount=vat8_amount,
        vat10_amount=vat10_amount,
        vat_amount=vat_amount,
        total_amount=total_amount,
    )
    return updated_items, summary
