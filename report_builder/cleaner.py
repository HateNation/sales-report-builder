"""Validate raw rows, normalise their values and remove duplicates."""

import re
from collections.abc import Iterable
from datetime import date, datetime
from decimal import Decimal

from .models import CleanResult, RawRow, Rejected, Sale
from .reader import is_blank

_PLAIN_NUMBER = re.compile(r"-?\d+(\.\d+)?")
_GROUPED = {
    ",": re.compile(r"-?\d{1,3}(,\d{3})+(\.\d+)?"),
    ".": re.compile(r"-?\d{1,3}(\.\d{3})+(,\d+)?"),
}


def parse_number(value: object) -> Decimal:
    """Read 1234.5, "1,234.50", "1.234,50", "1 234,50" or "$12.50".

    A lone comma before exactly three digits is a thousands separator ("1,234"),
    otherwise it is a decimal comma ("12,5"). A lone dot is always a decimal point.
    """
    if isinstance(value, bool):
        raise ValueError(f"not a number: {value}")
    if isinstance(value, (int, float)):
        return Decimal(str(value))
    text = re.sub(r"[\s'$€£₴]|USD|EUR|GBP|UAH", "", str(value), flags=re.IGNORECASE)
    if _PLAIN_NUMBER.fullmatch(text):
        return Decimal(text)
    if _GROUPED[","].fullmatch(text):
        return Decimal(text.replace(",", ""))
    if _GROUPED["."].fullmatch(text):
        return Decimal(text.replace(".", "").replace(",", "."))
    if re.fullmatch(r"-?\d+,\d+", text):
        return Decimal(text.replace(",", "."))
    raise ValueError(f"not a number: {value}")


def parse_date(value: object, formats: Iterable[str]) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    for pattern in formats:
        try:
            return datetime.strptime(text, pattern).date()
        except ValueError:
            continue
    raise ValueError(f"unknown date: {text}")


def parse_text(value: object) -> str:
    # Excel can store the ID 1001 as 1001.0
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return " ".join(str(value).split())


def _parse_row(row: RawRow, formats: Iterable[str]) -> Sale:
    empty = [name for name, value in row.values.items() if is_blank(value)]
    if empty:
        raise ValueError(f"empty: {', '.join(empty)}")
    quantity = parse_number(row.values["quantity"])
    unit_price = parse_number(row.values["unit_price"])
    if quantity <= 0:
        raise ValueError(f"quantity must be above zero: {quantity}")
    if unit_price < 0:
        raise ValueError(f"negative price: {unit_price}")
    return Sale(
        order_id=parse_text(row.values["order_id"]),
        day=parse_date(row.values["date"], formats),
        product=parse_text(row.values["product"]),
        category=parse_text(row.values["category"]),
        quantity=quantity,
        unit_price=unit_price,
        source=row.source,
        line=row.line,
    )


def _describe(row: RawRow) -> str:
    return " | ".join("" if v is None else str(v) for v in row.values.values())


def clean(rows: Iterable[RawRow], date_formats: Iterable[str]) -> CleanResult:
    """Split rows into sales, rejected rows and duplicates; nothing is lost."""
    formats = tuple(date_formats)
    result = CleanResult()
    seen: dict[tuple[object, ...], Sale] = {}
    products: dict[str, str] = {}
    categories: dict[str, str] = {}
    for row in rows:
        try:
            sale = _parse_row(row, formats)
        except ValueError as exc:
            result.rejected.append(Rejected(row.source, row.line, str(exc), _describe(row)))
            continue
        key = (
            sale.order_id.casefold(),
            sale.day,
            sale.product.casefold(),
            sale.category.casefold(),
            sale.quantity,
            sale.unit_price,
        )
        first = seen.get(key)
        if first is not None:
            reason = f"same as {first.source}, line {first.line}"
            result.duplicates.append(Rejected(row.source, row.line, reason, _describe(row)))
            continue
        seen[key] = sale
        # "vases" and "Vases" are one name: keep the first spelling seen
        result.sales.append(
            Sale(
                order_id=sale.order_id,
                day=sale.day,
                product=products.setdefault(sale.product.casefold(), sale.product),
                category=categories.setdefault(sale.category.casefold(), sale.category),
                quantity=sale.quantity,
                unit_price=sale.unit_price,
                source=sale.source,
                line=sale.line,
            )
        )
    result.sales.sort(key=lambda s: (s.day, s.order_id))
    return result
