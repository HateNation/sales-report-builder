"""Records passed between the reading, cleaning and reporting steps."""

from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal


class ReportError(Exception):
    """A problem the user can fix, shown without a traceback."""


@dataclass(frozen=True, slots=True)
class RawRow:
    """One source row; values are keyed by our field names, not the file's headers."""

    source: str
    line: int
    values: dict[str, object]


@dataclass(frozen=True, slots=True)
class Sale:
    order_id: str
    day: date
    product: str
    category: str
    quantity: Decimal
    unit_price: Decimal
    source: str
    line: int

    @property
    def total(self) -> Decimal:
        return self.quantity * self.unit_price


@dataclass(frozen=True, slots=True)
class Rejected:
    source: str
    line: int
    reason: str
    content: str


@dataclass(slots=True)
class CleanResult:
    sales: list[Sale] = field(default_factory=list)
    rejected: list[Rejected] = field(default_factory=list)
    duplicates: list[Rejected] = field(default_factory=list)
