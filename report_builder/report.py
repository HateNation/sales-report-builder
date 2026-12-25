"""Write the cleaned data to a formatted Excel workbook."""

from collections import defaultdict
from collections.abc import Callable, Iterable, Sequence
from datetime import date
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE, Cell
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.worksheet import Worksheet

from .config import Config
from .models import CleanResult, Rejected, ReportError, Sale

INK = "1F3A34"
HEADER_FILL = PatternFill("solid", start_color=INK)
FONT = "Calibri"
HEADER_FONT = Font(name=FONT, bold=True, color="FFFFFF")
MUTED = Font(name=FONT, color="6B7772")
COUNT = "#,##0"
DATE = "yyyy-mm-dd"
RIGHT_ALIGNED = {"Revenue", "Quantity", "Unit price", "Total", "Line"}

Totals = list[tuple[str, Decimal]]


def total_by(sales: Iterable[Sale], key: Callable[[Sale], str]) -> Totals:
    totals: defaultdict[str, Decimal] = defaultdict(Decimal)
    for sale in sales:
        totals[key(sale)] += sale.total
    return list(totals.items())


def largest_first(totals: Totals) -> Totals:
    return sorted(totals, key=lambda item: (-item[1], item[0]))


def money_format(currency: str) -> str:
    symbol = currency.replace('"', "")
    return f'"{symbol}"#,##0.00'


def _put(sheet: Worksheet, row: int, column: int, value: object, style: str = "") -> Cell:
    cell = sheet.cell(row, column)
    assert isinstance(cell, Cell)  # we never merge cells
    if isinstance(value, str):
        cell.value = ILLEGAL_CHARACTERS_RE.sub("", value)
        # Force text, or "=..." from a source file would run as a formula
        cell.data_type = "s"
    else:
        cell.value = value  # type: ignore[assignment]
    if style:
        cell.number_format = style
    return cell


def _header(sheet: Worksheet, row: int, column: int, titles: Sequence[str]) -> None:
    for offset, title in enumerate(titles):
        cell = _put(sheet, row, column + offset, title)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        if title in RIGHT_ALIGNED:
            cell.alignment = Alignment(horizontal="right")
        elif offset and title != "Date":
            cell.alignment = Alignment(horizontal="left", indent=1)


def _table(
    sheet: Worksheet,
    titles: Sequence[str],
    rows: Iterable[Sequence[object]],
    widths: Sequence[int],
    formats: dict[int, str],
) -> None:
    _header(sheet, 1, 1, titles)
    for line, row in enumerate(rows, start=2):
        for column, value in enumerate(row, start=1):
            cell = _put(sheet, line, column, value, formats.get(column, ""))
            if isinstance(value, date):
                cell.alignment = Alignment(horizontal="left")
            elif isinstance(value, str) and column > 1:
                cell.alignment = Alignment(horizontal="left", indent=1)
    for column, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(column)].width = width
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    _fit_page(sheet)


def _fit_page(sheet: Worksheet) -> None:
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)


def _bar_chart(sheet: Worksheet, title: str, top: int, count: int, *, flat: bool) -> BarChart:
    chart = BarChart()
    chart.type = "bar" if flat else "col"
    chart.title = title
    chart.legend = None
    chart.gapWidth = 60
    chart.add_data(Reference(sheet, min_col=2, min_row=top, max_row=top + count - 1))
    chart.set_categories(Reference(sheet, min_col=1, min_row=top, max_row=top + count - 1))
    chart.series[0].graphicalProperties.solidFill = "3C8D7A"
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.y_axis.number_format = COUNT
    chart.y_axis.numFmt.sourceLinked = False
    chart.y_axis.majorGridlines = ChartLines(
        GraphicalProperties(ln=LineProperties(solidFill="E1E6E4"))
    )
    if flat:
        chart.y_axis.crosses = "max"
        chart.x_axis.scaling.orientation = "maxMin"
    chart.width, chart.height = 17, 7.5
    return chart


def _summary(sheet: Worksheet, result: CleanResult, config: Config) -> None:
    sales = result.sales
    money = money_format(config.currency)
    sheet.sheet_view.showGridLines = False
    for column, width in {"A": 30, "B": 17, "C": 4}.items():
        sheet.column_dimensions[column].width = width

    _put(sheet, 1, 1, config.title).font = Font(name=FONT, bold=True, size=18, color=INK)
    period = f"{sales[0].day:%Y-%m-%d} to {sales[-1].day:%Y-%m-%d}"
    _put(sheet, 2, 1, period).font = MUTED

    revenue = sum((sale.total for sale in sales), Decimal())
    orders = len({sale.order_id.casefold() for sale in sales})
    facts: list[tuple[str, object, str]] = [
        ("Revenue", revenue, money),
        ("Orders", orders, COUNT),
        ("Average order", revenue / orders, money),
        ("Rows used", len(sales), COUNT),
        ("Duplicates removed", len(result.duplicates), COUNT),
        ("Rows to check", len(result.rejected), COUNT),
    ]
    for row, (label, value, style) in enumerate(facts, start=4):
        _put(sheet, row, 1, label)
        _put(sheet, row, 2, value, style).font = Font(name=FONT, bold=True)

    months = sorted(total_by(sales, lambda s: f"{s.day:%Y-%m}"))
    products = largest_first(total_by(sales, lambda s: s.product))[: config.top_products]
    categories = largest_first(total_by(sales, lambda s: s.category))
    row = 11
    chart_row = 4
    blocks = [
        ("Month", months, "Revenue by month", False),
        ("Top products", products, "Top products by revenue", True),
        ("Category", categories, "", False),
    ]
    for title, totals, chart_title, flat in blocks:
        _header(sheet, row, 1, (title, "Revenue"))
        for line, (name, amount) in enumerate(totals, start=row + 1):
            _put(sheet, line, 1, name)
            _put(sheet, line, 2, amount, money)
        if chart_title:
            chart = _bar_chart(sheet, chart_title, row + 1, len(totals), flat=flat)
            sheet.add_chart(chart, f"D{chart_row}")
            chart_row += 16
        row += len(totals) + 2
    _fit_page(sheet)


def write_report(result: CleanResult, config: Config, output: Path) -> None:
    if not result.sales:
        raise ReportError("No valid rows found, so there is nothing to report")
    workbook = Workbook()
    summary = workbook.active
    assert isinstance(summary, Worksheet)
    summary.title = "Summary"
    _summary(summary, result, config)

    money = money_format(config.currency)
    _table(
        workbook.create_sheet("Clean data"),
        ("Order", "Date", "Product", "Category", "Quantity", "Unit price", "Total", "Source"),
        (
            (s.order_id, s.day, s.product, s.category, s.quantity, s.unit_price, s.total, s.source)
            for s in result.sales
        ),
        (12, 12, 28, 18, 10, 12, 13, 30),
        {2: DATE, 6: money, 7: money},
    )
    for title, rows in (("Rows to check", result.rejected), ("Duplicates", result.duplicates)):
        _table(
            workbook.create_sheet(title),
            ("File", "Line", "Reason", "Original values"),
            map(_rejected_cells, rows),
            (32, 8, 42, 80),
            {},
        )
    try:
        output.parent.mkdir(parents=True, exist_ok=True)
        workbook.save(output)
    except PermissionError as exc:
        raise ReportError(f"Cannot write {output}. Is it open in Excel? Close it first.") from exc
    except OSError as exc:
        raise ReportError(f"Cannot write {output}: {exc}") from exc


def _rejected_cells(row: Rejected) -> tuple[str, int, str, str]:
    return (row.source, row.line, row.reason, row.content)
