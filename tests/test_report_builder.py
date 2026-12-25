from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from report_builder.__main__ import main
from report_builder.cleaner import clean, parse_date, parse_number
from report_builder.config import load_config
from report_builder.models import RawRow

ROOT = Path(__file__).resolve().parent.parent
CONFIG = ROOT / "config.toml"
HEADER = "Order ID,Date,Product,Category,Quantity,Unit Price\n"


def raw(line: int = 2, **changes: object) -> RawRow:
    values: dict[str, object] = {
        "order_id": "1",
        "date": "2026-01-05",
        "product": "Mug",
        "category": "Kitchen",
        "quantity": "2",
        "unit_price": "10",
    }
    return RawRow("a.csv", line, values | changes)


def run(folder: Path) -> int:
    return main([str(folder), "-o", str(folder / "report.xlsx"), "-c", str(CONFIG)])


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        (12, "12"),
        (0.1, "0.1"),
        ("$1,234.50", "1234.50"),
        ("1.234,50 €", "1234.50"),
        ("1 234,50", "1234.50"),
        ("1\u00a0234,50", "1234.50"),
        ("12,5", "12.5"),
        ("1,234", "1234"),
        ("1,234,567", "1234567"),
        ("-3", "-3"),
        ("0", "0"),
    ],
)
def test_parse_number(value: object, expected: str) -> None:
    assert parse_number(value) == Decimal(expected)


@pytest.mark.parametrize("value", ["ask Anna", "", "1,23,4", "1.2.3", "NaN", "12 pcs", True])
def test_parse_number_rejects(value: object) -> None:
    with pytest.raises(ValueError, match="not a number"):
        parse_number(value)


def test_parse_date() -> None:
    formats = load_config(CONFIG).date_formats
    expected = date(2026, 4, 3)
    for value in ("2026-04-03", "03.04.2026", "03/04/2026", datetime(2026, 4, 3, 9), expected):
        assert parse_date(value, formats) == expected
    with pytest.raises(ValueError, match="unknown date"):
        parse_date("31.02.2026", formats)


@pytest.mark.parametrize(
    ("changes", "reason"),
    [
        ({"quantity": None}, "empty: quantity"),
        ({"quantity": "0"}, "above zero"),
        ({"unit_price": "-5"}, "negative price"),
        ({"date": "soon"}, "unknown date"),
    ],
)
def test_bad_rows_are_kept_with_a_reason(changes: dict[str, object], reason: str) -> None:
    row = RawRow("a.csv", 2, raw().values | changes)
    result = clean([row], ["%Y-%m-%d"])
    assert result.sales == []
    assert reason in result.rejected[0].reason


def test_free_item_is_valid() -> None:
    assert clean([raw(unit_price="0")], ["%Y-%m-%d"]).sales[0].total == 0


def test_duplicates_ignore_formatting_but_not_order_id() -> None:
    rows = [
        raw(2),
        raw(3, product=" MUG ", unit_price="10.00", order_id=1.0),
        raw(4, order_id="2", product="mug"),
    ]
    result = clean(rows, ["%Y-%m-%d"])
    assert [(s.order_id, s.product) for s in result.sales] == [("1", "Mug"), ("2", "Mug")]
    assert result.duplicates[0].reason == "same as a.csv, line 2"


def test_end_to_end(tmp_path: Path) -> None:
    (tmp_path / "a.csv").write_text(
        HEADER + "1,2026-01-05,Mug,Kitchen,2,0.10\n1,2026-01-05,Mug,Kitchen,2,0.10\n"
        "3,2026-01-07,=1+1,Kitchen,1,5\n",
        encoding="utf-8",
    )
    (tmp_path / "b.csv").write_bytes(
        "Order_No;Sold on;Item;Group;Qty;Price\n2;06.01.2026;Café;Kitchen;1;0,10\n".encode("cp1252")
    )
    book = Workbook()
    for row in (HEADER.strip().split(","), [4, date(2026, 1, 8), "Bowl", "Kitchen", 1, 1.5]):
        book.worksheets[0].append(row)
    book.save(tmp_path / "c.xlsx")

    assert run(tmp_path) == 0
    assert run(tmp_path) == 0  # the report itself is not read as input

    report = load_workbook(tmp_path / "report.xlsx")
    assert report["Summary"]["B4"].value == pytest.approx(6.8)
    assert report["Summary"]["B5"].value == 4
    data = report["Clean data"]
    assert [data.cell(row, 3).value for row in (2, 3, 4, 5)] == ["Mug", "Café", "=1+1", "Bowl"]
    assert data["C4"].data_type == "s"  # text from the file, not a live formula
    assert report["Duplicates"].max_row == 2


@pytest.mark.parametrize(
    ("content", "message"),
    [
        ("Order ID,Date\n1,2026-01-05\n", "no column for product"),
        (HEADER, "nothing to report"),
        ("", "nothing to report"),
        (HEADER.replace("Category", "Item"), "two columns look like 'product'"),
    ],
)
def test_clear_errors(
    tmp_path: Path, capsys: pytest.CaptureFixture[str], content: str, message: str
) -> None:
    (tmp_path / "a.csv").write_text(content, encoding="utf-8")
    assert run(tmp_path) == 1
    assert message in capsys.readouterr().err


def test_broken_excel_and_empty_folder(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    assert run(tmp_path) == 1
    assert "No .csv or .xlsx" in capsys.readouterr().err
    (tmp_path / "a.xlsx").write_text("not excel")
    assert run(tmp_path) == 1
    assert "cannot open" in capsys.readouterr().err


def test_sample_data_loses_no_rows(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    output = tmp_path / "report.xlsx"
    assert main([str(ROOT / "sample_data"), "-o", str(output), "-c", str(CONFIG)]) == 0
    read = sum(
        int(line.split(": ")[1].split()[0])
        for line in capsys.readouterr().out.splitlines()
        if line.startswith("  ")
    )
    report = load_workbook(output)
    sheets = ("Clean data", "Rows to check", "Duplicates")
    assert sum(report[name].max_row - 1 for name in sheets) == read
