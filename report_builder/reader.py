"""Read CSV and Excel files into raw rows with a common set of field names."""

import csv
import io
from collections.abc import Iterable, Iterator, Sequence
from pathlib import Path
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

from .config import FIELDS, Config, normalise_header
from .models import RawRow, ReportError

SUFFIXES = {".csv", ".xlsx"}
DELIMITERS = ",;\t|"

NumberedRow = tuple[int, Sequence[object]]


def find_files(folder: Path, output: Path) -> list[Path]:
    """List input files, skipping Excel lock files and the report itself."""
    if not folder.is_dir():
        raise ReportError(f"Folder not found: {folder}")
    files = sorted(
        path
        for path in folder.iterdir()
        if path.suffix.lower() in SUFFIXES
        and not path.name.startswith("~$")
        and path.resolve() != output.resolve()
    )
    if not files:
        raise ReportError(f"No .csv or .xlsx files in {folder}")
    return files


def read_file(path: Path, config: Config) -> list[RawRow]:
    if path.suffix.lower() == ".csv":
        return _to_raw(path.name, _csv_rows(path, config.fallback_encoding), config)
    try:
        workbook = load_workbook(path, read_only=True, data_only=True)
    except (BadZipFile, InvalidFileException, KeyError, OSError) as exc:
        raise ReportError(f"{path.name}: cannot open this Excel file ({exc})") from exc
    try:
        rows: list[RawRow] = []
        for sheet in workbook.worksheets:
            numbered = enumerate(sheet.iter_rows(values_only=True), start=1)
            rows += _to_raw(f"{path.name} [{sheet.title}]", numbered, config)
        return rows
    finally:
        workbook.close()


def _csv_rows(path: Path, fallback_encoding: str) -> Iterator[NumberedRow]:
    try:
        data = path.read_bytes()
    except OSError as exc:
        raise ReportError(f"{path.name}: cannot read this file ({exc})") from exc
    try:
        text = data.decode("utf-8-sig")
    except UnicodeDecodeError:
        try:
            text = data.decode(fallback_encoding)
        except (UnicodeDecodeError, LookupError) as exc:
            raise ReportError(
                f"{path.name}: not UTF-8 or {fallback_encoding}; set fallback_encoding"
            ) from exc
    header = next((line for line in text.splitlines() if line.strip()), "")
    delimiter = max(DELIMITERS, key=header.count)
    reader = csv.reader(io.StringIO(text, newline=""), delimiter=delimiter)
    try:
        for row in reader:
            yield reader.line_num, row
    except csv.Error as exc:
        raise ReportError(f"{path.name}, line {reader.line_num}: {exc}") from exc


def is_blank(value: object) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


def _to_raw(source: str, rows: Iterable[NumberedRow], config: Config) -> list[RawRow]:
    """Use the first non-empty row as the header and drop fully empty rows."""
    filled = ((line, row) for line, row in rows if not all(map(is_blank, row)))
    first = next(filled, None)
    if first is None:
        return []

    positions: dict[str, int] = {}
    for index, header in enumerate(first[1]):
        name = config.columns.get(normalise_header(header))
        if name is None:
            continue
        if name in positions:
            raise ReportError(f"{source}: two columns look like '{name}'")
        positions[name] = index
    missing = [name for name in FIELDS if name not in positions]
    if missing:
        raise ReportError(
            f"{source}: no column for {', '.join(missing)}. "
            "Add the file's header to [columns] in the settings file."
        )
    return [
        RawRow(
            source,
            line,
            {name: row[i] if i < len(row) else None for name, i in positions.items()},
        )
        for line, row in filled
    ]
