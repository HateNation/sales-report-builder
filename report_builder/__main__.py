"""Command line entry point: python -m report_builder FOLDER."""

import argparse
import sys
from collections.abc import Sequence
from pathlib import Path

from .cleaner import clean
from .config import load_config
from .models import RawRow, ReportError
from .reader import find_files, read_file
from .report import write_report


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="report_builder",
        description="Combine messy CSV/Excel sales files into one clean Excel report.",
    )
    parser.add_argument("folder", type=Path, help="folder with .csv and .xlsx files")
    parser.add_argument("-o", "--output", type=Path, default=Path("report.xlsx"))
    parser.add_argument("-c", "--config", type=Path, default=Path("config.toml"))
    args = parser.parse_args(argv)

    try:
        if args.output.suffix.lower() != ".xlsx":
            raise ReportError("The output file name must end with .xlsx")
        config = load_config(args.config)
        rows: list[RawRow] = []
        for path in find_files(args.folder, args.output):
            file_rows = read_file(path, config)
            print(f"  {path.name}: {len(file_rows)} rows")
            rows += file_rows
        result = clean(rows, config.date_formats)
        write_report(result, config, args.output)
    except ReportError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    print(f"Rows used:          {len(result.sales)}")
    print(f"Duplicates removed: {len(result.duplicates)}")
    print(f"Rows to check:      {len(result.rejected)}")
    print(f"Report saved to {args.output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
