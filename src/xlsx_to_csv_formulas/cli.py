from __future__ import annotations

import argparse
from pathlib import Path
from typing import Sequence

from .converter import export_workbook_to_csvs


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Convert each worksheet in an XLSX workbook to its own CSV file."
    )
    parser.add_argument("input_xlsx", type=Path, help="Path to the source .xlsx workbook")
    parser.add_argument("output_dir", type=Path, help="Directory where CSV files will be written")
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    written_files = export_workbook_to_csvs(args.input_xlsx, args.output_dir)
    print(f"Generated {len(written_files)} CSV file(s):")
    for path in written_files:
        print(path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
