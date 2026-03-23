from __future__ import annotations

import csv
import re
from pathlib import Path

from openpyxl import load_workbook

WINDOWS_RESERVED_NAMES = {
    "CON",
    "PRN",
    "AUX",
    "NUL",
    *(f"COM{number}" for number in range(1, 10)),
    *(f"LPT{number}" for number in range(1, 10)),
}

INVALID_FILENAME_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def sanitize_filename_part(value: str) -> str:
    sanitized = INVALID_FILENAME_CHARS.sub("_", value).strip(" .")
    if not sanitized:
        sanitized = "sheet"
    if sanitized.upper() in WINDOWS_RESERVED_NAMES:
        sanitized = f"{sanitized}_"
    return sanitized


def build_output_path(
    workbook_path: Path,
    output_dir: Path,
    sheet_name: str,
    used_paths: set[str],
) -> Path:
    workbook_stem = sanitize_filename_part(workbook_path.stem)
    sheet_stem = sanitize_filename_part(sheet_name)
    base_name = f"{workbook_stem}_{sheet_stem}"
    candidate = base_name
    counter = 2

    while candidate.lower() in used_paths:
        candidate = f"{base_name}_{counter}"
        counter += 1

    used_paths.add(candidate.lower())
    return output_dir / f"{candidate}.csv"


def export_workbook_to_csvs(input_path: str | Path, output_dir: str | Path) -> list[Path]:
    workbook_path = Path(input_path).expanduser().resolve()
    output_path = Path(output_dir).expanduser().resolve()
    output_path.mkdir(parents=True, exist_ok=True)

    workbook = load_workbook(workbook_path, data_only=False)
    written_files: list[Path] = []
    used_paths: set[str] = set()

    try:
        for sheet in workbook.worksheets:
            csv_path = build_output_path(workbook_path, output_path, sheet.title, used_paths)
            with csv_path.open("w", newline="", encoding="utf-8") as csv_file:
                writer = csv.writer(csv_file)
                for index, row in enumerate(sheet.iter_rows(values_only=False)):
                    first_col = "Sheet Name" if index == 0 else sheet.title
                    writer.writerow(
                        [first_col, *("" if cell.value is None else cell.value for cell in row)]
                    )
            written_files.append(csv_path)
    finally:
        workbook.close()

    return written_files
