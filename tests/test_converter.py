from __future__ import annotations

import csv
from pathlib import Path

from openpyxl import Workbook

from xlsx_to_csv_formulas.cli import main
from xlsx_to_csv_formulas.converter import export_workbook_to_csvs


def read_csv(path: Path) -> list[list[str]]:
    with path.open(newline="", encoding="utf-8") as csv_file:
        return list(csv.reader(csv_file))


def create_workbook(path: Path) -> None:
    workbook = Workbook()
    summary = workbook.active
    summary.title = "Summary"
    summary["A1"] = "Metric"
    summary["B1"] = "Value"
    summary["A2"] = "Total"
    summary["B2"] = "=SUM(1,2)"

    reserved = workbook.create_sheet("CON")
    reserved["A1"] = "Item"
    reserved["B1"] = "Formula"
    reserved["A2"] = "Flag"
    reserved["B2"] = '=IF(1=1,"yes,no","no")'

    workbook.save(path)
    workbook.close()


def test_export_workbook_to_csvs_preserves_formulas_and_sheet_names(tmp_path: Path) -> None:
    workbook_path = tmp_path / "financial model.xlsx"
    output_dir = tmp_path / "csv"
    create_workbook(workbook_path)

    written_files = export_workbook_to_csvs(workbook_path, output_dir)

    assert [path.name for path in written_files] == [
        "financial model_Summary.csv",
        "financial model_CON_.csv",
    ]

    summary_rows = read_csv(written_files[0])
    assert summary_rows == [
        ["Sheet Name", "Metric", "Value"],
        ["Summary", "Total", "=SUM(1,2)"],
    ]

    reserved_rows = read_csv(written_files[1])
    assert reserved_rows == [
        ["Sheet Name", "Item", "Formula"],
        ["CON", "Flag", '=IF(1=1,"yes,no","no")'],
    ]


def test_cli_main_generates_files_and_reports_output(tmp_path: Path, capsys) -> None:
    workbook_path = tmp_path / "book.xlsx"
    output_dir = tmp_path / "out"
    create_workbook(workbook_path)

    exit_code = main([str(workbook_path), str(output_dir)])

    captured = capsys.readouterr()
    assert exit_code == 0
    assert "Generated 2 CSV file(s):" in captured.out
    assert (output_dir / "book_Summary.csv").exists()
    assert (output_dir / "book_CON_.csv").exists()
