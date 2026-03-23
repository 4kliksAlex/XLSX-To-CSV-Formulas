# XLSX To CSV Formulas

Convert every sheet in an `.xlsx` workbook into its own `.csv` file while keeping Excel formulas as formula text instead of exporting cached values.

## Install

```powershell
uv sync
```

## Usage

```powershell
uv run xlsx-to-csv-formulas "input.xlsx" "output"
```

Each generated CSV repeats the original worksheet name in the first column of every row. Output files are named from the workbook name and worksheet name, with Windows-safe filename sanitization applied when needed.
