# Form 26AS to Excel

A small Windows desktop app (Python + tkinter) that converts a TRACES **Form 26AS** PDF
into a two-sheet Excel workbook:

- **Details** – one row per TDS transaction (party, TAN, section, amount, TDS deposited)
- **Summary** – totals per party/section using live `SUMIFS` formulas

It also reconciles the extracted rows against the deductor totals printed in the PDF and
reports any variance.

## Download the .exe

Pre-built Windows executables are produced automatically by GitHub Actions:

- Go to the [Releases](../../releases) page and download `Form26AS_to_Excel.zip` (recommended if your browser blocks direct `.exe` downloads) or `Form26AS_to_Excel.exe`, extract the ZIP, then double-click the `.exe`, or
- Open the latest [Build Windows EXE](../../actions/workflows/build.yml) run and download
  the `Form26AS_to_Excel-Windows` artifact.

To build it yourself, push a tag starting with `v` (e.g. `v1.0.0`) — the workflow builds
the `.exe` and attaches it to a release.

## Run

Double-click `Form26AS_to_Excel.exe`, pick a 26AS PDF, optionally enter the PDF password
(usually `DDMMYYYY`), and choose where to save the `.xlsx`.

## Build locally (Windows)

```
pip install -r requirements.txt
build.bat
```

The executable is created in `dist/`.

## How it works

`form26as_to_excel.py` uses `pdfplumber` to extract text, regexes to identify the
"Details of Tax Deducted at Source" section, deductor headers (name + TAN) and transaction
lines, then `openpyxl` to write the styled workbook. PyInstaller bundles everything into a
single `.exe` (including tkinter and the pdfminer data files).

## Requirements

- Windows 10/11 (the provided `.exe`)
- Python 3.11+ and the packages in `requirements.txt` for local builds
