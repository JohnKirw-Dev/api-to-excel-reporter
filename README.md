# REST API to Excel Reporter (Portfolio Sample)

A Python ETL script that pulls paginated JSON from a REST API and builds a formatted multi-sheet Excel (`.xlsx`) workbook using `openpyxl`, complete with live Excel formulas (`SUM`, `SUMIF`, `AVERAGE`, `COUNTA`).

## Features

- **Resilient API client:** Uses `requests.Session` with exponential-backoff retries on `429` / `5xx` responses and configurable page delays.
- **Multi-sheet Excel output:** Generates a `Summary` tab with cross-sheet formulas and a styled `Data` tab with frozen headers, currency formatting, and auto-fitted column widths.
- **Offline `--demo` mode:** Generates `sample_report.xlsx` from a built-in JSON fixture so you can inspect the workbook without an external API key.

## Installation

```bash
pip install requests openpyxl
```

## Usage

Run offline demo:

```bash
python api_to_excel_reporter.py --demo --output sample_report.xlsx
```

Run against a live JSON endpoint:

```bash
python api_to_excel_reporter.py --endpoint https://api.example.com/v1/orders --max-pages 5 --output orders_report.xlsx
```
