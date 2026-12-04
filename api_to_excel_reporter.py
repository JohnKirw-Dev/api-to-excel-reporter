"""REST API JSON-to-Excel Reporter (Portfolio Sample).

Fetches paginated JSON records from a REST API, normalizes fields, and exports
a formatted multi-sheet Excel (.xlsx) workbook with live Summary formulas.
Includes an offline --demo mode for testing without network access.
"""

from __future__ import annotations

import argparse
import logging
import time
from pathlib import Path
from typing import Any

import openpyxl
import requests
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
)
logger = logging.getLogger(__name__)

DEMO_RECORDS: list[dict[str, Any]] = [
    {"id": "ORD-1001", "date": "2026-11-01", "region": "North", "category": "Hardware", "units": 4, "unit_price": 249.50, "status": "Completed"},
    {"id": "ORD-1002", "date": "2026-11-02", "region": "South", "category": "Software", "units": 12, "unit_price": 49.00, "status": "Completed"},
    {"id": "ORD-1003", "date": "2026-11-03", "region": "East", "category": "Services", "units": 6, "unit_price": 175.00, "status": "Pending"},
    {"id": "ORD-1004", "date": "2026-11-04", "region": "West", "category": "Hardware", "units": 2, "unit_price": 599.00, "status": "Completed"},
    {"id": "ORD-1005", "date": "2026-11-05", "region": "North", "category": "Software", "units": 20, "unit_price": 49.00, "status": "Completed"},
    {"id": "ORD-1006", "date": "2026-11-06", "region": "East", "category": "Hardware", "units": 5, "unit_price": 249.50, "status": "Completed"},
]


def build_session() -> requests.Session:
    session = requests.Session()
    retries = Retry(
        total=3,
        backoff_factor=1.0,
        status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=("GET",),
    )
    adapter = HTTPAdapter(max_retries=retries)
    session.mount("https://", adapter)
    session.mount("http://", adapter)
    session.headers.update({"Accept": "application/json"})
    return session


def fetch_paginated_api(
    endpoint: str, max_pages: int = 5, delay_seconds: float = 0.5
) -> list[dict[str, Any]]:
    session = build_session()
    results: list[dict[str, Any]] = []
    for page in range(1, max_pages + 1):
        logger.info("Fetching API page %d from %s", page, endpoint)
        resp = session.get(endpoint, params={"page": page, "limit": 50}, timeout=15)
        resp.raise_for_status()
        payload = resp.json()
        items = payload.get("data", payload) if isinstance(payload, dict) else payload
        if not items:
            break
        results.extend(items)
        if isinstance(payload, dict) and not payload.get("has_more", False):
            break
        time.sleep(delay_seconds)
    return results


def export_excel(records: list[dict[str, Any]], output_path: Path) -> None:
    wb = openpyxl.Workbook()

    navy = "1B365D"
    alt_fill_hex = "F4F7FA"
    border_hex = "D9E1E8"

    header_fill = PatternFill(start_color=navy, end_color=navy, fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    alt_fill = PatternFill(start_color=alt_fill_hex, end_color=alt_fill_hex, fill_type="solid")
    thin_border = Border(
        left=Side(style="thin", color=border_hex),
        right=Side(style="thin", color=border_hex),
        top=Side(style="thin", color=border_hex),
        bottom=Side(style="thin", color=border_hex),
    )

    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_sum.views.sheetView[0].showGridLines = True
    ws_sum.page_setup.orientation = "landscape"
    ws_sum.sheet_properties.pageSetUpPr.fitToPage = True

    ws_sum.merge_cells("A1:C1")
    ws_sum["A1"] = "API Extraction Executive Summary"
    ws_sum["A1"].font = Font(name="Calibri", size=15, bold=True, color=navy)
    ws_sum.row_dimensions[1].height = 28

    last_data_row = len(records) + 1
    summary_headers = ["Metric", "Value", "Notes"]
    for col_idx, text in enumerate(summary_headers, start=1):
        c = ws_sum.cell(row=3, column=col_idx, value=text)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="right" if col_idx == 2 else "left", vertical="center")
    ws_sum.row_dimensions[3].height = 22

    summary_rows = [
        ("Total Records Extracted", f"=COUNTA(Data!A2:A{last_data_row})", "Unique order IDs", "#,##0"),
        ("Total Units Sold", f"=SUM(Data!E2:E{last_data_row})", "Sum across all categories", "#,##0"),
        ("Total Gross Revenue", f"=SUM(Data!G2:G{last_data_row})", "Units x Unit Price", "$#,##0.00"),
        ("Completed Revenue", f"=SUMIF(Data!H2:H{last_data_row},\"Completed\",Data!G2:G{last_data_row})", "Filtered by Completed status", "$#,##0.00"),
        ("Average Order Value", f"=AVERAGE(Data!G2:G{last_data_row})", "Mean line-item total", "$#,##0.00"),
    ]

    for idx, (label, formula, note, num_fmt) in enumerate(summary_rows, start=4):
        ws_sum.cell(row=idx, column=1, value=label)
        val_cell = ws_sum.cell(row=idx, column=2, value=formula)
        val_cell.number_format = num_fmt
        ws_sum.cell(row=idx, column=3, value=note)
        for col_idx in range(1, 4):
            c = ws_sum.cell(row=idx, column=col_idx)
            c.border = thin_border
            if idx % 2 == 0:
                c.fill = alt_fill
            c.alignment = Alignment(horizontal="right" if col_idx == 2 else "left", vertical="center")

    ws_data = wb.create_sheet("Data")
    ws_data.views.sheetView[0].showGridLines = True
    ws_data.freeze_panes = "A2"
    ws_data.page_setup.orientation = "landscape"
    ws_data.sheet_properties.pageSetUpPr.fitToPage = True

    data_headers = ["Order ID", "Date", "Region", "Category", "Units", "Unit Price", "Line Total", "Status"]
    for col_idx, text in enumerate(data_headers, start=1):
        c = ws_data.cell(row=1, column=col_idx, value=text)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="right" if col_idx in (5, 6, 7) else "left", vertical="center")
    ws_data.row_dimensions[1].height = 22

    for row_idx, rec in enumerate(records, start=2):
        values = [
            rec.get("id", ""),
            rec.get("date", ""),
            rec.get("region", ""),
            rec.get("category", ""),
            int(rec.get("units", 0)),
            float(rec.get("unit_price", 0.0)),
            f"=E{row_idx}*F{row_idx}",
            rec.get("status", ""),
        ]
        for col_idx, val in enumerate(values, start=1):
            c = ws_data.cell(row=row_idx, column=col_idx, value=val)
            c.border = thin_border
            if row_idx % 2 == 0:
                c.fill = alt_fill
            if col_idx == 5:
                c.number_format = "#,##0"
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif col_idx in (6, 7):
                c.number_format = "$#,##0.00"
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif col_idx == 8:
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center")

    for ws in (ws_sum, ws_data):
        for col in ws.columns:
            max_len = 0
            for cell in col:
                if ws is ws_sum and cell.row == 1:
                    continue
                val = str(cell.value) if cell.value is not None else ""
                if not val.startswith("="):
                    max_len = max(max_len, len(val))
            col_letter = get_column_letter(col[0].column)
            ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 38)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(output_path))


def main() -> None:
    parser = argparse.ArgumentParser(description="Export paginated JSON API data to a formatted Excel workbook.")
    parser.add_argument("--endpoint", default="", help="REST API endpoint URL")
    parser.add_argument("--max-pages", type=int, default=5, help="Max API pages to fetch")
    parser.add_argument("--output", type=Path, default=Path("sample_report.xlsx"), help="Output .xlsx path")
    parser.add_argument("--demo", action="store_true", help="Run offline with built-in sample JSON records")
    args = parser.parse_args()

    if args.demo or not args.endpoint:
        logger.info("Running in offline --demo mode.")
        records = DEMO_RECORDS
    else:
        records = fetch_paginated_api(args.endpoint, max_pages=args.max_pages)

    export_excel(records, args.output)
    logger.info("Exported %d records to %s", len(records), args.output)


if __name__ == "__main__":
    main()
