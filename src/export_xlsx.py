from __future__ import annotations

import argparse
import json
import logging
import re
import sqlite3
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.worksheet.worksheet import Worksheet

from src.models import AppConfig, InvoiceRecord, configure_logging, load_config

logger = logging.getLogger(__name__)

_FORMULA_PREFIXES = ("=", "+", "-", "@")
_INVALID_SHEET_CHARS = re.compile(r"[\[\]:*?/\\]")


def sanitize_cell_value(value: Any) -> Any:
    if isinstance(value, str) and value.startswith(_FORMULA_PREFIXES):
        return f"'{value}"
    return value


def unique_sheet_name(wb: Workbook, raw_name: str) -> str:
    cleaned = _INVALID_SHEET_CHARS.sub("", raw_name).strip() or "Sheet"
    base = cleaned[:31]
    existing_lower = {name.lower() for name in wb.sheetnames}
    if base.lower() not in existing_lower:
        return base
    idx = 2
    while True:
        suffix = f"_{idx}"
        candidate = f"{base[: 31 - len(suffix)]}{suffix}"
        if candidate.lower() not in existing_lower:
            return candidate
        idx += 1


def format_worksheet(ws: Worksheet, max_width: int) -> None:
    if ws.max_row >= 1:
        for cell in ws[1]:
            cell.font = Font(bold=True)
        ws.freeze_panes = "A2"
    if ws.max_row >= 1 and ws.max_column >= 1:
        ws.auto_filter.ref = ws.dimensions
    for col in ws.columns:
        col_letter = col[0].column_letter
        longest = max((len(str(c.value or "")) for c in col), default=8)
        ws.column_dimensions[col_letter].width = min(max(longest + 2, 10), max_width)


_format_worksheet = format_worksheet


def _load_valid_records(config: AppConfig) -> list[InvoiceRecord]:
    db_path = config.database.path
    table = config.database.table_name
    if db_path.exists():
        with sqlite3.connect(db_path) as conn:
            exists = conn.execute(
                "SELECT 1 FROM sqlite_master WHERE type='table' AND name=?",
                (table,),
            ).fetchone()
            if exists:
                conn.row_factory = sqlite3.Row
                rows = conn.execute(f"SELECT * FROM {table}").fetchall()
                records: list[InvoiceRecord] = []
                for row in rows:
                    payload = dict(row)
                    payload["line_items"] = json.loads(str(payload["line_items"]))
                    payload["extracted_via_ocr"] = bool(payload["extracted_via_ocr"])
                    records.append(InvoiceRecord(**payload))
                return records

    if config.output.structured_json.exists():
        raw_items = json.loads(config.output.structured_json.read_text(encoding="utf-8"))
        return [InvoiceRecord(**item) for item in raw_items]
    return []


def _load_rejects_summary(config: AppConfig) -> tuple[int, list[str]]:
    rejects_path = config.output.rejects_csv
    if not rejects_path.exists():
        return 0, []
    df = pd.read_csv(rejects_path)
    sources = df["source_file"].dropna().astype(str).tolist() if "source_file" in df.columns else []
    return len(df), sources


def export_structured(config: AppConfig) -> Path:
    records = _load_valid_records(config)
    rejected_count, reject_sources = _load_rejects_summary(config)
    valid_count = len(records)

    wb = Workbook()
    ws_valid = wb.active
    ws_valid.title = unique_sheet_name(wb, config.export.valid_sheet_name)

    headers = list(InvoiceRecord.model_fields.keys())
    ws_valid.append([sanitize_cell_value(h) for h in headers])

    for row_idx, rec in enumerate(records, start=2):
        row_values: list[Any] = [
            sanitize_cell_value(rec.invoice_number),
            rec.invoice_date,
            sanitize_cell_value(rec.vendor_name),
            sanitize_cell_value(rec.currency),
            float(rec.subtotal),
            float(rec.tax),
            float(rec.total_amount),
            sanitize_cell_value(json.dumps([item.model_dump(mode="json") for item in rec.line_items])),
            sanitize_cell_value(rec.source_file),
            bool(rec.extracted_via_ocr),
        ]
        ws_valid.append(row_values)

        ws_valid.cell(row=row_idx, column=1).number_format = "@"
        ws_valid.cell(row=row_idx, column=2).number_format = "yyyy-mm-dd"
        for col_idx in (5, 6, 7):
            ws_valid.cell(row=row_idx, column=col_idx).number_format = "#,##0.00"

    _format_worksheet(ws_valid, config.export.max_column_width)
    logger.info("Exported sheet '%s' (%d row(s)) to %s", ws_valid.title, valid_count, config.export.valid_xlsx)

    ws_summary = wb.create_sheet(title=unique_sheet_name(wb, config.export.summary_sheet_name))
    source_files = ", ".join(sorted({rec.source_file for rec in records} | set(reject_sources)))
    summary_rows: list[tuple[str, Any]] = [
        ("total_extracted", valid_count + rejected_count),
        ("valid", valid_count),
        ("rejected", rejected_count),
        ("export_timestamp", datetime.now().replace(microsecond=0)),
        ("source_files", sanitize_cell_value(source_files)),
    ]
    ws_summary.append(["Metric", "Value"])
    for idx, (metric, val) in enumerate(summary_rows, start=2):
        ws_summary.append([metric, val])
        if isinstance(val, datetime):
            ws_summary.cell(row=idx, column=2).number_format = "yyyy-mm-dd hh:mm:ss"

    _format_worksheet(ws_summary, config.export.max_column_width)
    logger.info("Exported sheet '%s' (%d row(s)) to %s", ws_summary.title, len(summary_rows), config.export.valid_xlsx)

    config.export.valid_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(config.export.valid_xlsx)
    return config.export.valid_xlsx


def _parse_raw_cell(cell: Any) -> Any:
    if cell is None:
        return ""
    text = str(cell).strip()
    if not text:
        return ""
    if re.fullmatch(r"[1-9]\d*(?:\.\d+)?|0(?:\.\d+)?", text):
        return float(text) if "." in text else int(text)
    return sanitize_cell_value(text)


def export_raw(config: AppConfig) -> Path:
    pdf_files = sorted(config.source.input_dir.glob(config.source.file_glob))
    wb = Workbook()
    wb.remove(wb.active)

    for pdf_path in pdf_files:
        with pdfplumber.open(pdf_path) as pdf:
            for page_num, page in enumerate(pdf.pages, start=1):
                tables = page.extract_tables() or []
                if tables:
                    for t_idx, table in enumerate(tables, start=1):
                        sheet_title = unique_sheet_name(wb, f"p{page_num}_t{t_idx}")
                        ws = wb.create_sheet(title=sheet_title)
                        exported_rows = 0
                        for row in table:
                            if not row or all(not str(c or "").strip() for c in row):
                                continue
                            ws.append([_parse_raw_cell(c) for c in row])
                            exported_rows += 1
                        _format_worksheet(ws, config.export.max_column_width)
                        logger.info(
                            "Exported sheet '%s' (%d row(s)) from %s to %s",
                            sheet_title,
                            max(exported_rows - 1, 0),
                            pdf_path.name,
                            config.export.raw_xlsx,
                        )
                else:
                    sheet_title = unique_sheet_name(wb, f"p{page_num}_text")
                    ws = wb.create_sheet(title=sheet_title)
                    ws.append(["Line", "Text"])
                    lines = [ln.strip() for ln in (page.extract_text() or "").splitlines() if ln.strip()]
                    for ln_no, line in enumerate(lines, start=1):
                        ws.append([ln_no, sanitize_cell_value(line)])
                    _format_worksheet(ws, config.export.max_column_width)
                    logger.info(
                        "Exported sheet '%s' (%d row(s)) from %s to %s",
                        sheet_title,
                        len(lines),
                        pdf_path.name,
                        config.export.raw_xlsx,
                    )

    if not wb.sheetnames:
        ws = wb.create_sheet(title="Empty")
        ws.append(["Message"])
        ws.append(["No PDF files found"])
        _format_worksheet(ws, config.export.max_column_width)

    config.export.raw_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(config.export.raw_xlsx)
    return config.export.raw_xlsx


def export_xlsx(config: AppConfig, mode: str | None = None) -> list[Path]:
    selected = (mode or config.export.mode).lower()
    outputs: list[Path] = []
    if selected in ("structured", "both"):
        outputs.append(export_structured(config))
    if selected in ("raw", "both"):
        outputs.append(export_raw(config))
    if selected not in ("structured", "raw", "both"):
        raise ValueError(f"Unsupported export mode: {selected!r}")
    return outputs


def main() -> None:
    parser = argparse.ArgumentParser(description="Export ETL records or raw PDF tables to XLSX.")
    parser.add_argument(
        "--mode",
        choices=["structured", "raw", "both"],
        default=None,
        help="Export mode (defaults to config.yaml export.mode).",
    )
    parser.add_argument("--config", default=None, help="Optional path to config.yaml.")
    args = parser.parse_args()

    cfg = load_config(args.config)
    configure_logging(cfg.logging.level)
    export_xlsx(cfg, mode=args.mode)


if __name__ == "__main__":
    main()
