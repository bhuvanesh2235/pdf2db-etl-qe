from __future__ import annotations

from datetime import date, datetime
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd
import pdfplumber

from src.export_xlsx import export_xlsx, sanitize_cell_value, unique_sheet_name
from src.load import load_records
from src.models import AppConfig, InvoiceRecord
from src.transform import transform_records


def test_valid_xlsx_exists_and_opens(etl_result: dict[str, Any]) -> None:
    cfg: AppConfig = etl_result["config"]
    out_path = cfg.export.valid_xlsx
    assert out_path.exists()
    wb = openpyxl.load_workbook(out_path)
    assert cfg.export.valid_sheet_name in wb.sheetnames
    assert cfg.export.summary_sheet_name in wb.sheetnames


def test_valid_data_row_count_matches_db(etl_result: dict[str, Any], db_df: pd.DataFrame) -> None:
    cfg: AppConfig = etl_result["config"]
    wb = openpyxl.load_workbook(cfg.export.valid_xlsx)
    ws = wb[cfg.export.valid_sheet_name]
    assert ws.max_row - 1 == len(db_df)


def test_no_rejected_record_in_valid_xlsx(
    app_config: AppConfig,
    tmp_path: Path,
) -> None:
    cfg = app_config.model_copy(deep=True)
    cfg.output.dir = tmp_path
    cfg.output.structured_json = tmp_path / "structured.json"
    cfg.output.structured_csv = tmp_path / "structured.csv"
    cfg.output.rejects_csv = tmp_path / "rejects.csv"
    cfg.database.path = tmp_path / "etl.db"
    cfg.export.valid_xlsx = tmp_path / "valid_data.xlsx"

    mixed_raw = [
        {
            "source_file": "good.pdf",
            "text": (
                "Invoice Number: 00042\n"
                "Invoice Date: 2026-12-10\n"
                "Vendor: Valid Vendor\n"
                "Currency: USD\n"
                "Subtotal: $100.00\n"
                "Tax: $10.00\n"
                "Total Amount: $110.00\n"
                "ItemA 2 $50.00 $100.00"
            ),
            "tables": [],
            "extracted_via_ocr": False,
        },
        {
            "source_file": "bad.pdf",
            "text": "Invoice Number: INV-REJECT-999\nTotal Amount: $50.00",
            "tables": [],
            "extracted_via_ocr": False,
        },
    ]
    valid, rejects = transform_records(mixed_raw, cfg)
    assert len(valid) == 1 and len(rejects) == 1
    load_records(valid, cfg)
    export_xlsx(cfg, mode="structured")

    wb = openpyxl.load_workbook(cfg.export.valid_xlsx)
    ws = wb[cfg.export.valid_sheet_name]
    exported_ids = [ws.cell(row=r, column=1).value for r in range(2, ws.max_row + 1)]
    assert exported_ids == ["00042"]
    assert "INV-REJECT-999" not in exported_ids

    ws_sum = wb[cfg.export.summary_sheet_name]
    summary = {ws_sum.cell(row=r, column=1).value: ws_sum.cell(row=r, column=2).value for r in range(2, ws_sum.max_row + 1)}
    assert summary["valid"] == 1
    assert summary["rejected"] == 1
    assert summary["total_extracted"] == 2


def test_headers_match_pydantic_schema_order(etl_result: dict[str, Any]) -> None:
    cfg: AppConfig = etl_result["config"]
    wb = openpyxl.load_workbook(cfg.export.valid_xlsx)
    ws = wb[cfg.export.valid_sheet_name]
    headers = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
    assert headers == list(InvoiceRecord.model_fields.keys())


def test_column_data_types_and_formatting(etl_result: dict[str, Any]) -> None:
    cfg: AppConfig = etl_result["config"]
    wb = openpyxl.load_workbook(cfg.export.valid_xlsx)
    ws = wb[cfg.export.valid_sheet_name]

    assert ws.freeze_panes == "A2"
    assert ws.auto_filter.ref is not None
    for col in ws.columns:
        width = ws.column_dimensions[col[0].column_letter].width
        assert width is not None and width <= cfg.export.max_column_width

    for r in range(2, ws.max_row + 1):
        id_cell = ws.cell(row=r, column=1)
        date_cell = ws.cell(row=r, column=2)
        assert isinstance(id_cell.value, str)
        assert id_cell.number_format == "@"
        assert isinstance(date_cell.value, (date, datetime))
        assert date_cell.is_date
        for col_idx in (5, 6, 7):
            assert isinstance(ws.cell(row=r, column=col_idx).value, (int, float))


def test_summary_counts_equal_valid_plus_rejected(
    etl_result: dict[str, Any],
    db_df: pd.DataFrame,
    rejects_df: pd.DataFrame,
) -> None:
    cfg: AppConfig = etl_result["config"]
    wb = openpyxl.load_workbook(cfg.export.valid_xlsx)
    ws = wb[cfg.export.summary_sheet_name]
    summary = {ws.cell(row=r, column=1).value: ws.cell(row=r, column=2).value for r in range(2, ws.max_row + 1)}

    assert summary["valid"] == len(db_df)
    assert summary["rejected"] == len(rejects_df)
    assert summary["total_extracted"] == len(db_df) + len(rejects_df)


def test_rerun_idempotent_row_count(etl_result: dict[str, Any]) -> None:
    cfg: AppConfig = etl_result["config"]
    export_xlsx(cfg, mode="structured")
    first_rows = openpyxl.load_workbook(cfg.export.valid_xlsx)[cfg.export.valid_sheet_name].max_row

    export_xlsx(cfg, mode="structured")
    second_rows = openpyxl.load_workbook(cfg.export.valid_xlsx)[cfg.export.valid_sheet_name].max_row
    assert first_rows == second_rows


def test_raw_mode_sheets_per_table_page(etl_result: dict[str, Any]) -> None:
    cfg: AppConfig = etl_result["config"]
    export_xlsx(cfg, mode="raw")
    assert cfg.export.raw_xlsx.exists()

    wb = openpyxl.load_workbook(cfg.export.raw_xlsx)
    expected_table_pages = 0
    for pdf_path in sorted(cfg.source.input_dir.glob(cfg.source.file_glob)):
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                if page.extract_tables():
                    expected_table_pages += 1

    table_sheets = [name for name in wb.sheetnames if "_t" in name]
    assert len(table_sheets) >= expected_table_pages
    for name in wb.sheetnames:
        assert len(name) <= 31


def test_formula_injection_and_sheet_name_sanitization() -> None:
    assert sanitize_cell_value("=SUM(A1:A2)") == "'=SUM(A1:A2)"
    assert sanitize_cell_value("+1+1") == "'+1+1"
    assert sanitize_cell_value("-cmd") == "'-cmd"
    assert sanitize_cell_value("@SUM(1,2)") == "'@SUM(1,2)"
    assert sanitize_cell_value("Normal Text") == "Normal Text"

    wb = openpyxl.Workbook()
    s1 = unique_sheet_name(wb, "bad[name]:*?/\\very_long_sheet_title_12345")
    wb.create_sheet(title=s1)
    s2 = unique_sheet_name(wb, "bad[name]:*?/\\very_long_sheet_title_12345")
    assert len(s1) <= 31 and len(s2) <= 31
    assert s1 != s2
    for ch in "[]:*?/\\":
        assert ch not in s1 and ch not in s2
