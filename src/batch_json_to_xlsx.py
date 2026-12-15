from __future__ import annotations

import argparse
import fnmatch
import json
import logging
import re
import sys
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd

from src.export_xlsx import format_worksheet, sanitize_cell_value, unique_sheet_name
from src.json_ingest import coerce_value, flatten_dict, is_text_column, record_rejects
from src.models import AppConfig, RejectRecord, configure_logging, load_config

logger = logging.getLogger(__name__)

_SUMMARY_COLUMNS = [
    "file_name",
    "sheet_name",
    "status",
    "rows_expected",
    "rows_written",
    "columns_expected",
    "columns_written",
    "total_records_in_file",
    "count_match",
    "reason",
]


def _natural_key(path: Path) -> list[int | str]:
    return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r"(\d+)", path.name)]


def discover_json_files(input_dir: Path, file_pattern: str = "*.json") -> list[Path]:
    pattern = file_pattern.lower()
    files = [
        p for p in input_dir.iterdir()
        if p.is_file() and fnmatch.fnmatch(p.name.lower(), pattern)
    ]
    return sorted(files, key=_natural_key)


def _normalize_records(data_list: list[Any], file_name: str, sep: str) -> list[dict[str, Any]]:
    normalized: list[dict[str, Any]] = []
    for idx, item in enumerate(data_list):
        if isinstance(item, dict):
            normalized.append(flatten_dict(item, sep=sep))
        else:
            logger.warning("Non-dict element at data[%d] in %s; storing under 'value'", idx, file_name)
            raw_val = json.dumps(item, ensure_ascii=False) if isinstance(item, list) else item
            normalized.append({"value": raw_val})
    return normalized


def _write_typed_sheet(
    writer: pd.ExcelWriter,
    sheet_name: str,
    df: pd.DataFrame,
    columns: list[str],
    config: AppConfig,
) -> None:
    df_headers = pd.DataFrame(columns=[sanitize_cell_value(c) for c in columns])
    df_headers.to_excel(writer, sheet_name=sheet_name, index=False)
    ws = writer.sheets[sheet_name]

    text_flags = {
        col: is_text_column(col, df[col].tolist(), config.json_ingest.text_columns)
        for col in columns
    }
    for row_idx, record in enumerate(df.to_dict(orient="records"), start=2):
        row_vals: list[Any] = []
        formats: list[str | None] = []
        for col in columns:
            val, num_fmt = coerce_value(record.get(col), force_text=text_flags[col])
            row_vals.append(val)
            formats.append(num_fmt)
        ws.append(row_vals)
        for col_idx, num_fmt in enumerate(formats, start=1):
            if num_fmt:
                ws.cell(row=row_idx, column=col_idx).number_format = num_fmt

    format_worksheet(ws, config.batch.max_column_width)


def reconcile_workbook(
    workbook_path: Path,
    summary_rows: list[dict[str, Any]],
    expected_headers_by_sheet: dict[str, list[Any]],
    summary_sheet_name: str = "Summary",
    max_column_width: int = 50,
) -> bool:
    wb = openpyxl.load_workbook(workbook_path)
    has_mismatch = False

    for row in summary_rows:
        if row["status"] == "skipped":
            continue
        sheet_name = row["sheet_name"]
        if sheet_name not in wb.sheetnames:
            row["rows_written"] = 0
            row["columns_written"] = 0
            row["status"] = "MISMATCH"
            row["count_match"] = "N"
            row["reason"] = f"Missing sheet '{sheet_name}' in output workbook"
            logger.error("%s: %s", row["file_name"], row["reason"])
            has_mismatch = True
            continue

        ws = wb[sheet_name]
        rows_written = max(ws.max_row - 1, 0)
        actual_headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
        cols_written = len(actual_headers)
        expected_headers = expected_headers_by_sheet[sheet_name]

        row["rows_written"] = rows_written
        row["columns_written"] = cols_written

        issues: list[str] = []
        if rows_written != row["rows_expected"]:
            issues.append(f"rows {rows_written}!={row['rows_expected']}")
        if cols_written != row["columns_expected"] or actual_headers != expected_headers:
            issues.append(f"columns {cols_written}!={row['columns_expected']}")

        if issues:
            has_mismatch = True
            row["status"] = "MISMATCH"
            row["count_match"] = "N"
            row["reason"] = "Reconciliation mismatch: " + "; ".join(issues)
            logger.error("%s (%s): %s", row["file_name"], sheet_name, row["reason"])
        else:
            total_in_file = row["total_records_in_file"]
            row["count_match"] = "Y" if (total_in_file is None or total_in_file == rows_written) else "N"

    if summary_sheet_name in wb.sheetnames:
        ws_summary = wb[summary_sheet_name]
        ws_summary.delete_rows(1, ws_summary.max_row)
        ws_summary.append(_SUMMARY_COLUMNS)
        for row in summary_rows:
            ws_summary.append([sanitize_cell_value(row[col]) for col in _SUMMARY_COLUMNS])
        format_worksheet(ws_summary, max_column_width)

    wb.save(workbook_path)
    return not has_mismatch


def batch_json_to_xlsx(
    input_dir: Path,
    config: AppConfig,
    output_path: Path | None = None,
) -> tuple[Path, list[dict[str, Any]], list[RejectRecord]]:
    if not input_dir.exists() or not input_dir.is_dir():
        raise FileNotFoundError(f"Input folder does not exist or is not a directory: {input_dir}")

    target_output = (output_path or config.batch.output_path).resolve()
    target_output.parent.mkdir(parents=True, exist_ok=True)

    json_files = discover_json_files(input_dir, config.batch.file_pattern)
    summary_rows: list[dict[str, Any]] = []
    expected_headers_by_sheet: dict[str, list[Any]] = {}
    rejects: list[RejectRecord] = []
    processed_names = {p.name for p in json_files}
    sep = config.json_ingest.flatten_separator

    processed_count = 0
    skipped_count = 0

    with pd.ExcelWriter(target_output, engine="openpyxl") as writer:
        wb = writer.book
        ws_summary = None
        if config.batch.summary_sheet:
            ws_summary = wb.create_sheet(title=config.batch.summary_sheet_name)

        for json_path in json_files:
            expected_total: Any = None
            raw_excerpt = ""
            try:
                raw_text = json_path.read_text(encoding="utf-8")
                raw_excerpt = " ".join(raw_text.split())[:200]
                payload = json.loads(raw_text)
                if not isinstance(payload, dict) or "data" not in payload:
                    raise ValueError("Missing top-level 'data' key")
                expected_total = payload.get("total_records")
                data_list = payload["data"]
                if not isinstance(data_list, list):
                    raise ValueError("Top-level 'data' must be a list")

                if len(data_list) == 0:
                    meta_cols = payload.get("columns")
                    if isinstance(meta_cols, list) and meta_cols and all(isinstance(c, str) for c in meta_cols):
                        columns = list(dict.fromkeys(meta_cols))
                        df = pd.DataFrame(columns=columns, dtype=object)
                    else:
                        raise ValueError("Empty 'data' list with no determinable columns")
                else:
                    flattened = _normalize_records(data_list, json_path.name, sep)
                    columns = list(dict.fromkeys(k for rec in flattened for k in rec))
                    df = pd.DataFrame(flattened, columns=columns, dtype=object)

                sheet_name = unique_sheet_name(wb, json_path.stem)
                _write_typed_sheet(writer, sheet_name, df, columns, config)
                expected_headers_by_sheet[sheet_name] = [sanitize_cell_value(c) for c in columns]

                reason = ""
                if expected_total is not None and expected_total != len(df):
                    reason = f"total_records mismatch (expected={expected_total}, actual={len(df)})"
                    logger.warning("%s: %s", json_path.name, reason)

                processed_count += 1
                summary_rows.append({
                    "file_name": json_path.name,
                    "sheet_name": sheet_name,
                    "status": "processed",
                    "rows_expected": len(df),
                    "rows_written": len(df),
                    "columns_expected": len(columns),
                    "columns_written": len(columns),
                    "total_records_in_file": expected_total,
                    "count_match": "Y" if not reason else "N",
                    "reason": reason,
                })
                logger.info(
                    "File %s -> sheet '%s' | rows=%d | cols=%d | status=processed",
                    json_path.name,
                    sheet_name,
                    len(df),
                    len(columns),
                )
            except (ValueError, OSError, json.JSONDecodeError) as exc:
                reason = str(exc)
                skipped_count += 1
                rejects.append(
                    RejectRecord(
                        source_file=json_path.name,
                        invoice_number="",
                        reason=reason,
                        raw_excerpt=raw_excerpt,
                    )
                )
                summary_rows.append({
                    "file_name": json_path.name,
                    "sheet_name": "",
                    "status": "skipped",
                    "rows_expected": 0,
                    "rows_written": 0,
                    "columns_expected": 0,
                    "columns_written": 0,
                    "total_records_in_file": expected_total,
                    "count_match": "N",
                    "reason": reason,
                })
                logger.warning("File %s | rows=0 | cols=0 | status=skipped | reason=%s", json_path.name, reason)

        if ws_summary is not None:
            ws_summary.append(_SUMMARY_COLUMNS)
            for row in summary_rows:
                ws_summary.append([sanitize_cell_value(row[col]) for col in _SUMMARY_COLUMNS])
            format_worksheet(ws_summary, config.batch.max_column_width)
        elif not wb.sheetnames:
            ws_empty = wb.create_sheet(title="Empty")
            ws_empty.append(["Message"])
            ws_empty.append(["No valid JSON files processed"])
            format_worksheet(ws_empty, config.batch.max_column_width)

    reconcile_workbook(
        target_output,
        summary_rows,
        expected_headers_by_sheet,
        summary_sheet_name=config.batch.summary_sheet_name,
        max_column_width=config.batch.max_column_width,
    )
    record_rejects(rejects, processed_names, config.output.rejects_csv)
    mismatch_count = sum(1 for r in summary_rows if r["status"] == "MISMATCH")
    logger.info(
        "Batch complete: files_found=%d processed=%d skipped=%d mismatched=%d",
        len(json_files),
        processed_count - mismatch_count,
        skipped_count,
        mismatch_count,
    )
    return target_output, summary_rows, rejects


def main() -> None:
    parser = argparse.ArgumentParser(description="Combine a folder of JSON files into one XLSX workbook.")
    parser.add_argument("--input", required=True, help="Input folder containing JSON files.")
    parser.add_argument("--output", default=None, help="Output XLSX path (default from config.yaml).")
    parser.add_argument("--config", default=None, help="Optional path to config.yaml.")
    args = parser.parse_args()

    cfg = load_config(args.config)
    configure_logging(cfg.logging.level)

    input_dir = Path(args.input).resolve()
    if not input_dir.exists() or not input_dir.is_dir():
        msg = f"Invalid input folder: {args.input}"
        logger.error(msg)
        print(f"Error: {msg}", file=sys.stderr)
        sys.exit(1)

    output_path = Path(args.output).resolve() if args.output else None
    _, summary_rows, _ = batch_json_to_xlsx(input_dir=input_dir, config=cfg, output_path=output_path)
    if any(r["status"] == "MISMATCH" for r in summary_rows):
        sys.exit(1)


if __name__ == "__main__":
    main()
