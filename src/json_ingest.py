from __future__ import annotations

import argparse
import json
import logging
import math
import re
from datetime import date, datetime
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import Workbook

from src.export_xlsx import format_worksheet, sanitize_cell_value, unique_sheet_name
from src.models import AppConfig, RejectRecord, configure_logging, load_config

logger = logging.getLogger(__name__)

_DATE_FORMATS = ("%Y-%m-%d", "%Y/%m/%d", "%d-%m-%Y", "%m/%d/%Y", "%d/%m/%Y")
_DATETIME_FORMATS = ("%Y-%m-%dT%H:%M:%SZ", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M:%S")
_LEADING_ZERO_RE = re.compile(r"0\d+(?:[.\-/]\d+)*")
_NUMERIC_RE = re.compile(r"-?(?:0|[1-9]\d*)(?:\.\d+)?")


def flatten_dict(obj: dict[str, Any], sep: str = ".", prefix: str = "") -> dict[str, Any]:
    out: dict[str, Any] = {}
    for k, v in obj.items():
        key = f"{prefix}{sep}{k}" if prefix else str(k)
        if isinstance(v, dict):
            if v:
                out.update(flatten_dict(v, sep=sep, prefix=key))
            else:
                out[key] = None
        elif isinstance(v, list):
            out[key] = json.dumps(v, ensure_ascii=False)
        else:
            out[key] = v
    return out


_flatten_dict = flatten_dict


def is_text_column(col_name: str, values: list[Any], patterns: list[str]) -> bool:
    tokens = [t for t in re.split(r"[._\-\s]+", col_name.lower()) if t]
    for pat in patterns:
        p = pat.lower()
        if p in tokens or col_name.lower() == p:
            return True
        if p in {"code", "pin", "phone"} and any(t.endswith(p) for t in tokens):
            return True
    return any(isinstance(v, str) and _LEADING_ZERO_RE.fullmatch(v.strip()) for v in values)


_is_text_column = is_text_column


def coerce_value(value: Any, force_text: bool = False) -> tuple[Any, str | None]:
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return None, None
    try:
        if pd.isna(value):
            return None, None
    except (TypeError, ValueError):
        pass

    if force_text:
        return sanitize_cell_value(str(value)), "@"
    if isinstance(value, bool):
        return value, None
    if isinstance(value, (int, float)):
        return value, None
    if isinstance(value, datetime):
        return value.replace(tzinfo=None), "yyyy-mm-dd hh:mm:ss"
    if isinstance(value, date):
        return value, "yyyy-mm-dd"

    text = str(value).strip()
    if not text:
        return None, None
    if _LEADING_ZERO_RE.fullmatch(text):
        return sanitize_cell_value(text), "@"
    if _NUMERIC_RE.fullmatch(text):
        if "." in text:
            decimals = len(text.split(".", 1)[1])
            fmt = "0." + ("0" * min(decimals, 6))
            return float(text), fmt
        return int(text), None

    for fmt in _DATETIME_FORMATS:
        try:
            return datetime.strptime(text, fmt).replace(tzinfo=None), "yyyy-mm-dd hh:mm:ss"
        except ValueError:
            continue
    for fmt in _DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date(), "yyyy-mm-dd"
        except ValueError:
            continue

    return sanitize_cell_value(str(value)), None


_coerce_value = coerce_value


def record_rejects(rejects: list[RejectRecord], processed_files: set[str], rejects_path: Path) -> None:
    rejects_path.parent.mkdir(parents=True, exist_ok=True)
    columns = ["source_file", "invoice_number", "reason", "raw_excerpt"]
    existing: list[dict[str, Any]] = []
    if rejects_path.exists():
        df = pd.read_csv(rejects_path)
        existing = [
            row for row in df.to_dict(orient="records")
            if str(row.get("source_file", "")) not in processed_files
        ]
    combined = existing + [r.model_dump() for r in rejects]
    pd.DataFrame(combined, columns=columns).to_csv(rejects_path, index=False)


_record_rejects = record_rejects


def ingest_json_file(json_path: Path, config: AppConfig) -> Path | None:
    raw_text = json_path.read_text(encoding="utf-8")
    try:
        payload = json.loads(raw_text)
    except json.JSONDecodeError as exc:
        raise ValueError(f"Invalid JSON: {exc}") from exc

    if not isinstance(payload, dict) or "data" not in payload:
        raise ValueError("Missing top-level 'data' key")
    data_list = payload["data"]
    if not isinstance(data_list, list):
        raise ValueError("Top-level 'data' must be a list")
    if any(not isinstance(item, dict) for item in data_list):
        raise ValueError("All elements in 'data' must be JSON objects")

    sep = config.json_ingest.flatten_separator
    flattened = [_flatten_dict(item, sep=sep) for item in data_list]
    columns = list(dict.fromkeys(k for rec in flattened for k in rec))
    df = pd.DataFrame(flattened, columns=columns, dtype=object)

    if len(data_list) == 0:
        logger.warning("Empty 'data' list in %s; writing headers-only Data sheet", json_path.name)

    expected_total = payload.get("total_records")
    if expected_total is not None and expected_total != len(data_list):
        validation_status = f"MISMATCH (expected={expected_total}, actual={len(data_list)})"
        logger.warning("total_records mismatch in %s: %s", json_path.name, validation_status)
    elif expected_total is not None:
        validation_status = f"MATCH ({len(data_list)})"
    else:
        validation_status = "NOT_PROVIDED"

    wb = Workbook()
    ws_data = wb.active
    ws_data.title = unique_sheet_name(wb, "Data")

    if columns:
        ws_data.append([sanitize_cell_value(col) for col in columns])
        text_flags = {
            col: _is_text_column(col, df[col].tolist(), config.json_ingest.text_columns)
            for col in columns
        }
        for row_idx, record in enumerate(df.to_dict(orient="records"), start=2):
            row_vals: list[Any] = []
            formats: list[str | None] = []
            for col in columns:
                val, num_fmt = _coerce_value(record.get(col), force_text=text_flags[col])
                row_vals.append(val)
                formats.append(num_fmt)
            ws_data.append(row_vals)
            for col_idx, num_fmt in enumerate(formats, start=1):
                if num_fmt:
                    ws_data.cell(row=row_idx, column=col_idx).number_format = num_fmt

    format_worksheet(ws_data, config.json_ingest.max_column_width)

    meta_raw = {k: v for k, v in payload.items() if k != "data"}
    flat_meta = _flatten_dict(meta_raw, sep=sep)
    flat_meta["validation.total_records"] = validation_status

    ws_meta = wb.create_sheet(title=unique_sheet_name(wb, "Metadata"))
    ws_meta.append(["Key", "Value"])
    for row_idx, (k, v) in enumerate(flat_meta.items(), start=2):
        force_txt = _is_text_column(k, [v], config.json_ingest.text_columns)
        val, num_fmt = _coerce_value(v, force_text=force_txt)
        ws_meta.append([sanitize_cell_value(k), val])
        if num_fmt:
            ws_meta.cell(row=row_idx, column=2).number_format = num_fmt
    format_worksheet(ws_meta, config.json_ingest.max_column_width)

    ws_summary = wb.create_sheet(title=unique_sheet_name(wb, "Summary"))
    ws_summary.append(["Metric", "Value"])
    summary_rows: list[tuple[str, Any]] = [
        ("source_file", json_path.name),
        ("rows", len(df)),
        ("columns", len(columns)),
        ("total_records_validation", validation_status),
        ("export_timestamp", datetime.now().replace(microsecond=0)),
    ]
    for col in columns:
        summary_rows.append((f"nulls.{col}", int(df[col].isna().sum())))

    for row_idx, (metric, val) in enumerate(summary_rows, start=2):
        coerced, num_fmt = _coerce_value(val)
        ws_summary.append([sanitize_cell_value(metric), coerced])
        if num_fmt:
            ws_summary.cell(row=row_idx, column=2).number_format = num_fmt
    format_worksheet(ws_summary, config.json_ingest.max_column_width)

    out_path = config.json_ingest.output_dir / f"{json_path.stem}.xlsx"
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    logger.info("Exported %s -> %s (%d row(s), %d column(s))", json_path.name, out_path, len(df), len(columns))
    return out_path


def ingest_all_jsons(config: AppConfig, file_name: str | None = None) -> tuple[list[Path], list[RejectRecord]]:
    if file_name:
        candidate = Path(file_name)
        target = candidate if candidate.is_absolute() or candidate.exists() else config.source.input_dir / candidate
        json_files = [target]
    else:
        json_files = sorted(config.source.input_dir.glob(config.json_ingest.input_glob))

    outputs: list[Path] = []
    rejects: list[RejectRecord] = []
    processed_names = {p.name for p in json_files}

    for json_path in json_files:
        try:
            out_path = ingest_json_file(json_path, config)
            if out_path is not None:
                outputs.append(out_path)
        except (ValueError, OSError) as exc:
            reason = str(exc)
            excerpt = ""
            if json_path.exists():
                excerpt = " ".join(json_path.read_text(encoding="utf-8", errors="replace").split())[:200]
            rejects.append(
                RejectRecord(
                    source_file=json_path.name,
                    invoice_number="",
                    reason=reason,
                    raw_excerpt=excerpt,
                )
            )
            logger.warning("Rejected JSON %s: %s", json_path.name, reason)

    _record_rejects(rejects, processed_names, config.output.rejects_csv)
    return outputs, rejects


def main() -> None:
    parser = argparse.ArgumentParser(description="Convert JSON files with a 'data' array into XLSX.")
    parser.add_argument("--file", default=None, help="Optional JSON filename in input_dir (default: all *.json).")
    parser.add_argument("--config", default=None, help="Optional path to config.yaml.")
    args = parser.parse_args()

    cfg = load_config(args.config)
    configure_logging(cfg.logging.level)
    ingest_all_jsons(cfg, file_name=args.file)


if __name__ == "__main__":
    main()
