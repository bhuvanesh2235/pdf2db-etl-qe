from __future__ import annotations

import json
import logging
import re
from pathlib import Path
from typing import Any

import pandas as pd
from pydantic import ValidationError

from src.models import AppConfig, InvoiceRecord, RejectRecord

logger = logging.getLogger(__name__)

_LABEL_PATTERNS: dict[str, list[str]] = {
    "invoice_number": [r"\bInvoice\s*(?:Number|No\.?|#)\s*[:\-]?\s*([A-Za-z0-9\-_/]+)"],
    "invoice_date": [
        r"\bInvoice\s*Date\s*[:\-]?\s*([A-Za-z0-9,/\-\s]+?)(?=\n|$)",
        r"\b(?:Issue\s*)?Date\s*[:\-]?\s*([A-Za-z0-9,/\-\s]+?)(?=\n|$)",
    ],
    "vendor_name": [
        r"\b(?:Vendor|From|Supplier)\s*[:\-]\s*(.+?)(?=\s+Order\s+Number|\n|$)",
        r"\b(?:Vendor|From|Supplier)\s*[:\-]?\s*\n\s*(.+?)(?=\s+Order\s+Number|\n|$)",
    ],
    "currency": [r"\bCurrency\s*[:\-]?\s*([A-Za-z]{3})"],
    "subtotal": [r"\bSub\s*total\s*[:\-]?\s*([$€£]?\s*[\d,]+\.\d{2})"],
    "tax": [r"\bTax(?:\s*\([^)]*\))?\s*[:\-]?\s*([$€£]?\s*[\d,]+\.\d{2})"],
    "total_amount": [r"\bTotal(?:\s*Amount)?\s*[:\-]?\s*([$€£]?\s*[\d,]+\.\d{2})"],
}


def _match_field(text: str, patterns: list[str]) -> str | None:
    for pattern in patterns:
        match = re.search(pattern, text, flags=re.IGNORECASE | re.MULTILINE)
        if match:
            return match.group(1).strip()
    return None


def _extract_kv_from_tables(tables: list[list[list[str | None]]]) -> dict[str, str]:
    kv_aliases = {
        "invoice number": "invoice_number",
        "invoice no": "invoice_number",
        "invoice date": "invoice_date",
        "issue date": "invoice_date",
        "sub total": "subtotal",
        "subtotal": "subtotal",
        "tax": "tax",
        "total": "total_amount",
        "total amount": "total_amount",
    }
    found: dict[str, str] = {}
    for table in tables:
        for row in table:
            cells = [str(c or "").strip() for c in row if str(c or "").strip()]
            if len(cells) == 2:
                key = re.sub(r"[:\s]+", " ", cells[0].lower()).strip()
                if key in kv_aliases:
                    found.setdefault(kv_aliases[key], cells[1])
    return found


def _parse_line_items_from_tables(tables: list[list[list[str | None]]]) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    for table in tables:
        header_idx: int | None = None
        headers: list[str] = []
        for idx, row in enumerate(table):
            row_headers = [str(cell or "").strip().lower() for cell in row]
            has_desc = any(k in h for h in row_headers for k in ("desc", "item", "service", "product"))
            has_num = any(k in h for h in row_headers for k in ("qty", "quant", "hrs", "price", "rate", "amount", "total"))
            if has_desc and has_num:
                header_idx = idx
                headers = row_headers
                break
        if header_idx is None:
            continue

        idx_map = {
            "description": next(
                (i for i, h in enumerate(headers) if any(k in h for k in ("desc", "item", "service", "product"))),
                0,
            ),
            "quantity": next((i for i, h in enumerate(headers) if any(k in h for k in ("qty", "quant", "hrs"))), 1),
            "unit_price": next((i for i, h in enumerate(headers) if any(k in h for k in ("unit", "price", "rate"))), 2),
            "amount": next((i for i, h in enumerate(headers) if any(k in h for k in ("amount", "total"))), 3),
        }
        for row in table[header_idx + 1 :]:
            if not row or all(not str(c or "").strip() for c in row):
                continue
            desc = str(row[idx_map["description"]] or "").strip() if idx_map["description"] < len(row) else ""
            qty = str(row[idx_map["quantity"]] or "").strip() if idx_map["quantity"] < len(row) else ""
            price = str(row[idx_map["unit_price"]] or "").strip() if idx_map["unit_price"] < len(row) else ""
            amt = str(row[idx_map["amount"]] or "").strip() if idx_map["amount"] < len(row) else ""
            if not desc or not qty or not amt:
                continue
            items.append({
                "description": desc,
                "quantity": qty,
                "unit_price": price,
                "amount": amt,
            })
    return items


def _parse_line_items_from_text(text: str) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    pattern = re.compile(
        r"^(.+?)\s+(\d+(?:\.\d+)?)\s+([$€£]?[\d,]+\.\d{2})\s+([$€£]?[\d,]+\.\d{2})$",
        flags=re.MULTILINE,
    )
    for desc, qty, price, amt in pattern.findall(text):
        if any(k in desc.lower() for k in ("subtotal", "tax", "total", "description")):
            continue
        items.append({
            "description": desc.strip(),
            "quantity": qty,
            "unit_price": price,
            "amount": amt,
        })
    return items


def parse_raw_invoice(raw: dict[str, Any]) -> dict[str, Any]:
    text = raw.get("text", "")
    tables = raw.get("tables", [])
    candidate: dict[str, Any] = {
        "source_file": raw.get("source_file", ""),
        "extracted_via_ocr": bool(raw.get("extracted_via_ocr", False)),
    }
    table_kv = _extract_kv_from_tables(tables)
    for field, patterns in _LABEL_PATTERNS.items():
        value = table_kv.get(field) or _match_field(text, patterns)
        if value is not None:
            candidate[field] = value

    line_items = _parse_line_items_from_tables(tables) or _parse_line_items_from_text(text)
    candidate["line_items"] = line_items
    return candidate


def transform_records(
    raw_records: list[dict[str, Any]],
    config: AppConfig,
) -> tuple[list[InvoiceRecord], list[RejectRecord]]:
    valid: list[InvoiceRecord] = []
    rejects: list[RejectRecord] = []

    for raw in raw_records:
        source_file = str(raw.get("source_file", "unknown"))
        candidate = parse_raw_invoice(raw)
        try:
            record = InvoiceRecord(**candidate)
            valid.append(record)
        except (ValidationError, ValueError) as exc:
            rejects.append(
                RejectRecord(
                    source_file=source_file,
                    invoice_number=str(candidate.get("invoice_number", "")),
                    reason=str(exc).replace("\n", "; "),
                    raw_excerpt=" ".join(raw.get("text", "").split())[:200],
                )
            )
            logger.warning("Rejected record from %s: %s", source_file, exc)

    _write_outputs(valid, rejects, config)
    logger.info("Transformed %d valid record(s), %d reject(s)", len(valid), len(rejects))
    return valid, rejects


def _write_outputs(
    valid: list[InvoiceRecord],
    rejects: list[RejectRecord],
    config: AppConfig,
) -> None:
    config.output.dir.mkdir(parents=True, exist_ok=True)

    json_payload = [rec.model_dump(mode="json") for rec in valid]
    config.output.structured_json.write_text(
        json.dumps(json_payload, indent=2),
        encoding="utf-8",
    )

    csv_columns = [
        "invoice_number",
        "invoice_date",
        "vendor_name",
        "currency",
        "subtotal",
        "tax",
        "total_amount",
        "line_items",
        "source_file",
        "extracted_via_ocr",
    ]
    csv_rows = [
        {**row, "line_items": json.dumps(row["line_items"])}
        for row in json_payload
    ]
    pd.DataFrame(csv_rows, columns=csv_columns).to_csv(config.output.structured_csv, index=False)

    reject_columns = ["source_file", "invoice_number", "reason", "raw_excerpt"]
    reject_rows = [r.model_dump() for r in rejects]
    pd.DataFrame(reject_rows, columns=reject_columns).to_csv(config.output.rejects_csv, index=False)
