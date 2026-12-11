from __future__ import annotations

import json
import logging
import re
import sqlite3
from typing import Any

from src.models import AppConfig, InvoiceRecord

logger = logging.getLogger(__name__)


def _safe_identifier(name: str) -> str:
    if not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", name):
        raise ValueError(f"Unsafe SQL identifier: {name!r}")
    return name


def load_records(records: list[InvoiceRecord], config: AppConfig) -> int:
    table = _safe_identifier(config.database.table_name)
    key_field = _safe_identifier(config.validation.key_field)
    config.database.path.parent.mkdir(parents=True, exist_ok=True)

    with sqlite3.connect(config.database.path) as conn:
        conn.execute(
            f"""
            CREATE TABLE IF NOT EXISTS {table} (
                invoice_number TEXT PRIMARY KEY,
                invoice_date TEXT NOT NULL,
                vendor_name TEXT NOT NULL,
                currency TEXT NOT NULL,
                subtotal REAL NOT NULL,
                tax REAL NOT NULL,
                total_amount REAL NOT NULL,
                line_items TEXT NOT NULL,
                source_file TEXT NOT NULL,
                extracted_via_ocr INTEGER NOT NULL
            )
            """
        )

        upsert_sql = f"""
            INSERT INTO {table} (
                invoice_number, invoice_date, vendor_name, currency,
                subtotal, tax, total_amount, line_items, source_file, extracted_via_ocr
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT({key_field}) DO UPDATE SET
                invoice_date = excluded.invoice_date,
                vendor_name = excluded.vendor_name,
                currency = excluded.currency,
                subtotal = excluded.subtotal,
                tax = excluded.tax,
                total_amount = excluded.total_amount,
                line_items = excluded.line_items,
                source_file = excluded.source_file,
                extracted_via_ocr = excluded.extracted_via_ocr
        """

        rows: list[tuple[Any, ...]] = [
            (
                rec.invoice_number,
                rec.invoice_date.isoformat(),
                rec.vendor_name,
                rec.currency,
                rec.subtotal,
                rec.tax,
                rec.total_amount,
                json.dumps([item.model_dump(mode="json") for item in rec.line_items]),
                rec.source_file,
                int(rec.extracted_via_ocr),
            )
            for rec in records
        ]
        conn.executemany(upsert_sql, rows)
        conn.commit()

    logger.info("Upserted %d record(s) into %s.%s", len(records), config.database.path, table)
    return len(records)
