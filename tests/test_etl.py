from __future__ import annotations

import json
import sqlite3
from datetime import date
from pathlib import Path
from typing import Any

import pandas as pd
import pytest

from src.load import load_records
from src.models import AppConfig
from src.transform import transform_records


def test_row_count_reconciliation(
    etl_result: dict[str, Any],
    structured_df: pd.DataFrame,
    rejects_df: pd.DataFrame,
    db_df: pd.DataFrame,
) -> None:
    raw_count = len(etl_result["raw_records"])
    valid_count = len(structured_df)
    reject_count = len(rejects_df)

    assert raw_count > 0
    assert valid_count > 0
    assert raw_count == valid_count + reject_count
    assert len(db_df) == valid_count


def test_schema_and_data_types(structured_json: list[dict[str, Any]], db_df: pd.DataFrame) -> None:
    expected_columns = {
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
    }
    assert expected_columns.issubset(set(db_df.columns))

    for _, row in db_df.iterrows():
        date.fromisoformat(str(row["invoice_date"]))
        assert isinstance(float(row["subtotal"]), float)
        assert isinstance(float(row["tax"]), float)
        assert isinstance(float(row["total_amount"]), float)
        items = json.loads(str(row["line_items"]))
        assert isinstance(items, list) and len(items) > 0

    for rec in structured_json:
        assert isinstance(rec["line_items"], list)
        assert isinstance(rec["extracted_via_ocr"], bool)


def test_null_and_mandatory_fields(
    app_config: AppConfig,
    structured_df: pd.DataFrame,
    db_df: pd.DataFrame,
) -> None:
    for field in app_config.validation.mandatory_fields:
        assert field in structured_df.columns
        assert field in db_df.columns
        assert structured_df[field].isna().sum() == 0
        assert db_df[field].isna().sum() == 0
        if db_df[field].dtype == object:
            assert (db_df[field].astype(str).str.strip() != "").all()


def test_no_duplicate_keys(
    app_config: AppConfig,
    structured_df: pd.DataFrame,
    db_df: pd.DataFrame,
) -> None:
    key = app_config.validation.key_field
    assert structured_df[key].duplicated().sum() == 0
    assert db_df[key].duplicated().sum() == 0


def test_field_level_source_to_target_reconciliation(
    app_config: AppConfig,
    structured_json: list[dict[str, Any]],
    db_df: pd.DataFrame,
) -> None:
    key = app_config.validation.key_field
    tol = app_config.validation.amount_tolerance
    db_by_key = db_df.set_index(key).to_dict(orient="index")

    for src in structured_json:
        tgt = db_by_key[src[key]]
        assert tgt["invoice_date"] == src["invoice_date"]
        assert tgt["vendor_name"] == src["vendor_name"]
        assert tgt["currency"] == src["currency"]
        assert abs(float(tgt["subtotal"]) - float(src["subtotal"])) <= tol
        assert abs(float(tgt["tax"]) - float(src["tax"])) <= tol
        assert abs(float(tgt["total_amount"]) - float(src["total_amount"])) <= tol
        assert json.loads(tgt["line_items"]) == src["line_items"]
        assert tgt["source_file"] == src["source_file"]


def test_business_rules_totals_and_line_items(
    app_config: AppConfig,
    db_df: pd.DataFrame,
) -> None:
    tol = app_config.validation.amount_tolerance
    for _, row in db_df.iterrows():
        items = json.loads(str(row["line_items"]))
        for item in items:
            assert abs(item["quantity"] * item["unit_price"] - item["amount"]) <= tol
        line_sum = sum(item["amount"] for item in items)
        assert abs(line_sum - float(row["subtotal"])) <= tol
        assert abs((float(row["subtotal"]) + float(row["tax"])) - float(row["total_amount"])) <= tol


def test_idempotency(etl_result: dict[str, Any]) -> None:
    cfg: AppConfig = etl_result["config"]
    valid_records = etl_result["valid_records"]

    with sqlite3.connect(cfg.database.path) as conn:
        before_count = conn.execute(f"SELECT COUNT(*) FROM {cfg.database.table_name}").fetchone()[0]

    load_records(valid_records, cfg)

    with sqlite3.connect(cfg.database.path) as conn:
        after_count = conn.execute(f"SELECT COUNT(*) FROM {cfg.database.table_name}").fetchone()[0]

    assert before_count == after_count


def test_invalid_record_routed_to_rejects(app_config: AppConfig, tmp_path: Path) -> None:
    isolated_cfg = app_config.model_copy(deep=True)
    isolated_cfg.output.dir = tmp_path
    isolated_cfg.output.structured_json = tmp_path / "structured.json"
    isolated_cfg.output.structured_csv = tmp_path / "structured.csv"
    isolated_cfg.output.rejects_csv = tmp_path / "rejects.csv"

    bad_raw = [{
        "source_file": "bad_invoice.pdf",
        "text": "Invoice Number: INV-BAD-1\nTotal Amount: $100.00",
        "tables": [],
        "extracted_via_ocr": False,
    }]
    valid, rejects = transform_records(bad_raw, isolated_cfg)

    assert len(valid) == 0
    assert len(rejects) == 1
    rejects_df = pd.read_csv(isolated_cfg.output.rejects_csv)
    assert len(rejects_df) == 1
    assert rejects_df.loc[0, "source_file"] == "bad_invoice.pdf"
    assert pd.notna(rejects_df.loc[0, "reason"]) and str(rejects_df.loc[0, "reason"]).strip() != ""


def test_ui_loaded_data(
    request: pytest.FixtureRequest,
    app_config: AppConfig,
    db_df: pd.DataFrame,
    ui_server: str | None,
) -> None:
    if not ui_server:
        pytest.skip("ui_check_url not configured in config.yaml")
    page = request.getfixturevalue("page")
    page.goto(ui_server, timeout=app_config.source.download_timeout_ms)
    body = page.locator("body").inner_text()
    key = app_config.validation.key_field
    for _, row in db_df.iterrows():
        assert str(row[key]) in body
        assert str(row["vendor_name"]) in body
        assert str(row["total_amount"]) in body
