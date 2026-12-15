from __future__ import annotations

import json
import logging
from datetime import date, datetime
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

from src.json_ingest import ingest_all_jsons
from src.models import AppConfig


_SAMPLE_CPI_PAYLOAD = {
    "source": "https://api.mospi.gov.in/api/cpi/getCPIData",
    "params": {"base_year": 2024, "year": 2024, "month_code": 1},
    "year": 2024,
    "month": 1,
    "fetched_at": "2026-10-29T17:20:58Z",
    "total_records": 3,
    "data": [
        {
            "base_year": "2024", "series": "Back", "year": "2024", "month": "January",
            "state": "All India", "sector": "Rural", "division": "CPI (General)",
            "group": None, "class": None, "sub_class": None, "item": None,
            "code": None, "index": "97.80", "inflation": "5.34", "imputation": None,
        },
        {
            "base_year": "2024", "series": "Back", "year": "2024", "month": "January",
            "state": "All India", "sector": "Urban", "division": "CPI (General)",
            "group": None, "class": None, "sub_class": None, "item": None,
            "code": None, "index": "97.60", "inflation": "4.92", "imputation": None,
        },
        {
            "base_year": "2024", "series": "Back", "year": "2024", "month": "January",
            "state": "All India", "sector": "Combined", "division": "CPI (General)",
            "group": None, "class": None, "sub_class": None, "item": None,
            "code": None, "index": "97.70", "inflation": "5.10", "imputation": None,
        },
    ],
}


def _isolated_cfg(base: AppConfig, tmp_path: Path) -> AppConfig:
    cfg = base.model_copy(deep=True)
    cfg.source.input_dir = tmp_path / "input"
    cfg.source.input_dir.mkdir(parents=True, exist_ok=True)
    cfg.json_ingest.output_dir = tmp_path / "output"
    cfg.output.rejects_csv = tmp_path / "output" / "rejects.csv"
    return cfg


@pytest.fixture(scope="module")
def cpi_json_path(tmp_path_factory: pytest.TempPathFactory) -> Path:
    tmp_dir = tmp_path_factory.mktemp("cpi_input")
    path = tmp_dir / "cpi_data_2024_01.json"
    path.write_text(json.dumps(_SAMPLE_CPI_PAYLOAD, indent=2), encoding="utf-8")
    return path


@pytest.fixture(scope="module")
def cpi_xlsx_path(app_config: AppConfig, cpi_json_path: Path, tmp_path_factory: pytest.TempPathFactory) -> Path:
    out_dir = tmp_path_factory.mktemp("cpi_output")
    cfg = app_config.model_copy(deep=True)
    cfg.source.input_dir = cpi_json_path.parent
    cfg.json_ingest.output_dir = out_dir
    cfg.output.rejects_csv = out_dir / "rejects.csv"
    outputs, rejects = ingest_all_jsons(cfg, file_name=cpi_json_path.name)
    assert len(outputs) == 1
    assert len(rejects) == 0
    return outputs[0]


def test_cpi_xlsx_exists_and_opens(cpi_xlsx_path: Path) -> None:
    assert cpi_xlsx_path.exists()
    wb = openpyxl.load_workbook(cpi_xlsx_path)
    assert {"Data", "Metadata", "Summary"}.issubset(set(wb.sheetnames))


def test_cpi_data_rows_and_dynamic_columns(cpi_json_path: Path, cpi_xlsx_path: Path) -> None:
    payload = json.loads(cpi_json_path.read_text(encoding="utf-8"))
    expected_cols = list(dict.fromkeys(k for rec in payload["data"] for k in rec))

    wb = openpyxl.load_workbook(cpi_xlsx_path)
    ws = wb["Data"]
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    assert ws.max_row - 1 == len(payload["data"])
    assert headers == expected_cols
    assert ws.freeze_panes == "A2"
    assert ws.auto_filter.ref is not None


def test_cpi_cell_types_and_nulls(cpi_xlsx_path: Path) -> None:
    wb = openpyxl.load_workbook(cpi_xlsx_path)
    ws = wb["Data"]
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    col_idx = {name: i + 1 for i, name in enumerate(headers)}

    for r in range(2, ws.max_row + 1):
        assert isinstance(ws.cell(r, col_idx["base_year"]).value, int)
        assert isinstance(ws.cell(r, col_idx["index"]).value, float)
        assert isinstance(ws.cell(r, col_idx["inflation"]).value, float)
        assert ws.cell(r, col_idx["group"]).value is None
        assert ws.cell(r, col_idx["code"]).value is None


def test_cpi_metadata_and_summary_sheets(cpi_json_path: Path, cpi_xlsx_path: Path) -> None:
    payload = json.loads(cpi_json_path.read_text(encoding="utf-8"))
    wb = openpyxl.load_workbook(cpi_xlsx_path)

    ws_meta = wb["Metadata"]
    meta_map = {ws_meta.cell(r, 1).value: ws_meta.cell(r, 2).value for r in range(2, ws_meta.max_row + 1)}
    for top_key in payload:
        if top_key == "data":
            continue
        if isinstance(payload[top_key], dict):
            for sub_key in payload[top_key]:
                assert f"{top_key}.{sub_key}" in meta_map
        else:
            assert top_key in meta_map

    ws_sum = wb["Summary"]
    sum_map = {ws_sum.cell(r, 1).value: ws_sum.cell(r, 2).value for r in range(2, ws_sum.max_row + 1)}
    assert sum_map["source_file"] == cpi_json_path.name
    assert sum_map["rows"] == len(payload["data"])
    assert sum_map["columns"] == 15
    assert sum_map["nulls.group"] == 3
    assert isinstance(sum_map["export_timestamp"], datetime)


def test_synthetic_nested_json_types_and_sanitization(app_config: AppConfig, tmp_path: Path) -> None:
    cfg = _isolated_cfg(app_config, tmp_path)
    sample = {
        "pipeline": "synthetic",
        "env": {"region": "ap-south-1", "pin_code": "00456"},
        "total_records": 2,
        "data": [
            {
                "user_id": "00123",
                "event_date": "2026-12-15",
                "amount": "45.50",
                "customer": {"name": "Alice", "phone": "0987654321"},
                "tags": ["a", "b"],
                "note": "=SUM(A1:A2)",
            },
            {
                "user_id": "00999",
                "event_date": "2026-12-14",
                "amount": None,
                "customer": {"name": "Bob", "phone": "0112233445"},
                "extra_col": "@CMD",
            },
        ],
    }
    json_file = cfg.source.input_dir / "synthetic.json"
    json_file.write_text(json.dumps(sample), encoding="utf-8")

    outputs, rejects = ingest_all_jsons(cfg)
    assert len(outputs) == 1 and len(rejects) == 0

    wb = openpyxl.load_workbook(outputs[0])
    ws = wb["Data"]
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    assert headers == [
        "user_id",
        "event_date",
        "amount",
        "customer.name",
        "customer.phone",
        "tags",
        "note",
        "extra_col",
    ]
    assert ws.max_row - 1 == 2

    uid_cell = ws.cell(2, headers.index("user_id") + 1)
    assert uid_cell.value == "00123" and uid_cell.number_format == "@"
    phone_cell = ws.cell(2, headers.index("customer.phone") + 1)
    assert phone_cell.value == "0987654321" and phone_cell.number_format == "@"
    date_cell = ws.cell(2, headers.index("event_date") + 1)
    assert isinstance(date_cell.value, (date, datetime)) and date_cell.is_date
    amt_cell = ws.cell(2, headers.index("amount") + 1)
    assert amt_cell.value == 45.5
    assert ws.cell(3, headers.index("amount") + 1).value is None
    assert ws.cell(2, headers.index("tags") + 1).value == '["a", "b"]'
    assert ws.cell(2, headers.index("note") + 1).value == "'=SUM(A1:A2)"
    assert ws.cell(3, headers.index("extra_col") + 1).value == "'@CMD"


def test_total_records_mismatch_warns_without_failing(
    app_config: AppConfig,
    tmp_path: Path,
    caplog: pytest.LogCaptureFixture,
) -> None:
    cfg = _isolated_cfg(app_config, tmp_path)
    (cfg.source.input_dir / "mismatch.json").write_text(
        json.dumps({"total_records": 99, "data": [{"k": "v"}]}),
        encoding="utf-8",
    )

    with caplog.at_level(logging.WARNING):
        outputs, rejects = ingest_all_jsons(cfg)

    assert len(outputs) == 1 and len(rejects) == 0
    assert any("mismatch" in rec.message.lower() for rec in caplog.records)

    wb = openpyxl.load_workbook(outputs[0])
    sum_map = {
        wb["Summary"].cell(r, 1).value: wb["Summary"].cell(r, 2).value
        for r in range(2, wb["Summary"].max_row + 1)
    }
    assert "MISMATCH" in str(sum_map["total_records_validation"])


def test_invalid_json_and_missing_data_routed_to_rejects_and_batch_continues(
    app_config: AppConfig,
    tmp_path: Path,
) -> None:
    cfg = _isolated_cfg(app_config, tmp_path)
    (cfg.source.input_dir / "a_corrupt.json").write_text("{not valid json", encoding="utf-8")
    (cfg.source.input_dir / "b_missing_data.json").write_text(json.dumps({"source": "x"}), encoding="utf-8")
    (cfg.source.input_dir / "c_bad_data_type.json").write_text(json.dumps({"data": "oops"}), encoding="utf-8")
    (cfg.source.input_dir / "d_valid.json").write_text(json.dumps({"data": [{"x": "10"}]}), encoding="utf-8")

    outputs, rejects = ingest_all_jsons(cfg)
    assert len(outputs) == 1 and outputs[0].name == "d_valid.xlsx"
    assert len(rejects) == 3

    rdf = pd.read_csv(cfg.output.rejects_csv)
    assert set(rdf["source_file"]) == {"a_corrupt.json", "b_missing_data.json", "c_bad_data_type.json"}


def test_empty_data_list_and_rerun_idempotency(
    app_config: AppConfig,
    tmp_path: Path,
    caplog: pytest.LogCaptureFixture,
) -> None:
    cfg = _isolated_cfg(app_config, tmp_path)
    (cfg.source.input_dir / "empty.json").write_text(json.dumps({"total_records": 0, "data": []}), encoding="utf-8")

    with caplog.at_level(logging.WARNING):
        outputs1, _ = ingest_all_jsons(cfg)
    assert any("empty" in rec.message.lower() for rec in caplog.records)
    rows1 = openpyxl.load_workbook(outputs1[0])["Data"].max_row

    outputs2, _ = ingest_all_jsons(cfg)
    rows2 = openpyxl.load_workbook(outputs2[0])["Data"].max_row
    assert rows1 == rows2
