from __future__ import annotations

import json
import logging
import shutil
import subprocess
import sys
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

from src.batch_json_to_xlsx import batch_json_to_xlsx, discover_json_files, reconcile_workbook
from src.json_ingest import flatten_dict
from src.models import AppConfig

FIXTURE_DIR = Path(__file__).parent / "fixtures" / "input_batch"
VERIFY_SCRIPT = Path(__file__).resolve().parent.parent / "tools" / "verify_batch.py"


def _isolated_cfg(base: AppConfig, tmp_path: Path) -> AppConfig:
    cfg = base.model_copy(deep=True)
    cfg.batch.output_path = tmp_path / "output" / "combined_data.xlsx"
    cfg.output.rejects_csv = tmp_path / "output" / "rejects.csv"
    return cfg


def test_batch_fixtures_10_sheets_115_rows_15_cols_and_verify_script(
    app_config: AppConfig,
    tmp_path: Path,
) -> None:
    cfg = _isolated_cfg(app_config, tmp_path)
    out_path, summary_rows, rejects = batch_json_to_xlsx(FIXTURE_DIR, cfg)

    assert out_path.exists()
    assert len(rejects) == 0
    wb = openpyxl.load_workbook(out_path)

    expected_stems = [f"cpi_2024_{i:02d}" for i in range(1, 11)]
    assert wb.sheetnames == ["Summary", *expected_stems]

    total_rows = 0
    for json_file in discover_json_files(FIXTURE_DIR):
        payload = json.loads(json_file.read_text(encoding="utf-8"))
        data = payload["data"]
        ws = wb[json_file.stem]
        rows_written = ws.max_row - 1
        assert rows_written == len(data)
        total_rows += rows_written

        flattened = [flatten_dict(rec) for rec in data]
        expected_cols = list(dict.fromkeys(k for rec in flattened for k in rec))
        headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
        assert headers == expected_cols
        assert len(headers) == 15
        assert ws.freeze_panes == "A2"
        assert ws.auto_filter.ref is not None

    assert total_rows == 115
    assert all(r["rows_expected"] == r["rows_written"] for r in summary_rows)
    assert all(r["columns_expected"] == r["columns_written"] == 15 for r in summary_rows)
    assert all(r["count_match"] == "Y" and r["status"] == "processed" for r in summary_rows)

    proc = subprocess.run(
        [sys.executable, str(VERIFY_SCRIPT), "--input", str(FIXTURE_DIR), "--workbook", str(out_path)],
        capture_output=True,
        text=True,
        check=False,
    )
    assert proc.returncode == 0
    assert "ALL MATCH" in proc.stdout


def test_cell_level_values_and_types_match_source_json(app_config: AppConfig, tmp_path: Path) -> None:
    cfg = _isolated_cfg(app_config, tmp_path)
    out_path, _, _ = batch_json_to_xlsx(FIXTURE_DIR, cfg)
    wb = openpyxl.load_workbook(out_path)

    for json_file in discover_json_files(FIXTURE_DIR):
        payload = json.loads(json_file.read_text(encoding="utf-8"))
        ws = wb[json_file.stem]
        headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
        for r_idx, src_rec in enumerate(payload["data"], start=2):
            for c_idx, key in enumerate(headers, start=1):
                cell = ws.cell(r_idx, c_idx)
                raw_val = src_rec.get(key)
                if raw_val is None:
                    assert cell.value is None
                elif key == "code":
                    assert cell.value == str(raw_val)
                    assert isinstance(cell.value, str)
                    assert cell.number_format == "@"
                elif key in {"base_year", "year"}:
                    assert cell.value == int(raw_val)
                elif key in {"index", "inflation"}:
                    assert cell.value == pytest.approx(float(raw_val))
                else:
                    assert cell.value == raw_val


def test_later_record_extra_keys_all_null_col_nested_and_nondict(
    app_config: AppConfig,
    tmp_path: Path,
) -> None:
    cfg = _isolated_cfg(app_config, tmp_path)
    batch_dir = tmp_path / "edge_cases"
    batch_dir.mkdir()

    (batch_dir / "file2.json").write_text(
        json.dumps({
            "total_records": 3,
            "data": [
                {"id": "001", "always_null": None, "nested": {"x": 1}},
                {"id": "002", "always_null": None, "nested": {"x": 2, "y": "extra"}, "late_col": "99.5", "tags": [1, 2]},
                "scalar_item",
            ],
        }),
        encoding="utf-8",
    )
    (batch_dir / "file10.json").write_text(
        json.dumps({"total_records": 1, "data": [{"k": "v"}]}),
        encoding="utf-8",
    )

    out_path, _, rejects = batch_json_to_xlsx(batch_dir, cfg)
    assert len(rejects) == 0
    wb = openpyxl.load_workbook(out_path)
    assert wb.sheetnames == ["Summary", "file2", "file10"]

    ws = wb["file2"]
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    assert headers == ["id", "always_null", "nested.x", "nested.y", "late_col", "tags", "value"]
    assert ws.max_row - 1 == 3
    assert all(ws.cell(r, headers.index("always_null") + 1).value is None for r in range(2, 5))
    assert ws.cell(3, headers.index("nested.y") + 1).value == "extra"
    assert ws.cell(3, headers.index("late_col") + 1).value == 99.5
    assert ws.cell(3, headers.index("tags") + 1).value == "[1, 2]"
    assert ws.cell(4, headers.index("value") + 1).value == "scalar_item"


def test_deliberately_truncated_sheet_triggers_mismatch(
    app_config: AppConfig,
    tmp_path: Path,
    caplog: pytest.LogCaptureFixture,
) -> None:
    cfg = _isolated_cfg(app_config, tmp_path)
    out_path, summary_rows, _ = batch_json_to_xlsx(FIXTURE_DIR, cfg)

    wb = openpyxl.load_workbook(out_path)
    ws = wb["cpi_2024_01"]
    ws.delete_rows(ws.max_row, 1)
    wb.save(out_path)

    expected_headers = {
        row["sheet_name"]: [
            wb[row["sheet_name"]].cell(1, c).value
            for c in range(1, wb[row["sheet_name"]].max_column + 1)
        ]
        for row in summary_rows
    }
    with caplog.at_level(logging.ERROR):
        ok = reconcile_workbook(out_path, summary_rows, expected_headers)

    assert not ok
    first = next(r for r in summary_rows if r["sheet_name"] == "cpi_2024_01")
    assert first["status"] == "MISMATCH"
    assert first["count_match"] == "N"
    assert first["rows_written"] == first["rows_expected"] - 1
    assert any("Reconciliation mismatch" in rec.message for rec in caplog.records)

    wb_after = openpyxl.load_workbook(out_path)
    ws_sum = wb_after["Summary"]
    sum_headers = [ws_sum.cell(1, c).value for c in range(1, ws_sum.max_column + 1)]
    assert ws_sum.cell(2, sum_headers.index("status") + 1).value == "MISMATCH"


def test_batch_skips_bad_files_logs_rejects_and_continues(app_config: AppConfig, tmp_path: Path) -> None:
    cfg = _isolated_cfg(app_config, tmp_path)
    batch_dir = tmp_path / "mixed_batch"
    shutil.copytree(FIXTURE_DIR, batch_dir)

    (batch_dir / "bad_corrupt.json").write_text("{broken json", encoding="utf-8")
    (batch_dir / "bad_missing_data.json").write_text(json.dumps({"meta": 1}), encoding="utf-8")
    (batch_dir / "bad_empty_data.json").write_text(json.dumps({"total_records": 0, "data": []}), encoding="utf-8")

    out_path, summary_rows, rejects = batch_json_to_xlsx(batch_dir, cfg)
    assert len(rejects) == 3

    wb = openpyxl.load_workbook(out_path)
    assert len(wb.sheetnames) == 11

    ws_sum = wb["Summary"]
    sum_headers = [ws_sum.cell(1, c).value for c in range(1, ws_sum.max_column + 1)]
    status_by_file = {
        ws_sum.cell(r, 1).value: ws_sum.cell(r, sum_headers.index("status") + 1).value
        for r in range(2, ws_sum.max_row + 1)
    }
    assert status_by_file["bad_corrupt.json"] == "skipped"
    assert status_by_file["bad_missing_data.json"] == "skipped"
    assert status_by_file["bad_empty_data.json"] == "skipped"
    for i in range(1, 11):
        assert status_by_file[f"cpi_2024_{i:02d}.json"] == "processed"

    rdf = pd.read_csv(cfg.output.rejects_csv)
    assert {"bad_corrupt.json", "bad_missing_data.json", "bad_empty_data.json"}.issubset(set(rdf["source_file"]))
    assert len(summary_rows) == 13


def test_batch_unique_sheet_names_summary_collision_and_long_names(
    app_config: AppConfig,
    tmp_path: Path,
) -> None:
    cfg = _isolated_cfg(app_config, tmp_path)
    batch_dir = tmp_path / "collisions"
    batch_dir.mkdir()

    payload = json.dumps({"total_records": 1, "data": [{"a": "1", "formula": "=1+1"}]})
    (batch_dir / "summary.json").write_text(payload, encoding="utf-8")
    (batch_dir / "very_long_sheet_name_exceeding_31_chars_first.json").write_text(payload, encoding="utf-8")
    (batch_dir / "very_long_sheet_name_exceeding_31_chars_second.json").write_text(payload, encoding="utf-8")

    out_path, _, _ = batch_json_to_xlsx(batch_dir, cfg)
    wb = openpyxl.load_workbook(out_path)

    assert wb.sheetnames[0] == "Summary"
    assert len(wb.sheetnames) == 4
    assert len(set(wb.sheetnames)) == 4
    assert "summary_2" in wb.sheetnames
    for name in wb.sheetnames:
        assert len(name) <= 31

    assert wb["summary_2"].cell(2, 2).value == "'=1+1"


def test_batch_invalid_or_missing_folder_exits_with_error(app_config: AppConfig, tmp_path: Path) -> None:
    missing_dir = tmp_path / "does_not_exist"
    with pytest.raises(FileNotFoundError):
        batch_json_to_xlsx(missing_dir, _isolated_cfg(app_config, tmp_path))

    proc = subprocess.run(
        [sys.executable, "-m", "src.batch_json_to_xlsx", "--input", str(missing_dir)],
        capture_output=True,
        text=True,
        check=False,
    )
    assert proc.returncode != 0
    assert "Invalid input folder" in proc.stderr


def test_batch_rerun_idempotent_counts(app_config: AppConfig, tmp_path: Path) -> None:
    cfg = _isolated_cfg(app_config, tmp_path)
    out1, _, _ = batch_json_to_xlsx(FIXTURE_DIR, cfg)
    wb1 = openpyxl.load_workbook(out1)
    counts1 = {name: wb1[name].max_row for name in wb1.sheetnames}

    out2, _, _ = batch_json_to_xlsx(FIXTURE_DIR, cfg)
    wb2 = openpyxl.load_workbook(out2)
    counts2 = {name: wb2[name].max_row for name in wb2.sheetnames}

    assert wb1.sheetnames == wb2.sheetnames
    assert counts1 == counts2
