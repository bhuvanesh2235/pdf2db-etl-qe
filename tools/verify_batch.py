from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

import openpyxl


def _natural_key(path: Path) -> list[int | str]:
    return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r"(\d+)", path.name)]


def _flatten(obj: dict[str, Any], sep: str = ".", prefix: str = "") -> dict[str, Any]:
    out: dict[str, Any] = {}
    for k, v in obj.items():
        key = f"{prefix}{sep}{k}" if prefix else str(k)
        if isinstance(v, dict):
            if v:
                out.update(_flatten(v, sep=sep, prefix=key))
            else:
                out[key] = None
        elif isinstance(v, list):
            out[key] = json.dumps(v, ensure_ascii=False)
        else:
            out[key] = v
    return out


def verify_batch(input_dir: Path, workbook_path: Path) -> bool:
    if not input_dir.is_dir() or not workbook_path.exists():
        print(f"ERROR: Missing input ({input_dir}) or workbook ({workbook_path})", file=sys.stderr)
        return False

    wb = openpyxl.load_workbook(workbook_path, data_only=True)
    json_files = sorted(
        (p for p in input_dir.iterdir() if p.is_file() and p.suffix.lower() == ".json"),
        key=_natural_key,
    )
    if not json_files:
        print("ERROR: No JSON files found", file=sys.stderr)
        return False

    total_rows = 0
    all_ok = True
    for p in json_files:
        payload = json.loads(p.read_text(encoding="utf-8"))
        data = payload.get("data", [])
        records = [
            _flatten(item) if isinstance(item, dict)
            else {"value": json.dumps(item, ensure_ascii=False) if isinstance(item, list) else item}
            for item in data
        ]
        expected_cols = list(dict.fromkeys(k for rec in records for k in rec))
        sheet_name = p.stem[:31]
        if sheet_name not in wb.sheetnames:
            print(f"MISMATCH {p.name}: sheet '{sheet_name}' missing")
            all_ok = False
            continue

        ws = wb[sheet_name]
        rows_written = max(ws.max_row - 1, 0)
        headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
        if rows_written != len(data) or headers != expected_cols:
            print(
                f"MISMATCH {p.name}: rows {rows_written}/{len(data)}, "
                f"cols {len(headers)}/{len(expected_cols)}"
            )
            all_ok = False
        else:
            print(f"MATCH {p.name}: rows={rows_written}, cols={len(headers)}")
            total_rows += rows_written

    if all_ok:
        print(f"ALL MATCH ({len(json_files)} sheets, {total_rows} total rows)")
    return all_ok


def main() -> None:
    parser = argparse.ArgumentParser(description="Independently verify batch XLSX workbook against source JSONs.")
    parser.add_argument("--input", required=True, help="Input directory of JSON files.")
    parser.add_argument("--workbook", required=True, help="Generated XLSX workbook path.")
    args = parser.parse_args()

    ok = verify_batch(Path(args.input).resolve(), Path(args.workbook).resolve())
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    main()
