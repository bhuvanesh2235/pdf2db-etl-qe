# PDF & JSON ETL Validation Pipeline

An automated **PDF/JSON-to-Database & Excel pipeline with built-in quality testing**. It takes unstructured invoice PDFs (from a local folder or downloaded from web URLs) and structured JSON payloads (`data` array + metadata), cleans and validates records, loads valid invoices into SQLite without duplicates, exports formatted Excel workbooks, and runs automated `pytest` + Playwright checks—producing an HTML test report at the end.

## How It Works

1. **Extract (`src/extract.py`)**
   - Downloads PDFs from URLs listed in `config.yaml` using headless Chromium via **Playwright** (or reads local PDFs in `data/input/`).
   - Extracts text and tables with **pdfplumber**, falling back to **OCR (`pytesseract`)** when a page has sparse/scanned text.

2. **Transform & Validate (`src/transform.py`, `src/models.py`)**
   - Parses invoice header fields (`invoice_number`, `invoice_date`, `vendor_name`, `currency`, `subtotal`, `tax`, `total_amount`) and `line_items`.
   - Uses **Pydantic** to standardize dates (`YYYY-MM-DD`), normalize numbers/currencies, trim whitespace, and enforce math rules (line items sum to `subtotal`, `subtotal + tax == total_amount`).
   - Writes valid records to `data/output/structured.json` and `data/output/structured.csv`.
   - Routes invalid records to `data/output/rejects.csv` with the exact failure reason instead of crashing the pipeline.

3. **Load (`src/load.py`, `src/pipeline.py`)**
   - Upserts valid records into the `invoices` table in SQLite (`data/output/etl.db`) using `ON CONFLICT(invoice_number) DO UPDATE`.
   - **Idempotent**: re-running the pipeline updates existing invoices in place and never creates duplicate rows.

4. **Export PDFs to XLSX (`src/export_xlsx.py`)**
   - **`structured` mode** (default): Reads valid records from SQLite (never from `rejects.csv`) and writes `data/output/valid_data.xlsx` with:
     - `Valid_Data` sheet — one row per valid record, Pydantic field order, real Excel dates, numeric currency fields, text IDs (preserving leading zeros), bold/frozen header, autofilter, and auto-fit column widths (capped at 50)
     - `Summary` sheet — `total_extracted`, `valid`, `rejected`, `export_timestamp`, and `source_files`
   - **`raw` mode**: Converts PDFs via `pdfplumber` into `data/output/raw_converted.xlsx` with one sheet per detected table (`p{page}_t{n}`) or `p{page}_text` fallback.
   - **`both` mode**: Generates both `valid_data.xlsx` and `raw_converted.xlsx`.
   - Sanitizes string cells starting with `=`, `+`, `-`, `@` to prevent Excel formula injection, keeps sheet names unique and `<=31` chars, and overwrites files idempotently on rerun.

5. **JSON-to-XLSX Ingest (`src/json_ingest.py`)**
   - Processes any `*.json` file in `data/input/` (or a specific file via `--file`) containing a top-level `data` list of objects without hardcoded schema or metadata keys.
   - Dynamically computes columns as the ordered union of keys across all records, flattens nested dicts with `.` (`flatten_separator`), and serializes nested lists as JSON strings.
   - Converts numeric strings to Excel numbers, date-like strings to Excel dates, `null`s to empty cells, and keeps `text_columns` (`code`, `id`, `pin`, `phone`) and leading-zero values (`"01.1.1.1"`) as text.
   - Writes `data/output/{json_filename}.xlsx` with `Data`, `Metadata` (flattened top-level keys + `total_records` validation), and `Summary` (`source_file`, `rows`, `columns`, `total_records_validation`, `export_timestamp`, `nulls.<col>`) sheets.
   - Logs warnings on empty `data` lists or `total_records` mismatches without failing, and routes invalid JSON or missing/non-list `data` to `rejects.csv` while continuing the batch.

6. **Batch Folder JSON-to-XLSX & Reconciliation (`src/batch_json_to_xlsx.py`, `tools/verify_batch.py`)**
   - Discovers non-recursive `.json` files in any `--input <folder_path>` (case-insensitive extension, natural sort so `file2` precedes `file10`) and writes **one** workbook (`data/output/combined_data.xlsx` by default, or `--output <xlsx_path>`).
   - Processes files one at a time via a single `ExcelWriter`, placing `Summary` (`file_name`, `sheet_name`, `status`, `rows_expected`, `rows_written`, `columns_expected`, `columns_written`, `total_records_in_file`, `count_match`, `reason`) as the first sheet followed by one formatted sheet per JSON file (`<=31` chars, invalid chars stripped, unique `_2`/`_3` suffixes on collisions such as `summary.json`).
   - Preserves every record and the full ordered union of keys across all records (including all-null columns and late-record extra keys), flattens nested dicts, serializes nested lists as JSON, and stores non-dict `data` items under a `value` column with a warning.
   - **Post-write reconciliation (`reconcile_workbook`)**: reopens the generated workbook and verifies `rows_written`, `columns_written`, and headers against source for every sheet; any mismatch marks `status="MISMATCH"` (`count_match="N"`) in `Summary`, logs an `ERROR`, and exits non-zero.
   - **Independent verifier (`tools/verify_batch.py`)**: standalone CLI that validates workbook sheets, row counts, and headers against source JSONs (`ALL MATCH`).

7. **Automated ETL, XLSX & UI Testing (`tests/test_etl.py`, `tests/test_export_xlsx.py`, `tests/test_json_ingest.py`, `tests/test_batch_json.py`, `tests/conftest.py`)**
   - Runs 34 `pytest` checks covering:
     - Row count reconciliation (`raw == valid + rejects`, `db == valid`)
     - Schema, data-type, mandatory/null-field, and duplicate key checks on `invoice_number`
     - Field-level reconciliation between JSON output and SQLite
     - Business-rule math checks (`qty * unit_price`, line-item sum = `subtotal`, `subtotal + tax = total_amount`)
     - Idempotency checks across DB reload, PDF XLSX export, single JSON ingest, and batch folder JSON export
     - Reject-routing checks and exclusion of rejected records from `valid_data.xlsx`
     - XLSX schema header order, Excel cell types/formatting, `Summary` counts, raw table sheet extraction, and formula/sheet-name sanitization
     - Generic JSON-to-XLSX and batch folder checks (natural sheet ordering, dynamic union columns, late-record extra keys, all-null column preservation, nested dict/list & non-dict handling, cell-level value/type verification, `Metadata`/`Summary` validation, `total_records` mismatch warning, truncated-sheet `MISMATCH` detection, batch continuation on corrupt/empty JSONs, CLI invalid folder error exit, and `tools/verify_batch.py` verification)
     - Playwright UI check verifying loaded SQLite records on `validation.ui_check_url`
   - Generates a self-contained HTML test report at `data/output/report.html`.

## Structure

- `config.yaml` — source, extraction, output, database, export, `json_ingest`, `batch`, and validation settings
- `src/models.py` — Pydantic config and data schemas (`InvoiceRecord`, `LineItem`, `RejectRecord`, `ExportConfig`, `JsonIngestConfig`, `BatchConfig`)
- `src/extract.py` — Playwright downloader + `pdfplumber` extractor with `pytesseract` OCR fallback
- `src/transform.py` — parsing, normalization, validation, and output/reject routing
- `src/load.py` — idempotent SQLite upsert loader
- `src/export_xlsx.py` — formatted PDF XLSX exporter (`structured`, `raw`, `both`)
- `src/json_ingest.py` — per-file JSON-to-XLSX converter (`Data`, `Metadata`, `Summary`)
- `src/batch_json_to_xlsx.py` — folder-to-single-workbook batch JSON converter with post-write reconciliation
- `src/pipeline.py` — end-to-end PDF ETL runner
- `tools/verify_batch.py` — independent CLI verifier for batch XLSX outputs
- `tests/conftest.py`, `tests/test_etl.py`, `tests/test_export_xlsx.py`, `tests/test_json_ingest.py`, `tests/test_batch_json.py` — ETL, XLSX export, JSON ingest, batch JSON, and Playwright UI validation tests
- `tests/fixtures/input_batch/` — 10 sample CPI JSON fixtures (`cpi_2024_01.json`–`cpi_2024_10.json`, 115 rows total) for batch testing

## Setup

```bash
pip install -r requirements.txt
python -m playwright install chromium
```

## Usage

Run the full PDF ETL + structured XLSX export pipeline:

```bash
python -m src.pipeline
```

Run standalone PDF XLSX export (`structured`, `raw`, or `both`):

```bash
python -m src.export_xlsx --mode both
```

Convert JSON files in `data/input/` (or one specific file) to individual `.xlsx` files:

```bash
python -m src.json_ingest
python -m src.json_ingest --file cpi_2024_01.json
```

Combine all JSON files in a folder into one `.xlsx` workbook and verify it:

```bash
python -m src.batch_json_to_xlsx --input tests/fixtures/input_batch
python tools/verify_batch.py --input tests/fixtures/input_batch --workbook data/output/combined_data.xlsx
```

Run all validation tests and generate `data/output/report.html`:

```bash
python -m pytest -v
```
