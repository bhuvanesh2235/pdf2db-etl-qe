# PDF ETL & Validation Pipeline

An automated **PDF-to-Database pipeline with built-in quality testing**. It takes unstructured invoice PDFs (from a local folder or downloaded from web URLs), extracts key fields and line items, cleans and validates the data, loads valid records into SQLite without duplicates, and runs automated `pytest` + Playwright checks to verify data accuracy—producing an HTML test report at the end.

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

4. **Automated ETL & UI Testing (`tests/test_etl.py`, `tests/conftest.py`)**
   - Runs 9 `pytest` checks covering:
     - Row count reconciliation (`raw == valid + rejects`, `db == valid`)
     - Schema and data-type validation
     - Mandatory/null-field checks
     - Duplicate key check on `invoice_number`
     - Field-level reconciliation between JSON output and SQLite
     - Business-rule math checks (`qty * unit_price`, line-item sum = `subtotal`, `subtotal + tax = total_amount`)
     - Idempotency check (re-loading produces no duplicates)
     - Reject-routing check for malformed invoices
     - Playwright UI check verifying loaded SQLite records on `validation.ui_check_url`
   - Generates a self-contained HTML test report at `data/output/report.html`.

## Structure

- `config.yaml` — source, extraction, output, database, and validation settings
- `src/models.py` — Pydantic config and data schemas (`InvoiceRecord`, `LineItem`, `RejectRecord`)
- `src/extract.py` — Playwright downloader + `pdfplumber` extractor with `pytesseract` OCR fallback
- `src/transform.py` — parsing, normalization, validation, and output/reject routing
- `src/load.py` — idempotent SQLite upsert loader
- `src/pipeline.py` — end-to-end runner
- `tests/conftest.py`, `tests/test_etl.py` — ETL validation tests, local SQLite UI test server, and HTML report configuration

## Setup

```bash
pip install -r requirements.txt
python -m playwright install chromium
```

## Usage

Run the ETL pipeline:

```bash
python -m src.pipeline
```

Run ETL validation tests and generate `data/output/report.html`:

```bash
python -m pytest -v
```
