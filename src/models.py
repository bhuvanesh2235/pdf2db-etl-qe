from __future__ import annotations

import logging
import os
import re
from datetime import date, datetime
from pathlib import Path
from typing import Any

import yaml
from pydantic import BaseModel, Field, field_validator, model_validator


class SourceConfig(BaseModel):
    mode: str = "local"
    input_dir: Path
    file_glob: str = "*.pdf"
    urls: list[str] = Field(default_factory=list)
    download_timeout_ms: int = 30000


class ExtractionConfig(BaseModel):
    document_type: str = "invoice"
    fields: list[str] = Field(default_factory=list)
    ocr_min_text_length: int = 20
    ocr_dpi: int = 200


class OutputConfig(BaseModel):
    dir: Path
    structured_json: Path
    structured_csv: Path
    rejects_csv: Path
    report_html: Path


class DatabaseConfig(BaseModel):
    path: Path
    table_name: str = "invoices"


class ExportConfig(BaseModel):
    mode: str = "structured"
    valid_xlsx: Path = Path("data/output/valid_data.xlsx")
    raw_xlsx: Path = Path("data/output/raw_converted.xlsx")
    valid_sheet_name: str = "Valid_Data"
    summary_sheet_name: str = "Summary"
    max_column_width: int = 50


class JsonIngestConfig(BaseModel):
    input_glob: str = "*.json"
    output_dir: Path = Path("data/output")
    text_columns: list[str] = Field(default_factory=lambda: ["code", "id", "pin", "phone"])
    flatten_separator: str = "."
    max_column_width: int = 50


class BatchConfig(BaseModel):
    file_pattern: str = "*.json"
    output_path: Path = Path("data/output/combined_data.xlsx")
    summary_sheet: bool = True
    summary_sheet_name: str = "Summary"
    max_column_width: int = 50


class ValidationConfig(BaseModel):
    key_field: str = "invoice_number"
    mandatory_fields: list[str] = Field(default_factory=list)
    amount_tolerance: float = 0.01
    ui_check_url: str = ""


class LoggingConfig(BaseModel):
    level: str = "INFO"


class AppConfig(BaseModel):
    source: SourceConfig
    extraction: ExtractionConfig
    output: OutputConfig
    database: DatabaseConfig
    export: ExportConfig = Field(default_factory=ExportConfig)
    json_ingest: JsonIngestConfig = Field(default_factory=JsonIngestConfig)
    batch: BatchConfig = Field(default_factory=BatchConfig)
    validation: ValidationConfig
    logging: LoggingConfig = Field(default_factory=LoggingConfig)


def load_config(config_path: Path | str | None = None) -> AppConfig:
    path = Path(config_path or os.getenv("ETL_CONFIG_PATH", "config.yaml")).resolve()
    with path.open("r", encoding="utf-8") as fh:
        raw = yaml.safe_load(fh)
    base_dir = path.parent
    cfg = AppConfig(**raw)
    cfg.source.input_dir = _resolve(base_dir, cfg.source.input_dir)
    cfg.output.dir = _resolve(base_dir, cfg.output.dir)
    cfg.output.structured_json = _resolve(base_dir, cfg.output.structured_json)
    cfg.output.structured_csv = _resolve(base_dir, cfg.output.structured_csv)
    cfg.output.rejects_csv = _resolve(base_dir, cfg.output.rejects_csv)
    cfg.output.report_html = _resolve(base_dir, cfg.output.report_html)
    cfg.database.path = _resolve(base_dir, cfg.database.path)
    cfg.export.valid_xlsx = _resolve(base_dir, cfg.export.valid_xlsx)
    cfg.export.raw_xlsx = _resolve(base_dir, cfg.export.raw_xlsx)
    cfg.json_ingest.output_dir = _resolve(base_dir, cfg.json_ingest.output_dir)
    cfg.batch.output_path = _resolve(base_dir, cfg.batch.output_path)
    return cfg


def _resolve(base_dir: Path, target: Path) -> Path:
    return target if target.is_absolute() else (base_dir / target).resolve()


def configure_logging(level: str = "INFO") -> None:
    logging.basicConfig(
        level=getattr(logging, level.upper(), logging.INFO),
        format="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
    )


def _clean_text(value: Any) -> str:
    if value is None:
        raise ValueError("Value cannot be None")
    cleaned = " ".join(str(value).split())
    if not cleaned:
        raise ValueError("Value cannot be empty")
    return cleaned


def _parse_number(value: Any) -> float:
    if isinstance(value, (int, float)):
        return round(float(value), 2)
    cleaned = re.sub(r"[^\d.\-]", "", str(value or ""))
    if not cleaned:
        raise ValueError(f"Invalid numeric value: {value!r}")
    return round(float(cleaned), 2)


def _parse_date(value: Any) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = _clean_text(value)
    for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%d/%m/%Y", "%d-%b-%Y", "%b %d, %Y", "%B %d, %Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"Unrecognized date format: {value!r}")


class LineItem(BaseModel):
    description: str
    quantity: float = Field(gt=0)
    unit_price: float = Field(ge=0)
    amount: float = Field(ge=0)

    @field_validator("description", mode="before")
    @classmethod
    def normalize_description(cls, v: Any) -> str:
        return _clean_text(v)

    @field_validator("quantity", "unit_price", "amount", mode="before")
    @classmethod
    def normalize_numbers(cls, v: Any) -> float:
        return _parse_number(v)


class InvoiceRecord(BaseModel):
    invoice_number: str
    invoice_date: date
    vendor_name: str
    currency: str = "USD"
    subtotal: float = Field(ge=0)
    tax: float = Field(ge=0, default=0.0)
    total_amount: float = Field(ge=0)
    line_items: list[LineItem] = Field(min_length=1)
    source_file: str
    extracted_via_ocr: bool = False

    @field_validator("invoice_number", "vendor_name", "currency", "source_file", mode="before")
    @classmethod
    def normalize_strings(cls, v: Any) -> str:
        return _clean_text(v)

    @field_validator("currency", mode="after")
    @classmethod
    def uppercase_currency(cls, v: str) -> str:
        return v.upper()

    @field_validator("invoice_date", mode="before")
    @classmethod
    def normalize_date(cls, v: Any) -> date:
        return _parse_date(v)

    @field_validator("subtotal", "tax", "total_amount", mode="before")
    @classmethod
    def normalize_amounts(cls, v: Any) -> float:
        return _parse_number(v)

    @model_validator(mode="after")
    def validate_totals(self) -> InvoiceRecord:
        line_sum = round(sum(item.amount for item in self.line_items), 2)
        if abs(line_sum - self.subtotal) > 0.01:
            raise ValueError(f"Line items sum ({line_sum}) != subtotal ({self.subtotal})")
        expected_total = round(self.subtotal + self.tax, 2)
        if abs(expected_total - self.total_amount) > 0.01:
            raise ValueError(f"Subtotal + tax ({expected_total}) != total_amount ({self.total_amount})")
        return self


class RejectRecord(BaseModel):
    source_file: str
    invoice_number: str = ""
    reason: str
    raw_excerpt: str = ""
