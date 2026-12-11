from __future__ import annotations

import logging
from pathlib import Path
from typing import Any

from src.export_xlsx import export_xlsx
from src.extract import extract_all
from src.load import load_records
from src.models import AppConfig, InvoiceRecord, RejectRecord, configure_logging, load_config
from src.transform import transform_records

logger = logging.getLogger(__name__)


def run_pipeline(
    config_path: Path | str | None = None,
) -> tuple[AppConfig, list[dict[str, Any]], list[InvoiceRecord], list[RejectRecord], int]:
    config = load_config(config_path)
    configure_logging(config.logging.level)
    raw_records = extract_all(config)
    valid_records, reject_records = transform_records(raw_records, config)
    loaded_count = load_records(valid_records, config)
    export_xlsx(config)
    logger.info("Pipeline completed: extracted=%d valid=%d rejected=%d loaded=%d",
                len(raw_records), len(valid_records), len(reject_records), loaded_count)
    return config, raw_records, valid_records, reject_records, loaded_count


if __name__ == "__main__":
    run_pipeline()
