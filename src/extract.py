from __future__ import annotations

import logging
from pathlib import Path
from typing import Any
from urllib.parse import urlparse

import pdfplumber
import pytesseract
from playwright.sync_api import sync_playwright

from src.models import AppConfig

logger = logging.getLogger(__name__)


def download_pdfs(urls: list[str], input_dir: Path, timeout_ms: int = 30000) -> list[Path]:
    if not urls:
        return []
    input_dir.mkdir(parents=True, exist_ok=True)
    downloaded: list[Path] = []
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(accept_downloads=True)
        page = context.new_page()
        for idx, url in enumerate(urls, start=1):
            filename = Path(urlparse(url).path).name or f"download_{idx}.pdf"
            if not filename.lower().endswith(".pdf"):
                filename = f"{filename}.pdf"
            dest = input_dir / filename
            try:
                response = context.request.get(url, timeout=timeout_ms)
                if response.ok and b"%PDF" in response.body()[:1024]:
                    dest.write_bytes(response.body())
                    downloaded.append(dest)
                    logger.info("Downloaded %s -> %s", url, dest)
                    continue
            except Exception as exc:
                logger.debug("Direct request fallback for %s: %s", url, exc)

            with page.expect_download(timeout=timeout_ms) as download_info:
                page.goto(url, timeout=timeout_ms)
            download = download_info.value
            download.save_as(str(dest))
            downloaded.append(dest)
            logger.info("Downloaded via browser %s -> %s", url, dest)
        browser.close()
    return downloaded


def extract_pdf(pdf_path: Path, ocr_min_text_length: int = 20, ocr_dpi: int = 200) -> dict[str, Any]:
    pages_text: list[str] = []
    all_tables: list[list[list[str | None]]] = []
    used_ocr = False

    with pdfplumber.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf.pages, start=1):
            text = page.extract_text() or ""
            tables = page.extract_tables() or []
            if len("".join(text.split())) < ocr_min_text_length:
                logger.info("Page %d of %s has sparse text; running OCR fallback", page_num, pdf_path.name)
                image = page.to_image(resolution=ocr_dpi).original
                text = pytesseract.image_to_string(image)
                used_ocr = True
            pages_text.append(text)
            all_tables.extend(tables)

    return {
        "source_file": pdf_path.name,
        "text": "\n".join(pages_text),
        "tables": all_tables,
        "extracted_via_ocr": used_ocr,
    }


def extract_all(config: AppConfig) -> list[dict[str, Any]]:
    if config.source.mode == "url" or config.source.urls:
        download_pdfs(
            urls=config.source.urls,
            input_dir=config.source.input_dir,
            timeout_ms=config.source.download_timeout_ms,
        )

    pdf_files = sorted(config.source.input_dir.glob(config.source.file_glob))
    logger.info("Found %d PDF file(s) in %s", len(pdf_files), config.source.input_dir)
    return [
        extract_pdf(
            pdf_path=path,
            ocr_min_text_length=config.extraction.ocr_min_text_length,
            ocr_dpi=config.extraction.ocr_dpi,
        )
        for path in pdf_files
    ]
