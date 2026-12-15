from __future__ import annotations

import html
import json
import socket
import sqlite3
import threading
from collections.abc import Generator
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from urllib.parse import urlparse

import pandas as pd
import pytest

from src.models import AppConfig, load_config
from src.pipeline import run_pipeline


def pytest_configure(config: pytest.Config) -> None:
    app_cfg = load_config()
    if not getattr(config.option, "htmlpath", None):
        app_cfg.output.report_html.parent.mkdir(parents=True, exist_ok=True)
        config.option.htmlpath = str(app_cfg.output.report_html)
        config.option.self_contained_html = True


@pytest.fixture(scope="session")
def app_config() -> AppConfig:
    return load_config()


@pytest.fixture(scope="session")
def etl_result(app_config: AppConfig) -> dict[str, Any]:
    if app_config.database.path.exists():
        with sqlite3.connect(app_config.database.path) as conn:
            exists = conn.execute(
                "SELECT 1 FROM sqlite_master WHERE type='table' AND name=?",
                (app_config.database.table_name,),
            ).fetchone()
            if exists:
                conn.execute(f"DELETE FROM {app_config.database.table_name}")
                conn.commit()
    cfg, raw, valid, rejects, loaded_count = run_pipeline()
    return {
        "config": cfg,
        "raw_records": raw,
        "valid_records": valid,
        "reject_records": rejects,
        "loaded_count": loaded_count,
    }


@pytest.fixture(scope="session")
def structured_json(etl_result: dict[str, Any]) -> list[dict[str, Any]]:
    path: Path = etl_result["config"].output.structured_json
    return json.loads(path.read_text(encoding="utf-8"))


@pytest.fixture(scope="session")
def structured_df(etl_result: dict[str, Any]) -> pd.DataFrame:
    return pd.read_csv(etl_result["config"].output.structured_csv)


@pytest.fixture(scope="session")
def rejects_df(etl_result: dict[str, Any]) -> pd.DataFrame:
    return pd.read_csv(etl_result["config"].output.rejects_csv)


@pytest.fixture(scope="session")
def db_df(etl_result: dict[str, Any]) -> pd.DataFrame:
    cfg: AppConfig = etl_result["config"]
    with sqlite3.connect(cfg.database.path) as conn:
        return pd.read_sql_query(f"SELECT * FROM {cfg.database.table_name}", conn)


@pytest.fixture(scope="session")
def ui_server(etl_result: dict[str, Any]) -> Generator[str | None, None, None]:
    cfg: AppConfig = etl_result["config"]
    url = cfg.validation.ui_check_url
    if not url:
        yield None
        return

    parsed = urlparse(url)
    host = parsed.hostname or "127.0.0.1"
    port = parsed.port or 80
    if host not in {"127.0.0.1", "localhost"}:
        yield url
        return

    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        if sock.connect_ex((host, port)) == 0:
            yield url
            return

    class _Handler(BaseHTTPRequestHandler):
        def do_GET(self) -> None:
            with sqlite3.connect(cfg.database.path) as conn:
                df = pd.read_sql_query(f"SELECT * FROM {cfg.database.table_name}", conn)
            headers = "".join(f"<th>{html.escape(str(c))}</th>" for c in df.columns)
            rows = "".join(
                "<tr>" + "".join(f"<td>{html.escape(str(v))}</td>" for v in row) + "</tr>"
                for row in df.itertuples(index=False, name=None)
            )
            body = f"<html><body><table><thead><tr>{headers}</tr></thead><tbody>{rows}</tbody></table></body></html>"
            payload = body.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(payload)))
            self.end_headers()
            self.wfile.write(payload)

        def log_message(self, format: str, *args: Any) -> None:
            return

    server = ThreadingHTTPServer((host, port), _Handler)
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    try:
        yield url
    finally:
        server.shutdown()
        server.server_close()
