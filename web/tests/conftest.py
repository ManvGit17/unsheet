"""Serve the built page under a sub-path, with Pyodide and Ruff from web/node_modules, and open it.

Run: .venv/Scripts/python.exe -m pytest web/tests
Before the first run: npm install --ignore-scripts (in web/), playwright install chromium.
"""

from __future__ import annotations

import subprocess
import sys
import threading
from collections.abc import Iterator
from contextlib import contextmanager, suppress
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import pytest
from playwright.sync_api import Browser, sync_playwright

WEB = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(WEB.parent))  # for tests.workbooks

TYPES = {".html": "text/html", ".css": "text/css", ".js": "text/javascript", ".mjs": "text/javascript",
         ".wasm": "application/wasm", ".json": "application/json", ".svg": "image/svg+xml"}  # fmt: skip


def pytest_configure(config: pytest.Config) -> None:
    config.addinivalue_line("markers", "web: needs Chromium and web/node_modules")


def pytest_collection_modifyitems(items: list[pytest.Item]) -> None:
    for item in items:
        item.add_marker("web")


class Server(ThreadingHTTPServer):
    """Serves folders by URL prefix, and remembers every request it got."""

    daemon_threads = True

    def __init__(self, folders: dict[str, Path]) -> None:
        super().__init__(("127.0.0.1", 0), Handler)
        self.folders = folders
        self.seen: list[str] = []
        self.origin = f"http://127.0.0.1:{self.server_port}"


class Handler(BaseHTTPRequestHandler):
    server: Server

    def do_GET(self) -> None:
        path = self.path.partition("?")[0]
        self.server.seen.append(f"{self.command} {path}")
        for prefix, folder in self.server.folders.items():
            file = (folder / (path.removeprefix(prefix) or "index.html")).resolve()
            if path.startswith(prefix) and file.is_relative_to(folder.resolve()) and file.is_file():
                return self.answer(200, file.read_bytes(), TYPES.get(file.suffix, "application/octet-stream"))
        return self.answer(404, b"not found", "text/plain")

    do_POST = do_GET

    def answer(self, status: int, body: bytes, kind: str) -> None:
        self.send_response(status)
        self.send_header("Content-Type", kind)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Access-Control-Allow-Origin", "*")
        self.end_headers()
        with suppress(ConnectionError):  # a cancelled worker drops its downloads
            self.wfile.write(body)

    def log_message(self, *_: object) -> None:
        pass


@contextmanager
def serving(folders: dict[str, Path]) -> Iterator[Server]:
    server = Server(folders)
    thread = threading.Thread(target=server.serve_forever)
    thread.start()
    try:
        yield server
    finally:
        server.shutdown()
        server.server_close()
        thread.join()


@pytest.fixture(scope="session")
def site(tmp_path_factory: pytest.TempPathFactory) -> Path:
    folder = tmp_path_factory.mktemp("site")
    subprocess.run([sys.executable, str(WEB / "build.py"), "--site", str(folder)], check=True)
    return folder


@pytest.fixture(scope="session")
def server(site: Path) -> Iterator[Server]:
    with serving({"/some/where/": site, "/vendor/": WEB / "node_modules"}) as running:
        yield running


@pytest.fixture(scope="session")
def elsewhere(tmp_path_factory: pytest.TempPathFactory) -> Iterator[Server]:
    """Another origin that would happily accept anything sent to it."""
    folder = tmp_path_factory.mktemp("elsewhere")
    (folder / "index.html").write_text("elsewhere", encoding="utf-8")
    with serving({"/": folder}) as running:
        yield running


@pytest.fixture(scope="session")
def browser() -> Iterator[Browser]:
    with sync_playwright() as playwright:
        browser = playwright.chromium.launch()
        yield browser
        browser.close()


@pytest.fixture(scope="session")
def address(server: Server) -> str:
    return f"{server.origin}/some/where/?pyodide=/vendor/pyodide/&ruff=/vendor/@astral-sh/ruff-wasm-web/"
