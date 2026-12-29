"""The page in a real browser, with the real Pyodide. All workbooks are invented."""

from __future__ import annotations

import ast
import json
import os
import re
import subprocess
import sys
import zipfile
from collections.abc import Iterator
from pathlib import Path

import pytest
from conftest import WEB, Server
from playwright.sync_api import Browser, Page, expect

LONG = 180_000  # ms: Pyodide on a busy machine
COUNTS = ("match", "mismatch", "unsupported", "volatile")


class Visit:
    """One open page, with everything it asked for and complained about."""

    def __init__(self, browser: Browser, address: str, **options: object) -> None:
        self.context = browser.new_context(**options)
        self.requests: list[str] = []
        self.console: list[str] = []
        self.crashes: list[str] = []
        self.context.on("request", lambda r: self.requests.append(r.url))
        self.page = self.context.new_page()
        self.page.on("console", lambda m: self.console.append(f"{m.type}: {m.text}"))
        self.page.on("pageerror", lambda e: self.crashes.append(str(e)))
        self.page.add_init_script("window.hits = 0; window.hit = () => { window.hits += 1; };")
        self.page.goto(address)

    def convert(self, name: str, data: bytes) -> None:
        self.page.set_input_files("#file", {"name": name, "mimeType": "", "buffer": data})

    def finished(self) -> None:
        ended = self.page.locator(":is(#results, #notice):not([hidden])")
        expect(ended).to_have_count(1, timeout=LONG)
        assert ended.get_attribute("id") == "results", ended.inner_text()

    def file(self, name: str) -> str:
        self.page.get_by_role("tab", name=name, exact=True).click()
        return self.page.locator("#code").text_content() or ""


@pytest.fixture
def visit(browser: Browser, address: str) -> Iterator[Visit]:
    opened = Visit(browser, address)
    yield opened
    opened.context.close()


@pytest.fixture(scope="module")
def sample(browser: Browser, address: str) -> Iterator[Visit]:
    """The sample, converted once and looked at by several tests."""
    opened = Visit(browser, address, accept_downloads=True, permissions=["clipboard-read", "clipboard-write"])
    opened.page.get_by_role("button", name="Try the sample").click()
    opened.finished()
    yield opened
    opened.context.close()


def workbook(path: Path, sheets: dict[str, dict[str, object]]) -> bytes:
    from tests.workbooks import build

    return build(path, sheets).read_bytes()


def overflow(page: Page) -> int:
    return page.evaluate("document.documentElement.scrollWidth - document.documentElement.clientWidth")


def test_sample_converts(sample: Visit, site: Path) -> None:
    with zipfile.ZipFile(site / "sample.xlsx") as archive:
        sheets = [n for n in archive.namelist() if n.startswith("xl/worksheets/sheet")]
        formulas = sum(archive.read(n).count(b"<f>") for n in sheets)
    counts = {n: int(sample.page.locator(f"[data-count={n}]").inner_text().replace(",", "")) for n in COUNTS}
    assert formulas > 90
    assert counts == {"match": formulas, "mismatch": 0, "unsupported": 0, "volatile": 0}
    ast.parse(sample.file("model.py"))
    assert "class Inputs" in sample.file("model.py")
    assert not sample.crashes and not [m for m in sample.console if m.startswith("error")], sample.console


def test_download_is_the_same_as_on_a_computer(sample: Visit, site: Path, tmp_path: Path) -> None:
    """Byte for byte what desktop Python and Ruff make from the same source, so formatting works too."""
    with sample.page.expect_download() as waiting:
        sample.page.get_by_role("button", name="Download all").click()
    assert waiting.value.suggested_filename == "sample.zip"
    with zipfile.ZipFile(waiting.value.path()) as archive:
        ours = {n: archive.read(n).decode() for n in archive.namelist()}
    with zipfile.ZipFile(site / "unsheet.zip") as archive:
        archive.extractall(tmp_path)
    code = (
        "import sys; from pathlib import Path; from unsheet.browser import convert_bytes; "
        "print(convert_bytes(Path(sys.argv[1]).read_bytes(), 'sample.xlsx'))"
    )
    done = subprocess.run(
        [sys.executable, "-c", code, str(site / "sample.xlsx")],
        env={**os.environ, "PYTHONPATH": str(tmp_path)}, capture_output=True, text=True, check=True,
    )  # fmt: skip
    theirs = json.loads(done.stdout)["files"]
    assert ours == {f"sample/{name}": text for name, text in theirs.items()}
    expect(sample.page.locator("#unformatted")).to_be_hidden()


def test_desktop_layout(sample: Visit) -> None:
    assert overflow(sample.page) <= 0
    if folder := os.environ.get("UNSHEET_SHOTS"):
        sample.file("model.py")
        sample.page.screenshot(path=Path(folder, "web-desktop.png"), full_page=True)


def test_copy_and_tabs_by_keyboard(sample: Visit) -> None:
    page = sample.page
    source = sample.file("model.py")
    page.keyboard.press("ArrowRight")
    expect(page.get_by_role("tab", selected=True)).to_have_text("excel_functions.py")
    page.keyboard.press("ArrowLeft")
    expect(page.get_by_role("tab", selected=True)).to_be_focused()
    page.get_by_role("button", name="Copy this file").click()
    expect(page.locator("#copied")).to_have_text("Copied model.py")
    assert page.evaluate("navigator.clipboard.readText()").replace("\r\n", "\n") == source


def test_nothing_is_asked_of_another_server(sample: Visit, server: Server) -> None:
    assert any(url.endswith("pyodide.asm.wasm") for url in sample.requests), "worker requests are not seen"
    outside = [u for u in sample.requests if not u.startswith((server.origin + "/", f"blob:{server.origin}/"))]
    assert outside == []
    assert not [line for line in server.seen if not line.startswith("GET ")]


def test_policy_stops_the_worker_and_the_page(sample: Visit, elsewhere: Server, browser: Browser) -> None:
    """The code that holds the workbook cannot reach another origin, even if it tries."""
    send = """url => fetch(url, {method: 'POST', body: 'secret', mode: 'no-cors'})
        .then(() => 'sent', () => 'refused')"""
    [worker] = sample.page.workers
    assert worker.evaluate(send, f"{elsewhere.origin}/worker") == "refused"
    assert sample.page.evaluate(send, f"{elsewhere.origin}/page") == "refused"
    assert elsewhere.seen == []
    free = browser.new_page()  # the same request from a page with no policy does arrive
    free.goto(elsewhere.origin)
    assert free.evaluate(send, f"{elsewhere.origin}/control") == "sent"
    assert "POST /control" in elsewhere.seen
    free.close()


def test_hostile_text_stays_text(visit: Visit, tmp_path: Path) -> None:
    image, script = "<img src=x onerror=hit()>", '"><script>hit()</script>'
    quotes = """'''\"\"\"</pre><svg onload=hit()>\\"""
    data = workbook(tmp_path / "hostile.xlsx", {
        image: {"A1": script, "B1": 5, "A2": quotes, "B2": "=B1*2", "A3": script, "B3": "=B2+1"},
        "it's \"quoted\"": {"A1": image, "B1": f'="{image}"&"!"'},
    })  # fmt: skip
    visit.convert(f"{image}.xlsx", data)
    visit.finished()
    page = visit.page
    assert page.locator("#results-title").text_content() == f"{image}.xlsx"
    seen = {name: visit.file(name) for name in page.locator("#tabs button").all_text_contents()}
    ast.parse(seen["model.py"])
    assert image in seen["model.py"]
    assert image not in seen["REPORT.md"] and "&lt;img" in seen["REPORT.md"]
    assert "<script>hit()</script>" in "".join(seen.values())
    assert page.locator("#results :is(img, script, svg)").count() == 0
    assert page.evaluate("window.hits") == 0
    assert page.locator("[data-count=match]").inner_text() == "3"
    assert not [u for u in visit.requests if u.endswith("/x")]


def test_files_that_cannot_be_converted(visit: Visit, tmp_path: Path) -> None:
    notice = visit.page.locator("#notice")
    visit.convert("huge.xlsx", b"\0" * (25 * 2**20 + 1))
    expect(notice).to_have_text("huge.xlsx is 25.0 MB. The limit on this page is 25 MB.")
    visit.convert("notes.xlsx", b"just some text")
    expect(notice).to_have_text("notes.xlsx could not be converted: this is not an .xlsx file.", timeout=LONG)
    expect(visit.page.locator("#choose")).to_be_visible()
    expect(visit.page.locator("#results")).to_be_hidden()
    visit.convert("good.xlsx", workbook(tmp_path / "good.xlsx", {"S": {"A1": "Price", "B1": 2, "A2": "Twice", "B2": "=B1*2"}}))
    visit.finished()  # the page still works afterwards
    expect(notice).to_be_hidden()


def test_cancel_then_start_again(visit: Visit) -> None:
    page = visit.page
    page.get_by_role("button", name="Try the sample").click()
    page.get_by_role("button", name="Cancel").click()
    expect(page.locator("#choose")).to_be_visible()
    expect(page.locator("#working")).to_be_hidden()
    for _ in range(50):  # Playwright hears about the end of a worker a moment later
        if not page.workers:
            break
        page.wait_for_timeout(100)
    assert page.workers == []
    page.get_by_role("button", name="Try the sample").click()
    visit.finished()


def test_works_without_the_formatter(browser: Browser, address: str) -> None:
    visit = Visit(browser, address.partition("&ruff=")[0] + "&ruff=/vendor/missing/")
    visit.page.get_by_role("button", name="Try the sample").click()
    visit.finished()
    expect(visit.page.locator("#unformatted")).to_be_visible()
    ast.parse(visit.file("model.py"))
    visit.context.close()


def test_dropped_file(visit: Visit) -> None:
    visit.page.evaluate("""() => {
        const data = new DataTransfer();
        data.items.add(new File(['nope'], 'dropped.xlsx'));
        document.body.dispatchEvent(new DragEvent('drop', {dataTransfer: data, bubbles: true, cancelable: true}));
    }""")
    expect(visit.page.locator("#notice")).to_contain_text("dropped.xlsx could not be converted", timeout=LONG)


@pytest.mark.parametrize("scheme", ["light", "dark"])
def test_no_sideways_scrolling_on_a_phone(browser: Browser, address: str, scheme: str) -> None:
    visit = Visit(browser, address, viewport={"width": 375, "height": 740}, color_scheme=scheme)
    assert overflow(visit.page) <= 0
    with visit.page.expect_response("**/sample.xlsx") as answer:
        visit.page.get_by_role("button", name="Try the sample").click()
    visit.finished()
    assert overflow(visit.page) <= 0
    visit.convert("a_very_long_file_name_without_any_spaces_" * 4 + ".xlsx", answer.value.body())
    expect(visit.page.locator("#results-title")).to_contain_text("a_very_long", timeout=LONG)
    assert overflow(visit.page) <= 0
    if folder := os.environ.get("UNSHEET_SHOTS"):
        visit.page.screenshot(path=Path(folder, f"web-phone-{scheme}.png"), full_page=True)
    visit.context.close()


def test_versions_are_pinned_everywhere() -> None:
    page = (WEB / "index.html").read_text(encoding="utf-8")
    packages = json.loads((WEB / "package.json").read_text(encoding="utf-8"))["dependencies"]
    policy = re.search(r'http-equiv="Content-Security-Policy" content="([^"]+)"', page)[1]
    allowed = dict(part.split(" ", 1) for part in policy.split("; "))
    places = [f"https://cdn.jsdelivr.net/npm/{name}@{version}/" for name, version in packages.items()]
    assert sorted(re.findall(r'-base" content="([^"]+)"', page)) == sorted(places)
    assert sorted(allowed["connect-src"].split()) == sorted(["'self'", *places])
    assert sorted(allowed["script-src"].split()) == sorted(["'self'", "'wasm-unsafe-eval'", *places])
    assert allowed["default-src"] == allowed["form-action"] == "'none'"
