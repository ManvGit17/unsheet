"""Draw docs/images/before-after.png and demo.gif from the synthetic loan workbook.

Usage: .venv/Scripts/python.exe scripts/make_images.py     (needs Playwright's Chromium)
"""

from __future__ import annotations

import html
import io
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path[:0] = [str(ROOT), str(ROOT / "src")]

from PIL import Image  # noqa: E402
from playwright.sync_api import sync_playwright  # noqa: E402

from tests.samples import loan  # noqa: E402
from tests.workbooks import build  # noqa: E402
from unsheet.cli import summary  # noqa: E402
from unsheet.reader import read_workbook  # noqa: E402
from unsheet.verify import convert, format_code  # noqa: E402

STYLE = """
* { box-sizing: border-box } body { margin: 0; font: 15px/1.45 'Segoe UI', sans-serif; background: #f4f5f2; color: #1d2320 }
main { display: grid; grid-template-columns: max-content 1fr; gap: 28px; padding: 30px; width: 1500px }
main.one { display: block; width: 1000px; min-height: 640px } h2 { font-size: 17px; margin: 0 0 10px; font-weight: 600 }
table { border-collapse: collapse; background: #fff; width: 100%; font-size: 13px }
td, th { border: 1px solid #d5dad3; padding: 4px 7px; white-space: nowrap; text-align: left }
th { background: #e9ece6; font-weight: 500; color: #58625b } td.f { font-family: Consolas, monospace; font-size: 12px; color: #1c6b45 }
pre { margin: 0; background: #1d2622; color: #e6ebe6; padding: 18px 20px; border-radius: 8px; font: 13.5px/1.5 Consolas, monospace }
pre .k { color: #8fc7a6 } pre .c { color: #8b9890 }
"""


def sheet_table(rows: int) -> str:
    cells = loan()["Schedule"]
    head = "".join(f"<th>{c}</th>" for c in " ABCDE")
    body = ""
    for r in range(1, rows + 1):
        body += f"<tr><th>{r}</th>"
        for c in "ABCDE":
            value = str(cells[f"{c}{r}"])
            body += f'<td class="{"f" if value.startswith("=") else ""}">{html.escape(value)}</td>'
        body += "</tr>"
    return f"<table><tr>{head}</tr>{body}</table>"


def paint(code: str) -> str:
    lines = []
    for line in code.split("\n"):
        front, mark, note = line.partition("  # ")
        words = html.escape(front, quote=False).split(" ")
        keys = {"def", "for", "in", "if", "return", "else"}
        text = " ".join(f'<span class="k">{w}</span>' if w in keys else w for w in words)
        lines.append(text + (f'<span class="c">{mark}{html.escape(note)}</span>' if mark else ""))
    return f"<pre>{chr(10).join(lines)}</pre>"


def page(body: str, kind: str = "") -> str:
    return f"<!doctype html><meta charset=utf-8><style>{STYLE}</style><main class='{kind}'>{body}</main>"


def main() -> None:
    with tempfile.TemporaryDirectory() as folder:
        done = convert(read_workbook(build(Path(folder, "loan.xlsx"), loan())))
    source = format_code({"model.py": done.model.source})["model.py"]
    start = source.index("def schedule(")
    code = source[start : source.index("@dataclass", start)].rstrip()
    out = ROOT / "docs" / "images"
    out.mkdir(parents=True, exist_ok=True)
    said = "\n".join(summary(done))
    with sync_playwright() as p:
        browser = p.chromium.launch()
        view = browser.new_page(viewport={"width": 1500, "height": 700}, device_scale_factor=1.5)

        def shot(body: str, kind: str = "") -> bytes:
            view.set_content(page(body, kind))
            return view.locator("main").screenshot()

        both = f"<div><h2>Before: 99 formulas in loan.xlsx</h2>{sheet_table(16)}</div><div><h2>After: model.py</h2>{paint(code)}</div>"
        (out / "before-after.png").write_bytes(shot(both))
        view.set_viewport_size({"width": 1000, "height": 700})
        prompt = "$ uvx unsheet loan.xlsx"
        frames = [
            (shot(f"<h2>loan.xlsx</h2>{sheet_table(16)}", "one"), 2200),
            (shot(f"<h2>Terminal</h2>{paint(prompt)}", "one"), 1200),
            (shot(f"<h2>Terminal</h2>{paint(prompt + chr(10) + chr(10) + said)}", "one"), 2600),
            (shot(f"<h2>model.py</h2>{paint(code)}", "one"), 4500),
        ]
        browser.close()
    images = [Image.open(io.BytesIO(data)).convert("RGB") for data, _ in frames]
    size = images[0].width, max(i.height for i in images)
    canvas = []
    for image in images:
        frame = Image.new("RGB", size, "#f4f5f2")
        frame.paste(image)
        canvas.append(frame.resize((1000, round(size[1] * 1000 / size[0]))).quantize(64))
    canvas[0].save(out / "demo.gif", save_all=True, append_images=canvas[1:], duration=[t for _, t in frames], loop=0)
    for path in sorted(out.iterdir()):
        print(path.name, f"{path.stat().st_size:,} bytes")


if __name__ == "__main__":
    main()
