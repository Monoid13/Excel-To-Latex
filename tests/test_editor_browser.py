"""The editor in a real browser (Edge or Chrome via Playwright); skipped when neither is available.

    pip install playwright && pytest tests/test_editor_browser.py
"""

import io
import threading
import zipfile
from http.server import ThreadingHTTPServer

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

from excel2latex.web import Handler

sync_api = pytest.importorskip("playwright.sync_api")


@pytest.fixture(scope="module")
def page(tmp_path_factory):
    Handler.state_file = tmp_path_factory.mktemp("state") / "autosave.json"
    Handler.lifecycle = None
    srv = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    with sync_api.sync_playwright() as p:
        browser = None
        for channel in ("msedge", "chrome"):
            try:
                browser = p.chromium.launch(channel=channel, headless=True)
                break
            except Exception:
                continue
        if browser is None:
            pytest.skip("no Edge or Chrome to drive")
        pg = browser.new_page(viewport={"width": 1300, "height": 800}, accept_downloads=True)
        pg.add_init_script("delete window.showSaveFilePicker;")  # plain downloads in tests
        errors = []
        pg.on("pageerror", lambda e: errors.append(str(e)))
        pg.goto(f"http://127.0.0.1:{srv.server_address[1]}/")
        pg.wait_for_selector("#grid td")
        pg.errors = errors
        yield pg
        browser.close()
    srv.shutdown()
    srv.server_close()


def _cell(page, r, c):
    return page.locator(f'td[data-r="{r}"][data-c="{c}"]')


def _type(page, r, c, text):
    _cell(page, r, c).click()
    page.keyboard.type(text)
    page.keyboard.press("Enter")


def _export(page, fmt, path):
    with page.expect_download() as dl:
        page.click('[data-menu="menu-export"]')
        page.click(f'[data-export="{fmt}"]')
    dl.value.save_as(path)
    return path


def test_typing_typesets_live(page):
    _type(page, 0, 0, r"\textbf{Quantity}")
    _type(page, 1, 0, r"$\frac{a}{b}$")
    _type(page, 1, 1, "1.5")
    _cell(page, 2, 0).click()
    page.keyboard.type("first line")
    page.keyboard.press("Alt+Enter")
    page.keyboard.type(r"\textit{second}")
    assert _cell(page, 2, 0).locator(".ln").count() == 2  # typeset before Enter
    page.keyboard.press("Enter")
    assert _cell(page, 1, 0).locator(".mfrac").count() == 1
    assert "al-r" in _cell(page, 1, 1).get_attribute("class")
    assert not page.errors


def test_errors_undo_and_cancel(page):
    _type(page, 3, 0, "50% off")
    assert "err" in _cell(page, 3, 0).get_attribute("class")
    assert "LaTeX error" in page.inner_text("#status")
    page.keyboard.press("Control+z")
    assert _cell(page, 3, 0).inner_text().strip() == ""
    _cell(page, 3, 0).click()
    page.keyboard.type("draft")
    page.keyboard.press("Escape")
    assert _cell(page, 3, 0).inner_text().strip() == ""


def test_code_panel(page):
    page.click("#btn-code")
    page.wait_for_function("document.querySelector('#code').textContent.includes('tabular')")
    code = page.inner_text("#code")
    assert r"\makecell[l]{first line \\ \textit{second}}" in code and r"$\frac{a}{b}$ & 1.5 \\" in code
    page.click("#btn-closecode")


def test_rendered_export(page, tmp_path):
    path = _export(page, "rendered", tmp_path / "r.xlsx")
    assert len(load_workbook(path).active._images) == 4
    with zipfile.ZipFile(path) as z:
        assert min(len(z.read(n)) for n in z.namelist() if n.startswith("xl/media/")) > 300  # not blank


def test_import_and_round_trip(page, tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Imported"
    ws.append(["Item", "Price & tax"])
    ws.append(["中文", 0.25])
    ws.append(["Merged", None])
    ws.merge_cells("A3:B3")
    ws["A1"].font = Font(bold=True)
    ws["B2"].number_format = "0%"
    src = tmp_path / "in.xlsx"
    wb.save(src)
    page.set_input_files("#file", str(src))
    page.wait_for_function("document.querySelector('#status').textContent.includes('Imported')")
    assert "中文" in page.inner_text("#grid") and page.locator("td[colspan='2']").count() == 1
    latex = load_workbook(_export(page, "source", tmp_path / "l.xlsx")).active
    assert latex["B1"].value == r"Price \& tax" and latex["B2"].value == r"25\%"
    page.set_input_files("#file", str(tmp_path / "l.xlsx"))  # re-import: kept as LaTeX
    page.wait_for_function("document.querySelector('#status').textContent.includes('already hold LaTeX')")
    assert "Price & tax" in page.inner_text("#grid").replace("\xa0", " ")  # KaTeX spaces are non-breaking
    assert not page.errors
