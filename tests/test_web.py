import base64
import io
import re
import threading
import urllib.request
import uuid
from http.server import ThreadingHTTPServer

import pytest
from openpyxl import Workbook, load_workbook

from excel2latex.pdf import pdflatex_available
from excel2latex.web import Handler, options_from_form


@pytest.fixture
def server():
    srv = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    yield f"http://127.0.0.1:{srv.server_address[1]}"
    srv.shutdown()
    srv.server_close()


def _post(url, fields, file_bytes=None, filename="t.xlsx"):
    boundary = uuid.uuid4().hex
    body = b""
    for k, v in fields.items():
        body += f'--{boundary}\r\nContent-Disposition: form-data; name="{k}"\r\n\r\n{v}\r\n'.encode()
    if file_bytes is not None:
        body += (f'--{boundary}\r\nContent-Disposition: form-data; name="file"; filename="{filename}"\r\n'
                 "Content-Type: application/octet-stream\r\n\r\n").encode() + file_bytes + b"\r\n"
    body += f"--{boundary}--\r\n".encode()
    req = urllib.request.Request(url + "/convert", data=body,
                                 headers={"Content-Type": f"multipart/form-data; boundary={boundary}"})
    with urllib.request.urlopen(req) as resp:
        return resp.read().decode()


def _workbook():
    wb = Workbook()
    wb.active.title = "Data"
    wb.active.append(["Item & Co", "Price"])
    wb.active.append(["<script>alert(1)</script>", 9.5])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _data_uri(page, filename):
    m = re.search(r'href="data:[^;]+;base64,([^"]+)" download="' + re.escape(filename) + '"', page)
    assert m, f"no download for {filename}"
    return base64.b64decode(m.group(1))


def test_index(server):
    with urllib.request.urlopen(server + "/") as resp:
        assert resp.status == 200
        assert "Excel &rarr; LaTeX" in resp.read().decode()


def test_convert_renders_and_returns_everything(server):
    page = _post(server, {"booktabs": "on", "float_env": "on", "caption": "on", "styles": "on",
                          "header_rows": "1"}, _workbook(), "My File.xlsx")
    # rendered preview
    assert '<table class="tex-table booktabs">' in page
    assert "<caption>Table 1: Data</caption>" in page
    assert "<td style=\"text-align:left\">Item &amp; Co</td>" in page
    assert "&lt;script&gt;alert(1)&lt;/script&gt;" in page  # user text is never raw HTML
    assert "<script>alert(1)" not in page
    # LaTeX source
    assert r"Item \&amp; Co &amp; Price \\" in page
    # downloads
    tex = _data_uri(page, "My File.tex").decode()
    assert r"\begin{tabular}{lr}" in tex
    xlsx = load_workbook(io.BytesIO(_data_uri(page, "My File-latex.xlsx"))).active
    assert xlsx["A1"].value == r"Item \& Co"
    if pdflatex_available():
        assert _data_uri(page, "My File.pdf").startswith(b"%PDF")
    else:
        assert "Install a TeX distribution" in page


def test_errors_are_shown(server):
    assert "Please choose" in _post(server, {})
    assert "Could not convert" in _post(server, {}, b"not excel")
    assert "Invalid column spec" in _post(server, {"align": r"l}\input{x"}, _workbook())
    empty = io.BytesIO()
    Workbook().save(empty)
    assert "contain no data" in _post(server, {}, empty.getvalue())


def test_options_from_form():
    o = options_from_form({"sheets": " A, B ,", "header_rows": "-3", "booktabs": "on", "align": " lc "})
    assert o.sheets == ["A", "B"] and o.header_rows == 0 and o.booktabs and not o.float_env
    assert o.align == "lc"
    assert options_from_form({"header_rows": "x"}).header_rows == 1


def test_works_without_pdflatex(monkeypatch):
    import excel2latex.web as web
    monkeypatch.setattr(web, "pdflatex_available", lambda: False)
    page = web.build_result("x.xlsx", _workbook(), web.options_from_form(web.DEFAULT_FORM))
    assert "tex-table" in page and "x-latex.xlsx" in page
    assert "Install a TeX distribution" in page and "x.pdf" not in page and 'data-tab="pdf"' not in page
