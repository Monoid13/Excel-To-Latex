import io
import threading
import urllib.request
import uuid
from http.server import ThreadingHTTPServer

import pytest
from openpyxl import Workbook, load_workbook

from excel2latex.web import Handler, options_from_form


@pytest.fixture
def server():
    srv = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    yield f"http://127.0.0.1:{srv.server_address[1]}"
    srv.shutdown()
    srv.server_close()


def _post(url, fields, file_bytes=None):
    boundary = uuid.uuid4().hex
    body = b""
    for k, v in fields.items():
        body += f'--{boundary}\r\nContent-Disposition: form-data; name="{k}"\r\n\r\n{v}\r\n'.encode()
    if file_bytes is not None:
        body += (f'--{boundary}\r\nContent-Disposition: form-data; name="file"; filename="t.xlsx"\r\n'
                 "Content-Type: application/octet-stream\r\n\r\n").encode() + file_bytes + b"\r\n"
    body += f"--{boundary}--\r\n".encode()
    req = urllib.request.Request(url + "/convert", data=body,
                                 headers={"Content-Type": f"multipart/form-data; boundary={boundary}"})
    with urllib.request.urlopen(req) as resp:
        return resp.headers, resp.read()


def _workbook():
    wb = Workbook()
    wb.active.append(["a & b", 1])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_index(server):
    with urllib.request.urlopen(server + "/") as resp:
        assert resp.status == 200
        assert b"Excel &rarr; LaTeX" in resp.read()


def test_convert_tex(server):
    _, body = _post(server, {"mode": "tex", "booktabs": "on", "header_rows": "0"}, _workbook())
    assert b"a \\&amp; b &amp; 1 \\\\" in body  # HTML-escaped LaTeX in the textarea


def test_convert_cells_download(server):
    headers, body = _post(server, {"mode": "cells"}, _workbook())
    assert "attachment" in headers["Content-Disposition"]
    assert load_workbook(io.BytesIO(body)).active["A1"].value == r"a \& b"


def test_errors_are_shown(server):
    _, body = _post(server, {"mode": "tex"})
    assert b"Please choose" in body
    _, body = _post(server, {"mode": "tex"}, b"not excel")
    assert b"Could not convert" in body


def test_options_from_form():
    o = options_from_form({"sheets": " A, B ,", "header_rows": "-3", "booktabs": "on", "align": " lc "})
    assert o.sheets == ["A", "B"] and o.header_rows == 0 and o.booktabs and not o.float_env
    assert o.align == "lc"
    assert options_from_form({"header_rows": "x"}).header_rows == 1
