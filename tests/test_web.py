import base64
import io
import json
import threading
import time
import urllib.error
import urllib.request
import uuid
from http.server import ThreadingHTTPServer

import pytest
from openpyxl import Workbook, load_workbook

from excel2latex.rendered import render_png
from excel2latex.web import Handler, Lifecycle


@pytest.fixture
def server(tmp_path):
    Handler.state_file = tmp_path / "autosave.json"
    Handler.lifecycle = None
    srv = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    yield f"http://127.0.0.1:{srv.server_address[1]}"
    srv.shutdown()
    srv.server_close()


def _get(url):
    with urllib.request.urlopen(url) as resp:
        return resp.status, resp.headers, resp.read()


def _post_json(url, obj, headers=None):
    req = urllib.request.Request(url, data=json.dumps(obj).encode(),
                                 headers={"Content-Type": "application/json", **(headers or {})})
    with urllib.request.urlopen(req) as resp:
        return resp.headers, resp.read()


def _import(base, data, mode="auto", filename="Book 1.xlsx"):
    boundary = uuid.uuid4().hex
    body = (f'--{boundary}\r\nContent-Disposition: form-data; name="mode"\r\n\r\n{mode}\r\n'
            f'--{boundary}\r\nContent-Disposition: form-data; name="file"; filename="{filename}"\r\n'
            "Content-Type: application/octet-stream\r\n\r\n").encode() + data + f"\r\n--{boundary}--\r\n".encode()
    req = urllib.request.Request(base + "/api/import", data=body,
                                 headers={"Content-Type": f"multipart/form-data; boundary={boundary}"})
    with urllib.request.urlopen(req) as resp:
        return json.loads(resp.read())


def _workbook() -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Name", "Share"])
    ws.append(["A & B", 0.25])
    ws["B2"].number_format = "0%"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


SHEETS = [{"name": "Results", "cells": [[r"\textbf{Name}", "Value"], [r"$\alpha$", "1.5"], ["two\nlines", ""]],
           "merges": [], "aligns": ["", ""], "widths": [None, None]}]


def test_editor_and_static_files(server):
    status, headers, body = _get(server + "/")
    assert status == 200 and b'id="grid"' in body and headers["Content-Type"].startswith("text/html")
    _, headers, _ = _get(server + "/static/katex/katex.min.js")
    assert headers["Content-Type"].startswith("text/javascript")
    _, headers, _ = _get(server + "/static/katex/fonts/KaTeX_Main-Regular.woff2")
    assert headers["Content-Type"] == "font/woff2"
    for bad in ("/static/../web.py", "/static/%2e%2e/web.py", "/nothing"):
        with pytest.raises(urllib.error.HTTPError) as err:
            _get(server + bad)
        assert err.value.code == 404


def test_info(server):
    _, _, body = _get(server + "/api/info")
    info = json.loads(body)
    assert "version" in info and isinstance(info["pdf"], bool)


def test_import_converts_and_reports_mode(server):
    data = _import(server, _workbook())
    assert data["name"] == "Book 1" and data["mode"] == "convert"
    assert data["sheets"][0]["cells"] == [["Name", "Share"], [r"A \& B", r"25\%"]]
    raw = _import(server, _workbook(), mode="latex")
    assert raw["mode"] == "latex" and raw["sheets"][0]["cells"][1][0] == "A & B"


def test_import_rejects_non_excel(server):
    with pytest.raises(urllib.error.HTTPError) as err:
        _import(server, b"not a workbook")
    assert err.value.code == 400 and "Could not read" in json.loads(err.value.read())["error"]


def test_export_preview_and_tex(server):
    _, body = _post_json(server + "/api/export", {"format": "preview", "sheets": SHEETS, "options": {}})
    latex = json.loads(body)["latex"]
    assert r"\begin{tabular}{lr}" in latex and r"\makecell[l]{two \\ lines}" in latex
    headers, body = _post_json(server + "/api/export", {"format": "tex", "name": "My table", "sheets": SHEETS,
                                                         "options": {"standalone": True, "booktabs": False}})
    assert "My%20table.tex" in headers["Content-Disposition"]
    assert body.decode().startswith(r"\documentclass") and r"\hline" in body.decode()


def test_export_source_round_trip(server):
    headers, body = _post_json(server + "/api/export", {"format": "source", "name": "t", "sheets": SHEETS})
    assert "t-latex.xlsx" in headers["Content-Disposition"]
    back = _import(server, body)
    assert back["mode"] == "latex" and back["sheets"][0]["cells"] == SHEETS[0]["cells"]


def test_export_rendered(server):
    png, w, h = render_png("x")
    pictures = {"0": [[0, 0, base64.b64encode(png).decode(), w, h], [1, 1, base64.b64encode(png).decode(), w, h]]}
    _, body = _post_json(server + "/api/export", {"format": "rendered", "sheets": SHEETS, "pictures": pictures})
    ws = load_workbook(io.BytesIO(body)).active
    assert ws.title == "Results" and len(ws._images) == 2


def test_export_errors(server):
    with pytest.raises(urllib.error.HTTPError) as err:
        _post_json(server + "/api/export", {"format": "nope", "sheets": SHEETS})
    assert err.value.code == 400


def test_autosave(server):
    _, _, body = _get(server + "/api/state")
    assert json.loads(body) is None
    _post_json(server + "/api/state", {"version": 1, "book": {"sheets": SHEETS}})
    _, _, body = _get(server + "/api/state")
    assert json.loads(body)["book"]["sheets"][0]["name"] == "Results"


def test_other_sites_cannot_post(server):
    with pytest.raises(urllib.error.HTTPError) as err:
        _post_json(server + "/api/state", {"x": 1}, headers={"Origin": "https://evil.example"})
    assert err.value.code == 403
    _post_json(server + "/api/state", {"x": 1}, headers={"Origin": server})  # same origin is fine


def test_lifecycle_quits_after_the_window_closes():
    class FakeServer:
        stopped = False

        def shutdown(self):
            FakeServer.stopped = True

    life = Lifecycle(FakeServer(), idle_seconds=60, bye_grace=0.2)
    assert not life.should_quit()  # no window yet: wait for one
    life.ping()
    assert not life.should_quit()
    life.bye()
    assert not life.should_quit()  # a reload pings again within the grace period
    time.sleep(0.3)
    assert life.should_quit()
    life.ping()
    assert not life.should_quit()
