"""Small browser UI, standard library only: ``excel2latex-web`` then open the printed URL."""

from __future__ import annotations

import argparse
import html
import io
from email.parser import BytesParser
from email.policy import default as _email_policy
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from .converter import Options, convert_cells, workbook_to_latex

MAX_UPLOAD = 25 * 1024 * 1024  # 25 MB

PAGE = """<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8">
<title>Excel to LaTeX</title>
<style>
 body {{ font-family: system-ui, sans-serif; max-width: 960px; margin: 2rem auto; padding: 0 1rem; color: #222; }}
 h1 {{ font-size: 1.5rem; }}
 fieldset {{ border: 1px solid #ccc; border-radius: 6px; margin-bottom: 1rem; }}
 label {{ display: inline-block; margin: .25rem 1rem .25rem 0; }}
 textarea {{ width: 100%; height: 28rem; font-family: ui-monospace, monospace; font-size: .85rem; }}
 .warn {{ background: #fff4d6; border-left: 4px solid #e0a800; padding: .5rem 1rem; }}
 .err {{ background: #fde2e2; border-left: 4px solid #c00; padding: .5rem 1rem; }}
 button {{ padding: .5rem 1.2rem; }}
</style></head><body>
<h1>Excel &rarr; LaTeX</h1>
<form method="post" action="/convert" enctype="multipart/form-data">
 <fieldset><legend>Workbook</legend>
  <input type="file" name="file" accept=".xlsx,.xlsm" required>
  <label>Sheets (comma separated, empty = all) <input name="sheets" value="{sheets}"></label>
 </fieldset>
 <fieldset><legend>Options</legend>
  <label><input type="checkbox" name="booktabs" {booktabs}> booktabs rules</label>
  <label><input type="checkbox" name="float_env" {float_env}> table environment</label>
  <label><input type="checkbox" name="caption" {caption}> caption + label</label>
  <label><input type="checkbox" name="styles" {styles}> keep bold/italic/underline</label>
  <label><input type="checkbox" name="standalone" {standalone}> complete document</label>
  <label>Header rows <input type="number" name="header_rows" min="0" value="{header_rows}" style="width:4em"></label>
  <label>Column spec <input name="align" placeholder="auto" value="{align}" style="width:6em"></label>
 </fieldset>
 <button name="mode" value="tex">Convert to LaTeX table</button>
 <button name="mode" value="cells">Download .xlsx with every cell in LaTeX</button>
</form>
{result}
<script>
function copyTex() {{ navigator.clipboard.writeText(document.getElementById('tex').value); }}
function downloadTex() {{
  const blob = new Blob([document.getElementById('tex').value], {{type: 'text/x-tex'}});
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob);
  a.download = document.getElementById('tex').dataset.name; a.click();
}}
</script>
</body></html>"""

DEFAULT_FORM = {"sheets": "", "booktabs": "on", "float_env": "on", "caption": "on",
                "styles": "on", "standalone": "", "header_rows": "1", "align": ""}


def render(form: dict[str, str], result: str = "") -> bytes:
    ctx = {k: html.escape(form.get(k, "")) for k in ("sheets", "header_rows", "align")}
    for k in ("booktabs", "float_env", "caption", "styles", "standalone"):
        ctx[k] = "checked" if form.get(k) else ""
    return PAGE.format(result=result, **ctx).encode("utf-8")


def parse_multipart(content_type: str, body: bytes) -> tuple[dict[str, str], dict[str, tuple[str, bytes]]]:
    msg = BytesParser(policy=_email_policy).parsebytes(
        b"Content-Type: " + content_type.encode("latin-1") + b"\r\n\r\n" + body
    )
    fields: dict[str, str] = {}
    files: dict[str, tuple[str, bytes]] = {}
    if not msg.is_multipart():
        return fields, files
    for part in msg.iter_parts():
        name = part.get_param("name", header="content-disposition")
        if not name:
            continue
        payload = part.get_payload(decode=True) or b""
        filename = part.get_filename()
        if filename is not None:
            files[name] = (filename, payload)
        else:
            fields[name] = payload.decode("utf-8", "replace")
    return fields, files


def options_from_form(form: dict[str, str]) -> Options:
    sheets = [s.strip() for s in form.get("sheets", "").split(",") if s.strip()] or None
    try:
        header_rows = max(0, int(form.get("header_rows") or 0))
    except ValueError:
        header_rows = 1
    return Options(
        sheets=sheets,
        booktabs=bool(form.get("booktabs")),
        float_env=bool(form.get("float_env")),
        caption=bool(form.get("caption")),
        styles=bool(form.get("styles")),
        standalone=bool(form.get("standalone")),
        header_rows=header_rows,
        align=form.get("align", "").strip() or None,
    )


class Handler(BaseHTTPRequestHandler):
    server_version = "excel2latex"

    def _send(self, body: bytes, ctype="text/html; charset=utf-8", status=HTTPStatus.OK, extra=None):
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        if self.path not in ("/", "/index.html"):
            self._send(b"Not found", "text/plain", HTTPStatus.NOT_FOUND)
            return
        self._send(render(DEFAULT_FORM))

    def do_POST(self):
        if self.path != "/convert":
            self._send(b"Not found", "text/plain", HTTPStatus.NOT_FOUND)
            return
        length = int(self.headers.get("Content-Length") or 0)
        if length > MAX_UPLOAD:
            self._send(b"File too large", "text/plain", HTTPStatus.REQUEST_ENTITY_TOO_LARGE)
            return
        fields, files = parse_multipart(self.headers.get("Content-Type", ""), self.rfile.read(length))
        form = {**{k: "" for k in DEFAULT_FORM}, **fields}

        if "file" not in files or not files["file"][1]:
            self._send(render(form, '<p class="err">Please choose an .xlsx file.</p>'))
            return
        filename, data = files["file"]
        stem = filename.rsplit(".", 1)[0] or "workbook"
        opts = options_from_form(form)

        try:
            if fields.get("mode") == "cells":
                buf = io.BytesIO()
                convert_cells(data, buf, opts)
                safe = "".join(c for c in stem if c.isalnum() or c in "-_ ") or "workbook"
                self._send(
                    buf.getvalue(),
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    extra={"Content-Disposition": f'attachment; filename="{safe}-latex.xlsx"'},
                )
                return
            result = workbook_to_latex(data, opts)
        except Exception as exc:
            msg = html.escape(str(exc) or exc.__class__.__name__)
            self._send(render(form, f'<p class="err">Could not convert {html.escape(filename)}: {msg}</p>'))
            return

        warnings = "".join(f"<li>{html.escape(w)}</li>" for w in result.warnings)
        out = (f'<div class="warn"><ul>{warnings}</ul></div>' if warnings else "") + (
            f'<h2>Result</h2><p><button type="button" onclick="copyTex()">Copy</button> '
            f'<button type="button" onclick="downloadTex()">Download .tex</button></p>'
            f'<textarea id="tex" wrap="off" data-name="{html.escape(stem)}.tex" readonly>'
            f"{html.escape(result.latex)}</textarea>"
        )
        self._send(render(form, out))

    def log_message(self, fmt, *args):  # keep the console quiet
        pass


def main(argv: list[str] | None = None) -> None:
    p = argparse.ArgumentParser(prog="excel2latex-web", description="Run the Excel to LaTeX web UI.")
    p.add_argument("--host", default="127.0.0.1")
    p.add_argument("--port", type=int, default=8000)
    args = p.parse_args(argv)
    server = ThreadingHTTPServer((args.host, args.port), Handler)
    print(f"Excel to LaTeX running at http://{args.host}:{args.port}/  (Ctrl+C to stop)")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
