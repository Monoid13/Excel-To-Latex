"""Browser app: upload an .xlsx, see the rendered LaTeX tables, download the results.

Run ``excel2latex-web`` and open the printed URL.
"""

from __future__ import annotations

import argparse
import base64
import html
import io
import webbrowser
from email.parser import BytesParser
from email.policy import default as _email_policy
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from .converter import Options, convert_cells, workbook_to_latex
from .pdf import PdfError, compile_pdf, pdflatex_available
from .preview import PREVIEW_CSS, sheet_to_html
from .rendered import convert_rendered

MAX_UPLOAD = 25 * 1024 * 1024  # 25 MB
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

PAGE = """<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Excel to LaTeX</title>
<style>
 :root {{ --accent: #2b5797; }}
 body {{ font-family: system-ui, sans-serif; max-width: 1040px; margin: 2rem auto; padding: 0 1rem; color: #222; }}
 h1 {{ font-size: 1.6rem; margin-bottom: .2rem; }}
 .sub {{ color: #555; margin-top: 0; }}
 form {{ background: #f6f7f9; border: 1px solid #dde1e6; border-radius: 8px; padding: 1rem 1.2rem; }}
 .drop {{ display: block; border: 2px dashed #9aa7b8; border-radius: 8px; padding: 1.2rem; text-align: center;
          background: #fff; cursor: pointer; margin-bottom: .8rem; }}
 .drop.over {{ border-color: var(--accent); background: #eef3fb; }}
 .drop input {{ display: block; margin: .5rem auto 0; }}
 details {{ margin: .6rem 0; }}
 summary {{ cursor: pointer; color: var(--accent); }}
 .opts label {{ display: inline-block; margin: .3rem 1.2rem .3rem 0; }}
 .primary {{ background: var(--accent); color: #fff; border: 0; border-radius: 6px; padding: .6rem 1.6rem; font-size: 1rem; cursor: pointer; }}
 .warn {{ background: #fff4d6; border-left: 4px solid #e0a800; padding: .4rem 1rem; margin: 1rem 0; }}
 .err {{ background: #fde2e2; border-left: 4px solid #c00; padding: .6rem 1rem; margin: 1rem 0; }}
 .downloads a {{ display: inline-block; margin: .3rem .6rem .3rem 0; padding: .5rem 1rem; border-radius: 6px;
                 background: var(--accent); color: #fff; text-decoration: none; }}
 .downloads .note {{ color: #666; font-size: .9rem; }}
 .tabs {{ display: flex; gap: .3rem; border-bottom: 1px solid #ccc; margin-top: 1.5rem; }}
 .tabs button {{ border: 1px solid #ccc; border-bottom: 0; background: #f1f1f1; padding: .5rem 1rem;
                 border-radius: 6px 6px 0 0; cursor: pointer; }}
 .tabs button.active {{ background: #fff; font-weight: 600; position: relative; top: 1px; }}
 .panel {{ display: none; border: 1px solid #ccc; border-top: 0; padding: 1rem; background: #fff; }}
 .panel.active {{ display: block; }}
 textarea {{ width: 100%; height: 30rem; font-family: ui-monospace, monospace; font-size: .85rem; box-sizing: border-box; }}
 iframe {{ width: 100%; height: 75vh; border: 0; }}
 {preview_css}
</style></head><body>
<h1>Excel &rarr; LaTeX</h1>
<p class="sub">Import an .xlsx file to see it rendered as LaTeX tables and download the results.</p>
<form method="post" action="/convert" enctype="multipart/form-data" id="form">
 <label class="drop" id="drop">Drop an .xlsx file here or choose one
  <input type="file" name="file" id="file" accept=".xlsx,.xlsm" required></label>
 <details{open_opts}><summary>Options</summary><div class="opts">
  <label>Sheets <input name="sheets" value="{sheets}" placeholder="all (or: Sheet1, Sheet2)"></label>
  <label>Header rows <input type="number" name="header_rows" min="0" value="{header_rows}" style="width:4em"></label>
  <label>Column spec <input name="align" placeholder="auto, e.g. lrr" value="{align}" style="width:8em"></label><br>
  <label><input type="checkbox" name="booktabs" {booktabs}> booktabs rules</label>
  <label><input type="checkbox" name="float_env" {float_env}> table environment</label>
  <label><input type="checkbox" name="caption" {caption}> caption + label</label>
  <label><input type="checkbox" name="styles" {styles}> keep bold/italic/underline</label>
  <label><input type="checkbox" name="standalone" {standalone}> .tex is a complete document</label>
 </div></details>
 <button class="primary">Convert</button>
</form>
{result}
<script>
const drop = document.getElementById('drop'), file = document.getElementById('file');
['dragenter','dragover'].forEach(e => drop.addEventListener(e, ev => {{ ev.preventDefault(); drop.classList.add('over'); }}));
['dragleave','drop'].forEach(e => drop.addEventListener(e, ev => {{ ev.preventDefault(); drop.classList.remove('over'); }}));
drop.addEventListener('drop', ev => {{ if (ev.dataTransfer.files.length) {{ file.files = ev.dataTransfer.files;
  document.getElementById('form').submit(); }} }});
file.addEventListener('change', () => {{ if (file.files.length) document.getElementById('form').submit(); }});
function show(name) {{
  document.querySelectorAll('.tabs button').forEach(b => b.classList.toggle('active', b.dataset.tab === name));
  document.querySelectorAll('.panel').forEach(p => p.classList.toggle('active', p.id === name));
}}
function copyTex(btn) {{ navigator.clipboard.writeText(document.getElementById('tex').value);
  btn.textContent = 'Copied'; setTimeout(() => btn.textContent = 'Copy LaTeX', 1500); }}
const pdfData = document.getElementById('pdf-data');
if (pdfData) {{
  const bytes = Uint8Array.from(atob(pdfData.textContent), c => c.charCodeAt(0));
  document.getElementById('pdf-frame').src = URL.createObjectURL(new Blob([bytes], {{type: 'application/pdf'}}));
}}
</script>
</body></html>"""

DEFAULT_FORM = {"sheets": "", "booktabs": "on", "float_env": "on", "caption": "on",
                "styles": "on", "standalone": "", "header_rows": "1", "align": ""}


def render(form: dict[str, str], result: str = "", open_opts: bool = False) -> bytes:
    ctx = {k: html.escape(form.get(k, "")) for k in ("sheets", "header_rows", "align")}
    for k in ("booktabs", "float_env", "caption", "styles", "standalone"):
        ctx[k] = "checked" if form.get(k) else ""
    return PAGE.format(result=result, preview_css=PREVIEW_CSS,
                       open_opts=" open" if open_opts else "", **ctx).encode("utf-8")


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


def _download(label: str, data: bytes, mime: str, filename: str) -> str:
    b64 = base64.b64encode(data).decode("ascii")
    return (f'<a href="data:{mime};base64,{b64}" download="{html.escape(filename)}">'
            f"{html.escape(label)}</a>")


def build_result(filename: str, data: bytes, opts: Options) -> str:
    """Convert an uploaded workbook and return the HTML for the result section."""
    stem = "".join(c for c in filename.rsplit(".", 1)[0] if c.isalnum() or c in "-_ ").strip() or "workbook"
    result = workbook_to_latex(data, opts)
    if not any(s.rows for s in result.sheets):
        raise ValueError("the selected sheets contain no data.")

    cells = io.BytesIO()
    convert_cells(data, cells, opts)
    rendered = io.BytesIO()
    convert_rendered(data, rendered, opts)

    pdf, pdf_note = None, ""
    if pdflatex_available():
        try:
            pdf = compile_pdf(result.document())
        except PdfError as exc:
            pdf_note = f"PDF not available: {exc}"
    else:
        pdf_note = "Install a TeX distribution (pdflatex) to also get a compiled PDF."

    links = [
        _download("Download .tex", result.latex.encode("utf-8"), "text/x-tex", f"{stem}.tex"),
        _download("Download LaTeX spreadsheet (.xlsx)", cells.getvalue(), XLSX_MIME, f"{stem}-latex.xlsx"),
        _download("Download rendered spreadsheet (.xlsx)", rendered.getvalue(), XLSX_MIME,
                  f"{stem}-rendered.xlsx"),
    ]
    if pdf:
        links.append(_download("Download PDF", pdf, "application/pdf", f"{stem}.pdf"))
    if pdf_note:
        links.append(f'<span class="note">{html.escape(pdf_note)}</span>')

    warnings = "".join(f"<li>{html.escape(w)}</li>" for w in result.warnings)
    previews, n = [], 0
    for sheet in result.sheets:
        if sheet.rows:
            n += 1
            previews.append(sheet_to_html(sheet, n))

    tabs = ['<button type="button" data-tab="preview" class="active" onclick="show(\'preview\')">Rendered</button>']
    if pdf:
        tabs.append('<button type="button" data-tab="pdf" onclick="show(\'pdf\')">PDF</button>')
    tabs.append('<button type="button" data-tab="source" onclick="show(\'source\')">LaTeX source</button>')

    out = [f"<h2>{html.escape(filename)}</h2>"]
    if warnings:
        out.append(f'<div class="warn"><ul>{warnings}</ul></div>')
    out.append(f'<div class="downloads">{"".join(links)}</div>')
    out.append(f'<div class="tabs">{"".join(tabs)}</div>')
    out.append(f'<div class="panel active" id="preview">{"".join(previews)}</div>')
    if pdf:
        out.append('<div class="panel" id="pdf"><iframe id="pdf-frame" title="PDF"></iframe>'
                   f'<script type="application/octet-stream" id="pdf-data">{base64.b64encode(pdf).decode()}</script></div>')
    out.append('<div class="panel" id="source"><p><button type="button" onclick="copyTex(this)">Copy LaTeX</button></p>'
               f'<textarea id="tex" wrap="off" readonly>{html.escape(result.latex)}</textarea></div>')
    return "".join(out)


class Handler(BaseHTTPRequestHandler):
    server_version = "excel2latex"

    def _send(self, body: bytes, ctype="text/html; charset=utf-8", status=HTTPStatus.OK):
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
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
            self._send(b"File too large (limit 25 MB)", "text/plain", HTTPStatus.REQUEST_ENTITY_TOO_LARGE)
            return
        fields, files = parse_multipart(self.headers.get("Content-Type", ""), self.rfile.read(length))
        # Unchecked checkboxes are absent from a submitted form.
        form = {**{k: "" for k in DEFAULT_FORM}, **fields}

        if "file" not in files or not files["file"][1]:
            self._send(render(form, '<p class="err">Please choose an .xlsx file.</p>'))
            return
        filename, data = files["file"]
        try:
            result = build_result(filename, data, options_from_form(form))
        except Exception as exc:
            msg = html.escape(str(exc) or exc.__class__.__name__)
            self._send(render(form, f'<p class="err">Could not convert {html.escape(filename)}: {msg}</p>', True))
            return
        self._send(render(form, result))

    def log_message(self, fmt, *args):  # keep the console quiet
        pass


def main(argv: list[str] | None = None) -> None:
    p = argparse.ArgumentParser(prog="excel2latex-web", description="Run the Excel to LaTeX web app.")
    p.add_argument("--host", default="127.0.0.1")
    p.add_argument("--port", type=int, default=8000, help="port to listen on (0 = any free port)")
    p.add_argument("--open", action="store_true", help="open the app in the default browser")
    args = p.parse_args(argv)
    server = ThreadingHTTPServer((args.host, args.port), Handler)
    url = f"http://{args.host}:{server.server_address[1]}/"
    print(f"Excel to LaTeX running at {url}  (Ctrl+C to stop)")
    if not pdflatex_available():
        print("Note: pdflatex not found; previews and downloads work, PDF output is disabled.")
    if args.open:
        webbrowser.open(url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
