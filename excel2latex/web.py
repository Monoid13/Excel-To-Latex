"""The app: a spreadsheet editor in which every cell is LaTeX, typeset as you type.

A small local web server (standard library) serves the editor from ``static/`` and
does the Excel and LaTeX work: importing .xlsx files, and exporting .tex, PDF and
spreadsheets. Run ``excel2latex-web`` (or the app launcher) and it opens in a window.
"""

from __future__ import annotations

import argparse
import base64
import io
import json
import mimetypes
import os
import shutil
import subprocess
import sys
import threading
import time
import webbrowser
from email.parser import BytesParser
from email.policy import default as _email_policy
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import quote, urlparse

from . import __version__
from .converter import Options
from .grid import GridSheet, grid_to_latex, grid_to_rendered_xlsx, grid_to_source_xlsx, workbook_to_grid
from .pdf import PdfError, compile_pdf, pdflatex_available

STATIC = Path(__file__).with_name("static")
MAX_IMPORT = 50 * 1024 * 1024
MAX_EXPORT = 300 * 1024 * 1024  # a rendered export carries a picture of every cell
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
PREFERRED_PORT = 47815  # a fixed port keeps the window's origin, and so its settings, stable
_TYPES = {".html": "text/html; charset=utf-8", ".js": "text/javascript; charset=utf-8",
          ".css": "text/css; charset=utf-8", ".woff2": "font/woff2", ".txt": "text/plain; charset=utf-8",
          ".svg": "image/svg+xml", ".png": "image/png", ".ico": "image/x-icon"}


def data_dir() -> Path:
    """Where the app keeps its autosave."""
    if sys.platform == "win32":
        base = Path(os.environ.get("APPDATA") or Path.home() / "AppData" / "Roaming")
    elif sys.platform == "darwin":
        base = Path.home() / "Library" / "Application Support"
    else:
        base = Path(os.environ.get("XDG_DATA_HOME") or Path.home() / ".local" / "share")
    return base / "excel2latex"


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


def options_from_json(d: dict) -> Options:
    try:
        header_rows = max(0, int(d.get("header_rows", 1)))
    except (TypeError, ValueError):
        header_rows = 1
    return Options(
        booktabs=bool(d.get("booktabs", True)),
        float_env=bool(d.get("float_env", True)),
        caption=bool(d.get("caption", True)),
        standalone=bool(d.get("standalone", False)),
        header_rows=header_rows,
        align=(d.get("align") or "").strip() or None,
    )


def _stem(name: str) -> str:
    stem = "".join(c for c in name.rsplit(".", 1)[0] if c.isalnum() or c in "-_ ").strip()
    return stem or "workbook"


class Lifecycle:
    """Quits the app once its window has been closed (no page has checked in for a while)."""

    def __init__(self, server: ThreadingHTTPServer, idle_seconds: float = 150, bye_grace: float = 6):
        self.server, self.idle, self.grace = server, idle_seconds, bye_grace
        self.last_seen: float | None = None
        self.bye_at: float | None = None
        self.lock = threading.Lock()

    def ping(self) -> None:
        with self.lock:
            self.last_seen, self.bye_at = time.monotonic(), None

    def bye(self) -> None:
        with self.lock:
            self.bye_at = time.monotonic()

    def should_quit(self) -> bool:
        with self.lock:
            now = time.monotonic()
            if self.bye_at is not None and now - self.bye_at > self.grace:
                return True  # the window closed and no page came back (a reload would)
            return self.last_seen is not None and now - self.last_seen > self.idle

    def watch(self) -> None:
        while not self.should_quit():
            time.sleep(1)
        self.server.shutdown()


class Handler(BaseHTTPRequestHandler):
    server_version = "excel2latex"
    lifecycle: Lifecycle | None = None
    state_file: Path | None = None

    # -- plumbing ---------------------------------------------------------- #

    def _send(self, body: bytes, ctype: str, status=HTTPStatus.OK, filename: str | None = None):
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        if filename:
            self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{quote(filename)}")
        self.end_headers()
        self.wfile.write(body)

    def _json(self, obj, status=HTTPStatus.OK):
        self._send(json.dumps(obj, ensure_ascii=False).encode("utf-8"), "application/json; charset=utf-8", status)

    def _error(self, message: str, status=HTTPStatus.BAD_REQUEST):
        self._json({"error": message}, status)

    def _body(self, limit: int) -> bytes | None:
        length = int(self.headers.get("Content-Length") or 0)
        if length > limit:
            self._error(f"Too large (limit {limit // (1024 * 1024)} MB)", HTTPStatus.REQUEST_ENTITY_TOO_LARGE)
            return None
        return self.rfile.read(length)

    def _same_origin(self) -> bool:
        """Refuse requests sent by other web pages to this local server."""
        origin = self.headers.get("Origin")
        if origin is None:
            return True
        host = self.headers.get("Host", "")
        return urlparse(origin).netloc == host

    def log_message(self, fmt, *args):  # keep the console quiet
        pass

    # -- routes ------------------------------------------------------------- #

    def do_GET(self):
        path = urlparse(self.path).path
        if path == "/":
            path = "/static/editor.html"
        if path == "/api/info":
            self._json({"version": __version__, "pdf": pdflatex_available()})
        elif path == "/api/state":
            data = self.state_file.read_bytes() if self.state_file and self.state_file.is_file() else b"null"
            self._send(data, "application/json; charset=utf-8")
        elif path.startswith("/static/"):
            self._static(path[len("/static/"):])
        else:
            self._send(b"Not found", "text/plain", HTTPStatus.NOT_FOUND)

    def _static(self, rel: str):
        target = (STATIC / rel).resolve()
        if STATIC.resolve() not in target.parents or not target.is_file():
            self._send(b"Not found", "text/plain", HTTPStatus.NOT_FOUND)
            return
        ctype = _TYPES.get(target.suffix.lower()) or mimetypes.guess_type(target.name)[0] or "application/octet-stream"
        self._send(target.read_bytes(), ctype)

    def do_POST(self):
        if not self._same_origin():
            self._error("Forbidden", HTTPStatus.FORBIDDEN)
            return
        path = urlparse(self.path).path
        if path in ("/api/ping", "/api/bye"):
            if self.lifecycle:
                self.lifecycle.ping() if path == "/api/ping" else self.lifecycle.bye()
            self._json({"ok": True})
        elif path == "/api/import":
            self._import()
        elif path == "/api/export":
            self._export()
        elif path == "/api/state":
            self._save_state()
        else:
            self._error("Not found", HTTPStatus.NOT_FOUND)

    def _import(self):
        body = self._body(MAX_IMPORT)
        if body is None:
            return
        fields, files = parse_multipart(self.headers.get("Content-Type", ""), body)
        if "file" not in files or not files["file"][1]:
            self._error("Choose an .xlsx file.")
            return
        filename, data = files["file"]
        mode = fields.get("mode", "auto")
        try:
            sheets, used = workbook_to_grid(data, mode if mode in ("auto", "convert", "latex") else "auto")
        except Exception as exc:
            self._error(f"Could not read {filename}: {exc or exc.__class__.__name__}")
            return
        self._json({"name": _stem(filename), "mode": used, "sheets": [s.to_json() for s in sheets]})

    def _export(self):
        body = self._body(MAX_EXPORT)
        if body is None:
            return
        try:
            req = json.loads(body)
            sheets = [GridSheet.from_json(s) for s in req.get("sheets") or []]
            opts = options_from_json(req.get("options") or {})
        except (ValueError, TypeError, AttributeError) as exc:
            self._error(f"Bad request: {exc}")
            return
        fmt, stem = req.get("format"), _stem(req.get("name") or "workbook")
        try:
            if fmt == "preview":  # the LaTeX code panel
                res = grid_to_latex(sheets, opts)
                self._json({"latex": res.latex, "warnings": res.warnings})
            elif fmt == "tex":
                res = grid_to_latex(sheets, opts)
                self._send(res.latex.encode("utf-8"), "text/x-tex; charset=utf-8", filename=f"{stem}.tex")
            elif fmt == "pdf":
                pdf = compile_pdf(grid_to_latex(sheets, opts).document())
                self._send(pdf, "application/pdf", filename=f"{stem}.pdf")
            elif fmt == "source":
                buf = io.BytesIO()
                grid_to_source_xlsx(sheets, buf)
                self._send(buf.getvalue(), XLSX_MIME, filename=f"{stem}-latex.xlsx")
            elif fmt == "rendered":
                pictures: dict[int, list] = {}
                for key, entries in (req.get("pictures") or {}).items():
                    pictures[int(key)] = [(int(r), int(c), base64.b64decode(png), int(w), int(h))
                                          for r, c, png, w, h in entries]
                buf = io.BytesIO()
                grid_to_rendered_xlsx(sheets, pictures, buf, opts.header_rows)
                self._send(buf.getvalue(), XLSX_MIME, filename=f"{stem}-rendered.xlsx")
            else:
                self._error(f"Unknown format: {fmt}")
        except PdfError as exc:
            self._error(str(exc))
        except Exception as exc:  # report, rather than drop the connection
            self._error(f"Export failed: {exc or exc.__class__.__name__}", HTTPStatus.INTERNAL_SERVER_ERROR)

    def _save_state(self):
        body = self._body(MAX_EXPORT)
        if body is None:
            return
        if self.state_file is None:
            self._json({"ok": False})
            return
        try:
            json.loads(body)
        except ValueError:
            self._error("Bad state")
            return
        self.state_file.parent.mkdir(parents=True, exist_ok=True)
        tmp = self.state_file.with_suffix(".tmp")
        tmp.write_bytes(body)
        os.replace(tmp, self.state_file)
        self._json({"ok": True})


# --------------------------------------------------------------------------- #
# Starting the app
# --------------------------------------------------------------------------- #

def _app_browser() -> str | None:
    """A Chromium browser that can open the editor as an app window (no tabs or address bar)."""
    candidates = []
    if sys.platform == "win32":
        for base in (os.environ.get("PROGRAMFILES(X86)"), os.environ.get("PROGRAMFILES"), os.environ.get("LOCALAPPDATA")):
            if base:
                candidates += [Path(base) / "Microsoft/Edge/Application/msedge.exe",
                               Path(base) / "Google/Chrome/Application/chrome.exe"]
    elif sys.platform == "darwin":
        candidates += [Path("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"),
                       Path("/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge"),
                       Path("/Applications/Chromium.app/Contents/MacOS/Chromium")]
    else:
        for name in ("google-chrome", "chromium", "chromium-browser", "microsoft-edge"):
            found = shutil.which(name)
            if found:
                candidates.append(Path(found))
    return next((str(p) for p in candidates if p.is_file()), None)


def open_window(url: str) -> None:
    exe = _app_browser()
    if exe:
        try:
            subprocess.Popen([exe, f"--app={url}", "--window-size=1400,900"],
                             stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            return
        except OSError:
            pass
    webbrowser.open(url)


def make_server(host: str, port: int) -> ThreadingHTTPServer:
    try:
        return ThreadingHTTPServer((host, port), Handler)
    except OSError:
        if port == 0:
            raise
        return ThreadingHTTPServer((host, 0), Handler)  # the port is taken: use any free one


def main(argv: list[str] | None = None) -> None:
    p = argparse.ArgumentParser(prog="excel2latex-web", description="Run the Excel to LaTeX app.")
    p.add_argument("--host", default="127.0.0.1")
    p.add_argument("--port", type=int, default=PREFERRED_PORT,
                   help=f"port to listen on (default {PREFERRED_PORT}, or any free one if taken; 0 = any)")
    p.add_argument("--open", action="store_true", help="open the app in a window")
    p.add_argument("--quit-when-closed", action="store_true",
                   help="stop the server once the app window has been closed")
    args = p.parse_args(argv)

    server = make_server(args.host, args.port)
    Handler.state_file = data_dir() / "autosave.json"
    url = f"http://{args.host}:{server.server_address[1]}/"
    print(f"Excel to LaTeX running at {url}  (Ctrl+C to stop)", flush=True)
    if args.quit_when_closed:
        Handler.lifecycle = Lifecycle(server)
        threading.Thread(target=Handler.lifecycle.watch, daemon=True).start()
    if args.open:
        open_window(url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
