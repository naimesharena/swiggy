"""Browser file-selection menu for the Swiggy annexure reports.

The command line tool asks which annexures to read in the terminal.  This
module serves the same menu as a small local web page: tick the files (or
drop new ones in), choose the options and press Generate.  The report
builders themselves live in build_reports.py and are used unchanged.

Run it with:

    .venv/bin/python report_app.py            # http://localhost:8000
    .venv/bin/python build_reports.py --ui    # same, from the main tool
    PORT=8080 .venv/bin/python report_app.py

Only the Python standard library is used on top of openpyxl.
"""
import json
import os
import re
import threading
import urllib.parse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

import build_reports as core

ROOT = core.BASE_DIR
INCOMING = os.path.join(ROOT, "incoming")
UI_FILE = os.path.join(ROOT, "web_ui.html")
MAX_UPLOAD = 40 * 1024 * 1024  # 40 MB per file is far beyond any annexure

_STATE = {"files": [], "outputs": {}}
_LOCK = threading.Lock()

ALLOWED_SUFFIXES = (".xlsx", ".xlsm", ".xls")


# --------------------------------------------------------------------------
# Data helpers
# --------------------------------------------------------------------------
def scan_files():
    """Every annexure in the project folder (including incoming/)."""
    paths = core.expand_inputs([ROOT])
    rows = core.describe_files(paths)
    files = []
    for index, row in enumerate(rows):
        path = row["path"]
        try:
            size = os.path.getsize(path)
        except OSError:
            size = 0
        rel = os.path.relpath(path, ROOT)
        files.append({
            "index": index,
            "name": os.path.basename(path),
            "folder": os.path.dirname(rel) or ".",
            "path": path,
            "ok": bool(row.get("ok")),
            "why": row.get("why") or "",
            "restaurant": row.get("restaurant") or "",
            "rest_id": str(row.get("rest_id") or ""),
            "gstin": row.get("gstin") or "",
            "period": row.get("period") or "",
            "orders": row.get("orders") if row.get("orders") not in ("", None) else "",
            "payout": row.get("payout") if row.get("payout") not in ("", None) else "",
            "dup_of": row.get("dup_of"),
            "size": size,
            "legacy": path.lower().endswith(".xls"),
        })
    return files


def refresh():
    files = scan_files()
    with _LOCK:
        _STATE["files"] = files
    return files


def _selected_paths(indices):
    with _LOCK:
        files = list(_STATE["files"])
    # keep the on-disk order, drop repeats
    ordered, seen = [], set()
    for i in indices or []:
        try:
            path = files[int(i)]["path"]
        except (TypeError, ValueError, IndexError):
            continue
        if path not in seen:
            seen.add(path)
            ordered.append(path)
    return ordered


def _register_outputs(infos):
    """Turn written files into download links (tokens, never client paths)."""
    for info in infos:
        downloads = []
        for path in info.get("outputs", []):
            with _LOCK:
                token = str(len(_STATE["outputs"]) + 1)
                _STATE["outputs"][token] = path
            downloads.append({
                "name": os.path.basename(path),
                "token": token,
                "size": os.path.getsize(path) if os.path.exists(path) else 0,
            })
        info["downloads"] = downloads
        info.pop("outputs", None)
        info.pop("key", None)
    return infos


def generate(payload):
    indices = payload.get("files") or []
    paths = _selected_paths(indices)
    if not paths:
        raise ValueError("Select at least one annexure.")

    outdir = str(payload.get("outdir") or "reports").strip() or "reports"
    if not os.path.isabs(outdir):
        outdir = os.path.join(ROOT, outdir)

    rate = payload.get("gst_rate")
    gst_rate = None
    if rate not in (None, "", "auto"):
        try:
            gst_rate = float(rate) / 100.0
        except (TypeError, ValueError):
            raise ValueError("GST rate must be a number, e.g. 5 or 18.")
        if not 0 < gst_rate < 1:
            raise ValueError("GST rate must be between 0 and 100 per cent.")

    result = core.generate_reports(
        paths, outdir, gst_rate=gst_rate,
        write_csv=bool(payload.get("csv", True)))

    skipped = [{"file": os.path.basename(p), "why": why} for p, why in result["skipped"]]
    groups = _register_outputs(result["groups"])
    return {
        "ok": True,
        "files_read": result["files_read"],
        "orders": result["orders"],
        "outdir": result["outdir"],
        "index": os.path.relpath(result["index"], ROOT) if result["index"] else "",
        "groups": groups,
        "failures": result["failures"],
        "skipped": skipped,
    }


# --------------------------------------------------------------------------
# HTTP handler
# --------------------------------------------------------------------------
def _json_bytes(obj):
    return json.dumps(obj, ensure_ascii=False).encode("utf-8")


class Handler(BaseHTTPRequestHandler):
    server_version = "SwiggyReports/1.0"

    # -- plumbing ---------------------------------------------------------
    def send_json(self, obj, status=200):
        body = _json_bytes(obj)
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def send_error_json(self, message, status=400):
        self.send_json({"ok": False, "error": message}, status=status)

    def send_file(self, path, download=False):
        if not os.path.isfile(path):
            self.send_error_json("That file is no longer there. Generate again.", 404)
            return
        name = os.path.basename(path)
        with open(path, "rb") as fh:
            body = fh.read()
        ctype = ("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                 if name.lower().endswith(".xlsx") else
                 "text/csv; charset=utf-8" if name.lower().endswith(".csv") else
                 "application/octet-stream")
        self.send_response(200)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        if download:
            self.send_header("Content-Disposition",
                             'attachment; filename="{}"'.format(name.replace('"', "")))
        self.end_headers()
        self.wfile.write(body)

    def log_message(self, fmt, *args):  # keep the console readable
        if "/api/" in (args[0] if args else ""):
            print("  {} {}".format(self.address_string(), fmt % args))

    # -- routes -----------------------------------------------------------
    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        if path in ("/", "/index.html"):
            if not os.path.isfile(UI_FILE):
                self.send_error_json("web_ui.html is missing next to report_app.py", 500)
                return
            with open(UI_FILE, "rb") as fh:
                body = fh.read()
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(body)
            return

        if path == "/api/files":
            try:
                files = refresh()
            except Exception as exc:  # noqa: BLE001
                self.send_error_json("Could not read the folder: {}".format(exc), 500)
                return
            self.send_json({
                "ok": True,
                "root": ROOT,
                "incoming": os.path.relpath(INCOMING, ROOT),
                "files": files,
            })
            return

        m = re.match(r"^/download/(\d+)$", path)
        if m:
            with _LOCK:
                target = _STATE["outputs"].get(m.group(1))
            if not target:
                self.send_error_json("Unknown download link — generate the reports again.", 404)
                return
            self.send_file(target, download=True)
            return

        if path == "/favicon.ico":
            self.send_response(204)
            self.end_headers()
            return

        self.send_error_json("Not found", 404)

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)

        if parsed.path == "/api/generate":
            try:
                length = int(self.headers.get("Content-Length") or 0)
                payload = json.loads(self.rfile.read(length) or b"{}")
                self.send_json(generate(payload))
            except ValueError as exc:
                self.send_error_json(str(exc), 400)
            except Exception as exc:  # noqa: BLE001
                self.send_error_json("Could not build the reports: {}".format(exc), 500)
            return

        if parsed.path == "/api/upload":
            try:
                self.receive_upload()
            except ValueError as exc:
                self.send_error_json(str(exc), 400)
            except Exception as exc:  # noqa: BLE001
                self.send_error_json("Upload failed: {}".format(exc), 500)
            return

        self.send_error_json("Not found", 404)

    def receive_upload(self):
        raw_name = urllib.parse.unquote(self.headers.get("X-Filename") or "")
        name = os.path.basename(raw_name.replace("\\", "/")).strip()
        if not name:
            raise ValueError("No file name was sent.")
        if not name.lower().endswith(ALLOWED_SUFFIXES):
            raise ValueError("{} is not an Excel file (.xlsx, .xlsm or .xls).".format(name))
        if name.startswith("~$"):
            raise ValueError("That looks like an Excel lock file, not an annexure.")

        length = int(self.headers.get("Content-Length") or 0)
        if length <= 0:
            raise ValueError("The file is empty.")
        if length > MAX_UPLOAD:
            raise ValueError("The file is larger than 40 MB.")

        os.makedirs(INCOMING, exist_ok=True)
        target = os.path.join(INCOMING, name)
        stem, suffix = os.path.splitext(target)
        counter = 2
        while os.path.exists(target):
            target = "{}_{}{}".format(stem, counter, suffix)
            counter += 1

        remaining = length
        with open(target, "wb") as fh:
            while remaining > 0:
                chunk = self.rfile.read(min(65536, remaining))
                if not chunk:
                    break
                fh.write(chunk)
                remaining -= len(chunk)
        if remaining:
            os.remove(target)
            raise ValueError("The upload was interrupted.")

        files = refresh()
        with _LOCK:
            index = next((f["index"] for f in files
                          if os.path.abspath(f["path"]) == os.path.abspath(target)), None)
        self.send_json({"ok": True, "name": os.path.basename(target),
                        "folder": os.path.relpath(target, ROOT),
                        "index": index, "files": files})


# --------------------------------------------------------------------------
# Entry point
# --------------------------------------------------------------------------
def run(host="0.0.0.0", port=8000):
    os.makedirs(INCOMING, exist_ok=True)
    try:
        files = refresh()
        print("  {} annexure(s) found in {}".format(len([f for f in files if f["ok"]]), ROOT))
    except Exception as exc:  # noqa: BLE001 - the page will report it
        print("  Could not scan the folder yet: {}".format(exc))

    httpd = ThreadingHTTPServer((host, port), Handler)
    httpd.daemon_threads = True
    print("  Swiggy report builder is running on http://{}:{}".format(host, port))
    print("  Press Ctrl+C to stop.")
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\n  Stopped.")
    finally:
        httpd.server_close()
    return 0


if __name__ == "__main__":
    raise SystemExit(run(port=int(os.environ.get("PORT", "8000"))))
