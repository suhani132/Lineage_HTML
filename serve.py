"""Serve the STM lineage UI with live data from the Excel workbook.

Usage:  python3 serve.py [path/to/STM.xlsx] [--port 8765]

GET /api/stm      -> parsed workbook JSON (re-parsed only when the file mtime changes)
GET /api/version  -> {"mtime": ..., "filePath": ..., "error": ...}  (UI polls this to auto-refresh)
Everything else is served as static files from this folder.
"""
import sys
import json
import argparse
import threading
import http.server
from pathlib import Path
import openpyxl

from stm_parse import parse_workbook

HERE = Path(__file__).resolve().parent
DEFAULT_XLSX = Path.home() / "OneDrive - Xebia" / "STM_MVP_SOURCES.xlsx"
if not DEFAULT_XLSX.exists():
    DEFAULT_XLSX = Path.home() / "Downloads" / "STM_MVP_SOURCES.xlsx"


class Store:
    def __init__(self, path):
        self.path = Path(path).expanduser().resolve()
        self.lock = threading.Lock()
        self.data, self.mtime, self.error = None, None, None

    def get(self):
        with self.lock:
            try:
                mtime = self.path.stat().st_mtime
            except OSError as e:
                self.error = f"Cannot read {self.path}: {e}"
                return self.data, self.error
            if mtime != self.mtime:
                try:
                    self.data = parse_workbook(self.path)
                    self.data["filePath"] = str(self.path)
                    self.mtime, self.error = mtime, None
                except Exception as e:  # file mid-save or malformed: keep last good copy
                    self.error = f"Parse failed ({type(e).__name__}: {e}); showing last good version"
            return self.data, self.error

    def update_cell(self, sheet_name, cell_coord, new_value):
        with self.lock:
            if not self.path.exists():
                return False, f"Workbook not found at {self.path}"
            try:
                wb = openpyxl.load_workbook(self.path, data_only=False)
            except Exception as e:
                return False, f"Failed to open workbook: {e}"

            if sheet_name not in wb.sheetnames:
                return False, f"Sheet '{sheet_name}' not found in workbook"

            ws = wb[sheet_name]
            try:
                cell = ws[cell_coord]
                old_val = str(cell.value or "")
                cell.value = str(new_value).strip()
            except Exception as e:
                return False, f"Cannot access cell {cell_coord} in sheet {sheet_name}: {e}"

            try:
                wb.save(self.path)
            except PermissionError:
                return False, (
                    f"Permission denied when saving {self.path.name}. "
                    "The file appears to be open and locked by Microsoft Excel desktop. "
                    "Please close Excel or save your work, then try again."
                )
            except Exception as e:
                return False, f"Failed to save workbook: {e}"

            try:
                mtime = self.path.stat().st_mtime
                self.data = parse_workbook(self.path)
                self.data["filePath"] = str(self.path)
                self.mtime, self.error = mtime, None
            except Exception as e:
                self.error = f"Parse failed after update: {e}"

            return True, {
                "sheet": sheet_name,
                "cell": cell_coord,
                "oldValue": old_val,
                "newValue": new_value,
                "mtime": self.mtime,
            }


def make_handler(store):
    class Handler(http.server.SimpleHTTPRequestHandler):
        def __init__(self, *a, **kw):
            super().__init__(*a, directory=str(HERE), **kw)

        def _json(self, obj, code=200):
            body = json.dumps(obj, ensure_ascii=False).encode()
            self.send_response(code)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Cache-Control", "no-store")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)

        def do_GET(self):
            route = self.path.split("?", 1)[0]
            if route == "/api/stm":
                data, err = store.get()
                if data is None:
                    return self._json({"error": err, "filePath": str(store.path)}, 503)
                return self._json({**data, "warning": err, "filePath": str(store.path)})
            if route == "/api/version":
                data, err = store.get()
                return self._json({"mtime": data and data.get("mtime"), "filePath": str(store.path), "error": err})
            return super().do_GET()

        def do_POST(self):
            route = self.path.split("?", 1)[0]
            if route == "/api/update-type":
                try:
                    content_len = int(self.headers.get("Content-Length", 0))
                    body_bytes = self.rfile.read(content_len)
                    payload = json.loads(body_bytes.decode("utf-8"))
                except Exception as e:
                    return self._json({"error": f"Invalid JSON payload: {e}"}, 400)

                sheet = payload.get("sheet")
                cell = payload.get("cell")
                new_type = payload.get("newType")

                if not sheet or not cell or new_type is None:
                    return self._json({"error": "Missing required fields: sheet, cell, newType"}, 400)

                ok, res = store.update_cell(sheet, cell, new_type)
                if not ok:
                    code = 409 if "Permission denied" in str(res) else 500
                    return self._json({"error": res}, code)
                return self._json({"success": True, **res, "data": store.data})
            return self._json({"error": "Route not found"}, 404)

        def log_message(self, fmt, *args):
            if "/api/version" not in str(args[0] if args else ""):
                super().log_message(fmt, *args)

    return Handler


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx", nargs="?", default=str(DEFAULT_XLSX))
    ap.add_argument("--port", type=int, default=8765)
    a = ap.parse_args()
    store = Store(a.xlsx)
    _, err = store.get()
    if err:
        print("WARNING:", err, file=sys.stderr)
    srv = http.server.ThreadingHTTPServer(("127.0.0.1", a.port), make_handler(store))
    print(f"STM lineage UI: http://127.0.0.1:{a.port}/   (watching {store.path})")
    srv.serve_forever()


if __name__ == "__main__":
    main()
