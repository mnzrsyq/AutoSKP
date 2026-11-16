import glob
import datetime
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import threading
import urllib.parse
import webbrowser
import uuid
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer


APPDATA = os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"), "SKP Otomatis")
os.makedirs(APPDATA, exist_ok=True)
STATE = {"logs": [], "running": False, "process": None}
LOCK = threading.Lock()
EXIT_EVENT = threading.Event()
SERVER = None
SETTINGS_FILE = os.path.join(APPDATA, "settings.json")
HISTORY_FILE = os.path.join(APPDATA, "history.json")
UNDO_FILE = os.path.join(APPDATA, "history-undo.json")
PREFERENCES_FILE = os.path.join(APPDATA, "preferences.json")


def read_json(path, default):
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError, TypeError):
        return default


def write_json(path, data):
    temp = path + ".tmp"
    with open(temp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(temp, path)


def progress_filename(sheet, source):
    name = re.sub(r"[^A-Za-z0-9_-]", "_", sheet or "Sheet1")
    if source and source.startswith("http"):
        name += "_" + hashlib.sha256(source.encode("utf-8")).hexdigest()[:10]
    return os.path.join(APPDATA, f"progres_{name}.json")


def save_history_entry(item):
    with LOCK:
        entries = read_json(HISTORY_FILE, [])
        entries.append(item)
        write_json(HISTORY_FILE, entries[-5000:])


def load_settings():
    saved = read_json(SETTINGS_FILE, {})
    if not isinstance(saved, dict):
        saved = {}
    return {
        "save_button": saved.get("save_button", "Save & Review"),
        "browser": saved.get("browser", "auto"),
        "browser_path": saved.get("browser_path", ""),
    }


def configured_browser(settings=None):
    settings = settings or load_settings()
    custom = settings.get("browser_path", "").strip()
    if custom and os.path.isfile(custom):
        return custom
    roots = [os.environ.get("PROGRAMFILES", r"C:\Program Files"),
             os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)"),
             os.environ.get("LOCALAPPDATA", "")]
    chrome = [os.path.join(root, "Google", "Chrome", "Application", "chrome.exe") for root in roots]
    edge = [os.path.join(root, "Microsoft", "Edge", "Application", "msedge.exe") for root in roots[:2]]
    choice = settings.get("browser", "auto")
    candidates = chrome + edge if choice == "chrome" else edge + chrome if choice == "edge" else edge + chrome
    return next((path for path in candidates if os.path.isfile(path)), None)


def reset_history(ids=None, period=None, reset_all=False):
    entries = read_json(HISTORY_FILE, [])
    if reset_all:
        removed = list(entries)
    elif ids:
        selected = set(ids)
        removed = [item for item in entries if item.get("id") in selected]
    elif period:
        removed = [item for item in entries if str(item.get("date", "")).startswith(period)]
    else:
        raise ValueError("Choose history entries or a period to reset.")
    if not removed:
        return 0
    snapshots = {}
    by_progress = {}
    for item in removed:
        path = item.get("progress_file")
        row = item.get("row")
        if not path or not isinstance(row, int):
            continue
        if path not in snapshots:
            snapshots[path] = read_json(path, [])
        by_progress.setdefault(path, set()).add(row)
    for path, rows in by_progress.items():
        current = set(read_json(path, []))
        current.difference_update(rows)
        write_json(path, sorted(current))
    removed_ids = {item.get("id") for item in removed}
    write_json(UNDO_FILE, {"entries": removed, "progress": snapshots})
    write_json(HISTORY_FILE, [item for item in entries if item.get("id") not in removed_ids])
    return len(removed)


def undo_history_reset():
    backup = read_json(UNDO_FILE, None)
    if not isinstance(backup, dict):
        raise ValueError("There is no history reset to undo.")
    entries = read_json(HISTORY_FILE, [])
    known = {item.get("id") for item in entries}
    entries.extend(item for item in backup.get("entries", []) if item.get("id") not in known)
    entries.sort(key=lambda item: item.get("created_at", ""))
    write_json(HISTORY_FILE, entries)
    for path, rows in backup.get("progress", {}).items():
        current = set(read_json(path, []))
        current.update(rows)
        write_json(path, sorted(current))
    os.remove(UNDO_FILE)
    return len(backup.get("entries", []))


def app_command(args):
    if getattr(sys, "frozen", False):
        return [sys.executable, *args]
    return [sys.executable, os.path.join(os.path.dirname(__file__), "skp_otomatis.py"), *args]


def log(line):
    with LOCK:
        STATE["logs"].append(line.rstrip())
        STATE["logs"] = STATE["logs"][-400:]


def browser_path():
    roots = [os.environ.get("PROGRAMFILES", r"C:\Program Files"),
             os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)"),
             os.environ.get("LOCALAPPDATA", "")]
    paths = [os.path.join(roots[0], "Microsoft", "Edge", "Application", "msedge.exe"),
             os.path.join(roots[1], "Microsoft", "Edge", "Application", "msedge.exe"),
             os.path.join(roots[0], "Google", "Chrome", "Application", "chrome.exe"),
             os.path.join(roots[1], "Google", "Chrome", "Application", "chrome.exe"),
             os.path.join(roots[2], "Google", "Chrome", "Application", "chrome.exe")]
    return next((p for p in paths if p and os.path.isfile(p)), None)


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *_):
        return

    def reply(self, payload, status=200, content_type="application/json; charset=utf-8"):
        raw = payload if isinstance(payload, bytes) else json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(raw)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(raw)

    def body(self):
        length = int(self.headers.get("Content-Length", "0"))
        return self.rfile.read(min(length, 20_000_000))

    def do_GET(self):
        route = urllib.parse.urlparse(self.path).path
        if route == "/":
            base = getattr(sys, "_MEIPASS", os.path.dirname(__file__))
            path = os.path.join(base, "webui", "index.html")
            with open(path, "rb") as f:
                self.reply(f.read(), content_type="text/html; charset=utf-8")
        elif route == "/assets/skp-evening.svg":
            base = getattr(sys, "_MEIPASS", os.path.dirname(__file__))
            path = os.path.join(base, "webui", "assets", "skp-evening.svg")
            with open(path, "rb") as f:
                self.reply(f.read(), content_type="image/svg+xml")
        elif route == "/assets/auto-logo.png":
            base = getattr(sys, "_MEIPASS", os.path.dirname(__file__))
            path = os.path.join(base, "webui", "assets", "auto-logo.png")
            with open(path, "rb") as f:
                self.reply(f.read(), content_type="image/png")
        elif route == "/assets/auto.ico":
            base = getattr(sys, "_MEIPASS", os.path.dirname(__file__))
            path = os.path.join(base, "webui", "assets", "auto.ico")
            with open(path, "rb") as f:
                self.reply(f.read(), content_type="image/vnd.microsoft.icon")
        elif route == "/api/state":
            with LOCK:
                self.reply({"running": STATE["running"], "logs": STATE["logs"]})
        elif route == "/api/settings":
            self.reply(load_settings())
        elif route == "/api/preferences":
            prefs = read_json(PREFERENCES_FILE, {})
            self.reply(prefs if isinstance(prefs, dict) else {})
        elif route == "/api/history":
            query = urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query)
            period = query.get("period", [""])[0]
            entries = read_json(HISTORY_FILE, [])
            if period:
                entries = [item for item in entries if str(item.get("date", "")).startswith(period)]
            entries.sort(key=lambda item: item.get("created_at", ""), reverse=True)
            self.reply({"items": entries, "undo_available": os.path.isfile(UNDO_FILE)})
        elif route == "/api/progress":
            files = []
            for path in sorted(glob.glob(os.path.join(APPDATA, "progres_*.json"))):
                name = os.path.basename(path)[8:-5]
                try:
                    with open(path, encoding="utf-8") as f:
                        rows = sorted({int(x) for x in json.load(f)})
                except (OSError, ValueError, TypeError):
                    rows = []
                files.append({"name": name, "rows": rows})
            self.reply(files)
        elif route == "/api/close":
            EXIT_EVENT.set()
            self.reply({"ok": True})
        else:
            self.reply({"error": "Not found"}, 404)

    def do_POST(self):
        route = urllib.parse.urlparse(self.path).path
        try:
            if route == "/api/close":
                EXIT_EVENT.set()
                self.reply({"ok": True})
            elif route == "/api/upload":
                name = os.path.basename(urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query).get("name", ["data.xlsx"])[0])
                if not name.lower().endswith((".xlsx", ".xls")):
                    return self.reply({"error": "Choose an Excel file (.xlsx or .xls)."}, 400)
                folder = os.path.join(APPDATA, "sumber")
                os.makedirs(folder, exist_ok=True)
                path = os.path.join(folder, name)
                with open(path, "wb") as f:
                    f.write(self.body())
                self.reply({"path": path, "name": name})
            elif route == "/api/preview":
                data = json.loads(self.body())
                cmd = app_command(["--sumber", data["source"], "--preview-json"])
                if data.get("sheet"):
                    cmd += ["--sheet", data["sheet"]]
                result = subprocess.run(cmd, cwd=APPDATA, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=45)
                if result.returncode:
                    return self.reply({"error": result.stderr.strip() or result.stdout.strip()}, 400)
                self.reply(json.loads(result.stdout))
            elif route == "/api/run":
                data = json.loads(self.body())
                with LOCK:
                    if STATE["running"]:
                        return self.reply({"error": "A run is already in progress."}, 409)
                    STATE["running"] = True
                    STATE["logs"] = []
                threading.Thread(target=self.run_job, args=(data,), daemon=True).start()
                self.reply({"ok": True})
            elif route == "/api/progress":
                data = json.loads(self.body())
                name = os.path.basename(data.get("name", ""))
                if not name or not name.replace("_", "").replace("-", "").isalnum():
                    return self.reply({"error": "Invalid saved-row group name."}, 400)
                rows = sorted({int(x) for x in data.get("rows", [])})
                if any(x < 2 for x in rows):
                    return self.reply({"error": "Row numbers must be 2 or higher."}, 400)
                path = os.path.join(APPDATA, f"progres_{name}.json")
                with open(path, "w", encoding="utf-8") as f:
                    json.dump(rows, f)
                self.reply({"ok": True, "rows": rows})
            elif route == "/api/settings":
                data = json.loads(self.body())
                save_button = data.get("save_button", "Save & Review")
                browser = data.get("browser", "auto")
                browser_path = os.path.expandvars(str(data.get("browser_path", "")).strip())
                if save_button not in ("Save & Review", "Save as Draft"):
                    return self.reply({"error": "Choose a supported E-Kinerja save button."}, 400)
                if browser not in ("auto", "chrome", "edge"):
                    return self.reply({"error": "Choose Automatic, Chrome, or Edge."}, 400)
                if browser_path and not os.path.isfile(browser_path):
                    return self.reply({"error": "The browser path does not point to a file."}, 400)
                settings = {"save_button": save_button, "browser": browser, "browser_path": browser_path}
                write_json(SETTINGS_FILE, settings)
                self.reply({"ok": True, **settings})
            elif route == "/api/preferences":
                data = json.loads(self.body())
                prefs = read_json(PREFERENCES_FILE, {})
                if not isinstance(prefs, dict):
                    prefs = {}
                if "appearance" in data:
                    appearance = data["appearance"]
                    if not isinstance(appearance, dict) or appearance.get("wallpaper") not in ("dusk", "night", "rose") or appearance.get("theme") not in ("dark", "light") or appearance.get("accent") not in ("amber", "rose", "mint", "blue"):
                        return self.reply({"error": "Invalid appearance preferences."}, 400)
                    prefs["appearance"] = appearance
                if "source" in data:
                    source = data["source"]
                    if not isinstance(source, dict) or source.get("type") not in ("excel", "google"):
                        return self.reply({"error": "Invalid saved source."}, 400)
                    saved_source = {"type": source["type"], "sheet": str(source.get("sheet", "")).strip()[:200]}
                    if source["type"] == "excel":
                        folder = os.path.realpath(os.path.join(APPDATA, "sumber"))
                        path = os.path.realpath(str(source.get("path", "")))
                        if path and os.path.commonpath([folder, path]) == folder and os.path.isfile(path):
                            saved_source["path"] = path
                    else:
                        url = str(source.get("google", "")).strip()
                        if url.startswith(("https://docs.google.com/spreadsheets/", "http://docs.google.com/spreadsheets/")):
                            saved_source["google"] = url[:2000]
                    prefs["source"] = saved_source
                write_json(PREFERENCES_FILE, prefs)
                self.reply({"ok": True})
            elif route == "/api/history/reset":
                data = json.loads(self.body())
                count = reset_history(ids=data.get("ids"), period=data.get("period"), reset_all=bool(data.get("all")))
                self.reply({"ok": True, "count": count})
            elif route == "/api/history/undo":
                self.reply({"ok": True, "count": undo_history_reset()})
            elif route == "/api/open-data":
                if hasattr(os, "startfile"):
                    os.startfile(APPDATA)
                    self.reply({"ok": True})
                else:
                    self.reply({"error": "Opening folders is supported on Windows only."}, 400)
            elif route == "/api/open-browser":
                settings = load_settings()
                exe = configured_browser(settings)
                if not exe:
                    return self.reply({"error": "No supported browser was found."}, 400)
                profile = os.path.join(APPDATA, "Chrome")
                os.makedirs(profile, exist_ok=True)
                subprocess.Popen([exe, "--remote-debugging-port=9222", "--user-data-dir=" + profile,
                                  "--no-first-run", "--no-default-browser-check",
                                  "https://asn-kinerja.ciamiskab.go.id/pengukuran/harian"])
                self.reply({"ok": True})
            else:
                self.reply({"error": "Not found"}, 404)
        except Exception as exc:
            self.reply({"error": str(exc)}, 500)

    def run_job(self, data):
        cmd = app_command(["--sumber", data["source"], "--run"])
        if data.get("sheet"):
            cmd += ["--sheet", data["sheet"]]
        if data.get("rows"):
            cmd += ["--rows", ",".join(str(int(x)) for x in data["rows"])]
        mode = data.get("mode", "check")
        if mode == "check":
            cmd.append("--cek")
        elif mode == "save":
            cmd.append("--simpan")
            if data.get("limit"):
                cmd += ["--batas", str(int(data["limit"]))]
        settings = load_settings()
        env = os.environ.copy()
        env["AUTOSKP_SAVE_BUTTON"] = settings["save_button"]
        env["AUTOSKP_BROWSER"] = settings["browser"]
        if settings["browser_path"]:
            env["AUTOSKP_BROWSER_PATH"] = settings["browser_path"]
        row_details = {}
        history_sheet = data.get("sheet") or "Sheet1"
        if mode == "save":
            try:
                preview_cmd = app_command(["--sumber", data["source"], "--preview-json"])
                if data.get("sheet"):
                    preview_cmd += ["--sheet", data["sheet"]]
                result = subprocess.run(preview_cmd, cwd=APPDATA, capture_output=True, text=True,
                                        encoding="utf-8", errors="replace", timeout=45, env=env)
                if result.returncode == 0:
                    preview_data = json.loads(result.stdout)
                    history_sheet = preview_data.get("sheet") or history_sheet
                    row_details = {int(item["no"]): item for item in preview_data.get("ready", [])}
            except Exception as exc:
                log(f"Riwayat tidak dapat mengambil rincian baris: {exc}")
        try:
            p = subprocess.Popen(cmd, cwd=APPDATA, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                 text=True, encoding="utf-8", errors="replace",
                                 creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0), env=env)
            STATE["process"] = p
            for line in p.stdout:
                log(line)
                match = re.search(r"Excel row (\d+) saved", line, re.IGNORECASE)
                if match and mode == "save":
                    row_no = int(match.group(1))
                    detail = row_details.get(row_no, {})
                    d, m, y = detail.get("d"), detail.get("m"), detail.get("y")
                    activity_date = f"{int(y):04d}-{int(m):02d}-{int(d):02d}" if d and m and y else ""
                    item = {
                        "id": uuid.uuid4().hex, "created_at": datetime.datetime.now().isoformat(timespec="seconds"),
                        "date": activity_date, "time": f"{detail.get('jam_mulai', '')}–{detail.get('jam_selesai', '')}",
                        "row": row_no, "activity": detail.get("uraian", ""), "output": detail.get("output", ""),
                        "sheet": history_sheet, "source": os.path.basename(data["source"]) if not data["source"].startswith("http") else "Google Sheets",
                        "progress_file": progress_filename(history_sheet, data["source"]),
                    }
                    save_history_entry(item)
            log(f"Proses selesai dengan kode {p.wait()}.")
        except Exception as exc:
            log(f"Gagal menjalankan proses: {exc}")
        finally:
            with LOCK:
                STATE["running"] = False
                STATE["process"] = None


def start_webview():
    global SERVER
    server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    SERVER = server
    server.daemon_threads = True
    url = f"http://127.0.0.1:{server.server_port}/"
    threading.Thread(target=server.serve_forever, daemon=True).start()
    exe = browser_path()
    if exe:
        profile = os.path.join(APPDATA, "PanelBrowser")
        os.makedirs(profile, exist_ok=True)
        subprocess.Popen([exe, f"--app={url}", f"--user-data-dir={profile}", "--no-first-run", "--no-default-browser-check"])
    else:
        webbrowser.open(url)
    try:
        EXIT_EVENT.wait()
    except KeyboardInterrupt:
        pass
    server.shutdown()
