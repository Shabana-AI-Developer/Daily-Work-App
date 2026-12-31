"""Daily Work app: a small server that runs only on this computer.

Data is kept in Data\\dailywork.db. Each date's files are written to Records\\DD-MM-YYYY.
"""
import argparse, base64, datetime, hashlib, json, os, re, sqlite3, subprocess, threading, webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

import excel, winicon

HERE = os.path.dirname(os.path.abspath(__file__))
DATE = re.compile(r"\d{4}-\d{2}-\d{2}")
IMAGES = {"Daily_Schedule", "Day_End_Report", "MOM"}
LOCK = threading.Lock()


def connect():
    db = sqlite3.connect(os.path.join(ROOT, "Data", "dailywork.db"))
    db.execute("CREATE TABLE IF NOT EXISTS store (id INTEGER PRIMARY KEY, rev INTEGER, data TEXT)")
    return db


def read():
    db = connect()
    try:
        row = db.execute("SELECT rev, data FROM store WHERE id = 1").fetchone()
    finally:
        db.close()
    return {"rev": row[0], "db": json.loads(row[1])} if row else {"rev": 0, "db": None}


def backup(db):
    target = os.path.join(ROOT, "Data", "Backups", f"dailywork-{datetime.date.today()}.db")
    copy = sqlite3.connect(target)
    try:
        db.backup(copy)
    finally:
        copy.close()


def folder(date):
    if not DATE.fullmatch(date):
        raise ValueError("bad date")
    y, m, d = date.split("-")
    return os.path.join(ROOT, "Records", f"{d}-{m}-{y}")


PICTURE = re.compile(r"[0-9a-f]{16}\.(png|jpg)")


def add_picture(body):
    """Keeps a pasted picture as a file in Data\\Images and returns its name."""
    head, encoded = body["data"].split(",", 1)
    data = base64.b64decode(encoded)
    kind = "png" if data.startswith(b"\x89PNG") else "jpg" if data.startswith(b"\xff\xd8") else None
    if not kind or len(data) > 10_000_000:
        return 400, {"error": "Only PNG or JPEG pictures up to 10 MB."}
    name = f"{hashlib.sha1(data).hexdigest()[:16]}.{kind}"
    folder_ = os.path.join(ROOT, "Data", "Images")
    os.makedirs(folder_, exist_ok=True)
    write_bytes(os.path.join(folder_, name), data)
    return 200, {"name": name}


def picture(name):
    if not PICTURE.fullmatch(name):
        return None
    path = os.path.join(ROOT, "Data", "Images", name)
    if not os.path.isfile(path):
        return None
    with open(path, "rb") as f:
        return f.read()


def with_data(items):
    """The pictures a workbook needs, with their contents."""
    return [{**i, "data": data} for i in items if (data := picture(i["name"])) and i["w"] and i["h"]]


def attempt(errors, path, write):
    try:
        write(path)
    except PermissionError:
        errors.append(f"{os.path.basename(path)} is open. Close it in Excel.")
    except Exception as e:
        errors.append(f"{os.path.basename(path)} could not be written: {e}")


def write_bytes(path, data):
    with open(path, "wb") as f:
        f.write(data)


def write_reports(body):
    errors = []
    for report in body.get("reports", []):
        out = folder(report["date"])
        os.makedirs(out, exist_ok=True)
        name = os.path.basename(out)
        pics = {k: with_data(v) for k, v in report.get("pictures", {}).items()}
        attempt(errors, os.path.join(out, f"Schedule_Reporting_{name}.xlsx"), lambda p: excel.write_schedule(p, {**report, "pics": pics.get("schedule", [])}))
        attempt(errors, os.path.join(out, f"Weekly_Work_Log_{name}.xlsx"), lambda p: excel.write_worklog(p, {**report, "pics": pics.get("worklog", [])}))
        attempt(errors, os.path.join(out, f"Project_Status_Report_{name}.xlsx"),
                lambda p: excel.write_project(p, {"wip": report["wip"], "projects": report["projects"], "pics": pics.get("project", [])}))
        for kind, url in report.get("images", {}).items():
            if kind in IMAGES:
                data = base64.b64decode(url.split(",", 1)[1])
                attempt(errors, os.path.join(out, f"{kind}_{name}.png"), lambda p: write_bytes(p, data))
    if body.get("latest"):
        attempt(errors, os.path.join(ROOT, "Records", "Project_Status_Report.xlsx"),
                lambda p: excel.write_project(p, {**body["latest"], "pics": with_data(body["latest"].get("pictures", {}).get("project", []))}))
    return errors


def save(body):
    with LOCK:
        db = connect()
        try:
            row = db.execute("SELECT rev FROM store WHERE id = 1").fetchone()
            current = row[0] if row else 0
            if body["rev"] != current:
                return 409, {"error": "This page is out of date. Reload it before typing more."}
            with db:
                db.execute("INSERT OR REPLACE INTO store VALUES (1, ?, ?)", (current + 1, json.dumps(body["db"])))
            backup(db)
        finally:
            db.close()
        return 200, {"rev": current + 1, "errors": write_reports(body)}


def open_window(address):
    """Its own window in Edge (no tabs or address bar); otherwise the default browser."""
    for root in ("ProgramFiles(x86)", "ProgramFiles", "LOCALAPPDATA"):
        edge = os.path.join(os.environ.get(root, ""), "Microsoft", "Edge", "Application", "msedge.exe")
        if os.path.isfile(edge):
            subprocess.Popen([edge, f"--app={address}"])
            threading.Thread(target=winicon.brand_when_open).start()
            return
    webbrowser.open(address)


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *args):
        pass  # there is no console when started with pythonw

    def reply(self, status, body, kind="application/json"):
        data = body if isinstance(body, bytes) else json.dumps(body).encode()
        self.send_response(status)
        self.send_header("Content-Type", kind)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(data)

    def local(self):
        # Refuse requests that reach this server under any other name.
        port = self.server.server_address[1]
        return self.headers.get("Host") in (f"127.0.0.1:{port}", f"localhost:{port}")

    def do_GET(self):
        if not self.local():
            return self.reply(403, {})
        if self.path == "/":
            with open(os.path.join(HERE, "index.html"), "rb") as f:
                return self.reply(200, f.read(), "text/html; charset=utf-8")
        if self.path == "/api/data":
            return self.reply(200, read())
        if self.path.startswith("/images/"):
            data = picture(self.path[8:])
            if data:
                return self.reply(200, data, "image/png" if self.path.endswith(".png") else "image/jpeg")
        self.reply(404, {})

    def do_POST(self):
        # The custom header stops other websites from posting to this server.
        if not self.local() or self.headers.get("X-Daily-Work") != "1":
            return self.reply(403, {})
        try:
            body = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            if self.path == "/api/save":
                return self.reply(*save(body))
            if self.path == "/api/image":
                return self.reply(*add_picture(body))
            if self.path == "/api/open":
                path = folder(body["date"])
                if not os.path.isdir(path):
                    path = os.path.join(ROOT, "Records")
                os.startfile(path)
                return self.reply(200, {})
            self.reply(404, {})
        except Exception as e:
            self.reply(500, {"error": str(e)})


if __name__ == "__main__":
    args = argparse.ArgumentParser()
    args.add_argument("--root", default=HERE)
    args.add_argument("--port", type=int, default=8765)
    args.add_argument("--no-browser", action="store_true")
    a = args.parse_args()
    ROOT = os.path.abspath(a.root)
    os.makedirs(os.path.join(ROOT, "Data", "Backups"), exist_ok=True)
    os.makedirs(os.path.join(ROOT, "Records"), exist_ok=True)
    address = f"http://127.0.0.1:{a.port}/"
    try:
        ThreadingHTTPServer.allow_reuse_address = False
        server = ThreadingHTTPServer(("127.0.0.1", a.port), Handler)
    except OSError:
        server = None  # already running: just open the page
    if not a.no_browser:
        open_window(address)
    if server:
        server.serve_forever()
