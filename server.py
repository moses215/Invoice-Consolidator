"""
Local helper for the Invoice Consolidator.

- Serves the tool at http://localhost:8765 (this computer only).
- Relays calls to FDA's Product Code Builder API, adding your FDA API credentials.
  FDA's server does not allow calls straight from a web page (no CORS headers),
  and keeping the key here means it never sits in the browser.

Credentials are stored in your Windows profile (not in this folder):
    %APPDATA%\\InvoiceConsolidator\\fda-credentials.json

Run:  python server.py        (or double-click "Start Invoice Consolidator.bat")
Uses only the Python standard library.
"""
import json
import os
import re
import sys
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
import webbrowser
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer

HOST = "127.0.0.1"
PORT = int(os.environ.get("INVOICE_TOOL_PORT", "8765"))
APP_DIR = os.path.dirname(os.path.abspath(__file__))
FDA_BASE = "https://www.accessdata.fda.gov/rest/pcbapi/v1/"
CRED_DIR = os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"), "InvoiceConsolidator")
CRED_FILE = os.path.join(CRED_DIR, "fda-credentials.json")

# Only the documented Product Code Builder endpoints are relayed.
ALLOWED = re.compile(
    r"^(industry|subclass|class|pic|product|productcode|productcodeindustry|partialcode"
    r"|industrysubclass|industryclass|industrypic|industryproduct|product/name)(/[^/]+)?$"
)
# Requests to /api/* must carry this header. Browsers do not let other websites add
# custom headers to requests to this server, so they cannot use your key through it.
GUARD_HEADER = "X-Invoice-Tool"

_cache = {}
_cache_lock = threading.Lock()
CACHE_SECONDS = 6 * 3600


def load_credentials():
    try:
        with open(CRED_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        if data.get("user") and data.get("key"):
            return data
    except (OSError, ValueError):
        pass
    return None


def save_credentials(user, key):
    os.makedirs(CRED_DIR, exist_ok=True)
    with open(CRED_FILE, "w", encoding="utf-8") as f:
        json.dump({"user": user, "key": key}, f)


def fda_get(path, query, method="GET", form=None):
    """Call the FDA API. Returns (status, body_text)."""
    creds = load_credentials()
    if not creds:
        return 428, json.dumps({"MESSAGE": "FDA API credentials are not set up yet.", "APIRETURNCODE": 428})
    cache_key = (method, path, query, form)
    if method == "GET":
        with _cache_lock:
            hit = _cache.get(cache_key)
            if hit and time.time() - hit[0] < CACHE_SECONDS:
                return hit[1], hit[2]
    # FDA caches responses per URL; a unique "signature" (date-time number) avoids stale ones.
    params = urllib.parse.parse_qsl(query, keep_blank_values=True)
    params.append(("signature", time.strftime("%Y%m%d%H%M%S") + str(int(time.time() * 1000) % 1000)))
    url = FDA_BASE + path + "?" + urllib.parse.urlencode(params)
    data = urllib.parse.urlencode(form).encode() if form else None
    req = urllib.request.Request(url, data=data, method=method, headers={
        "Authorization-User": creds["user"],
        "Authorization-Key": creds["key"],
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) InvoiceConsolidator/1.0",
        "Accept": "application/json",
        **({"Content-Type": "application/x-www-form-urlencoded"} if data else {}),
    })
    try:
        with urllib.request.urlopen(req, timeout=40) as resp:
            status, body = resp.status, resp.read().decode("utf-8", "replace").strip()
    except urllib.error.HTTPError as e:
        status, body = e.code, e.read().decode("utf-8", "replace").strip()
    except urllib.error.URLError as e:
        return 502, json.dumps({"MESSAGE": f"Could not reach FDA: {e.reason}", "APIRETURNCODE": 502})
    if method == "GET" and status == 200:
        with _cache_lock:
            _cache[cache_key] = (time.time(), status, body)
    return status, body


class Handler(SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=APP_DIR, **kwargs)

    def end_headers(self):
        # Always serve the newest version of the tool's files.
        self.send_header("Cache-Control", "no-store")
        super().end_headers()

    def log_message(self, fmt, *args):
        sys.stderr.write("  " + (fmt % args) + "\n")

    def _json(self, status, obj_or_text):
        body = obj_or_text if isinstance(obj_or_text, str) else json.dumps(obj_or_text)
        raw = body.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        self.end_headers()
        self.wfile.write(raw)

    def _guarded(self):
        if self.headers.get(GUARD_HEADER) != "1":
            self._json(403, {"MESSAGE": "Forbidden"})
            return False
        return True

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path.startswith("/api/"):
            if not self._guarded():
                return
            if parsed.path == "/api/fda-status":
                creds = load_credentials()
                user = creds["user"] if creds else ""
                masked = (user[:3] + "…" + user[-2:]) if len(user) > 6 else ("set" if user else "")
                return self._json(200, {"configured": bool(creds), "user": masked})
            m = re.match(r"^/api/fda/(.+)$", parsed.path)
            if m and ALLOWED.match(m.group(1)):
                status, body = fda_get(m.group(1), parsed.query)
                return self._json(status, body or "{}")
            return self._json(404, {"MESSAGE": "Unknown API path"})
        return super().do_GET()

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        if not parsed.path.startswith("/api/") or not self._guarded():
            return self._json(404, {"MESSAGE": "Not found"})
        length = int(self.headers.get("Content-Length") or 0)
        try:
            payload = json.loads(self.rfile.read(length) or b"{}")
        except ValueError:
            return self._json(400, {"MESSAGE": "Bad JSON"})
        if parsed.path == "/api/fda-credentials":
            user, key = str(payload.get("user", "")).strip(), str(payload.get("key", "")).strip()
            if not user or not key:
                return self._json(400, {"MESSAGE": "Enter both the API user and the API key."})
            save_credentials(user, key)
            with _cache_lock:
                _cache.clear()
            status, body = fda_get("industry", "")   # check them straight away
            ok = status == 200 and '"RESULT"' in body
            if not ok:
                try:
                    msg = json.loads(body).get("MESSAGE", body)
                except ValueError:
                    msg = body[:200]
                return self._json(400, {"MESSAGE": f"Saved, but FDA did not accept them: {msg}"})
            return self._json(200, {"MESSAGE": "Connected to FDA Product Code Builder."})
        if parsed.path == "/api/fda/product/name":
            status, body = fda_get("product/name", "", method="POST", form={"payload": str(payload.get("payload", ""))})
            return self._json(status, body or "{}")
        return self._json(404, {"MESSAGE": "Unknown API path"})


def main():
    server = ThreadingHTTPServer((HOST, PORT), Handler)
    url = f"http://localhost:{PORT}/"
    print(f"Invoice Consolidator is running at {url}")
    print("Keep this window open while you use the tool. Close it (or press Ctrl+C) to stop.")
    if "--no-browser" not in sys.argv:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
