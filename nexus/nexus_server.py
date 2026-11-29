"""A.L.P.H.A Nexus local helper (Windows). Serves the app and opens installed apps on request.

Safety: listens on 127.0.0.1 only, requires a per-run token, checks the Host header,
and can only start entries from your Start menu (or the websites listed below).
"""
import json, os, re, secrets, subprocess, sys, threading, webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

ROOT = Path(__file__).resolve().parent
PORT = 8765
HOSTS = {f"localhost:{PORT}", f"127.0.0.1:{PORT}"}
TOKEN = secrets.token_urlsafe(32)
FILES = {
    "/": ("index.html", "text/html; charset=utf-8"),
    "/index.html": ("index.html", "text/html; charset=utf-8"),
    "/sw.js": ("sw.js", "text/javascript"),
    "/manifest.webmanifest": ("manifest.webmanifest", "application/manifest+json"),
    "/icons/icon-192.png": ("icons/icon-192.png", "image/png"),
    "/icons/icon-512.png": ("icons/icon-512.png", "image/png"),
}
WEB = {
    "whatsapp": "https://web.whatsapp.com", "instagram": "https://www.instagram.com",
    "facebook": "https://www.facebook.com", "youtube": "https://www.youtube.com",
    "google": "https://www.google.com", "gmail": "https://mail.google.com",
    "maps": "https://maps.google.com", "wikipedia": "https://www.wikipedia.org",
    "telegram": "https://web.telegram.org", "spotify": "https://open.spotify.com",
}
# spoken name -> Start menu name
ALIASES = {
    "chrome": "google chrome", "vs code": "visual studio code", "vscode": "visual studio code",
    "edge": "microsoft edge", "word": "word", "files": "file explorer", "explorer": "file explorer",
}


def norm(text):
    return " ".join(re.sub(r"[^\w+#]+", " ", text.lower()).split())


def start_apps():
    cmd = "[Console]::OutputEncoding=[Text.Encoding]::UTF8; Get-StartApps | ConvertTo-Json -Compress"
    try:
        out = subprocess.run(["powershell", "-NoProfile", "-Command", cmd], capture_output=True,
                             encoding="utf-8", timeout=30, check=True).stdout
        data = json.loads(out)
    except (OSError, ValueError, subprocess.SubprocessError) as err:
        print("Could not read the app list:", err)
        return []
    return data if isinstance(data, list) else [data]


def find_app(query, apps):
    q = norm(query)
    q = ALIASES.get(q, q)
    if len(q) < 2:
        return None
    usable = [(norm(a["Name"]), a) for a in apps if "uninstall" not in a["Name"].lower()]
    tests = (
        lambda n: n == q,
        lambda n: n.replace(" ", "") == q.replace(" ", ""),
        lambda n: n.startswith(q + " "),
        lambda n: f" {q} " in f" {n} ",
    )
    for test in tests:
        hits = [(n, a) for n, a in usable if test(n)]
        if hits:
            return min(hits, key=lambda h: len(h[0]))[1]
    return None


def launch(name):
    app = find_app(name, start_apps())  # re-read so newly installed apps work
    if app:
        subprocess.Popen(["explorer.exe", "shell:AppsFolder\\" + app["AppID"]])
        return 200, {"ok": True}
    url = WEB.get(norm(name))
    if url:
        webbrowser.open(url)
        return 200, {"ok": True, "web": True}
    return 404, {"ok": False}


class Handler(BaseHTTPRequestHandler):
    def send(self, code, body, ctype="application/json"):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Frame-Options", "DENY")
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        entry = FILES.get(self.path.split("?")[0])
        if self.headers.get("Host") not in HOSTS or not entry:
            return self.send(404, b"{}")
        body = (ROOT / entry[0]).read_bytes()
        if entry[0] == "index.html":
            body = body.replace(b"<head>", f'<head>\n<meta name="nexus-token" content="{TOKEN}">'.encode(), 1)
        self.send(200, body, entry[1])

    def do_POST(self):
        token = self.headers.get("X-Nexus-Token", "").encode()
        if (self.path != "/api/launch" or self.headers.get("Host") not in HOSTS
                or not secrets.compare_digest(token, TOKEN.encode())):
            return self.send(403, b'{"ok":false}')
        try:
            size = int(self.headers.get("Content-Length", 0))
            if not 0 < size <= 1000:
                raise ValueError
            name = json.loads(self.rfile.read(size))["name"]
            if not isinstance(name, str) or len(name) > 60:
                raise ValueError
        except (ValueError, KeyError, TypeError):
            return self.send(400, b'{"ok":false}')
        code, result = launch(name)
        self.send(code, json.dumps(result).encode())

    def log_message(self, *args):
        pass


def open_window(url):
    if os.name == "nt":
        for base in ("ProgramFiles(x86)", "ProgramFiles", "LocalAppData"):
            for tail in (r"Google\Chrome\Application\chrome.exe", r"Microsoft\Edge\Application\msedge.exe"):
                exe = Path(os.environ.get(base, "")) / tail
                if os.environ.get(base) and exe.exists():
                    subprocess.Popen([str(exe), f"--app={url}", "--window-size=1280,820"])
                    return
    webbrowser.open(url)


def main():
    url = f"http://localhost:{PORT}/"
    try:
        server = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
    except OSError:
        sys.exit(f"Port {PORT} is busy. Nexus may already be running; close its other window first.")
    if "--no-window" not in sys.argv:
        threading.Timer(0.6, open_window, [url]).start()
    print(f"A.L.P.H.A Nexus is running at {url}\nKeep this window open. Close it to stop.")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
