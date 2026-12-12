"""Development only: fixed loopback origin, no request logs, no external server."""
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlsplit

ROOT = Path(__file__).resolve().parent / "app"
PORT = 8765
FILES = {
    "/": ("index.html", "text/html; charset=utf-8"),
    "/app.js": ("app.js", "text/javascript; charset=utf-8"),
    "/auth.js": ("auth.js", "text/javascript; charset=utf-8"),
    "/core.js": ("core.js", "text/javascript; charset=utf-8"),
    "/demo.js": ("demo.js", "text/javascript; charset=utf-8"),
    "/style.css": ("style.css", "text/css; charset=utf-8"),
}
for font in sorted((ROOT / "assets/fonts").glob("*.woff2")):
    FILES["/assets/fonts/" + font.name] = ("assets/fonts/" + font.name, "font/woff2")
CSP = ("default-src 'none'; script-src 'self'; style-src 'self'; font-src 'self'; "
       "connect-src https://login.microsoftonline.com https://graph.microsoft.com; "
       "img-src 'self'; base-uri 'none'; form-action 'none'; object-src 'none'; "
       "frame-ancestors 'none'")

class Handler(BaseHTTPRequestHandler):
    def log_message(self, *args):
        pass

    def send_error(self, code, message=None, explain=None):
        self.respond(code, b"Request rejected.", "text/plain; charset=utf-8", self.command == "HEAD")

    def respond(self, code, body, mime, head=False):
        self.send_response(code)
        for name, value in {
            "Content-Type": mime, "Content-Length": str(len(body)),
            "Cache-Control": "no-store", "Content-Security-Policy": CSP,
            "Referrer-Policy": "no-referrer", "X-Content-Type-Options": "nosniff",
            "X-Frame-Options": "DENY",
            "Permissions-Policy": "camera=(), microphone=(), geolocation=()",
            "Cross-Origin-Resource-Policy": "same-origin",
        }.items():
            self.send_header(name, value)
        self.end_headers()
        if not head:
            self.wfile.write(body)

    def serve(self, head=False):
        if self.headers.get_all("Host") != [f"localhost:{PORT}"]:
            return self.send_error(403)
        try:
            parsed = urlsplit(self.path)
            if parsed.scheme or parsed.netloc or not self.path.startswith("/") or self.path.startswith("//"):
                return self.send_error(400)
            item = FILES.get(parsed.path)
            if not item:
                return self.send_error(404)
            if parsed.path != "/" and parsed.query:
                return self.send_error(400)
            self.respond(200, (ROOT / item[0]).read_bytes(), item[1], head)
        except (ValueError, OSError):
            self.send_error(400)

    def do_GET(self): self.serve()
    def do_HEAD(self): self.serve(True)
    def do_POST(self): self.send_error(405)

class Server(ThreadingHTTPServer):
    def handle_error(self, request, client_address):
        # Never emit request strings or stack traces containing callback data.
        pass

if __name__ == "__main__":
    with Server(("127.0.0.1", PORT), Handler) as server:
        print(f"Local development only: http://localhost:{PORT}/", flush=True)
        print("Use this exact URL; stop with Ctrl+C when finished.", flush=True)
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass
