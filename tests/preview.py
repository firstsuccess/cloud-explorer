
"""Serve development fixtures on loopback under the planned publication path."""
import argparse
from functools import partial
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlsplit

ROOT = Path(__file__).resolve().parents[1]
PREFIX = "/portfolio/cloud-explorer/"
PUBLIC = {
    "sign-in.html", "sign-in.js", "app.js", "auth.js", "auth.html", "auth-return.js", "config.js", "graph.js", "i18n.js", "style.css",
    "vendor/msal-browser.min.js", "tests/browser.js", "tests/mock.js",
}


class Preview(SimpleHTTPRequestHandler):
    def do_GET(self):
        address = urlsplit(self.path)
        if not address.path.startswith(PREFIX):
            self.send_error(404)
            return
        name = address.path.removeprefix(PREFIX)
        if name in ("", "index.html"):
            args = parse_qs(address.query)
            html = (ROOT / "index.html").read_text(encoding="utf-8")
            if "mock" in args:
                html = html.replace(
                    "</body>",
                    '<script type="module" src="./tests/browser.js"></script></body>',
                )
            payload = html.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(payload)))
            self.end_headers()
            self.wfile.write(payload)
            return
        if name == "counter.js":
            # Keep the production guard, but substitute the origin for the loopback mock.
            payload = (ROOT / name).read_text(encoding="utf-8").replace(
                "https://first-success.com", f"http://127.0.0.1:{self.server.server_port}"
            ).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/javascript; charset=utf-8")
            self.end_headers()
            self.wfile.write(payload)
            return
        if name not in PUBLIC:
            self.send_error(404)
            return
        self.path = "/" + name
        super().do_GET()

    def do_POST(self):
        if self.path != "/api/counter.php?app=cloud-explorer" or self.headers.get("Content-Length", "0") != "0" or any(
            self.headers.get(name) for name in ("Content-Type", "Authorization", "Cookie", "Referer")
        ):
            self.send_error(404)
            return
        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.end_headers()
        self.wfile.write(b'{"app":"cloud-explorer","count":1234}')


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--port", type=int, default=8765)
    options = parser.parse_args()
    with ThreadingHTTPServer(("127.0.0.1", options.port), partial(Preview, directory=ROOT)) as server:
        print(f"http://127.0.0.1:{options.port}{PREFIX}?mock=1", flush=True)
        server.serve_forever()

