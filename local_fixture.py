"""Standalone synthetic loopback release; no real executable or persistent signing key."""

import argparse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import re
import sys
import threading
from urllib.parse import urlsplit

import release
from release_format import HTML, LATEST, Source, canonical


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *args):
        pass

    def do_GET(self):
        self.server.requests.append(self.path)
        body = self.server.assets.get(self.path)
        if body is None:
            return self.send_error(404)
        self.send_response(200)
        missing = self.server.truncate if self.path.endswith(".zip") else 0
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        if self.server.gate and self.path.endswith(".zip"):
            self.server.gate.wait(15)
        self.wfile.write(body[:len(body) - missing])


class Fixture(ThreadingHTTPServer):
    def __init__(self):
        super().__init__(("127.0.0.1", 0), Handler)
        self.requests, self.assets, self.truncate = [], {}, 0
        self.gate = None
        self.private = release.generate()
        url = f"http://127.0.0.1:{self.server_port}{LATEST}"
        self.source = Source(url, release.public_key(self.private), dev=True)

    def publish(self, version, exe=b"MZ synthetic fixture only"):
        html = re.sub(rb'id="version">V[0-9.]+</span>',
                      f'id="version">V{version}</span>'.encode(),
                      (release.ROOT / HTML).read_bytes())
        manifest, data = release.package(self.source, self.private, version, exe, html)
        self.assets = {LATEST: canonical(manifest), urlsplit(manifest["url"]).path: data}
        return manifest, data

    def start(self):
        threading.Thread(target=self.serve_forever, daemon=True).start()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--version", default="4.6")
    args = parser.parse_args()
    with Fixture() as server:
        server.publish(args.version)
        print(release.pin(server.source).decode(), flush=True)
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            sys.exit(0)
