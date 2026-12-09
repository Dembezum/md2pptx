"""Local web editor for md2pptx."""

import argparse
import json
import subprocess
import tempfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlsplit

from .parser import parse
from .renderer import render
from .themes import THEMES

ASSETS = Path(__file__).with_name("web")
MAX_BODY = 1024 * 1024


class Handler(BaseHTTPRequestHandler):
    def reply(self, status, content, mime, filename=None):
        self.send_response(status)
        self.send_header("Content-Type", mime)
        self.send_header("Content-Length", str(len(content)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header(
            "Content-Security-Policy",
            "default-src 'self'; object-src 'none'; frame-ancestors 'none'",
        )
        if filename:
            self.send_header(
                "Content-Disposition", f'attachment; filename="{filename}"'
            )
        self.end_headers()
        self.wfile.write(content)

    def error(self, status, message):
        self.reply(status, json.dumps({"error": message}).encode(), "application/json")

    def do_GET(self):
        files = {
            "/": ("index.html", "text/html; charset=utf-8"),
            "/style.css": ("style.css", "text/css; charset=utf-8"),
            "/app.js": ("app.js", "text/javascript; charset=utf-8"),
        }
        asset = files.get(urlsplit(self.path).path)
        if not asset:
            self.error(404, "Not found")
            return
        name, mime = asset
        self.reply(200, (ASSETS / name).read_bytes(), mime)

    def do_POST(self):
        if self.path != "/convert":
            self.error(404, "Not found")
            return
        # Reject cross-origin requests, including DNS rebinding against localhost.
        host = self.headers.get("Host", "")
        allowed = {
            f"127.0.0.1:{self.server.server_port}",
            f"localhost:{self.server.server_port}",
        }
        if host not in allowed or self.headers.get("Origin") != f"http://{host}":
            self.error(403, "Use the local editor to export slides.")
            return
        if self.headers.get_content_type() != "application/json":
            self.error(415, "Expected JSON")
            return
        try:
            length = int(self.headers.get("Content-Length", "0"))
            if not 0 < length <= MAX_BODY:
                self.error(413, "Markdown must be smaller than 1 MB.")
                return
            data = json.loads(self.rfile.read(length))
            markdown = data["markdown"]
            theme = data.get("theme", "professional")
            ratio = data.get("ratio", "16:9")
            if not isinstance(markdown, str) or not markdown.strip():
                raise ValueError("Write some Markdown first.")
            if theme not in THEMES or ratio not in ("16:9", "4:3"):
                raise ValueError("Invalid theme or slide ratio.")
            with tempfile.TemporaryDirectory(prefix="md2pptx-web-") as directory:
                source = Path(directory) / "slides.md"
                output = Path(directory) / "slides.pptx"
                source.write_text(markdown, encoding="utf-8")
                slides = parse(source)
                if not slides or len(slides) > 100:
                    raise ValueError("Use between 1 and 100 source slides.")

                # Browser editor has no local image upload workflow. Never allow
                # Markdown to read arbitrary files from the server filesystem.
                def check(node):
                    if isinstance(node, dict):
                        if node.get("t") == "Image":
                            raise ValueError(
                                "Image uploads are not supported in the web editor yet."
                            )
                        for value in node.values():
                            check(value)
                    elif isinstance(node, list):
                        for value in node:
                            check(value)

                for slide in slides:
                    check(slide.blocks)
                render(slides, output, THEMES[theme], ratio)
                result = output.read_bytes()
            self.reply(
                200,
                result,
                "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                "slides.pptx",
            )
        except (ValueError, KeyError, TypeError) as exc:
            self.error(400, str(exc))
        except subprocess.CalledProcessError:
            self.error(
                422, "Pandoc or Mermaid failed. Check your Markdown and diagram syntax."
            )
        except Exception:
            self.log_error("Conversion failed")
            self.error(
                500, "Conversion failed. Check the local server and its dependencies."
            )


def main():
    parser = argparse.ArgumentParser(description="Start the local md2pptx web editor")
    parser.add_argument("--port", type=int, default=8080)
    args = parser.parse_args()
    with ThreadingHTTPServer(("127.0.0.1", args.port), Handler) as server:
        print(f"md2pptx Studio: http://127.0.0.1:{server.server_port}", flush=True)
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass


if __name__ == "__main__":
    main()
