"""Local web UI for tool.py.

    python app.py            # then open http://127.0.0.1:8765
    python app.py --port 9000 --no-browser

Uses only the standard library on top of tool.py's own dependencies.
"""
import argparse
import io
import json
import os
import re
import threading
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import quote, urlsplit

import tool

ROOT = Path(__file__).resolve().parent
UI = ROOT / "ui.html"
CACHE = ROOT / "card_images"
MIME = {
    "pdf": "application/pdf",
    "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
}
IMG_PATH = re.compile(r"^[A-Za-z0-9_\-]+(/[A-Za-z0-9_\-.]+)*$")


def safe_img_path(p: str) -> str:
    if not isinstance(p, str) or ".." in p or not IMG_PATH.match(p):
        raise ValueError(f"bad image path: {p!r}")
    return p


def region_of(value) -> str:
    return "jp" if value == "jp" else "en"


def deck_summary(region: str, code: str) -> dict:
    try:
        deck = tool.fetch_deck(code, region)
    except SystemExit as e:  # tool.fetch_deck exits on a missing deck
        raise ValueError(str(e))
    tool.image_base(region, deck.get("game_title_id"))
    sections = []
    for name, key, label in (("main", "list", "Main deck"),
                             ("ride", "p_list", "Ride deck"),
                             ("g", "sub_list", "G deck")):
        cards = deck.get(key) or []
        if not cards:
            continue
        sections.append({
            "id": name,
            "label": label,
            "cards": [{
                "card_number": c.get("card_number"),
                "name": c.get("name"),
                "num": c.get("num", 1),
                "img": c.get("img"),
                "rare": c.get("rare"),
                "grade": c.get("grade"),
                "landscape": (c.get("width") or 0) > (c.get("height") or 0),
            } for c in cards],
        })
    return {
        "region": region,
        "url": f"{tool.SITES[region]}view/{deck.get('deck_id') or code}",
        "code": deck.get("deck_id") or code,
        "title": deck.get("title") or code,
        "game_title_id": deck.get("game_title_id"),
        "params": [p for p in (deck.get("deck_param1"), deck.get("deck_param2")) if p],
        "sections": sections,
    }


def build(payload: dict) -> tuple[bytes, str, str]:
    region = region_of(payload.get("region"))
    base = tool.image_base(region, payload.get("game_title_id"))
    fmt = "pdf" if payload.get("format") == "pdf" else "docx"
    items = payload.get("items") or []
    cards = []  # (raw image bytes, copies)
    for it in items:
        n = min(int(it.get("num", 0)), 60)
        if n > 0:
            cards.append((tool.get_image(base, safe_img_path(it.get("img")), CACHE, region), n))
    if not cards:
        raise ValueError("No cards selected.")
    title = str(payload.get("title") or payload.get("code") or "deck")
    out = io.BytesIO()
    if fmt == "pdf":
        tool.build_pdf([raw for raw, n in cards for _ in range(n)], out, title)
    else:
        pngs = [(tool.portrait_png(raw).getvalue(), n) for raw, n in cards]
        tool.build_docx([io.BytesIO(d) for d, n in pngs for _ in range(n)], out, title)
    safe = re.sub(r'[\\/:*?"<>|]+', "_", title)
    return out.getvalue(), f"{payload.get('code', 'deck')}_{safe}.{fmt}", MIME[fmt]


class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        pass

    def _send(self, status, body: bytes, ctype, extra=None):
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def _json(self, status, obj):
        self._send(status, json.dumps(obj).encode(), "application/json")

    def do_GET(self):
        path = urlsplit(self.path).path
        if path == "/":
            return self._send(200, UI.read_bytes(), "text/html; charset=utf-8")
        m = re.match(r"^/img/(en|jp)/(\d+)/(.+)$", path)
        if m:
            region = m.group(1)
            try:
                raw = tool.get_image(tool.image_base(region, m.group(2)),
                                     safe_img_path(m.group(3)), CACHE, region)
            except Exception as e:
                return self._send(404, str(e).encode(), "text/plain")
            ctype = "image/jpeg" if raw[:2] == b"\xff\xd8" else "image/png"
            return self._send(200, raw, ctype, {"Cache-Control": "max-age=86400"})
        # Any other page (old links, typos, /index.html, /api/* opened in a browser)
        # sends the visitor back to the home page.
        self._send(302, b"", "text/plain", {"Location": "/"})

    def do_POST(self):
        try:
            length = int(self.headers.get("Content-Length") or 0)
            payload = json.loads(self.rfile.read(length) or b"{}")
            if self.path == "/api/deck":
                region, code = tool.deck_code(str(payload.get("deck", "")),
                                              region_of(payload.get("region")))
                return self._json(200, deck_summary(region, code))
            if self.path == "/api/build":
                data, name, ctype = build(payload)
                return self._send(200, data, ctype,
                    {"Content-Disposition": f"attachment; filename*=UTF-8''{quote(name)}"})
            self._json(404, {"error": "not found"})
        except Exception as e:
            self._json(400, {"error": str(e) or e.__class__.__name__})


def main():
    ap = argparse.ArgumentParser()
    hosted = "PORT" in os.environ  # Render and similar hosts set PORT
    ap.add_argument("--port", type=int, default=int(os.environ.get("PORT", 8765)))
    ap.add_argument("--host", default="0.0.0.0" if hosted else "127.0.0.1")
    ap.add_argument("--no-browser", action="store_true", default=hosted)
    args = ap.parse_args()
    srv = ThreadingHTTPServer((args.host, args.port), Handler)
    url = f"http://127.0.0.1:{args.port}"
    print(f"Deck Log Proxy UI running at {url}  (Ctrl+C to stop)", flush=True)
    if not args.no_browser:
        threading.Timer(0.5, webbrowser.open, [url]).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
