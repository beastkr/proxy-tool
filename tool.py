"""Download the card images of a Bushiroad Deck Log deck and lay them out in an
A4 Word document: every copy of every card, each 5.9 cm x 8.6 cm, 3 x 3 per page.
Landscape source images are rotated 90 degrees so they print in portrait.

Usage:
    python tool.py 3VBY9
    python tool.py https://decklog-en.bushiroad.com/view/3VBY9 -o deck.docx
    python tool.py 3VBY9 --sections main,ride   # skip the G deck

Needs: pip install requests pillow python-docx
"""
import argparse
import io
import re
import sys
from pathlib import Path

import requests
from PIL import Image
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

SITE = "https://decklog-en.bushiroad.com/"
API = SITE + "system/app/api/view/{code}"
# From the site's /conf/const.js: game_title_id -> card image base URL
IMAGE_BASE = {
    1: "https://en.cf-vanguard.com/wordpress/wp-content/images/cardlist/",            # Vanguard
    2: "https://en.ws-tcg.com/wordpress/wp-content/images/cardimages/",               # Weiss Schwarz
    6: "https://en.shadowverse-evolve.com/wordpress/wp-content/images/cardlist/",     # Shadowverse: Evolve
    7: "https://en.godzilla-cardgame.com/wordpress/wp-content/images/cardlist/",      # Godzilla
    8: "https://en.hololive-official-cardgame.com/wp-content/images/cardlist/",       # hololive
    9: "https://en.palworld-official-cardgame.com/wordpress/wp-content/images/cardlist/",  # Palworld
}
SECTIONS = {"main": "list", "g": "sub_list", "ride": "p_list"}

CARD_W, CARD_H = Cm(5.9), Cm(8.6)
COLS = 3
PAGE_W, PAGE_H = Cm(21.0), Cm(29.7)
MARGIN = Cm(1.0)

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                  "(KHTML, like Gecko) Chrome/131.0 Safari/537.36",
    "Referer": SITE,
    "Origin": SITE.rstrip("/"),
}


def deck_code(arg: str) -> str:
    m = re.search(r"/view/([A-Za-z0-9]+)", arg)
    return m.group(1) if m else arg.strip()


def fetch_deck(code: str) -> dict:
    r = requests.post(API.format(code=code), json={}, headers=HEADERS, timeout=30)
    r.raise_for_status()
    data = r.json()
    if not isinstance(data, dict) or "list" not in data:
        sys.exit(f"Deck {code} not found or unexpected response.")
    return data


def get_image(base: str, img_path: str, cache: Path) -> bytes:
    local = cache / img_path
    if local.exists():
        return local.read_bytes()
    r = requests.get(base + img_path, headers=HEADERS, timeout=30)
    r.raise_for_status()
    local.parent.mkdir(parents=True, exist_ok=True)
    local.write_bytes(r.content)
    return r.content


def portrait_png(raw: bytes) -> io.BytesIO:
    """Rotate landscape images 90 degrees; return PNG bytes."""
    im = Image.open(io.BytesIO(raw))
    if im.width > im.height:
        im = im.rotate(90, expand=True)
    out = io.BytesIO()
    im.save(out, format="PNG")
    out.seek(0)
    return out


def _set(el, tag, **attrs):
    child = el.find(qn(tag))
    if child is None:
        child = OxmlElement(tag)
        el.append(child)
    for k, v in attrs.items():
        child.set(qn(k), str(v))
    return child


def build_docx(images: list, out: Path, title: str):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = PAGE_W, PAGE_H
    sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = MARGIN
    sec.header_distance = sec.footer_distance = Cm(0)
    doc.core_properties.title = title

    # Remove the default empty first paragraph so the grid starts at the top.
    body = doc.element.body
    for p in list(body.iterchildren(qn("w:p"))):
        body.remove(p)

    rows = (len(images) + COLS - 1) // COLS
    table = doc.add_table(rows=rows, cols=COLS)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    tblPr = table._tbl.tblPr
    _set(tblPr, "w:tblLayout", **{"w:type": "fixed"})
    mar = _set(tblPr, "w:tblCellMar")
    for side in ("top", "left", "bottom", "right"):
        _set(mar, f"w:{side}", **{"w:w": 0, "w:type": "dxa"})
    borders = _set(tblPr, "w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        _set(borders, f"w:{side}", **{"w:val": "nil"})

    for i, row in enumerate(table.rows):
        trPr = row._tr.get_or_add_trPr()
        _set(trPr, "w:trHeight", **{"w:val": int(CARD_H.twips), "w:hRule": "exact"})
        _set(trPr, "w:cantSplit")
        for j, cell in enumerate(row.cells):
            cell.width = CARD_W
            p = cell.paragraphs[0]
            pf = p.paragraph_format
            pf.space_before = pf.space_after = Pt(0)
            pf.line_spacing = 1.0
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            k = i * COLS + j
            if k < len(images):
                p.add_run().add_picture(images[k], width=CARD_W, height=CARD_H)

    doc.save(out)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("deck", help="Deck Log code (e.g. 3VBY9) or view URL")
    ap.add_argument("-o", "--output", help="output .docx (default: <code>_<title>.docx)")
    ap.add_argument("--sections", default="main,g,ride",
                    help="which lists to include: main,g,ride (default: all)")
    ap.add_argument("--cache", default="card_images", help="image cache folder")
    args = ap.parse_args()

    code = deck_code(args.deck)
    deck = fetch_deck(code)
    base = IMAGE_BASE.get(deck.get("game_title_id"))
    if not base:
        sys.exit(f"Unknown game_title_id {deck.get('game_title_id')}")
    cache = Path(args.cache)

    images, rotated = [], 0
    for name in [s.strip() for s in args.sections.split(",") if s.strip()]:
        key = SECTIONS.get(name)
        if key is None:
            sys.exit(f"Unknown section '{name}' (use main, g, ride)")
        cards = deck.get(key) or []
        print(f"[{name}] {sum(c['num'] for c in cards)} cards")
        for c in cards:
            raw = get_image(base, c["img"], cache)
            png = portrait_png(raw)
            w, h = Image.open(io.BytesIO(raw)).size
            if w > h:
                rotated += 1
            print(f"  {c['num']}x {c['card_number']}  {c['name']}" + ("  (rotated)" if w > h else ""))
            data = png.getvalue()
            images.extend(io.BytesIO(data) for _ in range(c["num"]))

    safe_title = re.sub(r'[\\/:*?"<>|]+', "_", deck.get("title") or "deck")
    out = Path(args.output or f"{code}_{safe_title}.docx")
    build_docx(images, out, deck.get("title") or code)
    pages = (len(images) + COLS * 3 - 1) // (COLS * 3)
    print(f"\nWrote {out.resolve()}: {len(images)} cards on {pages} A4 pages "
          f"({rotated} landscape image(s) rotated).")


if __name__ == "__main__":
    main()
