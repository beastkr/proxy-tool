"""Download the card images of a Bushiroad Deck Log deck and lay them out in an
A4 Word document (or PDF): every copy of every card, each 5.9 cm x 8.6 cm, 3 x 3 per page.
Landscape source images are rotated 90 degrees so they print in portrait.

Usage:
    python tool.py 3VBY9
    python tool.py https://decklog-en.bushiroad.com/view/3VBY9 -o deck.docx
    python tool.py 3VBY9 --sections main,ride   # skip the G deck
    python tool.py 3VBY9 --pdf                  # PDF instead of .docx
    python tool.py https://decklog.bushiroad.com/view/3VBY9   # Japanese Deck Log
    python tool.py 3VBY9 --jp                   # same, bare code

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

# English and Japanese Deck Log are separate sites: the same deck code can be a
# different deck on each, and game_title_id means different games on each.
SITES = {
    "en": "https://decklog-en.bushiroad.com/",
    "jp": "https://decklog.bushiroad.com/",
}
API = "system/app/api/view/{code}"
# From each site's /conf/const.js: game_title_id -> card image base URL
IMAGE_BASE = {
    "en": {
        1: "https://en.cf-vanguard.com/wordpress/wp-content/images/cardlist/",            # Vanguard
        2: "https://en.ws-tcg.com/wordpress/wp-content/images/cardimages/",               # Weiss Schwarz
        6: "https://en.shadowverse-evolve.com/wordpress/wp-content/images/cardlist/",     # Shadowverse: Evolve
        7: "https://en.godzilla-cardgame.com/wordpress/wp-content/images/cardlist/",      # Godzilla
        8: "https://en.hololive-official-cardgame.com/wp-content/images/cardlist/",       # hololive
        9: "https://en.palworld-official-cardgame.com/wordpress/wp-content/images/cardlist/",  # Palworld
    },
    "jp": {
        1: "https://cf-vanguard.com/wordpress/wp-content/images/cardlist/",               # ヴァンガード
        2: "https://ws-tcg.com/wordpress/wp-content/images/cardlist/",                    # ヴァイスシュヴァルツ
        3: "https://fc-buddyfight.com/wordpress/wp-content/images/card/",                 # バディファイト
        5: "https://rebirth-fy.com/wordpress/wp-content/images/cardlist/",                # Reバース
        6: "https://shadowverse-evolve.com/wordpress/wp-content/images/cardlist/",        # Shadowverse EVOLVE
        7: "https://ws-blau.com/wordpress/wp-content/images/cardlist/",                   # ヴァイスシュヴァルツブラウ
        8: "https://dreamorder.com/wordpress/wp-content/images/cardlist/",                # ドリームオーダー
        9: "https://hololive-official-cardgame.com/wp-content/images/cardlist/",          # hololive
        10: "https://5hanayome-cardgame.com/wordpress/wp-content/images/cardlist/",       # 五等分の花嫁
        11: "https://llofficial-cardgame.com/wordpress/wp-content/images/cardlist/",      # ラブライブ！
        12: "https://ws-rose.com/wordpress/wp-content/images/cardlist/",                  # ヴァイスシュヴァルツロゼ
        13: "https://godzilla-cardgame.com/wordpress/wp-content/images/cardlist/",        # GODZILLA
        14: "https://palworld-official-cardgame.com/wordpress/wp-content/images/cardlist/",  # パルワールド
    },
}
SECTIONS = {"main": "list", "g": "sub_list", "ride": "p_list"}

CARD_W, CARD_H = Cm(5.9), Cm(8.6)
COLS = 3
PAGE_W, PAGE_H = Cm(21.0), Cm(29.7)
MARGIN = Cm(1.0)

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/131.0 Safari/537.36")


def headers(region: str) -> dict:
    site = SITES[region]
    return {"User-Agent": UA, "Referer": site, "Origin": site.rstrip("/")}


def deck_code(arg: str, region: str = "en") -> tuple[str, str]:
    """Return (region, code). A Deck Log URL decides the region itself;
    a bare code uses the given default."""
    arg = arg.strip()
    m = re.search(r"decklog(-en)?\.bushiroad\.com/.*?view/([A-Za-z0-9]+)", arg)
    if m:
        return ("en" if m.group(1) else "jp"), m.group(2)
    m = re.search(r"/view/([A-Za-z0-9]+)", arg)
    return region, (m.group(1) if m else arg)


def image_base(region: str, game_id) -> str:
    base = IMAGE_BASE.get(region, {}).get(int(game_id or 0))
    if not base:
        raise ValueError(f"Unsupported game_title_id {game_id} on the {region.upper()} site")
    return base


def fetch_deck(code: str, region: str = "en") -> dict:
    r = requests.post(SITES[region] + API.format(code=code), json={}, headers=headers(region), timeout=30)
    r.raise_for_status()
    data = r.json()
    if not isinstance(data, dict) or "list" not in data:
        sys.exit(f"Deck {code} not found on the {region.upper()} Deck Log.")
    return data


def get_image(base: str, img_path: str, cache: Path, region: str = "en") -> bytes:
    # EN and JP can share an image path but not the picture (card text language).
    local = cache / region / img_path
    if local.exists():
        return local.read_bytes()
    r = requests.get(base + img_path, headers=headers(region), timeout=30)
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


def _pdf_jpeg(raw: bytes) -> tuple[bytes, int, int]:
    """Portrait-orient an image and re-encode it as an RGB JPEG for the PDF."""
    im = Image.open(io.BytesIO(raw))
    if im.width > im.height:
        im = im.rotate(90, expand=True)
    if im.mode != "RGB":
        bg = Image.new("RGB", im.size, "white")
        im = im.convert("RGBA")
        bg.paste(im, mask=im.getchannel("A"))
        im = bg
    out = io.BytesIO()
    im.save(out, format="JPEG", quality=92)
    return out.getvalue(), im.width, im.height


def build_pdf(images: list, out, title: str):
    """Write an A4 PDF with the same 3 x 3 layout as build_docx.

    images: raw image bytes, one entry per printed copy. Copies that are the
    same bytes object are embedded once and drawn several times.
    """
    pt = lambda emu: emu / 12700  # python-docx lengths are EMU; 1 pt = 12700 EMU
    pw, ph, cw, ch = pt(PAGE_W), pt(PAGE_H), pt(CARD_W), pt(CARD_H)
    left = (pw - cw * COLS) / 2
    top = pt(MARGIN)
    per_page = COLS * 3

    objs = []  # body of object n is objs[n - 1]

    def add(body: bytes) -> int:
        objs.append(body)
        return len(objs)

    def stream(dict_part: str, data: bytes) -> bytes:
        return (f"<< {dict_part} /Length {len(data)} >>\nstream\n".encode()
                + data + b"\nendstream")

    catalog = add(b"")  # filled in at the end
    pages_obj = add(b"")
    xobj = {}  # id(bytes) -> (name, obj number)
    for raw in images:
        if id(raw) not in xobj:
            jpg, w, h = _pdf_jpeg(raw)
            n = add(stream(f"/Type /XObject /Subtype /Image /Width {w} /Height {h} "
                           "/ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode", jpg))
            xobj[id(raw)] = (f"Im{len(xobj)}", n)

    kids = []
    for start in range(0, len(images), per_page):
        chunk = images[start:start + per_page]
        ops, used = [], {}
        for k, raw in enumerate(chunk):
            name, n = xobj[id(raw)]
            used[name] = n
            x = left + (k % COLS) * cw
            y = ph - top - (k // COLS + 1) * ch
            ops.append(f"q {cw:.3f} 0 0 {ch:.3f} {x:.3f} {y:.3f} cm /{name} Do Q")
        content = add(stream("", "\n".join(ops).encode()))
        res = " ".join(f"/{nm} {n} 0 R" for nm, n in used.items())
        kids.append(add(f"<< /Type /Page /Parent {pages_obj} 0 R /MediaBox [0 0 {pw:.2f} {ph:.2f}] "
                        f"/Resources << /XObject << {res} >> >> /Contents {content} 0 R >>".encode()))

    objs[catalog - 1] = f"<< /Type /Catalog /Pages {pages_obj} 0 R >>".encode()
    objs[pages_obj - 1] = (f"<< /Type /Pages /Kids [{' '.join(f'{k} 0 R' for k in kids)}] "
                           f"/Count {len(kids)} >>").encode()
    safe_title = title.encode("utf-16-be").hex().upper()
    info = add(f"<< /Title <FEFF{safe_title}> /Producer (decklog-proxy) >>".encode())

    buf = io.BytesIO()
    buf.write(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
    offsets = []
    for i, body in enumerate(objs, 1):
        offsets.append(buf.tell())
        buf.write(f"{i} 0 obj\n".encode() + body + b"\nendobj\n")
    xref = buf.tell()
    buf.write(f"xref\n0 {len(objs) + 1}\n0000000000 65535 f \n".encode())
    for off in offsets:
        buf.write(f"{off:010d} 00000 n \n".encode())
    buf.write(f"trailer\n<< /Size {len(objs) + 1} /Root {catalog} 0 R /Info {info} 0 R >>\n"
              f"startxref\n{xref}\n%%EOF\n".encode())
    data = buf.getvalue()
    if hasattr(out, "write"):
        out.write(data)
    else:
        Path(out).write_bytes(data)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("deck", help="Deck Log code (e.g. 3VBY9) or view URL (EN or JP site)")
    ap.add_argument("--jp", action="store_true",
                    help="a bare code is from the Japanese Deck Log (URLs are detected)")
    ap.add_argument("-o", "--output", help="output .docx or .pdf (default: <code>_<title>.docx)")
    ap.add_argument("--pdf", action="store_true", help="write a PDF instead of a .docx")
    ap.add_argument("--sections", default="main,g,ride",
                    help="which lists to include: main,g,ride (default: all)")
    ap.add_argument("--cache", default="card_images", help="image cache folder")
    args = ap.parse_args()

    region, code = deck_code(args.deck, "jp" if args.jp else "en")
    deck = fetch_deck(code, region)
    try:
        base = image_base(region, deck.get("game_title_id"))
    except ValueError as e:
        sys.exit(str(e))
    cache = Path(args.cache)

    images, rotated = [], 0
    for name in [s.strip() for s in args.sections.split(",") if s.strip()]:
        key = SECTIONS.get(name)
        if key is None:
            sys.exit(f"Unknown section '{name}' (use main, g, ride)")
        cards = deck.get(key) or []
        print(f"[{name}] {sum(c['num'] for c in cards)} cards")
        for c in cards:
            raw = get_image(base, c["img"], cache, region)
            png = portrait_png(raw)
            w, h = Image.open(io.BytesIO(raw)).size
            if w > h:
                rotated += 1
            print(f"  {c['num']}x {c['card_number']}  {c['name']}" + ("  (rotated)" if w > h else ""))
            images.append((raw, png.getvalue(), c["num"]))

    safe_title = re.sub(r'[\\/:*?"<>|]+', "_", deck.get("title") or "deck")
    pdf = args.pdf or (args.output or "").lower().endswith(".pdf")
    out = Path(args.output or f"{code}_{safe_title}.{'pdf' if pdf else 'docx'}")
    if pdf:
        build_pdf([raw for raw, _, n in images for _ in range(n)], out, deck.get("title") or code)
    else:
        build_docx([io.BytesIO(data) for _, data, n in images for _ in range(n)],
                   out, deck.get("title") or code)
    total = sum(n for _, _, n in images)
    pages = (total + COLS * 3 - 1) // (COLS * 3)
    print(f"\nWrote {out.resolve()}: {total} cards on {pages} A4 pages "
          f"({rotated} landscape image(s) rotated).")


if __name__ == "__main__":
    main()
