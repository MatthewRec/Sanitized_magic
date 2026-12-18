#!/usr/bin/env python3
from __future__ import annotations

import argparse
import concurrent.futures
import csv
import ipaddress
import json
import os
import re
import socket
import ssl
import struct
import subprocess
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import date, datetime
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

from mp_intake import API, die, load_auth, request
from mp_notify import (DEFAULT_ENV_FILE, address_lines, import_sales, order_numbers,
                       unshipped_order_ids)

REPO = Path(__file__).resolve().parent
CONFIG_FILE = REPO / "print.json"
OUT_DIR = REPO / "printing"
SLIPS_DIR = OUT_DIR / "packing_slips"
PAST_DIR = "Past_orders"       # inside the slips folder: slips of orders marked printed
SLIP_EXTS = (".pdf", ".png", ".jpg", ".jpeg")
TCG_TRACKED_OVER = 49.99       # TCGplayer: an order over this must ship with tracking
NO_ENVELOPE = "must ship tracked, so no envelope. Ship it with a PirateShip label."
PLATFORMS = ("manapool", "tcgplayer")
STATE_FILE = REPO / "out" / "print-state.json"
TCG_LEDGER_FILE = REPO / "out" / "tcg-orders.json"
DEMO_ORDERS = REPO / "tests" / "fixtures" / "orders-demo.json"
DPI = 600                      # one of the printer's raster resolutions (300, 600)
PIECES = ("label", "envelope")
PLACEHOLDER = "YOUR "
JOB_TIMEOUT = 180
SLIP_GAP = float(os.environ.get("MP_PRINT_SLIP_GAP", 3))
PULL_SSH = ["ssh", "-n", "-o", "BatchMode=yes", "-o", "ConnectTimeout=10", "proxmox",
            "pct exec 102 -- cat /home/trader/magic/out/pull-snapshot.json"]
TCG_PULL_SSH = PULL_SSH[:-1] + ["pct exec 102 -- cat /home/trader/magic/out/tcg-pull-snapshot.json"]

LOAD = {
    "label": "4x6 label, label side UP, short edge first, centered",
    "envelope": ("A7 envelopes, EMPTY and unsealed, flap closed and on the LEFT, "
                 "address side UP, stamp end first, centered"),
}


# ---------------------------------------------------------------------------
# Config + state
# ---------------------------------------------------------------------------

def load_config(path: Path) -> dict:
    if not path.is_file():
        die(f"no {path.name}. Copy print.example.json to {path} and fill in the "
            "printer address and your return address.")
    try:
        # -sig: Notepad and PowerShell 5 save JSON with a BOM.
        cfg = json.loads(path.read_text(encoding="utf-8-sig"))
    except ValueError as exc:
        die(f"{path} is not valid JSON: {exc}")
    # A7 envelope, landscape as read: 7.25" x 5.25".
    cfg.setdefault("envelope_size_in", [7.25, 5.25])
    cfg.setdefault("envelope_media_type", "envelope")
    # BESTIKER 2" x 4" labels, 10 per letter sheet (Avery 5163 / 8163 layout):
    # the thank-you cards (mp_thanks.py). "address_sheet" is its old name.
    sheet = cfg.setdefault("sticker_sheet", cfg.get("address_sheet") or {})
    for k, v in (("columns", 2), ("rows", 5), ("label_in", [4, 2]), ("top_in", 0.5),
                 ("left_in", 0.15625), ("pitch_in", [4.1875, 2])):
        sheet.setdefault(k, v)
    cfg.setdefault("label_size_in", [4, 6])
    cfg.setdefault("margin_mm", 3)
    cfg.setdefault("offsets_in", {})
    return cfg


def load_state(path: Path) -> dict:
    try:
        state = json.loads(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        state = {}
    except ValueError:
        die(f"{path} is not valid JSON. Fix or delete it (deleting reprints every "
            "unshipped order).")
    state.setdefault("printed", [])
    # Next free 2x4 sticker, for mp_thanks.py. address_next is its old name,
    # from when the stickers carried the addresses: same sheets.
    state.setdefault("sticker_next", state.pop("address_next", 1))
    return state


def save_state(path: Path, state: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    state["printed"] = state["printed"][-1000:]
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(state, indent=1), encoding="utf-8")
    tmp.replace(path)


# ---------------------------------------------------------------------------
# Drawing
# ---------------------------------------------------------------------------

def px(inches: float) -> int:
    return round(inches * DPI)


def font(points: float, bold: bool = False) -> ImageFont.FreeTypeFont:
    size = max(1, round(points * DPI / 72))
    for name in (("arialbd.ttf", "DejaVuSans-Bold.ttf") if bold
                 else ("arial.ttf", "DejaVuSans.ttf")):
        try:
            return ImageFont.truetype(name, size)
        except OSError:
            continue
    return ImageFont.load_default(size)


def width(draw: ImageDraw.ImageDraw, text: str, f) -> int:
    return round(draw.textlength(text, font=f))


def fit(draw: ImageDraw.ImageDraw, text: str, f, room: int) -> str:
    """Cut text with an ellipsis until it fits in room pixels."""
    if width(draw, text, f) <= room:
        return text
    while text and width(draw, text + "…", f) > room:
        text = text[:-1]
    return text.rstrip() + "…"


def canvas(w_in: float, h_in: float) -> tuple[Image.Image, ImageDraw.ImageDraw]:
    img = Image.new("L", (px(w_in), px(h_in)), 255)
    draw = ImageDraw.Draw(img)
    # Solid black text
    draw.fontmode = "1"
    return img, draw


def shift(img: Image.Image, offset: list[float] | None) -> Image.Image:
    dx, dy = (px(v) for v in (offset or [0, 0]))
    if not dx and not dy:
        return img
    out = Image.new("L", img.size, 255)
    out.paste(img, (dx, dy))
    return out


def draw_envelope(cfg: dict, order: dict) -> Image.Image:
    w_in, h_in = cfg["envelope_size_in"]
    w_in, h_in = max(w_in, h_in), min(w_in, h_in)
    img, draw = canvas(w_in, h_in)
    edge = px(0.3)
    small = font(9)
    y = edge
    for line in cfg["return_address"]:
        draw.text((edge, y), fit(draw, line, small, px(w_in * 0.5)), font=small, fill=0)
        y += round(small.size * 1.25)

    lines = [l.upper() for l in address_lines(order.get("shipping_address") or {})]
    left = px(w_in * 0.36)
    room = img.width - left - edge
    points = 14.0
    while points > 8:
        f = font(points)
        if max(width(draw, l, f) for l in lines) <= room:
            break
        points -= 0.5
    lead = round(f.size * 1.3)
    block = lead * (len(lines) - 1) + f.size
    # USPS reads the delivery address in the middle band, below the stamp.
    top = max(px(1.5), round(img.height * 0.55) - block // 2)
    for i, line in enumerate(lines):
        draw.text((left, top + i * lead), fit(draw, line, f, room), font=f, fill=0)
    return img


def ships_tracked(order: dict) -> bool:
    """Whether the order goes in a tracked package, so it gets no envelope.
    Only first_class is a letter, as in mp_notify.py's alerts."""
    return order.get("shipping_method") != "first_class"


def order_date(order: dict) -> date:
    return datetime.fromisoformat(order["created_at"].replace("Z", "+00:00")).astimezone().date()


def buyer_names(order: dict) -> tuple[str, str]:
    """First and last word of the ship-to name: "Mary Ann Smith" -> Mary, Smith."""
    words = re.findall(r"[A-Za-z0-9'-]+", (order.get("shipping_address") or {}).get("name", ""))
    return (words[0], words[-1]) if words else ("buyer", "unknown")


def slip_name(order: dict) -> str:
    """The name to save the packing slip under, without extension: First_Last_YYYY-MM-DD."""
    first, last = buyer_names(order)
    return f"{first}_{last}_{order_date(order):%Y-%m-%d}"


def parse_date(text: str) -> date | None:
    parts = re.findall(r"\d+", text)
    if len(parts) == 1 and len(parts[0]) == 8:
        d = parts[0]
        parts = [d[:4], d[4:6], d[6:]] if d[:2] in ("19", "20") else [d[:2], d[2:4], d[4:]]
    if len(parts) != 3:
        return None
    try:
        if len(parts[0]) == 4:
            return date(int(parts[0]), int(parts[1]), int(parts[2]))
        year = int(parts[2]) + (2000 if len(parts[2]) == 2 else 0)
        return date(year, int(parts[0]), int(parts[1]))
    except ValueError:
        return None


def slip_files(folder: Path) -> list[Path]:
    if not folder.is_dir():
        return []
    return sorted(p for p in folder.iterdir() if p.is_file() and p.suffix.lower() in SLIP_EXTS)


def find_slip(order: dict, slips_dir: Path) -> Path | None:
    """The packing slip saved for this order: First_Last_<order date>, any case,
    any date format parse_date reads, as PDF, PNG or JPEG. Looks in slips_dir,
    then in its Past_orders (an order printed before)."""
    first, last = (w.lower() for w in buyer_names(order))
    want = order_date(order)
    paths = slip_files(slips_dir)
    for path in paths + slip_files(slips_dir / PAST_DIR):
        # An optional NN_ in front: the order's #N, from a default run.
        m = re.fullmatch(r"(?:\d+_)?([^_ ]+)[_ ]+([^_ ]+)[_ ]+(.+)", path.stem)
        if (m and m.group(1).lower() == first and m.group(2).lower() == last
                and parse_date(m.group(3)) == want):
            return path
    # A mistyped name or date: Mana Pool's PDF slip prints "Order #<label>",
    # so a PDF that carries this order's number is this order's slip.
    label = str(order.get("label") or "")
    for path in paths:
        if label and path.suffix.lower() == ".pdf" and label in pdf_text(path):
            print(f"  {path.name}: name or date does not match "
                  f"{slip_name(order)}, but it is order #{label}'s slip; using it")
            return path
    return None


SLIP_HEADER = re.compile(r"Mana Pool Order #\s*(\S+)")
TCG_ORDERS: dict[str, dict] | None = None


def slip_orders(path: Path) -> list[dict]:
    """The orders in a slip PDF, in page order: {label, name, date, pages}.

    A page headed "Mana Pool Order #<label>" starts an order; a page without
    the header, or repeating the order before's number, joins that order. Not
    a PDF, no PyMuPDF, or no header on page 1: [] (a slip printed as is).
    """
    if path.suffix.lower() != ".pdf":
        return []
    try:
        import pymupdf
        with pymupdf.open(path) as doc:
            texts = [page.get_text() for page in doc]
    except Exception:
        return []
    if TCG_ORDERS is not None:
        return tcg_slip_orders(texts)
    orders: list[dict] = []
    for i, text in enumerate(texts):
        m = SLIP_HEADER.search(text)
        if m and not (orders and orders[-1]["label"] == m.group(1)):
            lines = [l.strip() for l in text.splitlines()]
            name = next((lines[k + 1] for k, l in enumerate(lines[:-1])
                         if l.startswith("Scan to mark received")), "")
            d = re.search(r"Order Date:\s*(\S+)", text)
            orders.append({"label": m.group(1), "name": name,
                           "date": parse_date(d.group(1)) if d else None, "pages": [i]})
        elif orders:
            orders[-1]["pages"].append(i)
        else:
            return []
    return orders


def tcg_slip_orders(texts: list[str]) -> list[dict]:
    orders: list[dict] = []
    for i, text in enumerate(texts):
        flat = re.sub(r"\s+", "", text)
        hit = next((n for n in TCG_ORDERS or {} if n in flat), None)
        if hit and not (orders and orders[-1]["label"] == hit):
            order = TCG_ORDERS[hit]
            orders.append({"label": hit, "name": order["shipping_address"]["name"],
                           "date": order_date(order), "pages": [i]})
        elif orders:
            orders[-1]["pages"].append(i)
        else:
            return []
    return orders


TCG_COLUMNS = {
    "number": ("order", "ordernumber", "orderno", "orderid"),
    "first": ("firstname",),
    "last": ("lastname",),
    "name": ("name", "fullname", "shiptoname", "customername", "buyername"),
    "line1": ("address1", "addressline1", "address"),
    "line2": ("address2", "addressline2"),
    "city": ("city",),
    "state": ("state", "province", "stateprovince"),
    "postal_code": ("postalcode", "zip", "zipcode", "postcode"),
    "country": ("country",),
    "date": ("orderdate", "date"),
    "count": ("itemcount", "quantity", "items", "cardcount"),
    "value": ("valueofproducts", "productvalue", "productsvalue", "ordervalue", "value"),
    "method": ("shippingmethod", "shippingtype"),
    "shipping_paid": ("shippingfeepaid", "shippingpaid", "shippingfee"),
}
US_NAMES = {"", "US", "USA", "UNITED STATES", "UNITED STATES OF AMERICA"}


def _money(text: str) -> float | None:
    try:
        return float(re.sub(r"[^0-9.]", "", text or "")) if re.search(r"\d", text or "") else None
    except ValueError:
        return None


def read_tcg_orders(folder: Path) -> dict[str, dict]:
    """Every order on the Shipping Export CSV(s) in folder, as order number ->
    an order shaped like Mana Pool's, enough for the envelope and the slip:
    id tcg:<number>, label, created_at, shipping_address, items; plus value
    (the products' $, None if the CSV has no such column), shipping_method
    (tracked or first_class) and csv (its file)."""
    paths = sorted(p for p in folder.glob("*.csv") if p.is_file()) if folder.is_dir() else []
    if not paths:
        die(f"no TCGplayer shipping export in {folder}. In TCGplayer's Order Management, "
            "select the orders, Export Shipping, and save the CSV there with the packing slips.")
    orders: dict[str, dict] = {}
    for path in paths:
        with path.open(encoding="utf-8-sig", newline="") as fh:
            rows = list(csv.reader(fh))
        if not rows:
            continue
        keys = [re.sub(r"[^a-z0-9]", "", h.lower()) for h in rows[0]]
        col = {field: next((keys.index(n) for n in names if n in keys), None)
               for field, names in TCG_COLUMNS.items()}
        missing = [f for f in ("number", "line1", "city", "state", "postal_code") if col[f] is None]
        if col["name"] is None and col["first"] is None:
            missing.append("name")
        if missing:
            die(f"{path.name}: no {', '.join(missing)} column, so it is not TCGplayer's "
                f"shipping export. Its columns: {', '.join(rows[0])}")
        for row in rows[1:]:
            get = lambda f: (row[col[f]].strip() if col[f] is not None and col[f] < len(row) else "")
            number = get("number")
            if not number:
                continue
            name = get("name") or f"{get('first')} {get('last')}".strip()
            country = get("country").upper()
            country = "US" if country in US_NAMES else {"CANADA": "CA"}.get(country, country)
            when = parse_date(get("date").split(" ")[0]) or date.today()
            value = _money(get("value"))
            tracked = ((value or 0) > TCG_TRACKED_OVER
                       or re.search(r"(?i)expedited|priority", get("method")))
            orders[number] = {
                "id": f"tcg:{number}", "label": number, "created_at": when.isoformat(),
                "shipping_address": {"name": name, "line1": get("line1"), "line2": get("line2"),
                                     "city": get("city"), "state": get("state"),
                                     "postal_code": get("postal_code"), "country": country},
                "items": [{"quantity": int(_money(get("count")) or 0)}],
                "shipping_method": "tracked" if tracked else "first_class",
                "value": value, "shipping_paid": _money(get("shipping_paid")),
                "csv": path,
            }
    return orders


CONDITIONS = {"near mint": "NM", "lightly played": "LP", "moderately played": "MP",
              "heavily played": "HP", "damaged": "DMG"}


def tcg_card(description: str) -> dict:
    """A slip line's description as Mana Pool's product.single:
    "Magic - Amonkhet - Trespasser's Curse - #112 - C - Near Mint [Foil]"."""
    parts = [p.strip() for p in description.split(" - ")]
    cond, finish = (parts[-1] if parts else ""), "NF"
    for word, fin in ((" Etched Foil", "EF"), (" Foil", "FO")):
        if cond.endswith(word):
            cond, finish = cond[: -len(word)], fin
            break
    num = next((i for i, p in enumerate(parts) if i >= 2 and p.startswith("#")), None)
    name = " - ".join(parts[2:num] if num else parts[2:-2]) or description
    set_name = parts[1] if len(parts) > 1 else ""
    return {"name": name, "set": set_name, "set_name": set_name,
            "number": parts[num].lstrip("#") if num else "",
            "condition_id": CONDITIONS.get(cond.lower(), cond), "finish_id": finish,
            "scryfall_id": "", "language_id": ""}


def tcg_slip_items(path: Path, pages: list[int]) -> list[dict]:
    """The card lines on an order's slip pages: Mana Pool-shaped items
    {quantity, price_cents, product.single}. Each line is one text block:
    qty, description (maybe wrapped), price, total."""
    import pymupdf
    money = re.compile(r"^\$[\d,]+\.\d\d$")
    items = []
    with pymupdf.open(path) as doc:
        for i in pages:
            for block in doc[i].get_text("blocks"):
                lines = [l.strip() for l in block[4].splitlines() if l.strip()]
                if (len(lines) >= 4 and lines[0].isdigit() and money.match(lines[-1])
                        and money.match(lines[-2])):
                    desc = " ".join(lines[1:-2])
                    items.append({"quantity": int(lines[0]),
                                  "price_cents": round(float(lines[-2][1:].replace(",", "")) * 100),
                                  "product": {"single": tcg_card(desc)}})
    return items


def save_tcg_ledger(orders: list[dict], path: Path = TCG_LEDGER_FILE) -> None:
    """Add these orders to the file import_sales.ps1 -FromJson reads, keyed by
    order number (a re-read slip replaces its order)."""
    try:
        kept = json.loads(path.read_text(encoding="utf-8")).get("orders") or []
    except (FileNotFoundError, ValueError):
        kept = []
    new = {o["label"] for o in orders}
    kept = [o for o in kept if o.get("label") not in new] + orders
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps({"orders": kept[-2000:]}, indent=1), encoding="utf-8")
    tmp.replace(path)


def tcg_ledger_order(order: dict, items: list[dict]) -> dict:
    """A TCGplayer order shaped like Mana Pool's GET /seller/orders/{id}
    .order, for import_sales.ps1: platform TCGplayer, no fee_cents (the
    export has none), first_class unless it must ship tracked."""
    when = datetime.combine(date.fromisoformat(order["created_at"]),
                            datetime.min.time().replace(hour=12)).astimezone()
    sub = sum(i["price_cents"] * i["quantity"] for i in items)
    ship = round((order.get("shipping_paid") or 0) * 100)
    return {"id": order["id"], "label": order["label"], "platform": "TCGplayer",
            "created_at": when.isoformat(),
            "shipping_method": order["shipping_method"],
            "items": items,
            "payment": {"subtotal_cents": sub, "shipping_cents": ship, "net_cents": sub + ship}}


def is_joint(slip: Path) -> bool:
    return len(slip_orders(slip)) > 1


def free_path(dest: Path) -> Path:
    """dest, or dest with -2, -3, ... before the extension if that is taken."""
    path, n = dest, 2
    while path.exists():
        path = dest.with_name(f"{dest.stem}-{n}{dest.suffix}")
        n += 1
    return path


def split_slip(joint: Path, dest_dir: Path) -> list[Path]:
    """One PDF per order of a joint slip, first_last_MM_DD_YYYY.pdf in
    dest_dir; then the joint slip is deleted. Returns the new PDFs, or [] (and
    nothing written, the joint left whole) if it could not be split."""
    import pymupdf
    parts: list[Path] = []
    try:
        dest_dir.mkdir(parents=True, exist_ok=True)
        with pymupdf.open(joint) as src:
            for order in slip_orders(joint):
                words = re.findall(r"[A-Za-z0-9'-]+", order["name"])
                stem = (f"{words[0]}_{words[-1]}_{order['date']:%m_%d_%Y}".lower()
                        if words and order["date"] else f"order_{order['label']}")
                dest = free_path(dest_dir / f"{stem}.pdf")
                with pymupdf.open() as part:
                    part.insert_pdf(src, from_page=order["pages"][0], to_page=order["pages"][-1])
                    part.save(dest)
                parts.append(dest)
        joint.unlink()
    except Exception as exc:
        print(f"  could not split {joint.name}: {exc}", file=sys.stderr)
        for part in parts:
            part.unlink(missing_ok=True)
        return []
    print(f"  split {joint.name} into {', '.join(p.name for p in parts)} in {dest_dir.name}")
    return parts


NUMBERED = re.compile(r"^\d+_")


def number_slip(path: Path, n: int | None, width: int) -> Path:
    """Rename the slip NN_<name> for its order's #N (none: its name without a
    number). Returns the path it now has."""
    stem = NUMBERED.sub("", path.stem)
    want = path.with_name(f"{n:0{width}d}_{stem}{path.suffix}" if n else f"{stem}{path.suffix}")
    if want == path:
        return path
    want = free_path(want)
    path.rename(want)
    return want


def pdf_text(path: Path) -> str:
    try:
        import pymupdf
        with pymupdf.open(path) as doc:
            return "".join(page.get_text() for page in doc)
    except Exception:          # no PyMuPDF, or not a readable PDF: no text to match
        return ""


def slip_pages(path: Path) -> list[Image.Image]:
    """Each page of the slip as a 300 dpi grayscale image."""
    if path.suffix.lower() != ".pdf":
        with Image.open(path) as img:
            return [img.convert("L")]
    try:
        import pymupdf
    except ImportError:
        die("printing a PDF packing slip needs PyMuPDF: py -m pip install pymupdf "
            "(or save the slip as PNG or JPEG)")
    with pymupdf.open(path) as doc:
        if TCG_ORDERS is not None:
            return [tcg_slip_page(page) for page in doc]
        return [Image.frombytes("L", (pix.width, pix.height), pix.samples)
                for pix in (page.get_pixmap(dpi=DPI, colorspace=pymupdf.csGRAY) for page in doc)]


def tcg_slip_page(page) -> Image.Image:
    """A TCGplayer slip page (US letter, made for a window envelope) cut down
    to what fits a 4x6 label readably: the order number at the top, then the
    part below the fold line (date, shipping method, buyer, the cards, the
    total) down to the help text. The address in the window is left out: the
    envelope carries it. A page without those landmarks is kept whole."""
    import pymupdf

    def clip(rect) -> Image.Image:
        pix = page.get_pixmap(dpi=DPI, colorspace=pymupdf.csGRAY, clip=rect)
        return Image.frombytes("L", (pix.width, pix.height), pix.samples)

    blocks = [(pymupdf.Rect(b[:4]), b[4]) for b in page.get_text("blocks")]
    find = lambda text: next((r for r, t in blocks if text in t), None)
    left, right = 30, page.rect.width - 30
    header, fold = find("Thank you for buying"), find("Fold Line")
    ends = [r.y0 for r in (find("For Any Questions"), find("To Provide Feedback"),
                           find("Order Number:")) if r]
    bottom = min(ends) - 6 if ends else page.rect.height - 30
    top = fold.y1 + 8 if fold else (header.y1 + 8 if header else 30)
    if bottom <= top + 20:
        return clip(page.rect)
    parts = [clip(pymupdf.Rect(left, header.y0 - 6, right, header.y1 + 6))] if header else []
    body = [r for r, _ in blocks if r.y0 >= top and r.y1 <= bottom]
    if body:
        bottom = max(r.y1 for r in body) + 8
    parts.append(clip(pymupdf.Rect(left, top, right, bottom)))
    out = Image.new("L", (max(i.width for i in parts), sum(i.height for i in parts)), 255)
    y = 0
    for part in parts:
        out.paste(part, (0, y))
        y += part.height
    return out


# ---------------------------------------------------------------------------
# Pieces: a drawing turned the way it feeds, with its media
# ---------------------------------------------------------------------------

class Piece:
    def __init__(self, kind: str, image: Image.Image | list[Image.Image],
                 media_in: tuple[float, float], media_type: str, prompt: str, filename: str):
        # A list is one job of several pages (thank-you stickers over more than one sheet).
        self.pages = image if isinstance(image, list) else [image]
        self.kind, self.image, self.media_in = kind, self.pages[0], media_in
        self.media_type, self.prompt, self.filename = media_type, prompt, filename
        self.slot: int | None = None
        self.retarget = None


def feed_short_edge(img: Image.Image) -> Image.Image:
    return img.rotate(90, expand=True)


def file_stem(order: dict) -> str:
    return re.sub(r"[^A-Za-z0-9_-]+", "_", str(order.get("label") or order.get("id", "order")))


def sheet_slots(cfg: dict) -> int:
    """Stickers per 2x4 sheet (mp_thanks.py)."""
    sheet = cfg["sticker_sheet"]
    return int(sheet["columns"]) * int(sheet["rows"])


def envelope_piece(cfg: dict, order: dict) -> Piece:
    """One order's envelope, turned to feed stamp end first."""
    img = feed_short_edge(shift(draw_envelope(cfg, order), cfg["offsets_in"].get("envelope")))
    w, h = cfg["envelope_size_in"]
    return Piece("envelope", img, (min(w, h), max(w, h)), cfg["envelope_media_type"],
                 LOAD["envelope"], f"{file_stem(order)}-2-envelope")


def run_envelopes(args: argparse.Namespace, cfg: dict, orders: list[dict]) -> list[str] | None:
    """Every order's envelope as one job, a page each. The printer asks to
    confirm the paper on its screen for every envelope job, whatever paper type
    the job carries"""
    left = []
    for order in orders:
        piece = envelope_piece(cfg, order)
        print(f"  wrote {save_pdf(piece, args.out_dir)}")
        left.append((order, piece))
    if args.dry_run:
        return [o["id"] for o in orders]
    printed: list[str] = []
    while left:
        n = len(left)
        answer = ask(f"  Load {LOAD['envelope']}: {n} envelope{'s' * (n != 1)} stacked, one job.\n"
                     "  Enter = print them all, s = skip them, q = quit: ")
        if answer in ("q", "quit"):
            return None
        if answer in ("s", "skip"):
            print(f"    skipped {n} envelope{'s' * (n != 1)}; not marked printed")
            break
        for i, (order, _) in enumerate(left, start=1):
            name = (order.get("shipping_address") or {}).get("name", "?")
            print(f"  envelope {i} of {n}: Order #{order.get('label', '?')} for {name}", flush=True)
        first = left[0][1]
        job = Piece("envelope", [p.image for _, p in left], first.media_in, first.media_type,
                    first.prompt, first.filename if n == 1 else f"envelopes-{n}")
        try:
            send_job(cfg, args.config, job, JOB_TIMEOUT * n)
            print("    printed")
            out = n
        except PrintError as exc:
            print(f"    {exc}", file=sys.stderr)
            while True:
                answer = ask(f"  How many of these {n} came out right, counting from envelope 1? "
                             f"0-{n}, q = quit: ")
                if answer in ("q", "quit"):
                    return None
                if answer.isdecimal() and int(answer) <= n:
                    out = int(answer)
                    break
        printed += [o["id"] for o, _ in left[:out]]
        left = left[out:]
    return printed


def label_pieces(cfg: dict, order: dict, path: Path) -> list[Piece]:
    """The packing slip's pages, each fitted onto a 4x6 label, portrait."""
    w_in, h_in = sorted(cfg["label_size_in"])
    m = px(cfg["margin_mm"] / 25.4)
    room = (px(w_in) - 2 * m - 4, px(h_in) - 2 * m - 4)
    pages = slip_pages(path)
    pieces = []
    for i, page in enumerate(pages, start=1):
        if page.width > page.height:
            page = page.rotate(90, expand=True)
        scale = min(room[0] / page.width, room[1] / page.height, 1.0)
        page = page.resize((max(1, round(page.width * scale)), max(1, round(page.height * scale))),
                           Image.LANCZOS)
        label, _ = canvas(w_in, h_in)
        label.paste(page, ((label.width - page.width) // 2, (label.height - page.height) // 2))
        many = len(pages) > 1
        pieces.append(Piece("label", shift(label, cfg["offsets_in"].get("label")), (w_in, h_in),
                            "stationery",
                            LOAD["label"] + (f" (page {i} of {len(pages)})" if many else ""),
                            f"{file_stem(order)}-1-label" + (f"-p{i}" if many else "")))
    return pieces


def wait_for_slip(order: dict, slips_dir: Path) -> Path | str:
    """Ask for the packing slip until it is saved. Returns its path, 'skip' or 'quit'."""
    while True:
        path = find_slip(order, slips_dir)
        if path:
            return path
        answer = ask(f"  No packing slip yet. Save it as {slips_dir / slip_name(order)}.pdf\n"
                     "  Enter = look again, s = skip the label, q = quit: ")
        if answer in ("q", "quit"):
            return "quit"
        if answer in ("s", "skip"):
            return "skip"


def file_slip(slip: Path, slips_dir: Path) -> None:
    """Move a printed order's slip into Past_orders (already there= left alone).
    A joint slip is split into Past_orders instead; once split, it is gone and
    the joint's other orders have nothing left to file."""
    past = slips_dir / PAST_DIR
    if not slip.exists() or slip.parent.resolve() == past.resolve():
        return
    if is_joint(slip):
        split_slip(slip, past)
        return
    dest = free_path(past / slip.name)
    try:
        past.mkdir(parents=True, exist_ok=True)
        slip.rename(dest)
    except OSError as exc:     # open in a PDF viewer, say: the printing stands
        print(f"  could not move {slip.name} to {PAST_DIR}: {exc}", file=sys.stderr)
        return
    print(f"  moved {slip.name} to {PAST_DIR}")


def check_return_address(cfg: dict) -> None:
    if any(l.startswith(PLACEHOLDER) for l in cfg["return_address"]):
        die("print.json still has the example return address. Fill in yours.")


def save_pdf(piece: Piece, out_dir: Path) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    path = out_dir / f"{piece.filename}.pdf"
    piece.pages[0].save(path, "PDF", resolution=DPI, save_all=True,
                        append_images=piece.pages[1:])
    return path


PWG_RUN = re.compile(rb"(.)\1*", re.S)


def _pwg_row(row: bytes) -> bytes:
    """One row in PWG's PackBits: n-1 then a pixel for runs, 257-n then n pixels for literals."""
    out, lit = bytearray(), bytearray()

    def flush() -> None:
        while lit:
            chunk = lit[:128]
            del lit[:128]
            out.extend(bytes([0]) + chunk if len(chunk) == 1 else bytes([257 - len(chunk)]) + chunk)

    for m in PWG_RUN.finditer(row):
        n = m.end() - m.start()
        if n == 1:
            lit.extend(m.group())
            continue
        flush()
        while n:
            k = min(n, 128)
            out.extend((k - 1, row[m.start()]))
            n -= k
    flush()
    return bytes(out)


def pwg_raster(img: Image.Image | list[Image.Image], pages: int = 1) -> bytes:
    if isinstance(img, list):
        return b"RaS2" + b"".join(_pwg_page(i, len(img)) for i in img)
    return b"RaS2" + _pwg_page(img, pages) * pages


def _pwg_page(img: Image.Image, total: int) -> bytes:
    """One page: its 1796-byte header, then the rows run-length coded."""
    w, h = img.size
    hdr = bytearray(1796)
    hdr[0:9] = b"PwgRaster"
    struct.pack_into(">II", hdr, 276, DPI, DPI)                       # HWResolution
    struct.pack_into(">I", hdr, 340, 1)                               # NumCopies
    struct.pack_into(">II", hdr, 352, round(w * 72 / DPI), round(h * 72 / DPI))  # PageSize, pt
    struct.pack_into(">II", hdr, 372, w, h)                           # Width, Height
    struct.pack_into(">IIIII", hdr, 384, 8, 8, w, 0, 18)              # bits/color, bits/pixel,
    #                                                                   bytes/line, chunky, sgray
    struct.pack_into(">I", hdr, 420, 1)                               # NumColors
    struct.pack_into(">IiiIIIIII", hdr, 452, total, 1, 1, 0, 0, w, h,  # TotalPageCount, transforms,
                     0x00FFFFFF, 5)                                    # ImageBox, white, quality high
    raw = img.convert("L").tobytes()
    rows = [raw[i:i + w] for i in range(0, len(raw), w)]
    body, cache, i = bytearray(), {}, 0
    while i < h:
        n = 1
        while i + n < h and n < 256 and rows[i + n] == rows[i]:
            n += 1
        if rows[i] not in cache:
            cache[rows[i]] = _pwg_row(rows[i])
        body.append(n - 1)
        body += cache[rows[i]]
        i += n
    return bytes(hdr) + bytes(body)


# ---------------------------------------------------------------------------
# Orders
# ---------------------------------------------------------------------------

def demo_order() -> dict:
    order = json.loads(DEMO_ORDERS.read_text(encoding="utf-8"))["orders"][0]
    return dict(order, label="TEST")


def fetch_orders(auth: tuple[str, str], label: str | None, printed: list[str]) -> list[dict]:
    """Unshipped orders not printed yet, oldest first; or the one order with that label."""
    found = []
    pools = [unshipped_order_ids(auth)] + ([unshipped_order_ids(auth, every=True)] if label else [])
    seen: set[str] = set()
    for ids in pools:
        for oid in ids:
            if oid in seen or (not label and oid in printed):
                continue
            seen.add(oid)
            status, body = request("GET", f"{API}/seller/orders/{oid}", auth)
            if status == 404 or "order" not in body:
                continue
            order = body["order"]
            if label and order.get("label") != label:
                continue
            found.append(order)
            if label:
                return found
    if label:
        die(f"no order labelled {label!r}")
    return sorted(found, key=lambda o: o.get("created_at", ""))


def ask(prompt: str) -> str:
    try:
        # A piped answer from PowerShell can start with a BOM.
        return input(prompt).lstrip("\ufeff").strip().lower()
    except EOFError:
        return "q"


def run_piece(cfg: dict, config_path: Path, piece: Piece,
              prompt: bool = True) -> tuple[str, Piece]:
    """Prompt, print, wait. Returns ('done' | 'skip' | 'quit', the piece printed).

    prompt=False: the caller asked already (mp_thanks.py); print at once.
    """
    while True:
        if prompt:
            answer = ask(f"  Load {piece.prompt}.\n  Enter = print, s = skip, q = quit: ")
            if answer in ("q", "quit"):
                return "quit", piece
            if answer in ("s", "skip"):
                return "skip", piece
        prompt = True
        try:
            send_job(cfg, config_path, piece, JOB_TIMEOUT * len(piece.pages))
            print(f"    printed {piece.kind}" + (f" ({len(piece.pages)} sheets)"
                                                  if len(piece.pages) > 1 else ""))
            return "done", piece
        except PrintError as exc:
            print(f"    {exc}", file=sys.stderr)
            if ask("  r = retry, s = skip, q = quit: ") in ("q", "quit"):
                return "quit", piece


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--order", metavar="LABEL", help="(re)print this one order")
    ap.add_argument("--only", choices=PIECES, help="print just this piece per order")
    ap.add_argument("--test", action="store_true",
                    help="use the demo order (tests/fixtures/orders-demo.json); state untouched")
    ap.add_argument("--dry-run", action="store_true", help="write the PDFs; print nothing")
    ap.add_argument("--config", type=Path, default=CONFIG_FILE)
    ap.add_argument("--env-file", default=str(DEFAULT_ENV_FILE))
    ap.add_argument("--state", type=Path, default=STATE_FILE)
    ap.add_argument("--out-dir", type=Path, default=OUT_DIR, help="where the PDFs go")
    ap.add_argument("--slips-dir", type=Path, default=None,
                    help="where the packing slips are saved (default printing/packing_slips)")
    ap.add_argument("--no-ledger", action="store_true",
                    help="skip ledger/import_sales.ps1 after printing")
    ap.add_argument("--pull-file", type=Path, default=os.environ.get("MP_PULL_FILE") or None,
                    help="a local copy of the last pull (default: read it from CT 102 over ssh)")
    ap.add_argument("--any-order", action="store_true",
                    help="print every slip in the folder, pulled or not")
    ap.add_argument("--tcg-pull-file", type=Path, default=os.environ.get("MP_TCG_PULL_FILE") or None,
                    help="a local copy of the last pull in #tcgplayer (default: from CT 102)")
    ap.add_argument("--platform", choices=PLATFORMS,
                    help="whose orders these are (default: ask)")
    ap.add_argument("--tcg-orders", type=Path, default=TCG_LEDGER_FILE,
                    help="where TCGplayer orders are kept for the ledger "
                         "(default out/tcg-orders.json)")
    args = ap.parse_args()
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")

    if args.test:
        args.platform = "manapool"      # the demo order is a Mana Pool order
    elif not args.platform:
        args.platform = ask_platform()
        if not args.platform:
            return 1
    if args.platform == "tcgplayer":
        if args.order:
            die("--order is for Mana Pool orders only")
        args.slips_dir = args.slips_dir or SLIPS_DIR
        rc = print_tcgplayer(args)
        if args.dry_run or args.no_ledger or not args.tcg_orders.is_file():
            return rc
        print()
        return import_sales(args.env_file, apply=True, from_json=args.tcg_orders) or rc
    args.slips_dir = args.slips_dir or SLIPS_DIR

    rc = print_orders(args)
    if args.dry_run or args.test or args.no_ledger:
        return rc
    print()
    return import_sales(args.env_file, apply=True) or rc


def ask_platform() -> str | None:
    """Mana Pool or TCGplayer, asked at the start of a run. None: quit."""
    while True:
        answer = ask("Orders for which platform? 1 = Mana Pool, 2 = TCGplayer, q = quit: ")
        if answer in ("1", "m", "mp", "manapool", "mana pool"):
            return "manapool"
        if answer in ("2", "t", "tcg", "tcgplayer"):
            return "tcgplayer"
        if answer in ("q", "quit"):
            return None


def start_run(args: argparse.Namespace) -> tuple[dict, dict]:
    """Config and state, the terminal check, and the printer found."""
    cfg = load_config(args.config)
    state = load_state(args.state)
    if not args.dry_run and not sys.stdin.isatty() and not os.environ.get("MP_PRINT_ASSUME_TTY"):
        die("printing needs a terminal: you load the stock between pieces. "
            "Use --dry-run for the PDFs alone.")
    if not args.dry_run:
        find_printer(cfg, args.config)
    return cfg, state


def print_orders(args: argparse.Namespace) -> int:
    cfg, state = start_run(args)

    if not args.test and not args.order:
        return print_inventory(args, cfg, state)
    if args.test:
        orders = [demo_order()]
    else:
        orders = fetch_orders(load_auth(args.env_file), args.order, state["printed"])
    if not orders:
        print("nothing to print: every unshipped order is printed")
        return 0

    kinds = [k for k in PIECES if args.only in (None, k)]
    if "envelope" in kinds and not all(map(ships_tracked, orders)):
        check_return_address(cfg)
    joints: dict[Path, list[str]] = {}
    try:
        return print_kinds(args, cfg, state, orders, kinds, joints)
    finally:
        # Split a joint slip only once every order printed from it is marked
        for joint, ids in joints.items():
            if not args.dry_run and not args.test and all(i in state["printed"] for i in ids):
                file_slip(joint, args.slips_dir)


def fetch_by_label(auth: tuple[str, str], labels: list[str]) -> dict[str, dict]:
    found: dict[str, dict] = {}
    seen: set[str] = set()
    for every in (False, True):
        for oid in unshipped_order_ids(auth, every=every):
            if set(labels) <= found.keys():
                return found
            if oid in seen:
                continue
            seen.add(oid)
            status, body = request("GET", f"{API}/seller/orders/{oid}", auth)
            if status != 404 and "order" in body and body["order"].get("label") in labels:
                found[body["order"]["label"]] = body["order"]
    return found


def last_pull(path: Path | None, channel: str = "#manapool", cmd: list[str] = PULL_SSH) -> dict:
    """The last `pull` in channel: {orders: [{n, id, label, buyer}], ...}."""
    if path:
        try:
            return json.loads(Path(path).read_text(encoding="utf-8"))
        except FileNotFoundError:
            die(f"no pull yet ({path}): type pull in {channel} first")
    try:
        print("reading the last pull from CT 102...", flush=True)
        run = subprocess.run(cmd, stdin=subprocess.DEVNULL, capture_output=True,
                             text=True, encoding="utf-8", timeout=40)
    except (OSError, subprocess.TimeoutExpired) as exc:
        die(f"could not read the last pull from CT 102: {exc}. "
            "--any-order prints every slip without it")
    if run.returncode:
        if "No such file" in run.stderr:
            die(f"no pull yet: type pull in {channel} first, then print")
        die(f"could not read the last pull from CT 102: {run.stderr.strip()[:300]}. "
            "--any-order prints every slip without it")
    return json.loads(run.stdout)


def print_inventory(args: argparse.Namespace, cfg: dict, state: dict) -> int:
    files: list[Path] = []
    for path in slip_files(args.slips_dir):
        on = slip_orders(path)
        if not on:
            print(f"  {path.name}: no \"Mana Pool Order #\" header, left alone")
        elif len(on) > 1 and not args.dry_run:
            files += split_slip(path, args.slips_dir) or [path]
        else:
            files.append(path)
    if not files:
        print(f"nothing to print: no packing slips in {args.slips_dir}")
        return 0
    on_file = {p: slip_orders(p) for p in files}
    # Each order's #N: the #N the last pull gave it, as `sort` shows it in
    # Slack. Slips and envelopes go highest #N first, #1 last, and every slip is renamed
    # NN_<name>. A slip of an order the pull did not list waits for the next
    # pull. --any-order. Every unshipped order numbered oldest first, and an
    # order no longer unshipped has no #N and goes last, by date.
    auth = load_auth(args.env_file)
    print("looking up the unshipped orders on Mana Pool...", flush=True)
    numbered = order_numbers(auth)
    if args.any_order:
        num = {o.get("label"): n for n, o in numbered}
    else:
        pulled = last_pull(args.pull_file).get("orders") or []
        num = {o["label"]: o["n"] for o in pulled}
        later = [p for p in files if any(o["label"] not in num for o in on_file[p])]
        for path in later:
            labels = ", ".join(f"#{o['label']}" for o in on_file[path] if o["label"] not in num)
            print(f"  {path.name}: order {labels} is not on the last pull, left for the next pull")
        files = [p for p in files if p not in later]
        slipped = {o["label"] for p in files for o in on_file[p]}
        open_labels = {o.get("label") for _, o in numbered}
        for o in pulled:
            if o["label"] not in slipped and o["label"] in open_labels and o["id"] not in state["printed"]:
                print(f"  #{o['n']} Order #{o['label']} ({o['buyer']}) is on the last pull "
                      "but has no packing slip in the folder")
        if not files:
            print("nothing to print: no packing slip of an order on the last pull")
            return 0
    width = max(2, len(str(max(num.values(), default=1))))
    # Highest #N first, #1 last, slips and envelopes alike: #1 ends up on top
    # of each stack. A slip with no #N (--any-order, shipped) goes first.
    files.sort(key=lambda p: (-min(num.get(o["label"], 10**9) for o in on_file[p]),
                              min(o["date"] or date.max for o in on_file[p])))
    if not args.dry_run:
        renamed = []
        for path in files:
            ns = [num[o["label"]] for o in on_file[path] if o["label"] in num]
            new = number_slip(path, min(ns) if ns else None, width)
            on_file[new] = on_file.pop(path)
            renamed.append(new)
        files = renamed
    labels = list(dict.fromkeys(o["label"] for p in files for o in on_file[p]))
    found = {o["label"]: o for _, o in numbered if o.get("label") in labels}
    if set(labels) - found.keys():
        found.update(fetch_by_label(auth, [l for l in labels if l not in found]))
    print(f"{len(labels)} order{'s' * (len(labels) != 1)} on "
          f"{', '.join(p.name for p in files)}:")
    for label in labels:
        if label in found:
            tracked = ships_tracked(found[label])
            announce(found[label], "slip only" if tracked else "slip and envelope", num.get(label))
            if tracked:
                print(f"    {NO_ENVELOPE}")
        else:
            print(f"Order #{label}: not found on Mana Pool, so no envelope")
    for order in found.values():
        if order["id"] in state["printed"]:
            print(f"  note: order #{order['label']} was printed before; printing it again")

    kinds = [k for k in PIECES if args.only in (None, k)]
    if "envelope" in kinds and not all(map(ships_tracked, found.values())):
        check_return_address(cfg)
    if "label" in kinds:
        files = print_slips(args, cfg, files)
        if files is None:
            print("stopped; the slips stay in the folder and nothing is marked printed")
            return 1
    rc = print_envelopes(args, cfg, state, files, on_file, found, kinds)
    if rc or args.dry_run:
        return rc
    if "envelope" not in kinds:
        # The slips are the list of what to print: filed now, the envelopes
        # would have nothing left to come from.
        print("slips printed and left in the folder: py mp_print.py --only envelope "
              "prints the envelopes and files them")
    return 0


def send_tcg_orders(args: argparse.Namespace) -> bool:
    run = subprocess.run([sys.executable, str(REPO / "mp_tcg.py"),
                          "--slips-dir", str(args.slips_dir), "--state", str(args.state)],
                         stdin=subprocess.DEVNULL)
    if run.returncode:
        print("  the open orders were not sent to the bot, so pull in #tcgplayer may be out of date",
              file=sys.stderr)
    return run.returncode == 0


def print_tcgplayer(args: argparse.Namespace) -> int:
    global TCG_ORDERS
    cfg, state = start_run(args)
    orders = TCG_ORDERS = read_tcg_orders(args.slips_dir)
    files: list[Path] = []
    for path in slip_files(args.slips_dir):
        on = slip_orders(path)
        if not on:
            print(f"  {path.name}: no order from the shipping export on its first page, left alone")
        elif len(on) > 1 and not args.dry_run:
            files += split_slip(path, args.slips_dir) or [path]
        else:
            files.append(path)
    on_file = {p: slip_orders(p) for p in files}
    labels = sorted({o["label"] for p in files for o in on_file[p]},
                    key=lambda l: (orders[l]["created_at"], l))
    for number, order in orders.items():
        if number not in labels and order["id"] not in state["printed"]:
            print(f"  Order #{number} ({order['shipping_address']['name']}) is on the "
                  "shipping export but has no packing slip in the folder")
    if not files:
        print(f"nothing to print: no TCGplayer packing slips in {args.slips_dir}")
        return 0
    if args.any_order:
        num = {l: n for n, l in enumerate(labels, start=1)}
    else:
        sent = not args.dry_run and not args.tcg_pull_file and send_tcg_orders(args)
        while True:
            pulled = last_pull(args.tcg_pull_file, "#tcgplayer", TCG_PULL_SSH).get("orders") or []
            num = {o["label"]: o["n"] for o in pulled}
            later = [p for p in files if any(o["label"] not in num for o in on_file[p])]
            if not later or not sent:
                break
            waiting = ", ".join(sorted({f"#{o['label']}" for p in later for o in on_file[p]
                                        if o["label"] not in num}))
            answer = ask(f"  Not on the last pull: order {waiting}.\n  Type pull in #tcgplayer, then "
                         "Enter = check again, s = leave for the next pull, q = quit: ")
            if answer in ("q", "quit"):
                print("stopped; the slips stay in the folder and nothing is marked printed")
                return 1
            if answer in ("s", "skip"):
                break
        for path in later:
            waiting = ", ".join(f"#{o['label']}" for o in on_file[path] if o["label"] not in num)
            print(f"  {path.name}: order {waiting} is not on the last pull, left for the next pull "
                  "in #tcgplayer")
        files = [p for p in files if p not in later]
        if not files:
            print("nothing to print: no packing slip of an order on the last pull")
            return 0
        labels = sorted({o["label"] for p in files for o in on_file[p]}, key=lambda l: num[l])
    width = max(2, len(str(max(num.values(), default=1))))
    files.sort(key=lambda p: -min(num[o["label"]] for o in on_file[p]))
    if not args.dry_run:
        renamed = []
        for path in files:
            new = number_slip(path, min(num[o["label"]] for o in on_file[path]), width)
            on_file[new] = on_file.pop(path)
            renamed.append(new)
        files = renamed

    if not args.dry_run:
        booked = []
        for path in files:
            for o in on_file[path]:
                items = tcg_slip_items(path, o["pages"])
                if not items:
                    print(f"  Order #{o['label']}: no card lines read off {path.name}, "
                          "so it is not booked in the ledger")
                    continue
                order, sold = orders[o["label"]], sum(i["price_cents"] * i["quantity"] for i in items)
                if order["value"] is not None and abs(sold - round(order["value"] * 100)) > 1:
                    print(f"  Order #{o['label']}: the slip's cards come to ${sold / 100:.2f}, the "
                          f"export says ${order['value']:.2f}; check its Sales rows")
                booked.append(tcg_ledger_order(order, items))
        if booked:
            save_tcg_ledger(booked, args.tcg_orders)

    tracked = {l for l in labels if ships_tracked(orders[l])}
    print(f"{len(labels)} TCGplayer order{'s' * (len(labels) != 1)} on "
          f"{', '.join(p.name for p in files)}:")
    for label in labels:
        order = orders[label]
        announce(order, "slip only" if label in tracked else "slip and envelope", num[label])
        if label in tracked:
            why = (f"${order['value']:.2f}, over ${TCG_TRACKED_OVER}"
                   if (order["value"] or 0) > TCG_TRACKED_OVER else "expedited shipping")
            print(f"    {why}: {NO_ENVELOPE}")
        if order["id"] in state["printed"]:
            print(f"  note: order #{label} was printed before; printing it again")
    if any(orders[l]["value"] is None for l in labels):
        print("  note: the shipping export has no product value column, so no order is "
              f"checked for the over-${TCG_TRACKED_OVER} tracking rule")

    kinds = [k for k in PIECES if args.only in (None, k)]
    if "envelope" in kinds and set(labels) - tracked:
        check_return_address(cfg)
    if "label" in kinds:
        files = print_slips(args, cfg, files)
        if files is None:
            print("stopped; the slips stay in the folder and nothing is marked printed")
            return 1
    if "envelope" not in kinds:
        if not args.dry_run:
            print("slips printed and left in the folder: py mp_print.py --platform tcgplayer "
                  "--only envelope prints the envelopes and files them")
        return 0
    printed = [orders[o["label"]] for p in files for o in on_file[p]]
    envelopes = [o for o in printed if o["label"] not in tracked]
    done = {o["id"] for o in printed if o["label"] in tracked}
    if envelopes:
        print("\nEnvelopes")
        got = run_envelopes(args, cfg, envelopes)
        if got is None:
            print("stopped; the slips stay in the folder and are not marked printed")
            return 1
        done |= set(got)
    if args.dry_run:
        return 0
    for order in printed:
        if order["id"] in done:
            mark_printed(args, state, order, {})
    for path in files:
        if all(orders[o["label"]]["id"] in done for o in on_file[path]):
            file_slip(path, args.slips_dir)
    for sheet in {o["csv"] for o in orders.values()}:
        if all(o["id"] in state["printed"] for o in orders.values() if o["csv"] == sheet):
            past = args.slips_dir / PAST_DIR
            past.mkdir(parents=True, exist_ok=True)
            try:
                sheet.rename(free_path(past / sheet.name))
                print(f"  moved {sheet.name} to {PAST_DIR}")
            except OSError as exc:      # open in Excel, say
                print(f"  could not move {sheet.name} to {PAST_DIR}: {exc}", file=sys.stderr)
    return 0 if all(o["id"] in done for o in printed) else 1


def print_slips(args: argparse.Namespace, cfg: dict, files: list[Path]) -> list[Path] | None:
    """Every packing slip, each its own job, back to back: one prompt to load
    the labels, then each job is sent once the one before is finished and
    SLIP_GAP seconds have passed. Returns the slips printed (a skipped one is
    left out), or None on quit."""
    pieces = []
    print("\nPacking slips")
    for path in files:
        pages = [p.image for p in label_pieces(cfg, {"label": path.stem}, path)]
        piece = Piece("label", pages, tuple(sorted(cfg["label_size_in"])), "stationery",
                      LOAD["label"], f"{file_stem({'label': path.stem})}-1-label")
        print(f"  wrote {save_pdf(piece, args.out_dir)}")
        pieces.append((path, piece))
    if args.dry_run:
        return files
    total = sum(len(piece.pages) for _, piece in pieces)
    answer = ask(f"  Load {LOAD['label']}: {total} label{'s' * (total != 1)} stacked, "
                 f"{len(pieces)} packing slip{'s' * (len(pieces) != 1)}, one job each.\n"
                 "  Enter = print them all, q = quit: ")
    if answer in ("q", "quit"):
        return None
    printed: list[Path] = []
    for n, (path, piece) in enumerate(pieces, start=1):
        if n > 1:
            time.sleep(SLIP_GAP)
        pages = len(piece.pages)
        print(f"  slip {n} of {len(pieces)}: {path.name}" + (f" ({pages} labels)" if pages > 1 else ""),
              flush=True)
        while True:
            try:
                send_job(cfg, args.config, piece, JOB_TIMEOUT * pages)
                print("    printed")
                printed.append(path)
                break
            except PrintError as exc:
                print(f"    {exc}", file=sys.stderr)
                answer = ask("  r = retry, s = skip this slip, q = quit: ")
                if answer in ("q", "quit"):
                    return None
                if answer in ("s", "skip"):
                    print(f"    skipped; {path.name} stays in the folder")
                    break
    return printed


def print_envelopes(args: argparse.Namespace, cfg: dict, state: dict, files: list[Path],
                    on_file: dict[Path, list[dict]], found: dict[str, dict],
                    kinds: list[str]) -> int:
    """The envelope of every untracked order on the slips in files, all in one
    job (run_envelopes); then the orders whose envelope printed, and the
    tracked ones, which get none, are marked printed, and a slip whose orders
    are all marked is filed."""
    orders = [found[o["label"]] for p in files for o in on_file[p] if o["label"] in found]
    if "envelope" not in kinds or not orders:
        return 0
    done = {o["id"] for o in orders if ships_tracked(o)}
    envelopes = [o for o in orders if not ships_tracked(o)]
    if envelopes:
        print("\nEnvelopes")
    got = run_envelopes(args, cfg, envelopes) if envelopes else []
    if got is None:
        print("stopped; the slips stay in the folder and are not marked printed"
              + (": py mp_print.py --only envelope prints just the envelopes"
                 if "label" in kinds else ""))
        return 1
    done |= set(got)
    if args.dry_run:
        return 0
    for order in orders:
        if order["id"] in done:
            mark_printed(args, state, order, {})
    for path in files:
        if all(found.get(o["label"], {}).get("id") in done for o in on_file[path]):
            file_slip(path, args.slips_dir)
    return 0 if all(o["id"] in done for o in orders) else 1


def print_kinds(args: argparse.Namespace, cfg: dict, state: dict, orders: list[dict],
                kinds: list[str], joints: dict[Path, list[str]]) -> int:
    # One kind at a time across every order, so each stock is loaded for a
    # run of pieces. An order is marked printed when its last kind is through.
    # The envelopes are one job after one prompt.
    slips: dict[str, Path] = {}        # order id -> slip whose label printed
    joint_ok: dict[Path, bool] = {}    # joint slip -> its one job printed
    for kind in kinds:
        last = kind == kinds[-1]
        if kind == "envelope":
            print()
            letters = [o for o in orders if not ships_tracked(o)]
            for order in orders:
                if order in letters:
                    announce(order, kind)
                else:
                    print(f"Order #{order.get('label', '?')}: {NO_ENVELOPE}")
            done = run_envelopes(args, cfg, letters) if letters else []
            if done is None:
                print("stopped; orders not through every piece are not marked printed")
                return 1
            if args.dry_run:
                continue
            if last:
                # A tracked order is through once its slip is.
                slipped = set(slips).union(*joints.values())
                for order in orders:
                    if order["id"] in done or (ships_tracked(order) and order["id"] in slipped):
                        mark_printed(args, state, order, slips)
            continue
        for order in orders:
            print()
            announce(order, kind)
            slip = find_slip(order, args.slips_dir)
            if not slip and args.dry_run:
                print(f"  no packing slip yet: save it as "
                      f"{args.slips_dir / slip_name(order)}.pdf")
            elif not slip:
                slip = wait_for_slip(order, args.slips_dir)
            if slip == "quit":
                print("stopped; orders not through every piece are not marked printed")
                return 1
            joint = isinstance(slip, Path) and is_joint(slip)
            if joint and slip in joint_ok:
                print(f"  on the joint slip {slip.name}, "
                      f"{'printed' if joint_ok[slip] else 'skipped'} above")
                if joint_ok[slip]:
                    joints[slip].append(order["id"])
                pieces = []
            else:
                pieces = label_pieces(cfg, order, slip) if isinstance(slip, Path) else []
            if pieces:
                print(f"  packing slip: {slip.name}")
            if pieces and joint:
                labels = ", ".join(f"#{o['label']}" for o in slip_orders(slip))
                pieces = [Piece("label", [p.image for p in pieces], pieces[0].media_in,
                                "stationery",
                                f"{LOAD['label']}: {len(pieces)} labels stacked "
                                f"(joint slip, orders {labels})",
                                f"{file_stem({'label': slip.stem})}-1-label")]
                joint_ok[slip] = False
            for piece in pieces:
                print(f"  wrote {save_pdf(piece, args.out_dir)}")
                if args.dry_run:
                    continue
                outcome, piece = run_piece(cfg, args.config, piece)
                if outcome == "quit":
                    print("stopped; orders not through every piece are not marked printed")
                    return 1
                if outcome == "done" and joint:
                    joint_ok[slip] = True
                    joints[slip] = [order["id"]]
                elif outcome == "done":
                    slips[order["id"]] = slip
            if last:
                mark_printed(args, state, order, slips)
    return 0


def announce(order: dict, kind: str, n: int | None = None) -> None:
    cards = sum(int(i.get("quantity") or 0) for i in order.get("items") or [])
    name = (order.get("shipping_address") or {}).get("name", "?")
    print(f"{f'#{n} ' if n else ''}Order #{order.get('label', '?')} {kind}: "
          f"{cards} card{'s' * (cards != 1)} for {name}")


def mark_printed(args: argparse.Namespace, state: dict, order: dict,
                 slips: dict[str, Path]) -> None:
    if args.dry_run or args.test:
        return
    if order["id"] not in state["printed"]:
        state["printed"].append(order["id"])
        save_state(args.state, state)
    if order["id"] in slips:
        file_slip(slips[order["id"]], args.slips_dir)


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except KeyboardInterrupt:
        raise SystemExit(130)
