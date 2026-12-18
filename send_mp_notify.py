#!/usr/bin/env python3
from __future__ import annotations

import argparse
import email
import email.policy
import html
import imaplib
import json
import os
import re
import subprocess
import sys
import urllib.error
import urllib.parse
import urllib.request
from datetime import date, datetime, timedelta
from pathlib import Path

from mp_intake import (API, BATCH_DIR, DEFAULT_MAP_FILE, SAFE_LABEL, aggregate,
                       assign_external_ids, die, key_of, load_auth, load_batch_map,
                       map_key, map_row, read_rows, request, save_batch_map, scrub)

REPO = Path(__file__).resolve().parent
DEFAULT_ENV_FILE = REPO / ".manapool.env"
STATE_FILE = REPO / "out" / "notify-seen.json"
SOLD_FILE = REPO / "out" / "sold-orders.json"
# The orders the last `pull` in #manapool listed (mp_slackbot.py writes it on
# CT 102): `sort` and mp_print.py take only these, so a later order waits for
# the next pull.
PULL_FILE = REPO / "out" / "pull-snapshot.json"
IMPORTER = REPO / "ledger" / "import_sales.ps1"
SEEN_KEEP = 1000
PLATFORM = "Mana Pool"
ALERT_WEBHOOK = "MAGIC_ORDERS_WEBHOOK_URL"
TCG_PLATFORM = "TCGplayer"
GMAIL_USER = "GMAIL_USER"
GMAIL_PASSWORD = "GMAIL_APP_PASSWORD"
GMAIL_HOST = "imap.gmail.com"
TCG_LOOKBACK_DAYS = 3
TCG_TRACKED_OVER = 49.99

SLACK_RE = re.compile(r"https://hooks\.slack\.com/\S+")

# batches/batch-map.json, loaded in main(). One listing holds ONE batch tag, but
# a card scanned into several batches has copies in several boxes; the map
# says which, so the pull list can send you to the right ones.
BATCH_MAP: dict = {}

# {map key: {"B001": "B001-0023", "B008": "B008-0028"}}, loaded in main(): the
# tag each batch gave a listing, i.e. the card's place in that box (for a
# SortSwift batch, its slot from the batch CSV's Box position: 0001 is the
# first card in the box; B282-0007/0012 when the box holds copies in two slots). The listing
# itself carries only one of them, so a card in two boxes needs this for the
# second.
TAGS: dict[str, dict[str, str]] = {}

# {map key: {"B052": [71, 72], ...}}, filled by load_tags(): each copy's slot in
# each box, one entry per copy, lowest first (from the batch CSV's Box
# position; a row of 4 copies with one position shares it). 0 = unknown.
SLOTS: dict[str, dict[str, list[int]]] = {}


def load_tags(batch_dir: Path, min_price_cents: int = 15,
              slot_map: dict | None = None) -> dict[str, dict[str, str]]:
    args = argparse.Namespace(markup=1.0, round_to=0, min_price_cents=min_price_cents,
                              price_only=False)
    tags: dict[str, dict[str, str]] = {}
    for path in sorted(batch_dir.glob("B*.csv")):
        if not SAFE_LABEL.fullmatch(path.stem):
            continue
        try:
            rows = read_rows(path)
        except SystemExit:
            # not a batch CSV (a SortSwift export not yet run through
            # mp_getting_prices.py): skip it, so every other batch still tags
            print(f"{path.name}: not a batch CSV, its listings are untagged", file=sys.stderr)
            continue
        mapped = [rec for rec, _ in (map_row(r, args) for r in rows) if rec]
        records, _ = aggregate(mapped, False)
        assign_external_ids(records, None, path.stem)
        for rec in records:
            tag = rec["external_id"]
            slots = sorted(set(rec.get("positions") or []))
            if len(slots) > 1:
                # copies in several slots of one box: name them all, B282-0007/0012
                tag = f"{path.stem}-" + "/".join(f"{n:04d}" for n in slots)
            key = map_key(key_of(rec["item"]))
            tags.setdefault(key, {})[path.stem] = tag
            if slot_map is not None:
                qty = int(rec["item"].get("quantity") or 0)
                held = sorted(rec.get("positions") or [])[:qty]
                held += [held[-1] if held else 0] * (qty - len(held))
                slot_map.setdefault(key, {})[path.stem] = held
    return tags


def item_key(item: dict) -> str | None:
    single = (item.get("product") or {}).get("single") or {}
    if not single:
        return None
    return map_key((single.get("scryfall_id", ""), single.get("language_id", ""),
                    single.get("finish_id", ""), single.get("condition_id", "")))


def boxes(item: dict) -> dict[str, int]:
    """{"B001": 1, "B004": 2} copies still on the shelf, from the batch map; else {}.

    An entry's "sold" counts copies already pulled from a box. They stay in
    "batches", which is what mp_intake.py --apply diffs against, so a re-run
    never relists them.
    """
    entry = BATCH_MAP.get(item_key(item) or "") or {}
    sold = entry.get("sold", {})
    left = {b: int(n) - int(sold.get(b, 0)) for b, n in entry.get("batches", {}).items()}
    return {b: n for b, n in left.items() if n > 0}


def pick(item: dict) -> dict[str, int]:
    """Which boxes to pull this line's copies from: lowest batch number first."""
    want = int(item.get("quantity") or 0)
    picked: dict[str, int] = {}
    for b, n in sorted(boxes(item).items()):
        if want <= 0:
            break
        picked[b] = min(n, want)
        want -= picked[b]
    return picked


def book_sold(item: dict) -> int:
    """Add this line's picked copies to the map's "sold". Returns copies not found."""
    picked = pick(item)
    if picked:
        sold = BATCH_MAP[item_key(item)].setdefault("sold", {})
        for b, n in picked.items():
            sold[b] = int(sold.get(b, 0)) + n
        BATCH_MAP[item_key(item)]["sold"] = dict(sorted(sold.items()))
    return int(item.get("quantity") or 0) - sum(picked.values())


def book_order(order: dict) -> None:
    for item in order.get("items") or []:
        short = book_sold(item)
        if short:
            name = ((item.get("product") or {}).get("single") or {}).get("name", "?")
            print(f"  order #{order.get('label', '?')}: {short}× {name} not on the shelf "
                  "per the batch map; not booked", file=sys.stderr)


def redact(text: object) -> str:
    return SLACK_RE.sub("https://hooks.slack.com/[REDACTED]", scrub(text))


def env_optional(env_file: str | None, name: str) -> str:
    """name from the environment, else from the env file, else ""."""
    value = os.environ.get(name, "")
    if not value and env_file and Path(env_file).is_file():
        for line in Path(env_file).read_text(encoding="utf-8").splitlines():
            k, sep, v = line.strip().partition("=")
            if sep and k.strip() == name:
                value = v.strip().strip('"').strip("'")
    return value


def env_value(env_file: str | None, name: str) -> str:
    value = env_optional(env_file, name)
    if not value:
        die(f"no {name}. Set it in the environment or in {env_file or DEFAULT_ENV_FILE}.")
    return value


# ---------------------------------------------------------------------------
# Orders
# ---------------------------------------------------------------------------

def unshipped_order_ids(auth: tuple[str, str], every: bool = False) -> list[str]:
    ids: list[str] = []
    cursor = None
    while True:
        query = {"limit": 100} if every else {"needs_shipping": "true", "limit": 100}
        if cursor:
            query["cursor"] = cursor
        _, body = request("GET", f"{API}/seller/orders?{urllib.parse.urlencode(query)}", auth)
        ids += [o["id"] for o in body.get("orders", [])]
        cursor = (body.get("pagination") or {}).get("next_cursor")
        if not cursor:
            return ids


def esc(text: object) -> str:
    """Slack mrkdwn treats &, < and > as control characters."""
    return str(text).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def money(cents: float) -> str:
    return f"${cents / 100:,.2f}"


def address_lines(addr: dict) -> list[str]:
    """The envelope address, one line per entry, for the printed addresses."""
    lines = [addr.get("name"), addr.get("line1"), addr.get("line2"), addr.get("line3"),
             f"{addr.get('city', '')}, {addr.get('state', '')} {addr.get('postal_code', '')}"]
    if addr.get("country") and addr["country"] != "US":
        lines.append({"CA": "CANADA"}.get(addr["country"], addr["country"]))
    return [l for l in lines if l]


def card_count(order: dict) -> int:
    return sum(int(i.get("quantity") or 0) for i in order.get("items") or [])


def alert_text(platform: str, tracked: bool, cards: int | None, total_cents: float | None) -> str:
    """<!channel> :package: *New order* — Mana Pool · 3 cards · $18.90. A card
    count or total that is not known is left out."""
    icon = ":package:" if tracked else ":envelope:"
    parts = [esc(platform)]
    if cards is not None:
        parts.append(f"{cards} card{'s' * (cards != 1)}")
    if total_cents is not None:
        parts.append(money(total_cents))
    # <!channel> pushes to every member, whatever their channel notify level.
    return f"<!channel> {icon} *New order* — " + " · ".join(parts)


def build_alert(order: dict, platform: str = PLATFORM) -> str:
    """The #magic-orders alert: platform, card count, order total. Nothing else:
    the cards come from `pull` in #manapoo. The emoji is the mailer: :envelope: 
    for a letter (shipping_method first_class, untracked), :package: for anything 
    tracked (bubble or box), the same split ledger/import_sales.ps1 uses for ship_type."""
    pay = order.get("payment") or {}
    total = pay.get("total_cents", order.get("total_cents", 0))
    return alert_text(platform, order.get("shipping_method") != "first_class",
                      card_count(order), total)


# ---------------------------------------------------------------------------
# TCGplayer: new-order emails in Gmail
# ---------------------------------------------------------------------------

TCG_NUMBER_RE = re.compile(r"\b([0-9A-F]{8}-[0-9A-F]{6}-[0-9A-F]{5})\b", re.I)
# TCGplayer's new-order email (seen 2026-12-06):
#   subject  Your TCGplayer.com items of Trespasser's Curse have sold!
#   body     Order: 5B3F1DF3-77AD12-810E2 / Order Total: $1.61 / ORDER DETAILS /
#            1 / Trespasser's Curse/Near Mint   (quantity on its own line)
# The subject carries a card name, so it is trusted as is: a card called
# Cancel or Return to Dust must not trip TCG_NOT_NEW_RE.
TCG_SOLD_RE = re.compile(r"(?i)\bitems? of .+ ha(?:ve|s) sold")
TCG_LINE_QTY_RE = re.compile(r"(?im)^\s*(\d{1,4})\s*\n\s*[^\n]+/\s*(?:near mint|lightly played|"
                             r"moderately played|heavily played|damaged|unopened)")
TCG_NEW_RE = re.compile(r"(?i)new order|you (?:have )?(?:made a )?sale|you sold|order (?:notification|confirmation)|has been (?:placed|purchased)")
TCG_NOT_NEW_RE = re.compile(r"(?i)cancel|refund|shipped|deliver|message|payment|payout|review|feedback|dispute|return")
TCG_QTY_RE = re.compile(r"(?i)\b(?:qty|quantity)\b\s*[:#]?\s*(\d{1,4})\b")
TCG_TOTAL_RE = re.compile(r"(?i)(?<![a-z])(sub\s*-?\s*total|total)\b[^$\n]{0,40}\$\s*([\d,]+\.\d{2})")


def mail_text(msg: email.message.EmailMessage) -> str:
    part = msg.get_body(preferencelist=("html", "plain"))
    if part is None:
        return ""
    try:
        text = part.get_content()
    except (LookupError, ValueError):
        text = part.get_payload(decode=True).decode("utf-8", "replace")
    if part.get_content_subtype() == "html":
        text = re.sub(r"(?is)<(style|script)\b.*?</\1>", " ", text)
        text = re.sub(r"(?i)<br\s*/?>|</(p|div|tr|li|h[1-6])>", "\n", text)
        text = html.unescape(re.sub(r"<[^>]+>", " ", text))
    return re.sub(r"[ \t\xa0]+", " ", text)


def parse_tcg_mail(subject: str, text: str) -> dict | None:
    """A TCGplayer new-order email -> {number, cards, total_cents, tracked};
    None if the email is not one. cards / total_cents are None when the
    email does not show them."""
    if not TCG_SOLD_RE.search(subject) and (
            not TCG_NEW_RE.search(subject) or TCG_NOT_NEW_RE.search(subject)):
        return None
    m = TCG_NUMBER_RE.search(subject) or TCG_NUMBER_RE.search(text)
    if not m:
        return None
    qty = [int(q) for q in TCG_LINE_QTY_RE.findall(text) or TCG_QTY_RE.findall(text)]
    totals = {}
    for kind, amount in TCG_TOTAL_RE.findall(text):
        # the last "Total" in the email is the order's; keep the first subtotal
        key = "sub" if kind.lower().startswith("sub") else "total"
        if key == "total" or key not in totals:
            totals[key] = float(amount.replace(",", ""))
    total = totals.get("total")
    products = totals.get("sub", total)
    expedited = bool(re.search(r"(?i)expedited|priority", text))
    return {"number": m.group(1).upper(),
            "cards": sum(qty) if qty else None,
            "total_cents": round(total * 100) if total is not None else None,
            "tracked": expedited or (products is not None and products > TCG_TRACKED_OVER)}


def tcg_mails(user: str, password: str, days: int = TCG_LOOKBACK_DAYS) -> list[tuple[str, str]]:
    """(subject, text) of every email from tcgplayer.com in the last `days`
    days, oldest first. Read-only: the mailbox is opened with EXAMINE and
    bodies fetched with BODY.PEEK, so nothing is marked read."""
    imap = imaplib.IMAP4_SSL(GMAIL_HOST, timeout=60)
    try:
        imap.login(user, password.replace(" ", ""))
        status, _ = imap.select('"[Gmail]/All Mail"', readonly=True)
        if status != "OK":
            imap.select("INBOX", readonly=True)
        _, data = imap.search(None, "X-GM-RAW", f'"from:tcgplayer.com newer_than:{int(days)}d"')
        mails = []
        for num in (data[0] or b"").split():
            _, parts = imap.fetch(num, "(BODY.PEEK[])")
            raw = next((p[1] for p in parts if isinstance(p, tuple)), None)
            if raw is None:
                continue
            msg = email.message_from_bytes(raw, policy=email.policy.default)
            mails.append((str(msg.get("subject", "")), mail_text(msg)))
        return mails
    finally:
        try:
            imap.logout()
        except (imaplib.IMAP4.error, OSError):
            pass


def gmail_login(env_file: str | None) -> tuple[str, str] | None:
    user = env_optional(env_file, GMAIL_USER)
    password = env_optional(env_file, GMAIL_PASSWORD)
    return (user, password) if user and password else None


def tcg_check(env_file: str | None) -> int:
    """--tcg-check: every recent tcgplayer.com email and what it parses to."""
    login = gmail_login(env_file)
    if not login:
        die(f"no {GMAIL_USER} / {GMAIL_PASSWORD} in the environment or {env_file}.")
    mails = tcg_mails(*login)
    print(f"{len(mails)} email{'s' * (len(mails) != 1)} from tcgplayer.com "
          f"in the last {TCG_LOOKBACK_DAYS} days")
    for subject, text in mails:
        order = parse_tcg_mail(subject, text)
        print(f"\n{subject}")
        if order:
            print(f"  new order {order['number']}: cards {order['cards']}, "
                  f"total {money(order['total_cents']) if order['total_cents'] is not None else None}, "
                  f"{'tracked' if order['tracked'] else 'letter'}")
            print(f"  alert: {alert_text(TCG_PLATFORM, order['tracked'], order['cards'], order['total_cents'])}")
        else:
            print("  not a new-order email")
    return 0


def announce_tcg(env_file: str, slack: str | None, state: Path, seen: list[str]) -> int:
    """Post every TCGplayer order not announced yet. slack None = dry run.
    Returns 1 if Gmail could not be read (the Mana Pool alerts stand), else 0."""
    login = gmail_login(env_file)
    if not login:
        print(f"tcgplayer: skipped (no {GMAIL_USER} / {GMAIL_PASSWORD})")
        return 0
    try:
        mails = tcg_mails(*login)
    except (imaplib.IMAP4.error, OSError) as exc:
        print(f"tcgplayer: Gmail unreadable: {redact(exc)}", file=sys.stderr)
        return 1
    new = 0
    for subject, text in mails:
        order = parse_tcg_mail(subject, text)
        if not order or f"tcg:{order['number']}" in seen:
            continue
        new += 1
        alert = alert_text(TCG_PLATFORM, order["tracked"], order["cards"], order["total_cents"])
        if slack is None:
            print(alert)
            continue
        post_slack(slack, alert)
        seen.append(f"tcg:{order['number']}")
        save_seen(state, seen)
        print(f"announced TCGplayer {order['number']}")
    if not new:
        print("tcgplayer: no new orders")
    return 0


# ---------------------------------------------------------------------------
# Pull list: one line per copy, in box order
# ---------------------------------------------------------------------------

def card_text(item: dict) -> str:
    """Lightning Bolt (2XM #129) NM NF, or the sealed product's name."""
    product = item.get("product") or {}
    single = product.get("single") or {}
    sealed = product.get("sealed") or {}
    if single:
        lang = single.get("language_id")
        return (f"{single.get('name', '?')} ({single.get('set', '?')} #{single.get('number', '?')}) "
                f"{single.get('condition_id', '')} {single.get('finish_id', '')}"
                f"{'' if lang in (None, 'EN') else ' ' + lang}").strip()
    if sealed:
        return f"{sealed.get('name', '?')} ({sealed.get('set', '?')}) sealed"
    return f"product {item.get('product_id', '?')}"


TAG_RE = re.compile(r"^B([0-9]+)-([0-9]+)")


def box_order(tag: str) -> tuple:
    """Sort key: batch number, then place in the box. Untagged copies go last."""
    m = TAG_RE.match(tag or "")
    if m:
        return (0, int(m.group(1)), int(m.group(2)))
    m = re.match(r"^B([0-9]+)", tag or "")
    return (0, int(m.group(1)), 10**9) if m else (1, 0, 0)


def order_numbers(auth: tuple[str, str]) -> list[tuple[int, dict]]:
    """Every unshipped order, oldest first, numbered from 1: [(1, order), ...].

    `sort` in Slack and mp_print.py both number orders this way, so the #N on
    the sort list is the #N on the packing slip's file name and the sticker
    order. A new order always takes the next number.
    """
    orders = []
    for oid in unshipped_order_ids(auth):
        status, body = request("GET", f"{API}/seller/orders/{oid}", auth)
        if status == 404 or "order" not in body:
            print(f"order {oid}: not found, skipped", file=sys.stderr)
            continue
        orders.append(body["order"])
    orders.sort(key=lambda o: (o.get("created_at", ""), str(o.get("label", ""))))
    return list(enumerate(orders, start=1))


def shelf(key: str) -> list[str]:
    """Every copy the batch map has ever held of this card, as one tag per
    copy, in the order they leave the shelf, lowest batch first (pick()'s
    rule), then lowest slot in the box. Sold copies are the first ones."""
    tags = TAGS.get(key, {})
    copies = []
    for b, n in sorted(((BATCH_MAP.get(key) or {}).get("batches") or {}).items()):
        held = (SLOTS.get(key, {}).get(b) or [])[:int(n)]
        held += [held[-1] if held else 0] * (int(n) - len(held))
        copies += [f"{b}-{s:04d}" if s else tags.get(b, b) for s in held]
    return copies


def pull_rows(numbered: list[tuple[int, dict]], booked: list[str]) -> list[dict]:
    need: dict[str, list[tuple]] = {}   # key -> [(booked?, n, row)], one per copy
    rows: list[dict] = []
    for n, order in numbered:
        for item in order.get("items") or []:
            key = item_key(item)
            for _ in range(int(item.get("quantity") or 0)):
                row = {"card": card_text(item), "tag": item.get("custom_external_id") or "", "n": n}
                rows.append(row)
                if key:
                    need.setdefault(key, []).append((order["id"] not in booked, n, row))
    for key, wants in need.items():
        copies = shelf(key)
        sold = sum(int(v) for v in ((BATCH_MAP.get(key) or {}).get("sold") or {}).values())
        i = max(0, sold - sum(1 for unbooked, _, _ in wants if not unbooked))
        for _, _, row in sorted(wants, key=lambda w: (w[0], w[1])):
            if i < len(copies):
                row["tag"] = copies[i]
            i += 1
    rows.sort(key=lambda r: (box_order(r["tag"]), r["n"], r["card"]))
    # Copies that share one slot (a ManaBox row of 8 has no Box position per
    # copy) are told apart by count: B243-0011 (1/8), (2/8), ...
    same = {}
    for r in rows:
        same[(r["card"], r["tag"])] = same.get((r["card"], r["tag"]), 0) + 1
    count: dict[tuple, int] = {}
    for r in rows:
        k = (r["card"], r["tag"])
        if r["tag"] and same[k] > 1:
            count[k] = count.get(k, 0) + 1
            r["tag"] = f"{r['tag']} ({count[k]}/{same[k]})"
    return rows


# ---------------------------------------------------------------------------
# Slack + state
# ---------------------------------------------------------------------------

def post_slack(url: str, text: str) -> None:
    req = urllib.request.Request(url, data=json.dumps({"text": text}).encode(),
                                 method="POST", headers={"Content-Type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            resp.read()
    except urllib.error.HTTPError as exc:
        die(f"Slack rejected the message: HTTP {exc.code} "
            f"{exc.read().decode('utf-8', 'replace')[:200]}")
    except urllib.error.URLError as exc:
        die(f"Slack unreachable: {redact(exc.reason)}")


def load_seen(path: Path) -> list[str]:
    try:
        return list(json.loads(path.read_text(encoding="utf-8")))
    except FileNotFoundError:
        return []
    except (ValueError, TypeError):
        die(f"{path} is not a JSON list. Fix or delete it (deleting re-announces "
            "every unshipped order).")


def save_seen(path: Path, seen: list[str]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(seen[-SEEN_KEEP:]), encoding="utf-8")
    tmp.replace(path)


def rebuild_sold(auth: tuple[str, str], map_file: Path, sold_state: Path,
                 dry_run: bool) -> int:
    orders = []
    for oid in unshipped_order_ids(auth, every=True):
        status, body = request("GET", f"{API}/seller/orders/{oid}", auth)
        if status == 404 or "order" not in body:
            print(f"order {oid}: not found, skipped", file=sys.stderr)
            continue
        orders.append(body["order"])
    orders.sort(key=lambda o: o.get("created_at", ""))
    for entry in BATCH_MAP.values():
        entry.pop("sold", None)
    for order in orders:
        book_order(order)
    copies = sum(sum(e.get("sold", {}).values()) for e in BATCH_MAP.values())
    print(f"{len(orders)} orders -> {copies} copies booked as sold")
    for key, entry in sorted(BATCH_MAP.items(), key=lambda kv: kv[1].get("name", "")):
        for b, n in entry.get("sold", {}).items():
            print(f"  {TAGS.get(key, {}).get(b, b)}  {n}× {entry.get('name', key)}")
    if dry_run:
        print("dry run -- batch map not written")
        return 0
    save_batch_map(map_file, BATCH_MAP)
    save_seen(sold_state, [o["id"] for o in orders])
    print(f"batch map written: {map_file}")
    return 0


def import_sales(env_file: str, apply: bool, from_json: Path | None = None) -> int:
    """Book orders in the ledger's Sales sheet. Returns the importer's exit code.
    from_json: book the orders in that file (TCGplayer's, from mp_print.py)
    instead of Mana Pool's."""
    if os.name != "nt":
        print("ledger: skipped (import_sales.ps1 needs Windows and Excel)")
        return 0
    cmd = ["powershell", "-NoProfile", "-File", str(IMPORTER), "-EnvFile", env_file]
    if from_json:
        cmd += ["-FromJson", str(from_json)]
    if apply:
        cmd.append("-Apply")
    print(f"ledger: {'importing sales' if apply else 'dry run'}", flush=True)
    rc = subprocess.run(cmd).returncode
    if rc:
        print(f"ledger: import_sales.ps1 failed (exit {rc}). Fix the error above "
              "(close the workbook in Excel?) and re-run: "
              "powershell -File ledger\\import_sales.ps1 -Apply",
              file=sys.stderr)
    return rc


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--dry-run", action="store_true",
                    help="print messages; do not post to Slack or record anything")
    ap.add_argument("--no-ledger", action="store_true",
                    help="skip ledger/import_sales.ps1 after the Slack posts")
    ap.add_argument("--env-file", default=str(DEFAULT_ENV_FILE))
    ap.add_argument("--state", default=str(STATE_FILE), help="announced-order ids")
    ap.add_argument("--map-file", type=Path, default=DEFAULT_MAP_FILE,
                    help="which batches hold each listing (default batches/batch-map.json)")
    ap.add_argument("--sold-state", default=str(SOLD_FILE),
                    help="ids of orders whose copies are booked as sold in the batch map")
    ap.add_argument("--rebuild-sold", action="store_true",
                    help="re-book every order ever as sold (lowest batch first) and exit")
    ap.add_argument("--no-tcg", action="store_true",
                    help="skip the TCGplayer emails; Mana Pool only")
    ap.add_argument("--tcg-check", action="store_true",
                    help="list TCGplayer's recent emails and what each parses to; post nothing")
    args = ap.parse_args()
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    if args.tcg_check:
        return tcg_check(args.env_file)

    auth = load_auth(args.env_file)
    BATCH_MAP.update(load_batch_map(args.map_file))
    TAGS.update(load_tags(BATCH_DIR, slot_map=SLOTS))
    sold_state = Path(args.sold_state)
    if args.rebuild_sold:
        return rebuild_sold(auth, args.map_file, sold_state, args.dry_run)

    slack = None if args.dry_run else env_value(args.env_file, ALERT_WEBHOOK)
    state = Path(args.state)
    seen = load_seen(state)
    booked = load_seen(sold_state)

    unshipped = unshipped_order_ids(auth)
    new = [oid for oid in unshipped if oid not in seen]
    for oid in new:
        status, body = request("GET", f"{API}/seller/orders/{oid}", auth)
        if status == 404 or "order" not in body:
            print(f"order {oid}: not found, skipped", file=sys.stderr)
            continue
        order = body["order"]
        text = build_alert(order)
        if args.dry_run:
            print(text)
            continue
        post_slack(slack, text)
        seen.append(oid)
        save_seen(state, seen)
        print(f"announced #{order.get('label', oid)}")
        if oid not in booked:
            # The copies `pull` sends you to leave the shelf.
            book_order(order)
            save_batch_map(args.map_file, BATCH_MAP)
            booked.append(oid)
            save_seen(sold_state, booked)

    if not new:
        print("no new orders")
    tcg_rc = 0 if args.no_tcg else announce_tcg(args.env_file, slack, state, seen)
    # Every run, not only when something was announced: the importer skips
    # orders already on the sheet, so it also catches up on any it missed.
    if args.no_ledger:
        return tcg_rc
    return import_sales(args.env_file, apply=not args.dry_run) or tcg_rc


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except KeyboardInterrupt:
        raise SystemExit(130)
