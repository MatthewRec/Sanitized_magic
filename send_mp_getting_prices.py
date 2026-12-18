#!/usr/bin/env python3
"""Command modifiers that have been added

    py mp_getting_prices.py                     # every B###.csv in batch_ingest/
    py mp_getting_prices.py B280-B290           # those batches from batch_ingest/
    py mp_getting_prices.py B280,B283
    py mp_getting_prices.py path/B035.csv       # SortSwift CSV files anywhere
    py mp_getting_prices.py --dry-run           # whole pipeline, nothing sent
    py mp_getting_prices.py --no-batch          # price check only

SortSwift CSV
-------------
Put SortSwift exports in batch_ingest/, each named for its batch (B280.csv,
B281.csv, ...). One run takes them all: one Mana Pool price list, one review
of every card, one mp_intake.py run, one LXC sync and one ledger booking. A
file in batch_ingest/ not named for a batch is skipped; a batch that already
has batches/<batch>.csv is left out. A CSV in SortSwift's export layout 
(Set, Set Code, Card Number, Name, Rarity, Your Price, Condition, Language, 
Printing, Quantity, Is Foil) skips Scryfall altogether:

    - the price check comes first: the CSV's Your Price, which should already
      be Mana Pool's market price, is compared with Mana Pool's market price
      for that finish, both with no markup. Every card where the two differ,
      or Mana Pool has no market price, is flagged.
    - then the markup: the list price is Mana Pool's market price raised by
      Reference!B33 in the manapool-investment-ledger.xlsx, rounded up to the 
      next cent. A card with no Mana Pool market price gets the CSV price raised 
      the same way.
    - the review lists every card, batch by batch: y sends, a batch and line
      (B280 5; just 5 with one batch) changes that card's price (as typed,
      no markup), condition and language, q stops with nothing written.

On y it writes batches/<batch>.csv for each batch in the layout mp_intake.py
reads, copies each SortSwift CSV, name unchanged, to batches/sortswift/ (it
goes to the LXC with batches/, a second copy of the scan), and runs
mp_intake.py B280,B281,... --apply, which lists the cards, syncs batches/ to the
Magic Orders LXC and checks that the LXC tags the batch's listings, so the
Slack pull lists name the batch. Once mp_intake.py finishes, the SortSwift
CSVs leave batch_ingest/. If the batch errors out the cards are not moved, and the next
run sends those batches again as written. The purchase id comes from the ledger's
Reference!B34, read by mp_intake.py; nothing asks for it. Cards not found on
Mana Pool are left out and written to out/<batch>-left-out.csv.
--no-batch shows the checked list and stops; any other argument (--purchase
P004, --no-ledger ...) is passed to mp_intake.py.

--dry-run does all of that with nothing sent: no review question, batch CSVs
in out/dry-run/ (batches/ untouched), mp_intake.py's dry run on them,
mp_notify.py's Slack tags checked, and the purchase id Reference!B34 would
give shown. No LXC sync, no ledger change, and the SortSwift CSVs stay put.
"""

from __future__ import annotations

import argparse
import csv
import math
import re
import subprocess
import sys
import unicodedata
from datetime import datetime, timezone
from pathlib import Path

import openpyxl

from mp_missing_prices import fetch_prices

REPO = Path(__file__).resolve().parent
INGEST_DIR = REPO / "batch_ingest"   # SortSwift CSVs waiting to be ingested, B280.csv ...
DRY_RUN_DIR = REPO / "out" / "dry-run"   # --dry-run writes its batch CSVs here
# each SortSwift CSV, name unchanged, beside the batch CSVs: synced to the LXC
# with batches/, so the original scan is kept in two places
SORTSWIFT_DIR = REPO / "batches" / "sortswift"
LEDGER = REPO / "manapool-investment-ledger.xlsx"
INCREASE_CELL = ("Reference", "B33")    # Percentage above market rate, 0.01 = 1%
CONDITIONS = ("NM", "LP", "MP", "HP", "DMG")
DEFAULT_CONDITION = "NM"
DEFAULT_LANGUAGE = "English"
# mp_intake.py reads; every language/finish type Magic cards were printed in
LANGUAGES = {
    "English": "en", "Japanese": "ja", "French": "fr", "German": "de",
    "Italian": "it", "Spanish": "es", "Portuguese": "pt", "Russian": "ru",
    "Korean": "ko", "Chinese Simplified": "zhs", "Chinese Traditional": "zht",
    "Phyrexian": "ph", "Hebrew": "he", "Latin": "la", "Ancient Greek": "grc",
    "Arabic": "ar", "Sanskrit": "sa", "Quenya": "qya",
}
FINISH_LABEL = {"foil": "Foil", "normal": "Non-Foil", "etched": "Etched"}
# price_market* in the price list is cents, like every price_cents_* field
MARKET_FIELD = {"foil": "price_market_foil", "normal": "price_market"}
# the ManaBox export header, as in every batches/B###.csv
FIELDS = ["Name", "Set code", "Set name", "Collector number", "Foil", "Rarity",
          "Quantity", "ManaBox ID", "Scryfall ID", "Purchase price", "Misprint",
          "Altered", "Signed", "Condition", "Language", "Proxy",
          "Purchase price currency", "Added"]
MIN_PRICE = 0.15                    # mp_intake.py --min-price-cents default; cheaper is bulk
STAR = "★"                         # in a collector number: 9ED 213★ is the foil 9ED 213


def key(set_code: object, number: object) -> tuple[str, str]:
    return str(set_code).strip().upper(), str(number).strip()


def price_increase(ledger: Path = LEDGER) -> float:
    """The ledger's percentage above market rate, Reference!B33, as a fraction
    (0.01 = 1%). Stops the run when the cell is missing or not a percentage."""
    sheet, cell = INCREASE_CELL
    where = f"{ledger.name} {sheet}!{cell}"
    try:
        # read_only holds the file until close(); data_only reads a formula's value
        wb = openpyxl.load_workbook(ledger, read_only=True, data_only=True)
    except FileNotFoundError:
        raise SystemExit(f"  no ledger at {ledger}: the price increase is read from {where}")
    try:
        value = wb[sheet][cell].value if sheet in wb.sheetnames else None
    finally:
        wb.close()
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise SystemExit(f"  {where} is {value!r}; type a percentage there (1% or 0% for none)")
    if not -1 < value < 1:
        raise SystemExit(f"  {where} is {value:.0%}; type it as a percentage (1%), not 1")
    return float(value)


def language_name(text: object) -> str | None:
    """The language name (English, Japanese), from its name or Scryfall code in
    any case (ja, japanese); None if it is not one. Empty is English."""
    text = str(text or "").strip().lower()
    if not text:
        return DEFAULT_LANGUAGE
    for word, code in LANGUAGES.items():
        if text in {word.lower(), code}:
            return word
    return None



def ask(prompt: str) -> str:
    try:
        return input(prompt).strip()
    except (EOFError, KeyboardInterrupt):
        print()
        raise SystemExit(1)


def parse_price(text: str) -> float | None:
    """Dollars from '0.74', '$0.74' or '.74'; None if it is not a price above 0."""
    try:
        price = round(float(text.replace("$", "").replace(",", "")), 2)
    except ValueError:
        return None
    return price if price > 0 else None


def ask_price(label: str, current: object = None) -> float | None:
    """A price for one card. Enter keeps current (None if there is none)."""
    keep = f"${current:.2f}" if isinstance(current, (int, float)) else "leave unpriced"
    while True:
        text = ask(f"    {label}: price? $ (Enter = {keep}) ")
        if not text:
            return current if isinstance(current, (int, float)) else None
        price = parse_price(text)
        if price is not None:
            return price
        print("    type a price in dollars, e.g. 0.74")


def ask_row_condition(label: str, current: str) -> str:
    while True:
        text = ask(f"    {label}: condition? [{'/'.join(CONDITIONS)}] "
                   f"(Enter = {current or 'blank'}) ").upper()
        if not text:
            return current
        if text in CONDITIONS:
            return text


def ask_row_language(label: str, current: str) -> str:
    while True:
        text = ask(f"    {label}: language? (English, Japanese, ja, ...) "
                   f"(Enter = {current or DEFAULT_LANGUAGE}) ")
        if not text:
            return current or DEFAULT_LANGUAGE
        word = language_name(text)
        if word:
            return word
        print(f"    one of: {', '.join(LANGUAGES)}")


# ---------------------------------------------------------------------------
# SortSwift CSV: py mp_getting_prices.py B035.csv
# ---------------------------------------------------------------------------
SORTSWIFT_NEEDED = {"set code", "card number", "name", "your price"}
# finish -> the price list field with any price at all for it
ANY_PRICE_FIELD = {"foil": "price_cents_foil", "normal": "price_cents",
                   "etched": "price_cents_etched"}


def is_sortswift(path: Path) -> bool:
    """True when the file's header is SortSwift's export layout."""
    try:
        with path.open(newline="", encoding="utf-8-sig") as fh:
            header = next(csv.reader(fh), [])
    except OSError:
        return False
    return SORTSWIFT_NEEDED <= {h.strip().lower() for h in header}


def read_sortswift(path: Path) -> list[dict]:
    """The CSV rows, keys lower case, with the file line number in "line"."""
    with path.open(newline="", encoding="utf-8-sig") as fh:
        reader = csv.DictReader(fh)
        return [{"line": n, **{str(k).strip().lower(): str(v or "").strip()
                               for k, v in row.items() if k}}
                for n, row in enumerate(reader, start=2)]


def csv_finish(row: dict) -> str:
    printing = row.get("printing", "").lower()
    if "etched" in printing or "etched)" in row.get("name", "").lower():
        return "etched"
    if ("foil" in printing and "non" not in printing) \
            or row.get("is foil", "").lower() in {"true", "yes", "1"}:
        return "foil"
    return "normal"


def csv_condition(text: str) -> str | None:
    """Mana Pool's grade (NM, LP, ...) for the CSV's condition; empty is NM."""
    from mp_intake import CONDITION_ALIASES, CONDITION_MAP, MP_CONDITIONS
    if not text:
        return DEFAULT_CONDITION
    if text.upper() in MP_CONDITIONS:
        return text.upper()
    raw = text.lower().replace("-", "_")
    return CONDITION_MAP.get(CONDITION_ALIASES.get(raw, raw))


def csv_language(text: str) -> str | None:
    """Mana Pool's language id (EN, JA, ...) for the CSV's language; empty is EN."""
    from mp_intake import LANGUAGE_MAP, MP_LANGUAGES
    if not text:
        return "EN"
    if text.upper() in MP_LANGUAGES:
        return text.upper()
    return LANGUAGE_MAP.get(text.lower())


def plain_name(name: str) -> str:
    """A name to compare: no " - Full Art", "(017)" or "Token" on the end (SortSwift
    names a full-art basic "Forest (280) - Full Art"), accents dropped
    (Grishnákh is Grishnakh), letters and digits only."""
    name = unicodedata.normalize("NFKD", name).encode("ascii", "ignore").decode()
    name = re.sub(r"\s+-\s+full art\s*$", "", name, flags=re.IGNORECASE)
    name = re.sub(r"\s*\([^)]*\)\s*$", "", name)
    name = re.sub(r"\s+token$", "", name, flags=re.IGNORECASE)
    return re.sub(r"[^a-z0-9]", "", name.lower())


def names_match(csv_name: str, mp_name: str) -> bool:
    """True when the CSV name is the Mana Pool card, or one face of it."""
    mine = plain_name(csv_name)
    faces = {plain_name(f) for f in mp_name.split("//")} | {plain_name(mp_name)}
    return bool(mine) and mine in faces


def csv_card(row: dict, by_key: dict) -> tuple[dict | None, str]:
    """(Mana Pool's card, "") for the row's set and number, or (None, why).
    Tries the number without leading zeros and with the star, and for a token
    the token set (T + set code). The name must match."""
    set_code, number, name = row["set"], row["number"], row["name"]
    if not set_code or not number:
        return None, "set code or card number missing"
    numbers = [number]
    if number.lstrip("0") and number.lstrip("0") != number:
        numbers.append(number.lstrip("0"))
    numbers += [n + STAR for n in list(numbers) if STAR not in n]
    sets = [set_code]
    if row["rarity"].lower() == "token" or re.search(r"\btoken\b", name, re.IGNORECASE):
        sets.insert(0, "T" + set_code)          # SortSwift files a token under the main set
    found, other = [], []
    for s in sets:
        for n in numbers:
            card = by_key.get(key(s, n))
            if card is None:
                continue
            if names_match(name, card["name"]):
                found.append(card)
            else:
                other.append(f"{s} {n} is {card['name']!r}")
    if found:
        # 9ED 213 and 213* share a name: take the one sold in the row's finish
        finish = row["finish"]
        return next((c for c in found if c.get(ANY_PRICE_FIELD[finish])
                     or c.get(MARKET_FIELD.get(finish, ""))), found[0]), ""
    if other:
        return None, f"name {name!r} does not match Mana Pool: {'; '.join(other)}"
    return None, f"{set_code} {number} is not in Mana Pool's price list"


def csv_cents(text: str) -> int | None:
    try:
        cents = round(float(text.replace("$", "").replace(",", "")) * 100)
    except ValueError:
        return None
    return cents if cents > 0 else None


def match_row(row: dict, by_key: dict) -> None:
    """Fill in the row's Mana Pool card and market price, or why it has none."""
    row["card"], row["market"], row["why"] = None, None, ""
    if row["quantity"] < 1:
        row["why"] = f"quantity {row['quantity']!r}"
    elif row["condition"] is None:
        row["why"] = "condition is not a Mana Pool grade (NM, LP, MP, HP, DMG)"
    elif row["language"] is None:
        row["why"] = "language is not known"
    else:
        row["card"], row["why"] = csv_card(row, by_key)
    if row["card"]:
        field = MARKET_FIELD.get(row["finish"])
        row["market"] = row["card"].get(field) if field else None


def check_rows(path: Path, by_key: dict, increase: float) -> list[dict]:
    """Every CSV row, matched to Mana Pool and priced from the CSV."""
    rows = []
    for raw in read_sortswift(path):
        if not any(v for k, v in raw.items() if k != "line"):
            continue
        try:
            quantity = int(raw.get("quantity") or 1)
        except ValueError:
            quantity = 0
        row = {
            "line": raw["line"], "set": raw.get("set code", "").upper(),
            "number": raw.get("card number", ""), "name": raw.get("name", ""),
            "set_name": raw.get("set", ""), "rarity": raw.get("rarity", ""),
            "finish": csv_finish(raw), "quantity": quantity,
            "condition": csv_condition(raw.get("condition", "")),
            "language": csv_language(raw.get("language", "")),
            "csv_cents": csv_cents(raw.get("your price", "")),
            "price": None, "typed": False,
        }
        match_row(row, by_key)
        row["price"] = list_price(row, increase)
        rows.append(row)
    return rows


def list_price(row: dict, increase: float) -> float | None:
    """The price to list at, set after the price check: Mana Pool's market
    price raised by increase (0.02 = 2%), or the CSV price raised the same
    way when Mana Pool has no market price."""
    cents = row["market"] or row["csv_cents"]
    return marked_up(cents, increase) if cents else None


def marked_up(cents: int, increase: float) -> float:
    """cents raised by increase (0.02 = 2%), in dollars, rounded UP to the
    next cent, so any markup shows: 2% on $0.15 ($0.153) lists at $0.16, not
    $0.15."""
    return math.ceil(round(cents * (1 + increase), 6)) / 100


def money(cents: int | None) -> str:
    return f"${cents / 100:.2f}" if cents else "-"


def csv_check(row: dict) -> str:
    """What the price checker says about the row: '' when the CSV price is
    Mana Pool's market price."""
    if row["typed"]:
        return "price typed at the review"
    if not row["csv_cents"]:
        return "no price in the CSV"
    if row["market"] is None:
        return "Mana Pool has no market price; listed from the CSV price"
    if row["csv_cents"] != row["market"]:
        return (f"PRICE DIFFERS: CSV {money(row['csv_cents'])},"
                f" Mana Pool market {money(row['market'])}; listed from the market")
    return ""


def csv_flag(row: dict) -> str:
    """Why the row will not be listed, or ''."""
    if row["why"] or not row["card"]:
        return f"NOT LISTED: {row['why']}"
    if row["price"] is None:
        return "NOT LISTED: no price"
    if row["price"] < MIN_PRICE:
        return f"NOT LISTED: under ${MIN_PRICE:.2f}, goes to bulk"
    return ""


def show_csv(rows: list[dict]) -> None:
    """Every card, one table per batch, with the price check's note."""
    total = listed = 0
    batch = None
    for r in rows:
        if r["batch"] != batch:
            batch = r["batch"]
            print()
            print(f"  {batch}  ({r['source']})")
            print(f"  {'line':>4}  {'set':<6} {'no.':<6} {'finish':<9} {'cond':<5} {'lang':<4} "
                  f"{'qty':>3} {'CSV':>7} {'market':>7} {'list':>8}  name")
        card = r["card"] or {}
        why = csv_flag(r)
        if not why:
            listed += r["quantity"]
            total += r["price"] * r["quantity"]
        note = why or csv_check(r)
        price = f"${r['price']:.2f}" if r["price"] is not None else "-"
        print(f"  {r['line']:>4}  {card.get('set_code', r['set']).upper():<6} "
              f"{card.get('number', r['number']):<6} {FINISH_LABEL[r['finish']]:<9} "
              f"{r['condition'] or '?':<5} {r['language'] or '?':<4} {r['quantity']:>3} "
              f"{money(r['csv_cents']):>7} {money(r['market']):>7} {price:>8}  "
              f"{card.get('name', r['name'])}" + (f"   <- {note}" if note else ""))
    cards = sum(max(r["quantity"], 0) for r in rows)
    batches = len({r["batch"] for r in rows})
    print(f"  {cards} card(s) in {batches} batch(es), {listed} to list, ${total:.2f} in all;"
          f" {cards - listed} will not be listed")


def csv_summary(rows: list[dict], increase: float) -> None:
    """The price check, batch by batch."""
    for batch in dict.fromkeys(r["batch"] for r in rows):
        mine = [r for r in rows if r["batch"] == batch]
        found = [r for r in mine if r["card"]]
        same = sum(1 for r in found if not csv_check(r))
        differ = [r for r in found if csv_check(r).startswith("PRICE DIFFERS")]
        no_market = [r for r in found if r["market"] is None]
        missing = [r for r in mine if not r["card"]]
        print(f"  {batch} price check: {same} of {len(mine)} CSV price(s) match"
              " Mana Pool's market price")
        if differ:
            print(f"    {len(differ)} differ from Mana Pool's market price, listed from the"
                  " market: " + ", ".join(f"line {r['line']}" for r in differ))
        if no_market:
            print(f"    {len(no_market)} with no Mana Pool market price, listed from the CSV"
                  " price: " + ", ".join(f"line {r['line']}" for r in no_market))
        if missing:
            print(f"    {len(missing)} not found on Mana Pool, left out:")
            for r in missing:
                print(f"      line {r['line']} {r['set']} {r['number']} {r['name']}: {r['why']}")
    print(f"  then the markup: list price = Mana Pool market + {increase:.2%}"
          f" ({LEDGER.name} {'!'.join(INCREASE_CELL)})")


def pick_row(rows: list[dict], answer: str) -> dict | None:
    """The card a review answer names: "B280 5" or "280 5" (batch and line),
    or "5" when there is one batch."""
    parts = answer.upper().replace(":", " ").split()
    batches = list(dict.fromkeys(r["batch"] for r in rows))
    if len(parts) == 1 and len(batches) == 1:
        parts = [batches[0], parts[0]]
    if len(parts) != 2 or not parts[1].isdigit() or not re.fullmatch(r"B?\d{1,3}", parts[0]):
        return None
    batch = f"B{int(parts[0].lstrip('B')):03d}"
    return next((r for r in rows if r["batch"] == batch and r["line"] == int(parts[1])), None)


def review_csv(rows: list[dict], by_key: dict, increase: float) -> bool:
    """Show the checked list and let the user fix it. True on y."""
    from mp_intake import LANGUAGE_MAP
    unpriced = [r for r in rows if r["card"] and r["price"] is None]
    if unpriced:
        print(f"  {len(unpriced)} card(s) have no price in the CSV or on Mana Pool."
              " Type one, or Enter to leave it out:")
        for r in unpriced:
            r["price"] = ask_price(f"{r['batch']} line {r['line']} {r['set']} {r['number']} "
                                   f"{r['name']} ({FINISH_LABEL[r['finish']]})")
            r["typed"] = r["price"] is not None
    several = len({r["batch"] for r in rows}) > 1
    which = "batch and line (B280 5)" if several else "line number"
    while True:
        show_csv(rows)
        answer = ask(f"  All correct? [y]es, send to Mana Pool / {which} to change it"
                     " / [q]uit: ").lower()
        if answer in {"y", "yes"}:
            return True
        if answer in {"q", "quit"}:
            print("  stopped. Nothing was written or sent.")
            return False
        r = pick_row(rows, answer)
        if r is None:
            print(f"    no card at {answer!r}; type the {which}")
            continue
        label = f"{r['batch']} line {r['line']} {r['set']} {r['number']} {r['name']}"
        was = r["price"]
        r["price"] = ask_price(label, r["price"])
        r["typed"] = r["typed"] or r["price"] != was
        r["condition"] = ask_row_condition(label, r["condition"] or DEFAULT_CONDITION)
        current = next((w for w, c in LANGUAGES.items()
                        if LANGUAGE_MAP.get(c) == r["language"]), "")
        r["language"] = LANGUAGE_MAP[LANGUAGES[ask_row_language(label, current)]]
        price, typed = r["price"], r["typed"]
        match_row(r, by_key)                    # a fixed condition or language can list now
        r["price"] = price if typed else list_price(r, increase)


def batch_label(path: Path) -> str | None:
    """The batch number in the file name: B280.csv (or B28.csv) is B280; None
    for any other name."""
    stem = path.stem.strip().upper()
    if re.fullmatch(r"B\d{1,3}", stem):
        return f"B{int(stem[1:]):03d}"
    return None


def box_positions(rows: list[dict]) -> dict[int, str]:
    """{CSV line: "slot(s)"}: where each SortSwift row sits in the box.
    SortSwift exports the stack in reverse: its LAST row is the first card in
    the box (slot 1), its first row the last card. Every row takes a slot,
    listed or not (a card left out stays in the box), and a row of 2 copies
    takes 2 ("7 8")."""
    slots: dict[int, str] = {}
    n = 0
    for r in reversed(rows):
        q = max(int(r["quantity"] or 0), 0)
        slots[r["line"]] = " ".join(str(n + i) for i in range(1, q + 1))
        n += q
    return slots


def ask_batch() -> str:
    """Ask for the batch number of a CSV not named for one; Enter takes the
    next free number in batches/."""
    from mp_intake import BATCH_DIR, SAFE_LABEL
    nums = [int(p.stem[1:]) for p in BATCH_DIR.glob("B*.csv") if SAFE_LABEL.fullmatch(p.stem)]
    suggest = f"B{max(nums, default=0) + 1:03d}"
    while True:
        text = ask(f"  Batch number? [{suggest}] ").upper() or suggest
        if re.fullmatch(r"B?\d{1,3}", text):
            text = f"B{int(text.lstrip('B')):03d}"
        if not SAFE_LABEL.fullmatch(text):
            print("  must be B plus 3 digits, e.g. B069")
            continue
        if (BATCH_DIR / f"{text}.csv").exists():
            print(f"  batches\\{text}.csv already exists; pick another number")
            continue
        return text


def write_batch(rows: list[dict], csv_path: Path) -> int:
    """<batch>.csv in the ManaBox layout mp_intake.py reads, plus Box position
    (box_positions). Returns how many cards it holds."""
    now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.000Z")
    slots = box_positions(rows)
    out = []
    for r in rows:
        card = r["card"]
        if not card or r["why"]:
            continue
        out.append({
            "Name": card["name"], "Set code": card["set_code"].upper(),
            "Set name": r["set_name"], "Collector number": card["number"],
            "Foil": r["finish"], "Rarity": r["rarity"].lower(), "Quantity": r["quantity"],
            "ManaBox ID": "", "Scryfall ID": card["scryfall_id"],
            "Purchase price": f"{r['price']:.2f}" if r["price"] is not None else "",
            "Misprint": "false", "Altered": "false", "Signed": "false",
            "Condition": r["condition"], "Language": r["language"], "Proxy": "false",
            "Purchase price currency": "USD", "Added": now,
            "Box position": slots[r["line"]],
        })
    csv_path.parent.mkdir(parents=True, exist_ok=True)
    with csv_path.open("w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=[*FIELDS, "Box position"])
        w.writeheader()
        w.writerows(out)
    return sum(r["Quantity"] for r in out)


def write_left_out(rows: list[dict], path: Path) -> Path | None:
    """Every card of one batch not found on Mana Pool, as a CSV at path."""
    left = [r for r in rows if not r["card"] or r["why"]]
    if not left:
        return None
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["line", "set", "number", "name", "quantity", "csv_price", "reason"])
        for r in left:
            w.writerow([r["line"], r["set"], r["number"], r["name"], r["quantity"],
                        money(r["csv_cents"]), r["why"]])
    return path


def ingest_files(specs: list[str]) -> list[Path]:
    """The SortSwift CSVs to ingest: every B###.csv in batch_ingest/ when specs
    is empty; the named batches there for B280-B290 or B280,B283; or the CSV
    files named."""
    if not specs:
        found = sorted(p for p in INGEST_DIR.glob("*.csv") if batch_label(p))
        others = sorted(p.name for p in INGEST_DIR.glob("*.csv") if not batch_label(p))
        if others:
            print(f"  skipped in {INGEST_DIR.name}\\ (not named for a batch, e.g. B280.csv): "
                  + ", ".join(others))
        return found
    if all(s.lower().endswith(".csv") for s in specs):
        return [Path(s) for s in specs]
    from mp_batch_value import parse
    try:
        names = parse(" ".join(specs))
    except ValueError as exc:
        raise SystemExit(f"  {exc}")
    paths = []
    for name in names:
        path = INGEST_DIR / f"{name}.csv"
        if path.is_file():
            paths.append(path)
        elif len(names) == 1:
            raise SystemExit(f"  no {INGEST_DIR.name}\\{name}.csv")
        else:
            print(f"  {name}: no {INGEST_DIR.name}\\{name}.csv (left out)")
    return paths


def csv_main(specs: list[str], check_only: bool, dry_run: bool,
             intake_args: list[str]) -> int:
    """Check SortSwift CSVs against Mana Pool, then write and send the batches,
    all with one price list, one review and one mp_intake.py run."""
    from mp_intake import BATCH_DIR
    paths = ingest_files(specs)
    if not paths:
        print(f"  nothing to ingest: put SortSwift CSVs named B280.csv, B281.csv, ... in"
              f" {INGEST_DIR}")
        return 1
    jobs: dict[str, Path] = {}
    resume: dict[str, Path] = {}
    for path in paths:
        if not path.is_file():
            print(f"  no file at {path}")
            return 1
        if not is_sortswift(path):
            print(f"  {path.name} is not a SortSwift export (needs the columns Set Code,"
                  " Card Number, Name, Your Price)")
            return 1
        label = batch_label(path)
        if label is None:
            if len(paths) > 1:
                print(f"  {path.name}: not named for a batch (B280.csv), left out")
                continue
            print(f"  {path.name} is not named for a batch (B280.csv)")
            label = ask_batch()
        if label in jobs:
            print(f"  {path} and {jobs[label]} are both batch {label}; keep one")
            return 1
        out = BATCH_DIR / f"{label}.csv"
        if out.exists() and out.resolve() != path.resolve():
            kept = SORTSWIFT_DIR / path.name
            if kept.is_file() and kept.read_bytes() == path.read_bytes():
                # written by an earlier run that did not finish: send it again,
                # as it is (copies already on Mana Pool are not added twice)
                resume[label] = path
                continue
            print(f"  {label}: batches\\{label}.csv already exists, so it is left out;"
                  " rename the CSV to a new batch number")
            continue
        jobs[label] = path
    if resume:
        print(f"  {', '.join(resume)}: checked and written by an earlier run that did not"
              " finish; sent again as they are (cards already listed are not added twice)")
    if not jobs and not resume:
        print("  nothing to ingest")
        return 1
    if not jobs:
        if check_only:
            return 0
        if dry_run:
            return dry_run_checks([], intake_args, list(resume))
        return send_batches(list(resume), {**resume}, intake_args)
    print(f"  batches: {', '.join(f'{b} ({p.name})' for b, p in jobs.items())}")
    if not (check_only or dry_run):
        import mp_intake
        if mp_intake.load_pending()["lxc"] or mp_intake.load_pending()["ledger"]:
            print("  an earlier run left an LXC sync or ledger booking undone;"
                  " mp_intake.py does it first, by itself")

    increase = price_increase()
    prices = fetch_prices()
    by_key = {key(c["set_code"], c["number"]): c for c in prices.values()}
    rows = []
    for label, path in jobs.items():
        mine = check_rows(path, by_key, increase)
        if not mine:
            print(f"  {label}: no cards in {path.name}, left out")
        for r in mine:
            r["batch"], r["source"] = label, path.name
        rows += mine
    if not rows:
        return 1
    csv_summary(rows, increase)
    if check_only or dry_run:
        show_csv(rows)
        if check_only:
            return 0
    elif not review_csv(rows, by_key, increase):
        return 1

    dest = DRY_RUN_DIR if dry_run else BATCH_DIR
    written = []
    for label, path in jobs.items():
        mine = [r for r in rows if r["batch"] == label]
        if not mine:
            continue
        csv_path = dest / f"{label}.csv"
        if not dry_run:
            # the original, name unchanged, beside the batch CSVs (before the
            # batch CSV can take its place, when it sat in batches/ already)
            SORTSWIFT_DIR.mkdir(parents=True, exist_ok=True)
            (SORTSWIFT_DIR / path.name).write_bytes(path.read_bytes())
        copies = write_batch(mine, csv_path)
        where = csv_path.relative_to(REPO)
        print(f"  {label}: wrote {where}: {copies} card(s)")
        left = write_left_out(mine, REPO / "out" / f"{label}-left-out.csv")
        if left:
            print(f"  {label}: left-out cards in out\\{left.name}")
        if copies:
            written.append(label)
    if not written:
        print("  nothing to list: every card was left out")
        return 1

    if dry_run:
        return dry_run_checks(written, intake_args, list(resume))
    print(f"  SortSwift CSVs copied, names unchanged, to batches\\sortswift\\"
          " (they go to the LXC with the batch CSVs)")
    return send_batches(sorted([*written, *resume]), {**jobs, **resume}, intake_args)


def send_batches(labels: list[str], sources: dict[str, Path], intake_args: list[str]) -> int:
    """mp_intake.py --apply on the batches: lists them, syncs the LXC (with
    batches/sortswift/) and books the ledger. Once it finishes, each SortSwift
    CSV leaves batch_ingest/, its copy staying in batches/sortswift/. If it
    does not finish, the CSVs stay in batch_ingest/ and the next run of this
    script sends those batches again by itself."""
    if "--apply" not in intake_args:
        intake_args = [*intake_args, "--apply"]      # the review was the confirmation
    spec = ",".join(labels)
    print(f"  running mp_intake.py {spec} {' '.join(intake_args)}")
    sys.stdout.flush()                               # before mp_intake.py prints
    rc = subprocess.call([sys.executable, str(REPO / "mp_intake.py"), spec, *intake_args])
    if rc:
        print(f"  mp_intake.py ended with exit {rc}. The SortSwift CSVs stay in"
              f" {INGEST_DIR.name}\\: the next py mp_getting_prices.py picks up {spec} where"
              " this run stopped, by itself.")
        return rc
    for label in labels:
        path = sources[label]
        kept = SORTSWIFT_DIR / path.name
        if (path.parent.resolve() == INGEST_DIR.resolve() and kept.is_file()
                and kept.read_bytes() == path.read_bytes()):
            path.unlink()
    print(f"  done: {spec} listed, on the LXC and booked; the SortSwift CSVs are in"
          " batches\\sortswift\\")
    return 0


def dry_run_checks(labels: list[str], intake_args: list[str],
                   resume: list[str] | None = None) -> int:
    """--dry-run: everything an ingest does after the review, with nothing
    sent and nothing in batches/ or the ledger changed. Runs mp_intake.py's
    dry run on the batch CSVs in out/dry-run/, checks mp_notify.py tags their
    listings for Slack, and shows the purchase id Reference!B34 would give."""
    import mp_intake
    import mp_notify
    rc = 0
    if resume:
        print(f"\n  dry run: a real run sends {', '.join(resume)} again, as written by the"
              " earlier run (batches\\ already has them)")
    pending = mp_intake.load_pending()
    if pending["lxc"] or pending["ledger"]:
        print(f"  dry run: a real run first finishes what an earlier run left undone:"
              f" LXC sync {', '.join(pending['lxc']) or '-'}; ledger "
              f"{', '.join(b for e in pending['ledger'] for b in e['labels']) or '-'}")
    if not labels:
        return rc
    paths = [str(DRY_RUN_DIR / f"{b}.csv") for b in labels]
    args = [a for a in intake_args if a != "--apply"] + ["--dry-run"]
    print(f"\n  dry run: mp_intake.py on {', '.join(Path(p).name for p in paths)}"
          " (no --apply, nothing sent)")
    sys.stdout.flush()                               # before mp_intake.py prints
    code = subprocess.call([sys.executable, str(REPO / "mp_intake.py"), *paths, *args],
                           stdin=subprocess.DEVNULL)       # no terminal: it never asks y/N
    if code:
        print(f"  dry run: mp_intake.py FAILED (exit {code})")
        rc = 1
    tags = mp_notify.load_tags(DRY_RUN_DIR)
    for label in labels:
        n = sum(1 for v in tags.values() if label in v)
        if n:
            print(f"  dry run: mp_notify.py reads {label} and tags {n} listing(s) for Slack")
        else:
            print(f"  dry run: mp_notify.py tags NO listings for {label}; Slack pull lists"
                  " would not name it")
            rc = 1
    purchase = mp_intake.scan_purchase()
    where = f"{LEDGER.name} {'!'.join(mp_intake.PURCHASE_CELL)}"
    if purchase:
        print(f"  dry run: the ledger would book {', '.join(labels)} under {purchase} ({where})")
    else:
        print(f"  dry run: {where} is empty, so a real run books {', '.join(labels)} with"
              " purchase_id blank (highlighted). Type the purchase id there first.")
    print("  dry run: nothing sent to Mana Pool, nothing written to batches\\ or the ledger,"
          " no LXC sync; the SortSwift CSVs stay in batch_ingest\\ (a real run copies them"
          " to batches\\sortswift\\)")
    print(f"  dry run: {'no problems found' if not rc else 'PROBLEMS above'}")
    return rc


def main(argv: list[str]) -> int:
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("inputs", nargs="*",
                    help="batches in batch_ingest/ (B280-B290, B280,B283), SortSwift .csv "
                         "files; none = every "
                         "B###.csv in batch_ingest/")
    ap.add_argument("--no-batch", action="store_true",
                    help="check the prices and stop: nothing written or sent")
    ap.add_argument("--dry-run", action="store_true",
                    help="run the whole pipeline with nothing sent: batch CSVs go to "
                         "out/dry-run/, mp_intake.py runs without --apply")
    ap.add_argument("--purchase", metavar="P004",
                    help="passed to mp_intake.py (default: the ledger's Reference!B34)")
    args, rest = ap.parse_known_args(argv)
    if args.purchase:
        rest += ["--purchase", args.purchase]
    return csv_main(args.inputs, args.no_batch, args.dry_run, rest)


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
