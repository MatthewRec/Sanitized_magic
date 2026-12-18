#!/usr/bin/env python3
"""Command Modifiers

    py mp_intake.py B012.csv                  # dry run: map, price, report, ask y/N
    py mp_intake.py B059-B063                 # every batch in a range, one y/N for all
    py mp_intake.py B012.csv --apply          # actually POST, no question
    py mp_intake.py B012.csv --apply --limit 1  # the one-card round-trip test
    py mp_intake.py B012.csv --apply --no-sync  # skip the LXC sync

Nothing is sent without --apply or a y at the prompt. A range is sent one batch 
at a time, each under its own label in the batch map, then synced to the LXC once. 
Stdlib only, by design.

After an --apply that sends listings, it runs tools/sync_lxc.ps1, which copies
mp_intake.py, mp_notify.py and batches/ to the Magic Orders LXC (Proxmox CT
102), so the container's Slack posts carry the new batch's tags. It prints
"LXC synced" when that worked. --no-sync skips it; off Windows it is skipped.

An LXC sync is tried three times, and a ledger booking twice (after waiting
for Excel to let go of the ledger). One that still fails is kept in
out/intake-pending.json, and the next --apply, or py mp_getting_prices.py,
does it first by itself, so no command has to be typed to catch up.

    py mp_intake.py B026 --apply --purchase P004

Auth comes from MANAPOOL_EMAIL / MANAPOOL_TOKEN, or --env-file (default
.manapool.env beside this script, gitignored). The token is never printed:
every outbound message goes through scrub().
"""

from __future__ import annotations

import argparse
import csv
import json
import os
import re
import subprocess
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import uuid
from pathlib import Path


API = os.environ.get("MANAPOOL_API_BASE", "https://manapool.com/api/v1")
UPSERT = f"{API}/seller/inventory/scryfall_id"
# Repo-relative defaults, so the script behaves the same from any working dir.
REPO = Path(__file__).resolve().parent
BATCH_DIR = REPO / "batches"
DEFAULT_ENV_FILE = REPO / ".manapool.env"
DEFAULT_OUT_DIR = REPO / "out"
# Which batches hold how many copies of each listing. See load_batch_map().
DEFAULT_MAP_FILE = BATCH_DIR / "batch-map.json"
SYNC_SCRIPT = REPO / "tools" / "sync_lxc.ps1"
LEDGER_SCRIPT = REPO / "ledger" / "add_batches.ps1"
LEDGER = REPO / "manapool-investment-ledger.xlsx"
SAFE_PURCHASE = re.compile(r"P[0-9]{3}")
PURCHASE_CELL = ("Reference", "B34")    # Purchase ID for scans, ex: P004

MAX_ITEMS = 2000          # spec: maxItems on the upsert body
MAX_PRICE_CENTS = 2147483647
MAX_QUANTITY = 99999
BACKOFF = (2, 8, 30)      # seconds; 3 attempts total


CONDITION_MAP = {
    "mint": "NM",
    "near_mint": "NM",
    "excellent": "LP",
    "good": "MP",
    "light_played": "MP",
    "played": "HP",
    "poor": "DMG",
}
CONDITION_ALIASES = {
    "nearmint": "near_mint", "near mint": "near_mint",
    "lightplayed": "light_played", "light played": "light_played",
    "lightly played": "light_played", "lightly_played": "light_played",
    "moderately played": "good", "heavily played": "played",
    "damaged": "poor",
}
MP_CONDITIONS = {"NM", "LP", "MP", "HP", "DMG"}   # UC is read-only; never send it

FINISH_MAP = {
    "normal": "NF", "nonfoil": "NF", "non-foil": "NF", "none": "NF",
    "false": "NF", "no": "NF", "": "NF",
    "foil": "FO", "true": "FO", "yes": "FO",
    "etched": "EF", "etched foil": "EF",
}

# Scryfall language codes (in older batch CSVs) and names -> Mana Pool language_id.
LANGUAGE_MAP = {
    "en": "EN", "ja": "JA", "jp": "JA", "fr": "FR", "it": "IT", "de": "DE",
    "es": "ES", "sp": "ES", "ar": "AR", "zhs": "CS", "zht": "CT", "grc": "EL",
    "he": "HE", "ko": "KO", "la": "LA", "ph": "PH", "pt": "PT", "ru": "RU",
    "sa": "SA", "qya": "QYA", "dw": "DW",
    "english": "EN", "japanese": "JA", "french": "FR", "italian": "IT",
    "german": "DE", "spanish": "ES", "korean": "KO", "russian": "RU",
    "portuguese": "PT", "chinese simplified": "CS", "chinese traditional": "CT",
}
MP_LANGUAGES = set(LANGUAGE_MAP.values())
SAFE_LABEL = re.compile(r"B[0-9]{3}")
TOKEN_RE = re.compile(r"mpat_\S+")


def scrub(text: object) -> str:
    """Never let a token reach a log, a report or a traceback."""
    return TOKEN_RE.sub("mpat_[REDACTED]", str(text))


def die(msg: str) -> "NoReturn":  # noqa: F821
    print(f"error: {scrub(msg)}", file=sys.stderr)
    raise SystemExit(1)


# ---------------------------------------------------------------------------
# Input
# ---------------------------------------------------------------------------

CANON = {
    "name": "name", "set code": "set",
    "collector number": "number", "foil": "foil", "quantity": "quantity",
    "scryfall id": "scryfall_id", "purchase price": "price",
    "condition": "condition", "language": "language",
    "box position": "position",
}
REQUIRED = {"scryfall_id", "quantity", "condition", "foil", "language", "price"}


def read_rows(path: Path) -> list[dict[str, str]]:
    with path.open(newline="", encoding="utf-8-sig") as fh:
        reader = csv.DictReader(fh)
        if not reader.fieldnames:
            die(f"{path} has no header row")
        mapped = {}
        for raw in reader.fieldnames:
            key = CANON.get(raw.strip().lower())
            if key:
                mapped[raw] = key
        missing = REQUIRED - set(mapped.values())
        if missing and "your price" in {f.strip().lower() for f in reader.fieldnames}:
            die(f"{path} is a SortSwift export, not a batch CSV. Run "
                f"py mp_getting_prices.py {path} first: it checks the prices and "
                "writes the batch CSV this script reads")
        if missing:
            die(
                f"{path} is missing required column(s): {', '.join(sorted(missing))}\n"
                f"       saw: {', '.join(reader.fieldnames)}"
            )
        rows = []
        for n, row in enumerate(reader, start=2):      # 2 = first data line
            out = {"_line": str(n)}
            for raw, key in mapped.items():
                out[key] = (row.get(raw) or "").strip()
            rows.append(out)
        return rows


def parse_cents(value: str) -> int | None:
    cleaned = value.replace("$", "").replace(",", "").strip()
    if not cleaned:
        return None
    try:
        return int(round(float(cleaned) * 100))
    except ValueError:
        return None


def parse_positions(value: str) -> list[int]:
    """The "Box position" column: the card's slot(s) in its box, 1 = first
    card in the box. "7" or, for a row of 2 copies, "7 8". Empty: unknown."""
    return [int(t) for t in value.replace(",", " ").split() if t.isdigit() and int(t) > 0]


def map_row(row: dict[str, str], args) -> tuple[dict | None, dict | None]:
    """One CSV row -> one API item, or one exclusion with a reason."""

    def reject(reason: str, detail: str = "") -> tuple[None, dict]:
        return None, {
            "line": row["_line"], "name": row.get("name", ""),
            "set": row.get("set", ""), "number": row.get("number", ""),
            "reason": reason, "detail": detail,
        }

    sid = row["scryfall_id"]
    try:
        uuid.UUID(sid)
    except (ValueError, AttributeError):
        return reject("bad_scryfall_id", sid or "(empty)")

    raw_cond = row["condition"].strip().lower().replace("-", "_")
    raw_cond = CONDITION_ALIASES.get(raw_cond, raw_cond)
    if row["condition"].strip().upper() in MP_CONDITIONS:
        condition = row["condition"].strip().upper()    # already a MP grade
    elif raw_cond in CONDITION_MAP:
        condition = CONDITION_MAP[raw_cond]
    else:
        return reject("unknown_condition", row["condition"])

    raw_finish = row["foil"].strip().lower()
    if raw_finish.upper() in {"NF", "FO", "EF"}:
        finish = raw_finish.upper()
    elif raw_finish in FINISH_MAP:
        finish = FINISH_MAP[raw_finish]
    else:
        return reject("unknown_finish", row["foil"])

    raw_lang = row["language"].strip().lower()
    if row["language"].strip().upper() in MP_LANGUAGES:
        language = row["language"].strip().upper()
    elif raw_lang in LANGUAGE_MAP:
        language = LANGUAGE_MAP[raw_lang]
    else:
        return reject("unknown_language", row["language"])

    try:
        quantity = int(row["quantity"] or 0)
    except ValueError:
        return reject("bad_quantity", row["quantity"])
    if quantity < 1:
        return reject("bad_quantity", row["quantity"])
    if quantity > MAX_QUANTITY:
        return reject("quantity_too_large", row["quantity"])

    cents = parse_cents(row["price"])
    if cents is None:
        return reject("no_price", row["price"] or "(empty)")
    if cents <= 0:
        return reject("zero_price", row["price"])
    cents = min(cents, MAX_PRICE_CENTS)

    if cents < args.min_price_cents:
        # Phase 3: below the handling-time floor the card is bulk, not a
        # listing. Excluded, not clamped up to the floor.
        return reject("below_floor", f"{cents}c < {args.min_price_cents}c")

    item = {
        "scryfall_id": sid,
        "language_id": language,
        "finish_id": finish,
        "condition_id": condition,
        # Repricing writes price and leaves quantity alone: quantity is
        # absolute, and Mana Pool owns it. Never the other way round.
        "price_cents": cents,
        "quantity": None if args.price_only else quantity,
    }
    return {
        "item": item, "line": row["_line"],
        "name": row.get("name", ""), "set": row.get("set", ""),
        "number": row.get("number", ""), "quantity": quantity,
        "price_cents": cents, "positions": parse_positions(row.get("position", "")),
    }, None


def key_of(item: dict) -> tuple:
    return (
        item["scryfall_id"], item["language_id"],
        item["finish_id"], item["condition_id"],
    )


def confirmed_keys(body: dict) -> set[tuple]:
    """Tuples Mana Pool says it wrote: the singles in an upsert's inventory[].

    A 200 can carry an empty inventory[] AND an empty skipped[]: on 2026-10-23
    a chunk holding one FO listing for a card with no foil printing came back
    exactly like that, and none of its 90-odd items landed. So "not in
    skipped[]" does not mean landed; only inventory[] does.
    """
    keys = set()
    for entry in body.get("inventory", []):
        single = (entry.get("product") or {}).get("single") or {}
        if all(single.get(f) for f in ("scryfall_id", "language_id", "finish_id", "condition_id")):
            keys.add((single["scryfall_id"], single["language_id"],
                      single["finish_id"], single["condition_id"]))
    return keys


def aggregate(mapped: list[dict], price_only: bool) -> tuple[list[dict], int]:
    """Mana Pool holds one entry per (card, language, finish, condition).

    Two CSV rows for the same tuple are the same listing, and quantity is
    absolute -- sending both would leave only the last one's count. Merge them.
    """
    merged: dict[tuple, dict] = {}
    collisions = 0
    for rec in mapped:
        k = key_of(rec["item"])
        if k in merged:
            collisions += 1
            prev = merged[k]
            prev["quantity"] += rec["quantity"]
            prev["positions"] = prev.get("positions", []) + rec.get("positions", [])
            prev["price_cents"] = max(prev["price_cents"], rec["price_cents"])
            prev["item"]["price_cents"] = prev["price_cents"]
            if not price_only:
                prev["item"]["quantity"] = prev["quantity"]
        else:
            merged[k] = rec
    return list(merged.values()), collisions


def assign_external_ids(records: list[dict], override: str | None,
                        fallback: str | None = None) -> None:
    """Sequence within the batch.

    Readable at pick time, unique per entry, and it reveals nothing. Sequence
    follows CSV order, so re-exporting after adding cards renumbers; that is
    what the custom_external_id_conflict path below is for.

    The label is --batch, else `fallback` (the CSV's filename stem), so
    batches/B001.csv is labelled B001.

    A batch CSV with a "Box position" column (written from SortSwift exports)
    numbers each listing by the card's slot in the box instead: B282-0001 is
    the first card in the box. A listing merged from several rows takes its
    lowest slot. A row with no position gets a number after the box's last
    slot, so no two listings share an id.
    """
    if not records:
        return
    label = (override or fallback or "").strip()
    if not SAFE_LABEL.fullmatch(label):
        die(
            f"bad batch label {label!r}: must be B plus 3 digits, e.g. B012.\n"
            "       custom_external_id is PUBLIC to every Mana Pool API user, and the\n"
            "       ledger matches batch_id by exact text, so nothing else is accepted.\n"
            "       Rename the file (B012.csv) or pass --batch B012."
        )
    counter = max((p for rec in records for p in rec.get("positions") or []), default=0)
    for rec in records:
        if rec.get("positions"):
            rec["external_id"] = f"{label}-{min(rec['positions']):04d}"
        else:
            counter += 1
            rec["external_id"] = f"{label}-{counter:04d}"
        rec["item"]["custom_external_id"] = rec["external_id"]


# ---------------------------------------------------------------------------
# API
# ---------------------------------------------------------------------------

def load_auth(env_file: str | None) -> tuple[str, str]:
    email = os.environ.get("MANAPOOL_EMAIL", "")
    token = os.environ.get("MANAPOOL_TOKEN", "")
    if (not email or not token) and env_file:
        path = Path(env_file)
        if path.is_file():
            for line in path.read_text(encoding="utf-8").splitlines():
                line = line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                k, v = line.split("=", 1)
                v = v.strip().strip('"').strip("'")
                if k.strip() == "MANAPOOL_EMAIL" and not email:
                    email = v
                elif k.strip() == "MANAPOOL_TOKEN" and not token:
                    token = v
    if not email or not token:
        die(
            "no credentials. Set MANAPOOL_EMAIL and MANAPOOL_TOKEN, or point\n"
            "       --env-file at a file holding them (default "
            f"{DEFAULT_ENV_FILE})."
        )
    return email, token


def request(method: str, url: str, auth: tuple[str, str],
            payload: object | None = None) -> tuple[int, dict]:
    """One call, with the two auth headers. Retries 429 and 5xx, 3 attempts."""
    email, token = auth
    body = json.dumps(payload).encode() if payload is not None else None
    headers = {
        "X-ManaPool-Email": email,
        "X-ManaPool-Access-Token": token,
        "Accept": "application/json",
        "User-Agent": "mp_intake/1.0",
    }
    if body is not None:
        headers["Content-Type"] = "application/json"

    last = ""
    for attempt, pause in enumerate(BACKOFF, start=1):
        req = urllib.request.Request(url, data=body, method=method, headers=headers)
        try:
            with urllib.request.urlopen(req, timeout=60) as resp:
                raw = resp.read().decode("utf-8", "replace")
                return resp.status, (json.loads(raw) if raw else {})
        except urllib.error.HTTPError as exc:
            detail = exc.read().decode("utf-8", "replace")[:400]
            last = f"HTTP {exc.code}: {detail}"
            if exc.code == 404:
                return 404, {}
            if exc.code == 429:
                # Read the header rather than hardcoding a rate.
                wait = pause
                hdr = exc.headers.get("Retry-After")
                if hdr:
                    try:
                        wait = max(wait, int(float(hdr)))
                    except ValueError:
                        pass
                if attempt < len(BACKOFF):
                    print(f"  429, waiting {wait}s (Retry-After)", flush=True)
                    time.sleep(wait)
                    continue
            elif 500 <= exc.code < 600 and attempt < len(BACKOFF):
                print(f"  HTTP {exc.code}, retrying in {pause}s", flush=True)
                time.sleep(pause)
                continue
            break
        except urllib.error.URLError as exc:
            last = f"network error: {exc.reason}"
            if attempt < len(BACKOFF):
                print(f"  {scrub(last)}, retrying in {pause}s", flush=True)
                time.sleep(pause)
                continue
            break
    die(f"{method} {url} failed after {len(BACKOFF)} attempts -- {last}")


def map_key(key: tuple) -> str:
    return "|".join(key)


def load_batch_map(path: Path) -> dict:
    """{"<scryfall_id>|<lang>|<finish>|<cond>": {"name", "set", "number",
    "batches": {"B001": 1, "B004": 2}}} -- copies each batch has put on Mana Pool.

    Mana Pool keeps ONE entry per tuple with ONE absolute quantity and ONE
    custom_external_id, so a card scanned into two batches is one listing. This
    file is the only record of which boxes hold its copies, and it is what makes
    --apply additive and safe to re-run: a batch only ever adds the copies it
    has not added before. Written by --apply and by mp_reconcile.py.

    An optional "sold": {"B001": 1} counts copies pulled from a box. "batches"
    keeps counting them, so --apply still never relists them; mp_notify.py
    writes "sold" as it posts orders and subtracts it to send you only to boxes
    that still hold a copy.
    """
    if path.is_file():
        return json.loads(path.read_text(encoding="utf-8"))
    return {}


def save_batch_map(path: Path, data: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(dict(sorted(data.items())), indent=1), encoding="utf-8")
    tmp.replace(path)


def fetch_live(auth: tuple[str, str]) -> dict[tuple, dict]:
    live: dict[tuple, dict] = {}
    cursor = None
    while True:
        query = {"type": "mtg_single", "limit": 1000}
        if cursor:
            query["cursor"] = cursor
        status, body = request(
            "GET", f"{API}/seller/inventory?{urllib.parse.urlencode(query)}", auth)
        if status != 200:
            die(f"GET /seller/inventory -> {status}; refusing to write quantities blind")
        for entry in body.get("inventory", []):
            single = (entry.get("product") or {}).get("single")
            if not single:
                continue
            key = (single["scryfall_id"], single["language_id"],
                   single["finish_id"], single["condition_id"])
            live[key] = entry
        cursor = (body.get("pagination") or {}).get("next_cursor")
        if not cursor:
            return live


def plan_additive(records: list[dict], live: dict[tuple, dict],
                  bmap: dict) -> tuple[list[dict], int, int]:
    send, done, added = [], 0, 0
    for rec in records:
        item = rec["item"]
        label = rec["external_id"][:4]
        entry = bmap.get(map_key(key_of(item)), {})
        delta = rec["quantity"] - int(entry.get("batches", {}).get(label, 0))
        if delta <= 0:
            if delta < 0:
                print(f"  NOTE {rec['external_id']} {rec['name']}: CSV has fewer copies "
                      f"than {label} already listed; not reducing. Fix by hand.")
            done += 1
            continue
        cur = live.get(key_of(item))
        have = int(cur.get("quantity") or 0) if cur else 0
        item["quantity"] = min(have + delta, MAX_QUANTITY)
        if cur and cur.get("custom_external_id"):
            item.pop("custom_external_id", None)
            rec["kept_tag"] = cur["custom_external_id"]
        if cur:
            added += 1
        rec["new"] = not cur
        rec["delta"] = delta
        send.append(rec)
    return send, done, added


def record_landed(bmap: dict, rec: dict) -> None:
    item = rec["item"]
    entry = bmap.setdefault(map_key(key_of(item)), {
        "name": rec["name"], "set": rec["set"], "number": rec["number"], "batches": {}})
    label = rec["external_id"][:4]
    entry["batches"][label] = int(entry["batches"].get(label, 0)) + rec["delta"]


def resolve_conflict(rec: dict, auth: tuple[str, str]) -> tuple[bool, str]:
    """A custom_external_id another entry already uses. Re-send without one.

    The quantity is already the absolute target from plan_additive() (live +
    this batch's new copies), so it is re-sent as is: no second read-add.
    """
    item = rec["item"]
    if item.get("quantity") is None:
        # This path writes a quantity, so it must never be
        # reachable from --price-only. Mana Pool owns quantity.
        return False, "refusing to write quantity during a price-only run"
    retry = {k: v for k, v in item.items() if k != "custom_external_id"}
    _, result = request("POST", UPSERT, auth, [retry])
    if result.get("skipped"):
        return False, result["skipped"][0].get("reason", "unknown")
    if key_of(item) not in confirmed_keys(result):
        return False, "re-sent untagged, but Mana Pool did not confirm it"
    return True, f"re-sent untagged, quantity {retry['quantity']}"


# ---------------------------------------------------------------------------

def write_report(path: Path, rows: list[dict], fields: list[str]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=fields, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


def resolve_csv(path: Path) -> Path:
    """Accept a real path, or a batch name looked up in batches/."""
    if path.is_file():
        return path
    for cand in (BATCH_DIR / path.name, BATCH_DIR / f"{path.name}.csv"):
        if cand.is_file():
            return cand
    die(f"no such file: {path} (also looked in {BATCH_DIR})")


LXC_HOST, LXC_CT, LXC_HOME = "proxmox", 102, "/home/trader/magic"
# Run on the LXC with the batch labels as arguments: how many listings
# mp_notify.py tags with each batch. No quotes in it, so it passes through
# ssh, pct and su -c unchanged.
TAG_COUNT = ("import sys, mp_notify as n; t = n.load_tags(n.BATCH_DIR); "
             "print(*[sum(1 for v in t.values() if b in v) for b in sys.argv[1:]])")


def tag_counts(labels: list[str]) -> list[int]:
    """Listings mp_notify.py tags with each batch here on the PC."""
    import mp_notify     # here, not at the top: mp_notify imports this module
    tags = mp_notify.load_tags(BATCH_DIR)
    return [sum(1 for v in tags.values() if b in v) for b in labels]


def verify_lxc(labels: list[str]) -> int:
    """After a sync: check that mp_notify.py on the LXC reads each batch and
    tags as many listings with it as the PC does, so its Slack pull lists
    name the batch. 0 when every batch matches."""
    if not labels:
        return 0
    want = tag_counts(labels)
    remote = (f"pct exec {LXC_CT} -- su trader -c 'cd {LXC_HOME} && "
              f"python3 -c \"{TAG_COUNT}\" {' '.join(labels)}'")
    try:
        res = subprocess.run(["ssh", "-o", "BatchMode=yes", LXC_HOST, remote],
                             capture_output=True, text=True, timeout=120)
        got = [int(n) for n in res.stdout.split()]
    except (subprocess.TimeoutExpired, OSError, ValueError):
        res, got = None, []
    if res is None or res.returncode or len(got) != len(labels):
        detail = (res.stderr.strip().splitlines() or ["no answer"])[-1] if res else "no answer"
        print(f"LXC check FAILED: could not read the batch tags on CT {LXC_CT} ({scrub(detail)})",
              file=sys.stderr)
        return 1
    bad = 0
    for label, mine, theirs in zip(labels, want, got):
        if mine and mine == theirs:
            print(f"LXC check: {label} is on CT {LXC_CT}, {theirs} listings tagged for Slack")
        else:
            bad += 1
            print(f"LXC check FAILED: {label} has {theirs} listings tagged on CT {LXC_CT}, "
                  f"{mine} on this PC", file=sys.stderr)
    return 1 if bad else 0


# A sync or ledger booking that still fails after its tries is kept here, and
# the next --apply (or py mp_getting_prices.py) does it first, by itself: no
# command to type. {"lxc": [batch labels to check], "ledger": [{"purchase":
# "P004", "labels": [...]}]}
PENDING_FILE = DEFAULT_OUT_DIR / "intake-pending.json"
SYNC_WAITS = (10, 30)     # seconds before the 2nd and 3rd sync try


def load_pending() -> dict:
    try:
        data = json.loads(PENDING_FILE.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        data = {}
    return {"lxc": list(data.get("lxc") or []), "ledger": list(data.get("ledger") or [])}


def save_pending(data: dict) -> None:
    if not data["lxc"] and not data["ledger"]:
        PENDING_FILE.unlink(missing_ok=True)
        return
    PENDING_FILE.parent.mkdir(parents=True, exist_ok=True)
    PENDING_FILE.write_text(json.dumps(data, indent=1), encoding="utf-8")


def sync_lxc(labels: list[str] | None = None) -> int:
    """Push batches/ to the Magic Orders LXC, then check the LXC tags each
    batch's listings (verify_lxc), with the batches an earlier sync left
    pending. Tries again by itself; if it still fails, the batches stay
    pending and the next --apply syncs them first. Non-zero on failure."""
    if os.name != "nt":
        print("LXC sync: skipped (tools/sync_lxc.ps1 runs on the Windows PC)")
        return 0
    pending = load_pending()
    if pending["lxc"]:
        print(f"\nLXC sync: {', '.join(pending['lxc'])} did not reach the LXC last time;"
              " syncing them now")
    labels = sorted(set(labels or []) | set(pending["lxc"]))
    tries = len(SYNC_WAITS) + 1
    for n in range(1, tries + 1):
        print(f"\nLXC sync: copying mp_intake.py, mp_notify.py and batches/ to CT {LXC_CT}"
              + (f" (try {n} of {tries})" if n > 1 else ""), flush=True)
        rc = subprocess.run(["powershell", "-NoProfile", "-File", str(SYNC_SCRIPT)]).returncode
        if rc:
            print(f"LXC sync FAILED (exit {rc})", file=sys.stderr)
        else:
            print("LXC synced: the Magic Orders container has this batch")
            rc = verify_lxc(labels)
        if not rc:
            if pending["lxc"]:
                pending["lxc"] = []
                save_pending(pending)
            return 0
        if n < tries:
            wait = SYNC_WAITS[n - 1]
            print(f"LXC sync: trying again in {wait} s", flush=True)
            time.sleep(wait)
    pending["lxc"] = labels
    save_pending(pending)
    print(f"LXC sync failed {tries} times. The listings are live; Slack pull lists may lack "
          f"{', '.join(labels) or 'this batch'} until the next sync. The next "
          "py mp_intake.py ... --apply or py mp_getting_prices.py syncs it first, by itself.",
          file=sys.stderr)
    return 1


def ledger_locked() -> bool:
    """True while Excel holds the ledger open, so add_batches.ps1 could not save."""
    if os.name != "nt" or not LEDGER.is_file():
        return False
    try:
        with LEDGER.open("r+b"):
            return False
    except PermissionError:
        return True


def wait_for_ledger() -> None:
    """Before posting: if Excel holds the ledger, ask the user to close it (at a
    terminal), or stop. Nothing is sent while the ledger cannot be saved."""
    while ledger_locked():
        if not (sys.stdin.isatty() and sys.stdout.isatty()):
            die(f"{LEDGER.name} is open in Excel. Close it and re-run "
                "(or pass --no-ledger to list without booking).")
        try:
            input(f"\n{LEDGER.name} is open in Excel. Close it there, then press Enter "
                  "(Ctrl+C to stop; nothing is sent yet) ")
        except (EOFError, KeyboardInterrupt):
            print()
            die("stopped: nothing sent")


def ledger_purchases(labels: list[str]) -> dict[str, str]:
    """purchase_id on the ledger's Batches sheet for each label ("" if the batch
    is not there or its purchase_id is blank). Windows only, like the ledger."""
    found = {label: "" for label in labels}
    if os.name != "nt" or not LEDGER.is_file():
        return found
    import openpyxl
    # read_only keeps the file open until close(); Excel then cannot save the
    # ledger in add_batches.ps1 and drops out with RPC_E_DISCONNECTED.
    wb = openpyxl.load_workbook(LEDGER, read_only=True)
    try:
        for batch, purchase, *_ in wb["Batches"].iter_rows(min_row=2, max_col=2,
                                                           values_only=True):
            if batch in found:
                found[batch] = str(purchase or "").strip()
    finally:
        wb.close()
    return found


def add_to_ledger(purchase: str, labels: list[str], apply: bool) -> int:
    """Book the batches on the ledger under `purchase` ("" leaves purchase_id
    blank), or refresh their card count and market if already there. Returns
    the script's exit code."""
    if os.name != "nt":
        print("ledger: skipped (ledger/add_batches.ps1 needs Excel on the Windows PC)")
        return 0
    batches = ",".join(labels)
    under = f" under {purchase}" if purchase else ""
    print(f"\nledger: {'booking' if apply else 'dry run for'} {batches}{under}", flush=True)
    cmd = ["powershell", "-NoProfile", "-File", str(LEDGER_SCRIPT), "-Batch", batches]
    if purchase:
        cmd += ["-PurchaseId", purchase]
    if apply:
        cmd.append("-Apply")
    rc = subprocess.run(cmd).returncode
    if rc and apply:
        print(f"ledger: add_batches.ps1 failed (exit {rc}); trying again", file=sys.stderr)
        if ledger_locked() and sys.stdin.isatty() and sys.stdout.isatty():
            wait_for_ledger()
        else:
            time.sleep(5)
        rc = subprocess.run(cmd).returncode
    if apply:
        pending = load_pending()
        left = [e for e in pending["ledger"]
                if not (e.get("purchase", "") == purchase and set(e["labels"]) <= set(labels))]
        if rc:
            left.append({"purchase": purchase, "labels": labels})
            print(f"ledger: booking {batches} failed (exit {rc}). The listings are live. The "
                  "next py mp_intake.py ... --apply or py mp_getting_prices.py books it "
                  "first, by itself (close the ledger in Excel before then).", file=sys.stderr)
        if left != pending["ledger"]:
            pending["ledger"] = left
            save_pending(pending)
    return rc


def book_pending_ledger(args) -> int:
    """Book what an earlier run could not put on the ledger. 0 when all went."""
    if args.no_ledger or args.price_only or os.name != "nt":
        return 0
    rc = 0
    for entry in load_pending()["ledger"]:
        print(f"\nledger: {', '.join(entry['labels'])} were not booked last time; booking now")
        rc |= add_to_ledger(entry.get("purchase", ""), entry["labels"], True)
    return rc


def scan_purchase() -> str:
    """The purchase id in the ledger's Reference!B34 ("Purchase ID for scans"),
    "" when it is empty or not P plus 3 digits. Windows only, like the ledger."""
    if os.name != "nt" or not LEDGER.is_file():
        return ""
    import openpyxl
    sheet, cell = PURCHASE_CELL
    wb = openpyxl.load_workbook(LEDGER, read_only=True, data_only=True)
    try:
        value = wb[sheet][cell].value if sheet in wb.sheetnames else None
    finally:
        wb.close()
    text = str(value or "").strip().upper()
    if re.fullmatch(r"P?\d{1,3}", text):
        text = f"P{int(text.lstrip('P')):03d}"
    if text and not SAFE_PURCHASE.fullmatch(text):
        print(f"ledger: {LEDGER.name} {sheet}!{cell} is {value!r}, not a purchase id "
              "(P plus 3 digits, e.g. P004); not used")
        return ""
    return text


def book_ledger(args, labels: list[str]) -> int:
    """After an --apply: book the batches on the ledger under --purchase, or,
    for batches the ledger has no purchase id for, the one in Reference!B34."""
    pending = book_pending_ledger(args)
    if args.no_ledger or args.price_only or not labels:
        return pending
    purchase = args.purchase or ""
    if not purchase and os.name == "nt":
        missing = [b for b, p in ledger_purchases(labels).items() if not p]
        if missing:
            purchase = scan_purchase()
            where = f"{LEDGER.name} {'!'.join(PURCHASE_CELL)}"
            if purchase:
                print(f"ledger: purchase id {purchase} for {', '.join(missing)}, from {where}")
            else:
                print(f"ledger: {where} is empty, so purchase_id is left blank "
                      "(highlighted) to type in on the Batches sheet")
    return add_to_ledger(purchase, labels, True) | pending


def batch_paths(specs: list[str]) -> list[Path]:
    """CSV paths, bare batch names, ranges and lists -> batch CSVs, in order.

    `B012`, `batches/B012.csv`, `B059-B063`, `B001,B004` and `B059 - B063`
    all work. A batch in a range with no CSV is reported and left out.
    """
    from mp_batch_value import parse
    paths: list[Path] = []
    try:
        names = parse(" ".join(specs))
    except ValueError:
        names = []
    if len(names) == 1:
        paths.append(resolve_csv(Path(specs[0])))
    elif names:
        for name in names:
            cand = BATCH_DIR / f"{name}.csv"
            if cand.is_file():
                paths.append(cand)
            else:
                print(f"{name}: no file at {cand} (left out)")
    else:
        paths = [resolve_csv(Path(spec)) for spec in specs]
    seen: set[Path] = set()
    out = []
    for path in paths:
        if path.resolve() not in seen:
            seen.add(path.resolve())
            out.append(path)
    if not out:
        die("no batch CSV found")
    return out


def prepare(path: Path, args, bmap: dict) -> dict:
    """Dry run of one batch: map, price, report. Sends nothing."""
    rows = read_rows(path)
    if args.limit:
        rows = rows[: args.limit]

    mapped, excluded = [], []
    for row in rows:
        rec, bad = map_row(row, args)
        (mapped if rec else excluded).append(rec or bad)

    records, collisions = aggregate(mapped, args.price_only)
    if not args.price_only:
        assign_external_ids(records, args.batch, path.stem)

    stem = path.stem
    print(f"{path}: {len(rows)} rows -> {len(records)} listings, "
          f"{len(excluded)} excluded"
          + (f", {collisions} merged into existing tuples" if collisions else ""))

    if excluded:
        by_reason: dict[str, int] = {}
        for bad in excluded:
            by_reason[bad["reason"]] = by_reason.get(bad["reason"], 0) + 1
        for reason, count in sorted(by_reason.items(), key=lambda kv: -kv[1]):
            print(f"  excluded {count:>5}  {reason}")
        unknown = sorted({
            bad["detail"] for bad in excluded
            if bad["reason"] in {"unknown_finish", "unknown_condition", "unknown_language"}
        })
        if unknown:
            print("  NOTE: unrecognised source values -- add them to the maps at the"
                  f" top of this file: {', '.join(repr(u) for u in unknown)}")
        write_report(
            args.out_dir / f"{stem}-excluded.csv", excluded,
            ["line", "name", "set", "number", "reason", "detail"],
        )

    cards = sum(r["quantity"] for r in records)
    value = sum(r["price_cents"] * r["quantity"] for r in records)
    # Copies the batch map says this batch already put on Mana Pool: what an
    # --apply would skip. Read from the local map, so the dry run stays offline.
    already = 0
    if not args.price_only:
        for r in records:
            entry = bmap.get(map_key(key_of(r["item"])), {})
            already += min(r["quantity"],
                           int(entry.get("batches", {}).get(r["external_id"][:4], 0)))
    if records:
        print(f"  {cards} cards, list value ${value / 100:,.2f}"
              + (f"; {already} of them already listed by this batch" if already else ""))
        write_report(
            args.out_dir / "plan" / f"{stem}-plan.csv",
            [{**r, **r["item"]} for r in records],
            ["external_id", "name", "set", "number", "condition_id", "finish_id",
             "language_id", "quantity", "price_cents", "scryfall_id", "line"],
        )
        print(f"  reports in {args.out_dir}/ (plan in plan/)")

    labels = sorted({r["external_id"][:4] for r in records if r.get("external_id")})
    return {"stem": stem, "records": records, "excluded": excluded, "cards": cards,
            "value": value, "already": already, "labels": labels}


def summarize(preps: list[dict]) -> None:
    """One line per batch, then a total: the range at a glance before applying."""
    print()
    for p in preps:
        note = f"   {p['already']} already listed" if p["already"] else ""
        print(f"  {p['stem']:<6} {len(p['records']):>4} listings  {p['cards']:>4} cards  "
              f"${p['value'] / 100:>9,.2f}  {len(p['excluded']):>3} excluded{note}")
    print(f"  {'-' * 56}")
    already = sum(p["already"] for p in preps)
    print(f"  Total  {sum(len(p['records']) for p in preps):>4} listings  "
          f"{sum(p['cards'] for p in preps):>4} cards  "
          f"${sum(p['value'] for p in preps) / 100:>9,.2f}  "
          f"{sum(len(p['excluded']) for p in preps):>3} excluded"
          + (f"   {already} already listed" if already else "")
          + f"  ({len(preps)} batches)")


def confirm(question: str) -> bool:
    """y/N at the terminal. False when nobody is there to answer (cron, tests)."""
    if not (sys.stdin.isatty() and sys.stdout.isatty()):
        return False
    try:
        return input(f"\n{question} [y/N] ").strip().lower() in {"y", "yes"}
    except (EOFError, KeyboardInterrupt):
        print()
        return False


def send(prep: dict, args, auth: tuple[str, str], bmap: dict) -> tuple[bool, bool]:
    """POST one batch. Returns (posted anything, anything skipped).

    Each batch is sent on its own, after a fresh read of the live inventory, so
    a card in two batches of a range adds both boxes' copies, and each box is
    booked under its own label in the batch map.
    """
    records, stem = prep["records"], prep["stem"]
    print(f"\n== {stem} ==")
    landed, skipped, conflicts_fixed = 0, [], 0
    landed_recs: list[dict] = []
    if not args.price_only:
        live = fetch_live(auth)
        records, done, added = plan_additive(records, live, bmap)
        stocked = [e for e in live.values() if e.get("quantity", 0) > 0]
        print(f"  live inventory read: {len(stocked)} listings, "
              f"{sum(e['quantity'] for e in stocked)} cards. {done} already listed by "
              f"this batch (not sent), {added} add to an existing listing, "
              f"{len(records) - added} new.")
        if not records:
            print("nothing new to send.")
            return False, False
    by_key = {key_of(r["item"]): r for r in records}

    for start in range(0, len(records), args.batch_size):
        chunk = records[start : start + args.batch_size]
        payload = [r["item"] for r in chunk]
        print(f"POST {len(payload)} items "
              f"({start + 1}-{start + len(chunk)} of {len(records)})", flush=True)
        _, body = request("POST", UPSERT, auth, payload)

        # A 200 is partial success. What landed is inventory[]; skipped[] says
        # why some did not; anything in neither was dropped without a word.
        confirmed = confirmed_keys(body)
        failed = {(e.get("scryfall_id"), e.get("language_id"), e.get("finish_id"),
                   e.get("condition_id")) for e in body.get("skipped", [])}
        for r in chunk:
            key = key_of(r["item"])
            if key in confirmed:
                landed += 1
                if not args.price_only:
                    record_landed(bmap, r)
                    landed_recs.append(r)
            elif key not in failed:
                skipped.append({
                    "scryfall_id": key[0], "language_id": key[1],
                    "finish_id": key[2], "condition_id": key[3],
                    "reason": "not_confirmed",
                    "detail": "200, but in neither inventory[] nor skipped[]; often a "
                              "finish the printing does not have (FO with no foil printing)",
                    "name": r["name"], "set": r["set"], "number": r["number"],
                    "external_id": r.get("external_id", ""),
                })
        for entry in body.get("skipped", []):
            reason = entry.get("reason", "unknown")
            rec = by_key.get((
                entry.get("scryfall_id"), entry.get("language_id"),
                entry.get("finish_id"), entry.get("condition_id"),
            ))
            if reason == "custom_external_id_conflict" and rec and not args.price_only:
                ok, note = resolve_conflict(rec, auth)
                if ok:
                    conflicts_fixed += 1
                    landed += 1
                    record_landed(bmap, rec)
                    landed_recs.append(rec)
                    print(f"  conflict resolved {rec.get('external_id', '?')}: {note}")
                    continue
                entry["detail"] = f"conflict retry failed: {note}"
            elif reason == "custom_external_id_conflict":
                entry["detail"] = "conflict during --price-only; not retried"
            elif reason == "ambiguous_scryfall_id":
                entry["detail"] = "resolve via product_id"
            if rec:
                entry["name"] = rec["name"]
                entry["set"] = rec["set"]
                entry["number"] = rec["number"]
                entry["external_id"] = rec.get("external_id", "")
            skipped.append(entry)

    if not args.price_only:
        # Saved after every batch, so a failure later in a range loses nothing.
        save_batch_map(args.map_file, bmap)
        print(f"  batch map updated: {args.map_file}")

    print(f"\nlanded {landed} / {len(records)}"
          + (f" ({conflicts_fixed} after resolving external-id conflicts)"
             if conflicts_fixed else ""))
    if not args.price_only:
        new = sum(1 for r in landed_recs if r["new"])
        cards = sum(r["delta"] for r in landed_recs)
        print(f"  {new} new listings, {len(landed_recs) - new} added to existing "
              f"listings; {cards} cards posted to Mana Pool")

    if skipped:
        dead = args.out_dir / f"{stem}-skipped.json"
        dead.parent.mkdir(parents=True, exist_ok=True)
        dead.write_text(json.dumps(skipped, indent=2), encoding="utf-8")
        counts: dict[str, int] = {}
        for entry in skipped:
            reason = entry.get("reason", "unknown")
            counts[reason] = counts.get(reason, 0) + 1
        for reason, count in sorted(counts.items(), key=lambda kv: -kv[1]):
            print(f"  skipped {count:>5}  {reason}")
        print(f"  dead letters: {dead}")
    return True, bool(skipped)


def main() -> int:
    ap = argparse.ArgumentParser(
        description="Batch CSV -> Mana Pool listings.",
        epilog="Nothing is sent without --apply or a y at the prompt. "
               "See docs/intake-runbook.md.",
    )
    ap.add_argument("csv", nargs="+",
                    help="batch CSV(s) from mp_getting_prices.py; a bare name like B001 is "
                         "looked up in batches/, and a range (B059-B063) or list "
                         "(B001,B004) does several batches")
    ap.add_argument("--apply", action="store_true",
                    help="actually POST without asking; without it the run is a dry "
                         "run that asks y/N at the end (only at a terminal)")
    ap.add_argument("--batch", metavar="B012",
                    help="batch label (B + 3 digits), overriding the CSV's file name")
    ap.add_argument("--min-price-cents", type=int, default=15, metavar="CENTS",
                    help="handling-time floor; cheaper rows go to bulk (default 15)")
    ap.add_argument("--price-only", action="store_true",
                    help="send price with quantity null, for repricing")
    ap.add_argument("--batch-size", type=int, default=500,
                    help=f"items per request (default 500, max {MAX_ITEMS})")
    ap.add_argument("--limit", type=int, default=0,
                    help="only process the first N rows (use 1 for the round-trip test)")
    ap.add_argument("--env-file", default=str(DEFAULT_ENV_FILE),
                    help="file holding MANAPOOL_EMAIL / MANAPOOL_TOKEN "
                         "(default .manapool.env beside this script)")
    ap.add_argument("--out-dir", type=Path, default=DEFAULT_OUT_DIR,
                    help="where the reports go (default out/ beside this script)")
    ap.add_argument("--map-file", type=Path, default=DEFAULT_MAP_FILE,
                    help="which batches hold each listing's copies "
                         "(default batches/batch-map.json)")
    ap.add_argument("--no-sync", action="store_true",
                    help="after --apply, do not copy the batches to the Magic Orders LXC")
    ap.add_argument("--purchase", metavar="P004",
                    help="book the batches on the ledger's Batches sheet under this "
                         "purchase; without it an --apply uses the ledger's Reference!B34")
    ap.add_argument("--dry-run", action="store_true",
                    help="never send, and do not ask y/N (mp_getting_prices.py --dry-run)")
    ap.add_argument("--no-ledger", action="store_true",
                    help="after --apply, do not book or refresh the batches on the ledger")
    args = ap.parse_args()

    if not 1 <= args.batch_size <= MAX_ITEMS:
        die(f"--batch-size must be between 1 and {MAX_ITEMS}")
    if args.purchase and not SAFE_PURCHASE.fullmatch(args.purchase):
        die(f"bad --purchase {args.purchase!r}: must be P plus 3 digits, e.g. P004")
    if args.purchase and args.price_only:
        die("--purchase books a new batch; a --price-only run adds none")
    paths = batch_paths(args.csv)
    if args.batch and len(paths) > 1:
        die("--batch labels one CSV; a range takes each batch's label from its file")

    bmap = {} if args.price_only else load_batch_map(args.map_file)
    preps = []
    for path in paths:
        if len(paths) > 1:
            print()
        preps.append(prepare(path, args, bmap))
    if len(preps) > 1:
        summarize(preps)

    # Two files under one label would book two boxes as one in the batch map.
    owner: dict[str, str] = {}
    for p in preps:
        for label in p["labels"]:
            if label in owner:
                die(f"{owner[label]} and {p['stem']} both carry batch label {label} "
                    "(--batch?); each box needs its own label")
            owner[label] = p["stem"]
    labels = sorted(owner)
    if args.purchase and not labels:
        die("--purchase: no batch label to book (no listings in these CSVs)")

    if not any(p["records"] for p in preps):
        print("\nnothing to send.")
        if not args.apply or args.dry_run:
            return 0
        # Already listed, maybe before the ledger or the LXC knew: still book
        # and sync them.
        if not (args.no_ledger or args.price_only):
            wait_for_ledger()
        synced = sync_lxc(labels) if not (args.no_sync or args.price_only) else 0
        return 1 if book_ledger(args, labels) or synced else 0
    apply = args.apply and not args.dry_run
    if not apply and not args.dry_run:
        names = ", ".join(p["stem"] for p in preps if p["records"])
        what = "Reprice" if args.price_only else "Apply"
        apply = confirm(f"{what} {names} on Mana Pool"
                        + ("" if args.price_only or args.no_sync else " and sync the LXC")
                        + (f", and book them under {args.purchase}" if args.purchase else "")
                        + "?")
    if not apply:
        print("\ndry run -- nothing sent.")
        return add_to_ledger(args.purchase, labels, False) if args.purchase else 0
    # Mana Pool, the LXC and the ledger move together: do not post while the
    # ledger cannot be saved.
    if not (args.no_ledger or args.price_only):
        wait_for_ledger()

    auth = load_auth(args.env_file)
    posted, skipped = False, False
    for prep in preps:
        if not prep["records"]:
            continue
        p, s = send(prep, args, auth, bmap)
        posted, skipped = posted or p, skipped or s

    synced = (sync_lxc([] if args.price_only else labels)
              if (posted or not args.price_only) and not args.no_sync else 0)
    ledgered = book_ledger(args, labels)

    if posted:
        print("\nNext: audit before going live -- GET /seller/inventory/anomalies, "
              "spot-check\n'vs. Low Price' in the UI, and confirm three known-NM "
              "cards read NM.\nOnly then flip 'Singles are live'. (Runbook Phase 5.)")
    return 1 if skipped or synced or ledgered else 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except KeyboardInterrupt:
        raise SystemExit(130)
