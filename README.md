## Layout

```

mp_intake.py                     batch CSV -> condition remap -> bulk upsert
mp_notify.py                     new order -> #magic-orders alert (platform, cards, total); saves each order's boxes
mp_slackbot.py                   `pull` / `sort` typed in #manapool -> cards to pull, box order, with each order's #N
mp_print.py                      slip PDFs in printing/packing_slips -> split per order, then Epson: every slip (4x6), each its own job, then every untracked order's envelope (A7) in one job
mp_thanks.py                     thank-you cards in bulk on 2x4 sticker sheets, asks the start position, then how many
print.example.json               mp_print.py config template (copy to print.json, gitignored)
mp_getting_prices.py             SortSwift CSVs in batch_ingest/ -> price check against Mana Pool market, markup from the ledger's Reference!B33, you review prices/conditions/languages, then writes batches\B###.csv and runs mp_intake.py --apply (openpyxl)
batch_ingest/                    SortSwift exports waiting to be listed, one per batch (B280.csv, ...)
batches/sortswift/               each SortSwift export, name unchanged, kept after its batch is listed
```

## Scanning and pricing a batch: `mp_getting_prices.py`

Cards are scanned on a **Ricoh fi-8170** feeder scanner into **SortSwift**,
which identifies each printing and exports the stack as a CSV. Then Save each 
export in `batch_ingest/`, named for its batch (`B280.csv`, `B281.csv`, ...).


One run takes every batch within `batch_ingest/` and runs `mp_intake.py` to 
list and sync the cards to the LXC  and ledger. A file not named for a batch 
is skipped, and a batch that already has `batches/<batch>.csv` is left out.

- **Price check:** each card's `Your Price` is compared with Mana Pool's
  market price for its finish, both without markup. Every card where the two
  differ, or where Mana Pool has no market price, is flagged.
- **Markup:** the list price is Mana Pool's market price raised by
  `Reference!B33` in `manapool-investment-ledger.xlsx`, rounded up to the next
  cent. A card with no Mana Pool market price gets its CSV price raised the
  same way.
- **Review:** every card is listed, batch by batch. `y` sends. A batch and
  line (`B280 5`, or just `5` with one batch) changes that card's price (as
  typed, no markup), condition and language. `q` stops with nothing written.

On `y` it writes `batches/<batch>.csv` for each batch, with each card's slot
in the box (`Box position`; SortSwift exports the stack in reverse, so its
last row is slot 1). It copies each SortSwift CSV to `batches/sortswift/`
and runs `mp_intake.py B280,B281,... --apply`. When that finishes, the
SortSwift CSVs leave `batch_ingest/`. If a batch errors out, its CSVs stay,
and the next run sends that batch again. The purchase id comes from the
ledger's `Reference!B34`. Cards not found on Mana Pool are left out and
written to `out/<batch>-left-out.csv`. Any other argument (`--purchase P004`,
`--no-ledger`, ...) is passed to `mp_intake.py`.

`--dry-run` does all of that with nothing sent: no review question, batch
CSVs in `out/dry-run/` (`batches/` untouched), `mp_intake.py`'s dry run on
them, and no LXC sync or ledger change.

## Listing a batch: `mp_intake.py`

Takes a batch CSV written by `mp_getting_prices.py`, remaps the grades
honestly, and bulk-upserts to `POST /seller/inventory/scryfall_id`. Stdlib
only — no `pip install`. A raw SortSwift export is refused: run
`mp_getting_prices.py` on it first.
**Nothing is sent without `--apply` or a `y` at the prompt.**

**A range does several batches in one run.** `py mp_intake.py B059-B063` (or a
list, `B059,B061`) checks every batch, prints each one's report and a
one-line-per-batch summary with a total, then asks
`Apply B059, B060, ... on Mana Pool and sync the LXC? [y/N]`. A `y` sends the
batches one at a time, each after a fresh read of the live inventory and under
its own label in `batches/batch-map.json`, so a card in two boxes stays two
boxes. The LXC is synced once at the end, and `--purchase` books every batch in
the range. `--apply` sends without asking. The prompt only appears at a
terminal; piped or under cron, a run without `--apply` stays a dry run. The
summary's `already listed` column counts copies the batch map says the batch
has already put on Mana Pool, so a range that was applied before shows it
before anything is sent.

**`--apply` adds to the shelf; it never overwrites it.** Mana Pool keeps one
listing per `(card, language, finish, condition)` with one absolute quantity, and
a card scanned into two batches is that one listing. So `--apply` first reads
the live inventory (`GET /seller/inventory`), then sends
`live quantity + copies this batch has not added yet`. What each batch has
added is kept in `batches/batch-map.json`, which makes a re-run a no-op (it
prints `N already listed by this batch (not sent)`) and never relists a copy
that has sold. A listing that already has a batch tag keeps it; the map holds
the other boxes. Before 2026-10-14 the script sent the batch's own count
instead, and six overlapping batches left 286 of 447 cards listed.

Auth from `MANAPOOL_EMAIL` / `MANAPOOL_TOKEN`, or `--env-file` (default
`.manapool.env` in the repo root, gitignored). The token never reaches stdout, a report or a
traceback. A bare batch name (`B012`) is read from `batches/B012.csv`, and the
label comes from the filename. Reports land in `out/` beside the script (gitignored): `plan/<batch>-plan.csv` is what would be
sent, `-excluded.csv` is every row held back and why, `-skipped.json` is the
dead-letter queue read out of `skipped[]`. Exit status is non-zero if anything
was skipped, so cron notices.

**The condition map at the top of the script is a judgement call.**
`mp_getting_prices.py` uses the same table to read SortSwift's condition
text: Near Mint becomes `NM`, Lightly Played and Moderately Played both become
`MP` (the business plan says to grade one notch conservative), Heavily Played
becomes `HP` and Damaged becomes `DMG`. A grade already written as a Mana Pool
code (`NM`, `LP`, ...) passes through unchanged. Edit that table, never the
grades in SortSwift.


## Order alerts: `mp_notify.py`

Posts one short alert per new unshipped order to **#magic-orders** (incoming
webhook `MAGIC_ORDERS_WEBHOOK_URL`): the platform (Mana Pool or TCGplayer),
the card count and the order total. The emoji is the mailer:
:envelope: for a letter (`shipping_method` `first_class`, untracked), :package:
for anything tracked (bubble mailer or box). It starts with `@channel`
(`<!channel>`), so phones get a push even at Slack's default notify level,
which ignores webhook posts that carry no mention. Stdlib only.

The cards are not in the alert. Type in **#manapool**:

- **`pull`**: the bot asks how many orders to pull and shows how many are unshipped.
  Reply with a number, or `all`, within 10 minutes. The bot takes that many orders,
  oldest first. `pull 20` skips the question. The list has every copy of those
  orders, one **checkbox** each, never combined, in box order (batch, then slot):
  `1x Lightning Bolt (2XM #129) NM NF B282-0007`. Newer orders wait for the next `pull`.
- **`sort`**: the same lines in reverse order (the last card pulled is first), each a checkbox ending in its
  order **#N** (`→ #2`), #1 being the oldest unshipped order, with a key `#1 = <order> (<buyer>)`.
  `mp_print.py` numbers the slips and stickers the same way.

`pull` freezes the order set. It saves its orders, their #N and its lines in
`out/pull-snapshot.json` on CT 102. `sort` shows exactly those lines, and
`mp_print.py` prints slips and stickers only for those orders. An order that
comes in while you pull is on neither: `sort` says how many newer orders are
waiting, its slip stays in the folder unprinted, and the next `pull` takes it
in. `sort` before any pull asks for one. An order of the pull that has
shipped since drops off `sort`; the rest keep their #N.

`mp_slackbot.py` answers them. Tick a card as you pull or
sort it to keep your place: the bot saves each tick into the message
(`chat.update`), so it shows after a reload and on the phone. Checkboxes come
in groups of 10 (Slack's limit), and need Interactivity on in the app
(on since 2026-11-23; Socket Mode, so no Request URL). Each copy's box and
slot are replayed from the batch map, not read off the listing (a listing's
`custom_external_id` can name a batch that no longer holds the card). A card's
copies leave the shelf lowest batch first, then lowest slot; `"sold"` counts
the copies gone, and the unshipped orders booked in `out/sold-orders.json` hold
the last of those, oldest order first. So two orders of one card get two
slots, the same boxes the old per-order messages named. Copies on one batch CSV
row share a slot (no `Box position` per copy) and are counted instead:
`B243-0011 (1/8)`, `(2/8)`, ...

A card held in several boxes is pulled from the **lowest batch number first**,
and each copy gets its own tag (`B001-0023`, `B008-0028`). Once an order is
posted, those copies are booked as `"sold"` in `batches/batch-map.json`, so the
next order goes to the next box. `"batches"` keeps counting them, so
`mp_intake.py --apply` never relists them.



**TCGplayer orders come from email.** TCGplayer has no seller API, so each run
also reads the last 3 days of mail from `tcgplayer.com` in Gmail over IMAP
and posts a new-order email as `New order — TCGplayer · N cards · $total`.
It reads `[Gmail]/All Mail` read-only: nothing is marked read or moved. It
needs `GMAIL_USER` and `GMAIL_APP_PASSWORD` in `.manapool.env` (an app
password from myaccount.google.com/apppasswords, with 2-Step Verification on;
the spaces Google shows are dropped). Without them the check is skipped. The
app password reads the whole mailbox, so keep it in the env file only. Each
order is remembered as `tcg:<order number>` in `out/notify-seen.json`, so it
is posted once; a Slack or Gmail outage retries on the next run. A new-order
email is TCGplayer's "Your TCGplayer.com items of <card> have sold!" (or a
subject saying new order or sale, not shipped, refund, cancel, message or
payout) that carries an order number (`5B3F1DF3-77AD12-810E2`). Cards are the
sum of the quantities above each `Card/Near Mint` line (else of `Qty` /
`Quantity` figures), the total its last `Total` amount; one not found is left out of the
alert. :package: when the subtotal is over $49.99 or the email says
Expedited or Priority, else :envelope:. No batch-map booking and no ledger
import for TCGplayer. Run `--tcg-check` after the first real order to see what
the parser made of it.

### Where it runs: the Magic Orders container

Since 2026-10-18 it runs unattended on Proxmox CT 102 (hostname
`magic-orders`, Debian 13, user `trader`), from `/home/trader/magic`:

```
*/5 * * * * cd /home/trader/magic && flock -n .notify.lock python3 mp_notify.py --no-ledger >> notify.log 2>&1
```

- **The container owns `"sold"`.** It books every order it posts. Do not run
  `mp_notify.py` on the PC as well: the PC's batch map would book the same
  copies a second time. Run `--rebuild-sold` on the container.
- **Secrets are not synced.** `.manapool.env` was copied to
  `/home/trader/magic` by hand (mode 600). Besides the Mana Pool login it
  holds `MAGIC_ORDERS_WEBHOOK_URL`, `SLACK_BOT_TOKEN` (xoxb-) and
  `SLACK_APP_TOKEN` (xapp-), the last two from the Slack app *Manapool Bot*
  (api.slack.com/apps, app A0CL9DSJBCN: Socket Mode, bot scopes `chat:write`
  and `groups:history`, event `message.groups`, invited to #manapool).
- **The Slack bot** is the systemd service `mp-slackbot`
  (`tools/mp-slackbot.service`), running `mp_slackbot.py` in the venv
  `/home/trader/magic/.venv` (slack_sdk) as `trader`. Socket Mode is an
  outbound WebSocket, so it needs no public endpoint. Log:
  `ssh proxmox "pct exec 102 -- journalctl -u mp-slackbot -n 20"`.
- **Log:** `ssh proxmox "pct exec 102 -- su trader -c 'tail -20 /home/trader/magic/notify.log'"`.
  From Windows PowerShell, keep outer double quotes and inner single quotes.
  PowerShell 5.1 drops inner double quotes, and `su -c` then gets only the
  first word.
- **DNS:** the LAN DNS server `{Internal DNS IP}` does not answer this container.
  `/etc/dhcp/dhclient.conf` has
  `supersede domain-name-servers 8.8.8.8, {Internal DNS IP};`, or a reboot puts
  the dead server back and every run fails with
  `Temporary failure in name resolution`.
- The same container also runs the trading-research Databento download
  (weekdays 09:30 ET). It was named `trading-data` until 2026-10-18.
