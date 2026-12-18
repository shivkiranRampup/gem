#!/usr/bin/env python3
"""
GeM BidPlus daily bid scraper + item (atom) matcher + healthcare filter.

Pipeline
  1. Fetch every bid whose start date is the target date (default: today, IST)
     from https://bidplus.gem.gov.in/all-bids-data (no search term - we filter ourselves).
  2. Keep only bids whose item/category text fuzzily matches an item name from
     "Item list with master Filters.xlsx" (typo-tolerant + phonetic matching).
  3. Keep only healthcare-related bids (keywords in category / ministry / department / buyer).
  4. Write an Excel report (+ raw JSON cache) into ./output/.

The site is protected by a JavaScript bot-challenge, so requests are made from inside
a real (headless) Chrome page via Playwright.

Usage
  .venv/bin/python gem_bids.py                     # today's bids
  .venv/bin/python gem_bids.py --date 2026-12-16   # a specific start date
  .venv/bin/python gem_bids.py --use-cache         # re-run matching on already fetched bids
  .venv/bin/python gem_bids.py --show-browser      # watch the browser (debug)
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import time
from collections import defaultdict
from datetime import datetime, timedelta, timezone
from pathlib import Path

import jellyfish
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from rapidfuzz import fuzz, process

BASE = "https://bidplus.gem.gov.in"
HERE = Path(__file__).resolve().parent
DEFAULT_ITEMS = HERE / "Item list with master Filters.xlsx"
IST = timezone(timedelta(hours=5, minutes=30))

# ----------------------------------------------------------------------------- config
# Tokens in item names that carry no product meaning (dose forms, packs, units, fillers).
ITEM_STOPWORDS = set("""
TAB TABS TABLET TABLETS CAP CAPS CAPSULE CAPSULES SYP SYRUP SUSP SUSPENSION INJ INJECTION
DROP DROPS CREAM GEL OINT OINTMENT LOTION POWDER SACHET LIQUID SOLU SOLN DRY ORAL
SR ER MR XR CR DSR OD MD DT LS XL CV DS FORTE PLUS NEW NRX KID KIDS
ML MG MCG GM GMS KG LTR LIT UL IU MM CM MTR NOS PCS PC PKT PACK BOX BOTTLE VIAL AMP
TEST TESTS KIT KITS SET SETS UNIT UNITS
AND WITH FOR THE OF IN TO BY ON NO SIZE TYPE SMALL LARGE MEDIUM STD STANDARD BULK
NATURAL EACH PER ALL ONE TWO SIX TOP LONG FULL GEN
""".split())

# Generic words that may appear in an item but must not be the ONLY basis for a match.
WEAK_TOKENS = set("""
SOLUTION REAGENT BUFFER CONTROL CALIBRATOR CAL TRAY TUBE TUBES STRIP STRIPS CARD
PLATE PLATES PAPER CLOTH BAG BAGS COVER CAPS HOLDER STAND ROLL SHEET BRUSH PROBE
WASH CLEANER CLEANING DILUENT LEVEL HIGH LOW
SYSTEM WATER PRINTER LIGHT BOARD SHEET FILTER TAPE CARTRIDGE GLASS STORAGE BELT LAMP METAL
IRON PEN PENCIL GATE BULB SITE MICRO CELL TOTAL ANTI PIECE HEALTH GAUGE ARC CARE EXTENSION
COMPLEX CHECK DRAIN CLAMP BLOOD ACID MEMBRANE PATCH HCL MACHINE MOTOR PUMP OIL FAN BATTERY
WHITE BLUE RED GREEN BLACK YELLOW PINK ORANGE BROWN GREY GRAY
ACCESSORY ACCESSORIE STANDARAD DIGITAL DISPLAY ELECTRIC ELECTRONIC PLASTIC STEEL HEATING
""".split())

# Healthcare keywords (regex, case-insensitive) checked in category + ministry + department + buyer.
# STRONG: on its own marks a bid as healthcare.
HEALTH_STRONG = [
    r"health", r"medical", r"medicines?", r"medicinal", r"hospital", r"family welfare",
    r"aiims", r"\besic\b", r"employees.? state insurance", r"\bcghs\b", r"\bicmr\b",
    r"\bayush\b", r"dispensary", r"pharma\w*", r"\bdrugs?\b", r"surgical", r"surgery",
    r"diagnos\w*", r"clinical", r"patient", r"nursing", r"pathology", r"biochem\w*",
    r"haemato\w*|hemato\w*", r"vaccin\w*", r"injection", r"\btablets?\b", r"\bcapsules?\b",
    r"\bsyrup\b", r"ointment", r"immunoassay", r"elisa", r"\brt-?pcr\b|\bqpcr\b",
    r"syringe", r"catheter", r"suture", r"bandage", r"gauze", r"cannula", r"ventilator",
    r"\becg\b", r"ultrasound", r"dental", r"medical college", r"\bnhm\b|\bnrhm\b",
    r"reagents?", r"laborator\w* (?:consumables?|chemicals?|glassware|reagents?)",
]
# WEAK: counts only when the bid is not obviously non-medical (see NON_HEALTH).
HEALTH_WEAK = [
    r"consumables?", r"laborator\w*", r"\blab\b", r"analy[sz]er", r"centrifuge", r"glove",
    r"x-?ray", r"oxygen", r"ortho\w*", r"\bpcr\b", r"steriliz\w*|sterile", r"disinfect\w*",
]
NON_HEALTH = re.compile(
    r"toner|printer|ink cartridge|stationery|computer|laptop|vehicle|automobile|tyre|furniture|"
    r"cab & taxi|manpower|security service|civil work|construction|facility management|"
    r"housekeeping|electrical|smartphone", re.I)
HEALTH_STRONG_RE = [re.compile(p, re.I) for p in HEALTH_STRONG]
HEALTH_WEAK_RE = [re.compile(p, re.I) for p in HEALTH_WEAK]

FUZZY_CUTOFF = 88        # rapidfuzz ratio for typo-tolerant token match (multi-word items)
SINGLE_CUTOFF = 94       # stricter ratio when an item has only ONE meaningful word
PHONETIC_MIN_RATIO = 75  # sound-alike match must also be reasonably similar in spelling
MIN_FUZZY_LEN = 6        # only fuzzy / phonetic / prefix match tokens at least this long


# ----------------------------------------------------------------------------- text utils
def norm_text(s: str) -> str:
    s = str(s).upper().replace("µ", "U").replace("Μ", "U")
    s = re.sub(r"[^A-Z0-9]+", " ", s)
    return s.strip()


def tokens(s: str) -> list[str]:
    return norm_text(s).split()


def stem(t: str) -> str:
    if len(t) > 4 and t.endswith("IES"):
        return t[:-3] + "Y"
    if len(t) > 4 and t.endswith("ES") and t[-3] in "SXZH":
        return t[:-2]
    if len(t) > 3 and t.endswith("S") and not t.endswith("SS"):
        return t[:-1]
    return t


def item_key_tokens(name: str) -> list[str]:
    """Meaningful tokens of an item name (drops numbers, units, dose forms, model codes)."""
    name = re.sub(r"\([^)]*\)", " ", str(name))           # drop "(PCT-020-S-B)" style codes
    out = []
    for t in tokens(name):
        letters = sum(c.isalpha() for c in t)
        if t in ITEM_STOPWORDS:
            continue
        if t.isalpha():
            if len(t) < 3:
                continue
        elif letters < 4:                                  # 2X50T, CL900I, 150 ...
            continue
        if re.fullmatch(r"\d*X\d+[A-Z]*", t):
            continue
        out.append(stem(t))
    # dedupe, keep order
    seen, res = set(), []
    for t in out:
        if t not in seen:
            seen.add(t)
            res.append(t)
    return res


# ----------------------------------------------------------------------------- fetching
FETCH_JS = """async ([payloads, csrf]) => {
  const one = async (payload) => {
    for (let attempt = 0; attempt < 4; attempt++) {
      try {
        const body = new URLSearchParams({payload: JSON.stringify(payload), csrf_bd_gem_nk: csrf});
        const r = await fetch('/all-bids-data', {method: 'POST', body,
                    headers: {'X-Requested-With': 'XMLHttpRequest'}});
        const t = await r.text();
        const d = JSON.parse(t);
        if (d && d.response && d.response.response) return d.response.response;
      } catch (e) {}
      await new Promise(res => setTimeout(res, 1500 * (attempt + 1)));
    }
    return null;
  };
  return await Promise.all(payloads.map(one));
}"""


def make_payload(page: int) -> dict:
    return {
        "page": page,
        "param": {"searchBid": "", "searchType": "fullText"},
        "filter": {
            "bidStatusType": "ongoing_bids",
            "byType": "all",
            "highBidValue": "",
            "byEndDate": {"from": "", "to": ""},
            "sort": "Bid-Start-Date-Latest",
        },
    }


def doc_date(doc: dict) -> str:
    # GeM stores IST wall-clock time with a "Z" suffix; the site itself shows the raw
    # value, so the date part is already the Indian calendar date.
    v = doc.get("final_start_date_sort") or [""]
    return (v[0] if isinstance(v, list) else v)[:10]


class GemClient:
    def __init__(self, show_browser: bool = False):
        from playwright.sync_api import sync_playwright
        self._pw = sync_playwright().start()
        try:
            self.browser = self._pw.chromium.launch(channel="chrome", headless=not show_browser)
        except Exception:
            self.browser = self._pw.chromium.launch(headless=not show_browser)
        self.page = self.browser.new_page()
        self.csrf = None
        self.refresh()

    def refresh(self):
        self.page.goto(f"{BASE}/all-bids", wait_until="domcontentloaded", timeout=120000)
        self.page.wait_for_function(
            "document.documentElement.innerHTML.includes('all-bids-data')", timeout=120000)
        m = re.search(r"'csrf_bd_gem_nk':\s*'([0-9a-f]+)'", self.page.content())
        if not m:
            raise RuntimeError("Could not find csrf_bd_gem_nk token on the page")
        self.csrf = m.group(1)

    def fetch_pages(self, pages: list[int]) -> dict[int, dict]:
        res = self.page.evaluate(FETCH_JS, [[make_payload(p) for p in pages], self.csrf])
        out = {p: r for p, r in zip(pages, res)}
        missing = [p for p, r in out.items() if r is None]
        if missing:  # session/csrf probably expired -> reload once and retry
            print(f"  ! {len(missing)} page(s) failed, refreshing session and retrying...")
            self.refresh()
            res = self.page.evaluate(FETCH_JS, [[make_payload(p) for p in missing], self.csrf])
            for p, r in zip(missing, res):
                if r is None:
                    raise RuntimeError(f"Failed to fetch page {p}")
                out[p] = r
        return out

    def close(self):
        self.browser.close()
        self._pw.stop()


def fetch_bids_for_date(target: str, show_browser=False, concurrency=6) -> list[dict]:
    """All ongoing bids whose start date == target (YYYY-MM-DD)."""
    cli = GemClient(show_browser)
    try:
        first = cli.fetch_pages([1])[1]
        total = first["numFound"]
        per_page = max(1, len(first["docs"]))
        last_page = (total + per_page - 1) // per_page
        print(f"Ongoing bids on GeM: {total} ({last_page} pages of {per_page})")

        # Pages are sorted by start date, newest first (future-dated RA starts come first).
        # Binary search the first page whose LAST doc starts on/before the target date.
        cache: dict[int, dict] = {1: first}

        def get(p):
            if p not in cache:
                cache.update(cli.fetch_pages([p]))
            return cache[p]

        lo, hi = 1, last_page
        while lo < hi:
            mid = (lo + hi) // 2
            docs = get(mid)["docs"]
            if docs and doc_date(docs[-1]) > target:
                lo = mid + 1
            else:
                hi = mid
        start_page = lo
        print(f"Bids for {target} start around page {start_page}")

        bids: dict[str, dict] = {}
        page, done = start_page, False
        while not done and page <= last_page:
            batch = list(range(page, min(page + concurrency, last_page + 1)))
            need = [p for p in batch if p not in cache]
            if need:
                cache.update(cli.fetch_pages(need))
            for p in batch:
                docs = cache[p]["docs"]
                if not docs:
                    done = True
                    break
                for d in docs:
                    if doc_date(d) == target:
                        bids[str(d["id"])] = d
                if doc_date(docs[0]) < target:
                    done = True
                    break
            page = batch[-1] + 1
            print(f"  fetched up to page {page - 1}  ->  {len(bids)} bids for {target}", end="\r")
        print()
        return list(bids.values())
    finally:
        cli.close()


# ----------------------------------------------------------------------------- matching
def load_items(path: Path) -> list[str]:
    wb = openpyxl.load_workbook(path, read_only=True)
    items = []
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            v = row[0] if row else None
            if v is None:
                continue
            v = str(v).strip()
            if not v or v.upper() == "ITEM_NAME":
                continue
            items.append(v)
    # dedupe preserving order
    return list(dict.fromkeys(items))


def first(doc, key, default=""):
    v = doc.get(key)
    if isinstance(v, list):
        return v[0] if v else default
    return v if v is not None else default


def bid_text(doc) -> str:
    return " ".join(str(first(doc, k)) for k in ("b_category_name", "bd_category_name"))


class ItemMatcher:
    def __init__(self, items: list[str]):
        self.items = []  # (name, key_tokens)
        for name in items:
            kt = item_key_tokens(name)
            if not kt:
                continue
            if len(kt) == 1 and (len(kt[0]) < 4 or kt[0] in WEAK_TOKENS):
                continue  # too generic to identify a product on its own
            if all(t in WEAK_TOKENS for t in kt):
                continue
            self.items.append((name, kt))
        print(f"Items loaded: {len(items)}  usable for matching: {len(self.items)}")

    def match(self, bids: list[dict]) -> dict[str, list[tuple[str, float]]]:
        # vocabulary of bid tokens + postings (token -> bid ids)
        postings: dict[str, set[str]] = defaultdict(set)
        for d in bids:
            for t in tokens(bid_text(d)):
                postings[stem(t)].add(str(d["id"]))
        vocab = list(postings)
        long_vocab = [v for v in vocab if len(v) >= MIN_FUZZY_LEN]
        vocab_meta = defaultdict(list)
        for v in long_vocab:
            if v.isalpha():
                vocab_meta[jellyfish.metaphone(v)].append(v)

        def similar(it: str, single: bool) -> dict[str, float]:
            """bid tokens that 'are' the item token -> similarity (0-100)."""
            m: dict[str, float] = {}
            if it in postings:
                m[it] = 100.0
            if len(it) < MIN_FUZZY_LEN:
                return m
            cutoff = SINGLE_CUTOFF if single else FUZZY_CUTOFF
            # typo tolerant ("BUFFRE" ~ "BUFFER", "CHIKUNGUNIYA" ~ "CHIKUNGUNYA")
            for v, score, _ in process.extract(it, long_vocab, scorer=fuzz.ratio,
                                               score_cutoff=cutoff, limit=None):
                if v[:2] == it[:2]:
                    m[v] = max(m.get(v, 0), float(score))
            # sounds alike (metaphone) - also needs similar spelling + same first letter;
            # not used for one-word items (brand names would hit ordinary English words)
            if it.isalpha() and not single:
                for v in vocab_meta.get(jellyfish.metaphone(it), []):
                    r = fuzz.ratio(it, v)
                    if v[0] == it[0] and r >= PHONETIC_MIN_RATIO:
                        m[v] = max(m.get(v, 0), float(r))
            # abbreviation prefix ("CENTRIF" -> "CENTRIFUGE"), only inside multi-word items
            if not single:
                for v in long_vocab:
                    if v != it and v.startswith(it) and len(it) / len(v) >= 0.6:
                        m.setdefault(v, 85.0)
            return m

        cache: dict[tuple[str, bool], dict[str, float]] = {}
        result: dict[str, list[tuple[str, float]]] = defaultdict(list)
        for name, kt in self.items:
            single = len(kt) == 1
            per_tok = []
            for t in kt:
                k = (t, single)
                if k not in cache:
                    cache[k] = similar(t, single)
                if not cache[k]:
                    break
                per_tok.append(cache[k])
            else:
                hit = set.intersection(*(set().union(*(postings[v] for v in m)) for m in per_tok))
                for bid_id in hit:
                    score = sum(max(s for v, s in m.items() if bid_id in postings[v])
                                for m in per_tok) / len(per_tok)
                    result[bid_id].append((name, round(score, 1)))
        for k in result:
            result[k].sort(key=lambda x: (-x[1], -len(x[0])))
        return result


def health_hits(doc) -> list[str]:
    text = " ".join(str(first(doc, k)) for k in (
        "b_category_name", "bd_category_name", "ba_official_details_minName",
        "ba_official_details_deptName", "b.b_created_by"))
    hits = {m.group(0).lower() for rx in HEALTH_STRONG_RE if (m := rx.search(text))}
    if not hits and not NON_HEALTH.search(text):
        hits = {m.group(0).lower() for rx in HEALTH_WEAK_RE if (m := rx.search(text))}
    return sorted(hits)


# ----------------------------------------------------------------------------- output
def bid_url(doc) -> str:
    bt, ev = first(doc, "b_bid_type", 1), first(doc, "b_eval_type", 0)
    lbl = "showbidDocument"
    if bt == 5:
        lbl = "showdirectradocumentPdf"
    elif bt == 2:
        lbl = "list-ra-schedules" if (ev or 0) > 0 else "showradocumentPdf"
    return f"{BASE}/{lbl}/{first(doc, 'b_id')}"


def row_for(doc, matches=None, hhits=None) -> list:
    fmt = lambda s: str(s).replace("T", " ").replace("Z", "")
    return [
        first(doc, "b_bid_number"),
        "RA" if first(doc, "b_bid_type") in (2, 5) else "BID",
        first(doc, "b_category_name"),
        first(doc, "b_total_quantity"),
        fmt(first(doc, "final_start_date_sort")),
        fmt(first(doc, "final_end_date_sort")),
        first(doc, "ba_official_details_minName"),
        first(doc, "ba_official_details_deptName"),
        "; ".join(n for n, _ in (matches or [])[:10]),
        max((s for _, s in matches), default="") if matches else "",
        len(matches or []),
        ", ".join(hhits or []),
        bid_url(doc),
    ]


HEADERS = ["Bid Number", "Type", "Items / Category", "Quantity", "Start Date", "End Date",
           "Ministry", "Department", "Matched Items (top 10)", "Best Match Score",
           "# Matched Items", "Healthcare Keywords", "Bid Document URL"]
WIDTHS = [22, 6, 60, 9, 18, 18, 32, 32, 60, 10, 10, 30, 50]


def write_sheet(wb, title, rows):
    ws = wb.create_sheet(title)
    ws.append(HEADERS)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
        c.alignment = Alignment(vertical="center", wrap_text=True)
    for r in rows:
        ws.append(r)
        cell = ws.cell(row=ws.max_row, column=len(HEADERS))
        cell.hyperlink = cell.value
        cell.font = Font(color="0563C1", underline="single")
    for i, w in enumerate(WIDTHS, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


# ----------------------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--date", default=datetime.now(IST).strftime("%Y-%m-%d"),
                    help="bid start date YYYY-MM-DD (default: today IST)")
    ap.add_argument("--items", default=str(DEFAULT_ITEMS), help="Excel file with item names (col A)")
    ap.add_argument("--out", default=str(HERE / "output"), help="output folder")
    ap.add_argument("--use-cache", action="store_true", help="reuse raw bids already fetched for this date")
    ap.add_argument("--show-browser", action="store_true", help="run Chrome with a visible window")
    ap.add_argument("--concurrency", type=int, default=6, help="pages fetched in parallel")
    args = ap.parse_args()

    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    raw_path = out / f"raw_bids_{args.date}.json"

    t0 = time.time()
    if args.use_cache and raw_path.exists():
        bids = json.loads(raw_path.read_text())
        print(f"Loaded {len(bids)} cached bids from {raw_path}")
    else:
        bids = fetch_bids_for_date(args.date, args.show_browser, args.concurrency)
        raw_path.write_text(json.dumps(bids, ensure_ascii=False))
    print(f"Bids starting {args.date}: {len(bids)}")
    if not bids:
        sys.exit("No bids found for that date.")

    matcher = ItemMatcher(load_items(Path(args.items)))
    matches = matcher.match(bids)
    item_bids = [d for d in bids if str(d["id"]) in matches]
    print(f"Bids matching item list: {len(item_bids)}")

    final = []
    for d in item_bids:
        h = health_hits(d)
        if h:
            final.append((d, h))
    print(f"Healthcare bids matching item list: {len(final)}")

    key = lambda d: first(d, "final_end_date_sort")
    final.sort(key=lambda x: key(x[0]))
    item_bids.sort(key=key)

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    write_sheet(wb, "Healthcare Matched", [row_for(d, matches[str(d["id"])], h) for d, h in final])
    write_sheet(wb, "All Item Matched", [row_for(d, matches[str(d["id"])], health_hits(d)) for d in item_bids])
    write_sheet(wb, "All Bids Today", [row_for(d, matches.get(str(d["id"])), health_hits(d))
                                       for d in sorted(bids, key=key)])
    xlsx = out / f"gem_healthcare_bids_{args.date}.xlsx"
    wb.save(xlsx)
    print(f"\nSaved: {xlsx}   ({time.time() - t0:.0f}s)")


if __name__ == "__main__":
    main()
