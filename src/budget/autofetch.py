"""Unattended yearly fetch: download all budget docs, parse, write data/parsed.

Run by .github/workflows/fetch-budget.yml (GitHub runners, not the blocked sandbox).
Tries, per URL: plain HTTP with browser headers -> headless Chromium -> Wayback copy.
  python -m budget.autofetch [year] [--probe]
"""
import json
import sys
import time
from datetime import date
from pathlib import Path

import requests

from . import deficit, detail, docyear, fetch, major, parse, quality
from .fetch import budget_year

ROOT = Path(__file__).resolve().parents[2]
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) "
      "Chrome/124.0.0.0 Safari/537.36")
HEADERS = {"User-Agent": UA, "Accept": "application/pdf,text/html,*/*;q=0.8",
           "Accept-Language": "en-IN,en;q=0.9", "Referer": "https://www.indiabudget.gov.in/"}


def _ok(b: bytes, url: str) -> bool:
    return len(b) > 2000 and (b[:4] == b"%PDF" or not url.lower().endswith(".pdf"))


_status: dict = {}


def via_http(url: str, tries=3) -> bytes | None:
    s = requests.Session()
    s.headers.update(HEADERS)
    for i in range(tries):
        try:
            r = s.get(url, timeout=45)
            if r.ok and _ok(r.content, url):
                return r.content
            print(f"  http {r.status_code}", file=sys.stderr)
            _status[url] = r.status_code
            if r.status_code == 404:
                return None  # genuinely absent: retrying just wastes time
        except Exception as e:
            print(f"  http err {e}", file=sys.stderr)
        time.sleep(2 ** i)
    return None


def via_browser(url: str) -> bytes | None:
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        return None
    try:
        with sync_playwright() as p:
            b = p.chromium.launch()
            ctx = b.new_context(user_agent=UA, locale="en-IN")
            pg = ctx.new_page()
            pg.goto("https://www.indiabudget.gov.in/", timeout=60000)  # pick up cookies
            r = ctx.request.get(url, timeout=90000, headers={"Referer": "https://www.indiabudget.gov.in/"})
            body = r.body() if r.ok else None
            b.close()
            if body and _ok(body, url):
                return body
            print(f"  browser {r.status}", file=sys.stderr)
    except Exception as e:
        print(f"  browser err {e}", file=sys.stderr)
    return None


def via_wayback(url: str) -> bytes | None:
    try:
        api = requests.get("https://archive.org/wayback/available", params={"url": url}, timeout=30).json()
        snap = api.get("archived_snapshots", {}).get("closest", {})
        if not snap.get("available"):
            return None
        raw = snap["url"].replace("/http", "id_/http", 1)  # id_ = original bytes
        r = requests.get(raw, timeout=45)
        return r.content if r.ok and _ok(r.content, url) else None
    except Exception as e:
        print(f"  wayback err {e}", file=sys.stderr)
        return None


STRATEGIES = (("http", via_http), ("browser", via_browser), ("wayback", via_wayback))


def get(url: str) -> tuple[bytes, str] | None:
    for name, fn in STRATEGIES:
        if name == "browser" and _status.get(url) == 404:
            continue  # a browser sees the same 404; go straight to Wayback
        body = fn(url)
        if body:
            return body, name
    return None


def major_check(pdf: Path, det: dict, year: int) -> tuple[str, bool]:
    """Read Expenditure of Major Items from the downloaded PDF itself, even when it is stored already, and compare."""
    try:
        new = major.read(pdf)
    except Exception as e:
        return f"Budget {year}: major items not read ({e})", True
    if not new:
        return f"Budget {year}: Expenditure of Major Items not found in Budget at a Glance", True
    a, b = major.table({"major_items": new}), major.table(det)
    diff = sorted(k for k in a.keys() | b.keys() if any((a.get(k) or {}).get(c) != (b.get(k) or {}).get(c) for c in major.COLS))
    size = f"{len(a)} major items read from the PDF, total {new['total']['be_next']:.0f}"
    return f"Budget {year}: {size}, " + (f"different from stored: {', '.join(diff)}" if diff else "same as stored"), bool(diff)


def financing_check(pdf: Path, det: dict, year: int) -> tuple[str, bool]:
    """Same check for deficit financing and the debt trend (the chart is printed from Budget FY27 on)."""
    try:
        new = deficit.read(pdf)
    except Exception as e:
        return f"Budget {year}: deficit financing not read ({e})", True
    if not new.get("financing"):
        return f"Budget {year}: Sources of Financing Fiscal Deficit not found in Budget at a Glance", True
    lost = year >= 2026 and not new.get("debt_trend")
    if lost:
        print(f"::notice::debt chart text: {deficit.chart_text(pdf)}")  # what the reader saw, to fix it from the run page
    diff = [k for k in ("financing", "debt_trend") if new.get(k) and det.get(k) and
            ([(r["key"], *(r[c] for c in deficit.COLS)) for r in new[k]["rows"]] != [(r["key"], *(r[c] for c in deficit.COLS)) for r in det[k]["rows"]]
             if k == "financing" else new[k] != det[k])]
    size = f"{len(new['financing']['rows'])} financing lines and {len(new.get('debt_trend') or [])} years of debt read from the PDF"
    return f"Budget {year}: {size}, " + (f"different from stored: {', '.join(diff)}" if diff else "debt trend chart not read" if lost else "same as stored"), bool(diff) or lost


def run(year: int, probe=False, data: Path | None = None) -> dict:
    cfg = json.loads(fetch.CFG.read_text())
    data = data or ROOT / "data"
    raw = data / "raw" / str(year)
    raw.mkdir(parents=True, exist_ok=True)
    got, missed, wrong = {}, [], {}
    for key, urls in fetch.candidates(year, budget_year(), cfg).items():
        dest = raw / f"{key}.pdf"
        for url in urls:
            print(f"{key}: {url}")
            res = get(url)
            if not res:
                continue
            dest.write_bytes(res[0])
            why = None if probe else docyear.mismatch(dest, key, year)
            if why:  # e.g. site still shows last year's Budget
                print(f"  rejected: {why}")
                wrong[key] = why
                dest.unlink()
                continue
            got[key] = res[1]
            wrong.pop(key, None)
            break
        else:
            missed.append(key)
        if probe and got or key == "bag" and not probe and "bag" not in got:
            break  # probe: one success proves access. No Budget at a Glance: nothing else is worth fetching
    report = {"year": year, "got": got, "missed": missed, "wrong_year": wrong}
    if probe or "bag" not in got:
        return report
    out = data / "parsed" / f"{year}.json"
    if year >= budget_year() or not out.exists():  # older years: keep existing parsed data
        parse.parse_year(year, data / "raw", data / "parsed")
        new, before = json.loads(out.read_text()), data / "parsed" / f"{year - 1}.json"
        prev = json.loads(before.read_text()) if before.exists() else None
        if prev and docyear.same_figures(new, prev):
            out.unlink()
            del got["bag"]
            wrong["bag"] = f"same figures as Budget {year - 1}"
            return report
        report["check"] = quality.continuity(new, prev) + [f"not found: {k}" for k in new["missing"]]
    det = detail.load(year, data)
    report["check"] = report.get("check", []) + det.get("errors", [])
    for check in (major_check, financing_check):
        text, problem = check(raw / "bag.pdf", det, year)
        print(f"::{'warning' if problem else 'notice'}::{text}")  # shown on the run's page
        report["check"] += [text] if problem else []
    if "speech" in got:
        from . import commentary
        sp = data / "speech" / f"{year}.txt"
        sp.parent.mkdir(parents=True, exist_ok=True)
        sp.write_text(commentary.speech_text(raw / "speech.pdf"))
    return report


def exit_code(reps: list[dict], day: date) -> int:
    """0 = saved, or simply not published yet (up to 3 Feb). 1 = needs a person (GitHub emails the owner)."""
    if any("bag" in r["got"] for r in reps):
        return 0
    waiting = all("bag" in r.get("wrong_year", {}) for r in reps)
    return 0 if waiting and day <= date(max(r["year"] for r in reps), 2, 3) else 1


if __name__ == "__main__":
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    ys = []
    for a in args:  # "2026" or "2014-2025"
        lo, _, hi = a.partition("-")
        ys += list(range(int(lo), int(hi or lo) + 1))
    ys = ys or [budget_year()]
    reps = [run(y, probe="--probe" in sys.argv) for y in ys]
    for r in reps:
        print(json.dumps(r))
    print(json.dumps({"year": max(ys), "years": ys}))
    sys.exit(exit_code(reps, fetch.today()))
