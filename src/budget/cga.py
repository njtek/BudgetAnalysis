"""Monthly accounts of the Union Government from the Controller General of Accounts (cga.nic.in).

Each month's pages list every month of the current and the previous financial year, so one download refreshes
both; older years come from the stored file. Stored as data/parsed/cga.json, cumulative Rs crore from April:
  {"fy": 2026, "months": 7, "ytd": {"2026": {"gross_tax_revenue": [12 numbers or null]}, ...}}

Refreshed by .github/workflows/fetch-cga.yml; the app only reads the stored file.
  python -m budget.cga OUT.json [--history 2017]
"""
import html
import json
import re
import sys
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
NAME = "cga.json"
BASE = "https://cga.nic.in/writereaddata/MonthAccount"
MONTHS = ["April", "May", "June", "July", "August", "September", "October", "November", "December", "January", "February", "March"]
# item number on CGA's "Accounts at a Glance" -> key
GLANCE = {1: "revenue_receipts", 2: "tax_revenue_net", 3: "non_tax_revenue", 4: "non_debt_capital_receipts",
          5: "recovery_of_loans", 6: "disinvestment", 7: "total_non_debt_receipts", 8: "revenue_expenditure",
          9: "interest_payments", 10: "capital_expenditure", 11: "loans_disbursed", 12: "total_expenditure",
          13: "fiscal_deficit", 14: "revenue_deficit", 15: "primary_deficit"}
# title on the tax page -> key; titles that share a key are added up (the Budget shows them as one line,
# and leaves Union Territory GST out of it)
TAXES = [(r"GROSS TAX REVENUE", "gross_tax_revenue"), (r"CORPORAT(?:E|ION) TAX", "corporation_tax"),
         (r"INCOME TAX|TAXES ON INCOME.*|SECURITIES TRANSACTION TAX|OTHER RECEIPTS", "income_tax"),
         (r"(?:CENTRAL |INTEGRATED )?GOODS AND SERVICES? TAX.*", "gst"), (r"CUSTOMS", "customs"), (r"UNION EXCISE DUTIES", "union_excise"),
         (r"ASSIGNMENT TO STATES", "states_share")]
NEEDED = set(GLANCE.values()) | {k for _, k in TAXES}
SUMS = [("revenue_receipts", ("tax_revenue_net", "non_tax_revenue")), ("total_expenditure", ("revenue_expenditure", "capital_expenditure")),
        ("total_non_debt_receipts", ("revenue_receipts", "non_debt_capital_receipts")),
        ("total_expenditure", ("total_non_debt_receipts", "fiscal_deficit"))]
NUM = r"-?[\d,]+(?:\.\d+)?"
ROW = re.compile(rf"({'|'.join(MONTHS)})\s*(?:\(Prov\.?\)\.?)?\s*\*?((?:\s+{NUM}(?![\d-]))+)")
HEAD = re.compile(r"Months\s+(\d{4})-\d{2}\s+(\d{4})-\d{2}")


def _text(page: str) -> str:
    """Words of a page. Only table and paragraph tags separate words: Word puts others in the middle of numbers."""
    page = re.sub(r"<!--.*?-->|<(style|script)\b.*?</\1>", " ", page, flags=re.S | re.I)
    plain = re.sub(r"<[^>]*>", "", re.sub(r"</?(?:t[drh]|table|p|div|br|h\d)\b[^>]*>", " ", page, flags=re.I))
    return re.sub(r"[\s\xa0\ufffd]+", " ", html.unescape(plain)).replace("--", "-")  # typed "--5" once


def _key(title: str):
    """Which item a table is, from the words printed above it."""
    m = re.search(r"\(\s*refer to item No\.?\s*(\d+)", title, re.I)
    if m:
        return GLANCE.get(int(m.group(1)))
    m = re.search(r"\(([^()]*)\)\s*\*?\s*\(\s*refer to details", title, re.I)
    name = re.sub(r"\s+", " ", m.group(1)).strip(" *").upper() if m else ""
    return next((k for rx, k in TAXES if re.fullmatch(rx, name)), None)


def tables(page: str) -> dict:
    """{fy: {key: [12 cumulative numbers or None]}} from one CGA page."""
    text, out = _text(page), {}
    heads = list(HEAD.finditer(text))
    for i, h in enumerate(heads):
        key = _key(text[max(heads[i - 1].end() if i else 0, h.start() - 300):h.start()])
        if not key:
            continue
        body = text[h.end():heads[i + 1].start() if i + 1 < len(heads) else len(text)]
        cur, prev, seen = [None] * 12, [None] * 12, set()
        for month, nums in ROW.findall(body):
            if month in seen:  # a footnote that names a month
                continue
            seen.add(month)
            v, m = [float(x.replace(",", "")) for x in nums.split()], MONTHS.index(month)
            if len(v) == 4:  # month, year to date; the same for the previous year
                cur[m], prev[m] = v[1], v[3]
            elif len(v) == 2:  # month not published yet for the current year
                prev[m] = v[1]
            else:
                raise ValueError(f"CGA table {key}, {month}: {len(v)} numbers")
        for y, vals in zip((int(g) for g in h.groups()), (cur, prev)):
            have = out.setdefault(y, {}).get(key)
            out[y][key] = [None if None in p else sum(p) for p in zip(have, vals)] if have else vals
    return out


def problems(fys: dict) -> list:
    """Accounting checks on parsed tables. Anything listed means a page was misread."""
    bad = []
    for y, items in fys.items():
        missing = NEEDED - set(items)
        n = sum(v is not None for v in items.get("revenue_receipts", []))
        if missing:
            bad.append(f"{y}: missing {', '.join(sorted(missing))}")
        elif any([v is not None for v in items[k]] != [m < n for m in range(12)] for k in NEEDED):
            bad.append(f"{y}: items cover different months")
        else:
            bad += [f"{y} {MONTHS[m]}: {total} does not add up" for total, parts in SUMS for m in range(n)
                    if abs(items[total][m] - sum(items[p][m] for p in parts)) > 5]
    return bad


def urls(fy: int, month: int) -> list:
    """Pages for the accounts up to a month (1 = April ... 12 = March) of the year starting in April fy."""
    cal, year = (month + 2) % 12 + 1, fy + (month > 9)
    return [f"{BASE}/{cal}{year}/DTL{n}{fy % 100:02d}{(fy + 1) % 100:02d}.HTM" for n in (1, 3)]


def download(fy: int, month: int, get) -> dict | None:
    """Both pages for a month, parsed and checked; None when that month is not published."""
    out = {}
    for u in urls(fy, month):
        page = get(u)
        if not page:
            return None
        for y, items in tables(page).items():
            out.setdefault(y, {}).update(items)
    bad = problems(out)
    if bad or fy not in out:
        raise ValueError(f"{urls(fy, month)[0]}: " + ("; ".join(bad[:5]) or "no tables found"))
    return out if out[fy]["revenue_receipts"][month - 1] is not None else None


def merge(old: dict | None, fys: dict) -> dict:
    """New tables win; years no longer on the page are kept."""
    ytd = {**(old or {}).get("ytd", {}), **{str(y): v for y, v in fys.items()}}
    fy = max(int(y) for y, v in ytd.items() if v["revenue_receipts"][0] is not None)
    return {"fy": fy, "months": sum(v is not None for v in ytd[str(fy)]["revenue_receipts"]),
            "ytd": {y: ytd[y] for y in sorted(ytd)}}


def update(old: dict | None, day: date, get, history: int | None = None) -> dict | None:
    """Stored data refreshed with the newest published month; None when there is none."""
    fys = {}
    if history:
        for y in range(history, day.year - (day.month < 6)):  # each March page has two full years
            fys.update(download(y, 12, get) or {})
    y, m = day.year, day.month
    for _ in range(4):  # accounts come out about a month later, March's at the end of May
        y, m = (y - 1, 12) if m == 1 else (y, m - 1)
        got = download(*((y, m - 3) if m > 3 else (y - 1, m + 9)), get)
        if got:
            return merge(old, {**fys, **got})
    return None


def load(*folders: Path) -> dict | None:
    """Newest stored accounts found in the given folders."""
    found = [json.loads(p.read_text()) for d in folders if (p := Path(d) / NAME).exists()]
    return max(found, key=lambda d: (d["fy"], d["months"]), default=None)


def http_get(url: str) -> str | None:
    import requests
    for i in range(3):
        try:
            r = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=60)
            if r.status_code == 404:
                return None
            r.raise_for_status()
            return r.content.decode("cp1252", "replace")
        except requests.RequestException:
            if i == 2:
                raise


if __name__ == "__main__":
    out = Path(sys.argv[1])
    new = update(load(out.parent, ROOT / "data" / "parsed"), date.today(), http_get,
                 int(sys.argv[3]) if "--history" in sys.argv else None)
    if not new:
        sys.exit("CGA: no monthly accounts found")
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(new, separators=(",", ":")) + "\n")
    print(f"CGA accounts up to {MONTHS[new['months'] - 1]}, FY{(new['fy'] + 1) % 100:02d}")
