"""What markets actually did on Budget day: NSE index closes, the G-sec price index and USD/INR.

Sources: NSE's daily index file (every index, published after the close), the ECB reference rate for the rupee, and
Yahoo's chart feed for index levels while the market is still open. Every call may fail; the report then uses the
figures typed in the form, or leaves the section out.
"""
import csv
import io
from datetime import date, datetime, timedelta, timezone

import requests

NSE = "https://nsearchives.nseindia.com/content/indices/ind_close_all_{:%d%m%Y}.csv"
FX = "https://api.frankfurter.dev/v1/{}..{}?base=USD&symbols=INR"
YAHOO = "https://query1.finance.yahoo.com/v8/finance/chart/{}?interval=1d&range=5d"
LIVE = {"Nifty 50": "^NSEI", "Nifty Bank": "^NSEBANK", "Nifty IT": "^CNXIT", "Nifty Auto": "^CNXAUTO", "Nifty FMCG": "^CNXFMCG",
        "Nifty Metal": "^CNXMETAL", "Nifty Pharma": "^CNXPHARMA", "Nifty PSU Bank": "^CNXPSUBANK", "Nifty Realty": "^CNXREALTY",
        "Nifty Energy": "^CNXENERGY", "Nifty Infrastructure": "^CNXINFRA", "Sensex": "^BSESN", "USD/INR": "INR=X"}
IST = timezone(timedelta(hours=5, minutes=30))
HEAD = {"User-Agent": "Mozilla/5.0"}
OTHER_DAYS = {2019: date(2019, 7, 5), 2024: date(2024, 7, 23)}  # full Budgets after a general election
GSEC = "Nifty 10 yr Benchmark G-Sec (Clean Price)"
# sector index in configs/sectors.json -> name in the NSE file, where they differ
ALIAS = {"Nifty Capital Goods": "Nifty India Manufacturing", "Nifty CPSE / Infra": "Nifty India Railways PSU", "Nifty Healthcare": "Nifty Healthcare Index",
         "Nifty Rural / Agri proxies": "Nifty Rural", "Nifty Services": "Nifty Services Sector", "Nifty Transport & Logistics": "Nifty Transportation & Logistics"}
# market theme in configs/market_themes.json -> the index that shows its effect
THEME = {"Equity derivatives and STT": "Nifty Capital Markets", "Banking, NBFC and credit": "Nifty Bank", "Insurance and pension": "Nifty Financial Services Ex-Bank",
         "Government securities and borrowing": GSEC, "REITs, InvITs and real assets": "Nifty REITs & InvITs",
         "Disinvestment and PSU stake sales": "Nifty CPSE", "Remittance, TCS and TDS": "Nifty India Tourism"}
SHOW = ["Nifty 50", "Nifty Bank", "Nifty PSU Bank", "Nifty Private Bank", "Nifty Capital Markets", "Nifty IT", "Nifty Auto", "Nifty FMCG", "Nifty Metal",
        "Nifty Pharma", "Nifty Energy", "Nifty Realty", "Nifty India Defence", "Nifty India Railways PSU", "Nifty Infrastructure"]


def budget_day(year: int) -> date:
    return OTHER_DAYS.get(year, date(year, 2, 1))


def _num(x):
    try:
        return float(str(x).strip())
    except ValueError:
        return None


def parse_nse(text: str) -> dict:
    """{index name: (close, change %)} from NSE's daily index file."""
    out = {}
    for r in csv.DictReader(io.StringIO(text)):
        c, p = _num(r.get("Closing Index Value")), _num(r.get("Change(%)"))
        if c is not None and p is not None:
            out[r["Index Name"].strip()] = (c, p)
    return out


def _get(url, timeout):
    r = requests.get(url, headers=HEAD, timeout=timeout)
    r.raise_for_status()
    return r


def closes(day: date, timeout=10) -> dict:
    """Index closes for one day, {} when there was no session or the file is not out yet."""
    try:
        got = parse_nse(_get(NSE.format(day), timeout).text)
    except (requests.RequestException, KeyError):
        return {}
    return got if "Nifty 50" in got else {}


def session(day: date, step=1, tries=5, today: date | None = None, get=closes):
    """First trading session from `day` onwards (step=1) or backwards (step=-1): (date, closes) or None."""
    today = today or datetime.now(IST).date()
    for i in range(tries):
        d = day + timedelta(days=i * step)
        if d <= today and (got := get(d)):
            return d, got
    return None


def intraday(day: date, timeout=8, before=None) -> dict:
    """Index moves so far on `day` against the previous close, for use before the closing file is out.
    The base is NSE's own close: Yahoo's daily history skips sessions for some sector indices."""
    if before is None:
        before = (session(day - timedelta(days=1), -1) or (None, {}))[1]
    out = {}
    for name, sym in LIVE.items():
        try:
            res = _get(YAHOO.format(sym.replace("^", "%5E").replace("=", "%3D")), timeout).json()["chart"]["result"][0]
            m = res["meta"]
            if datetime.fromtimestamp(m["regularMarketTime"], IST).date() != day:
                continue
            now, base = m["regularMarketPrice"], (before.get(name) or (None,))[0]
            chg = (now / base - 1) * 100 if base else m.get("regularMarketChangePercent")
            if chg is not None:
                out[name] = (now, chg)
        except (requests.RequestException, KeyError, IndexError, TypeError, ValueError):
            if not out:  # the first call failed: the feed is out of reach, do not wait for the rest
                return {}
    return out


def rupee(day: date, timeout=10):
    """(rate before the Budget, first rate after it), rupees per dollar."""
    try:
        rates = _get(FX.format(day - timedelta(days=6), day + timedelta(days=5)), timeout).json()["rates"]
    except (requests.RequestException, KeyError, ValueError):
        return None
    before = [v["INR"] for d, v in sorted(rates.items()) if d < day.isoformat()]
    after = [v["INR"] for d, v in sorted(rates.items()) if d >= day.isoformat()]
    return (before[-1], after[0]) if before and after else None


def fetch(year: int, today: date | None = None) -> dict | None:
    """{date, day, next_date, next, week_date, week, live, inr}; day/next/week are {index: (close, change %)}."""
    today = today or datetime.now(IST).date()
    bday = budget_day(year)
    if bday > today:
        return None
    first = session(bday, today=today)
    if not first:
        now = intraday(bday) if today == bday else {}
        return {"date": bday, "day": now, "live": datetime.now(IST).strftime("%H:%M IST")} if now else None
    out = {"date": first[0], "day": first[1], "live": "", "inr": rupee(first[0])}
    nxt = session(first[0] + timedelta(days=1), today=today)
    if nxt:
        out["next_date"], out["next"] = nxt
        last = session(min(today, first[0] + timedelta(days=8)), -1, 6, today)  # a week on; later moves have other causes
        if last and last[0] > nxt[0]:
            out["week_date"], out["week"] = last
    return out


def move(live, name, when="day"):
    """Change in % for a sector index named as in configs/sectors.json, or None."""
    got = ((live or {}).get(when) or {}).get(ALIAS.get(name, name))
    return got[1] if got else None


def since(live, name):
    """Change in % from the close before the Budget to about a week after it."""
    n = ALIAS.get(name, name)
    a, b = ((live or {}).get("day") or {}).get(n), ((live or {}).get("week") or {}).get(n)
    return (b[0] / (a[0] / (1 + a[1] / 100)) - 1) * 100 if a and b else None


def bonds(live):
    """(date, change %) of the 10-year benchmark price index in its first session with bond trading."""
    for d, k in (("date", "day"), ("next_date", "next")):
        got = ((live or {}).get(k) or {}).get(GSEC)
        if got and got[1]:
            return live[d], got[1]
    return None
