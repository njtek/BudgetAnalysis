"""Collect detail tables (receipt trends, tax mix, expenditure composition, ministries, schemes,
subsidies) for a year from raw PDFs, cached as data/parsed/<year>_detail.json."""
import json
from pathlib import Path

from . import deficit, expprofile, major, receipts, receipts_extra, expprofile_extra

ROOT = Path(__file__).resolve().parents[2]


_GDP_OVERRIDE: dict = {}


def set_gdp(table: dict) -> None:
    """Newest-budget GDP figures (FY start year -> Rs crore) that override the bundled config."""
    _GDP_OVERRIDE.clear()
    _GDP_OVERRIDE.update({int(k): v for k, v in (table or {}).items()})


SERIES = "new"  # "new": MoSPI 2022-23 base (see nas.py); "budget": the GDP each Budget prints (2011-12 base)


def set_series(name: str) -> None:
    global SERIES
    if name not in ("new", "budget"):
        raise ValueError(f"unknown GDP series {name!r}")
    SERIES = name


def budget_gdp_table() -> dict:
    """Nominal GDP as the Budgets state it: bundled config, then the newest Budget's footnote per FY."""
    p = ROOT / "configs" / "gdp.json"
    base = {int(k): v for k, v in json.loads(p.read_text())["gdp"].items()} if p.exists() else {}
    return {**base, **_GDP_OVERRIDE}


def gdp_table(series: str | None = None) -> dict:
    """Nominal GDP per FY start year (Rs crore) on the chosen series. See nas.rebase for the "new" series."""
    b = budget_gdp_table()
    if (series or SERIES) == "budget":
        return b
    from . import nas
    return nas.rebase(b)


def _add_extras(out: dict, raw: Path) -> bool:
    """Parse extra Receipt Budget tables and Annex 14 from raw PDFs into out. True if anything was added."""
    rp, ap = raw / "receipt.pdf", raw / "annex14.pdf"
    r = rp if rp.exists() and "taxlines" not in out else None
    a = ap if ap.exists() and "redemptions" not in out else None
    ep = raw / "expenditure_profile.pdf"
    e = ep if ep.exists() and "transfers" not in out else None
    if not (r or a or e):
        return False
    try:
        if r or a:
            out.update(receipts_extra.extras(r, a))
        if e:
            out.update(expprofile_extra.extras(e))
    except Exception as e:
        out.setdefault("errors", []).append(f"extras: {e}")
    return True


def _add_base(out: dict, raw: Path) -> bool:
    """Parse the main tables of any document whose tables are not stored yet (PDFs can arrive days apart)."""
    added = False
    for name, marker, fn in (("receipt.pdf", "abstract", lambda p: {"trends": receipts.trends(p), "abstract": receipts.abstract(p)}),
                             ("expenditure_profile.pdf", "ministries", expprofile.statements),
                             ("bag.pdf", "major_items", lambda p: {"major_items": major.read(p)}),
                             ("bag.xlsx", "major_items", lambda p: {"major_items": major.read(p)}),
                             ("bag.pdf", "financing", deficit.read),
                             ("bag.xlsx", "financing", deficit.read)):
        p = raw / name
        if p.exists() and marker not in out:
            try:
                out.update(fn(p))
            except Exception as e:  # keep going; report missing parts
                out.setdefault("errors", []).append(f"{name}: {e}")
            added = True
    return added


def without_switches(det: dict) -> dict:
    """Gross market borrowing and repayments without switches. The documents include them on both sides, but a switch
    swaps one bond for another and raises no money, so the reports leave it out. Safe to apply twice."""
    r = ((det or {}).get("trends") or {}).get("rows") or {}
    sw = r.pop("switching", None)
    fresh, gross, rep = r.pop("fresh_borrowings", None), r.get("gross_market_borrowings"), r.get("repayments")
    less = lambda xs: [x if x is None or i >= len(sw) or sw[i] is None else x - sw[i] for i, x in enumerate(xs)] if sw else xs
    if gross:
        net = less(gross)
        r["gross_market_borrowings"] = [fresh[i] if fresh and i < len(fresh) and fresh[i] else v for i, v in enumerate(net)]
    if rep:
        r["repayments"] = less(rep)
    return det


def load(year: int, data: Path) -> dict:
    """Detail tables: cache in data/parsed (temp dir first, then the bundled repo data), then raw PDFs."""
    raw = data / "raw" / str(year)
    for base in (data, ROOT / "data"):
        cache = base / "parsed" / f"{year}_detail.json"
        if cache.exists():
            out = json.loads(cache.read_text())
            ours = ROOT / "data" / "parsed" / cache.name
            if ours != cache and ours.exists():  # tables shipped with the app that the saved copy predates
                out = {**json.loads(ours.read_text()), **{k: v for k, v in out.items() if v}}
            base_added = _add_base(out, raw)
            if _add_extras(out, raw) or base_added:  # newer docs on disk fill in missing tables
                tmp = data / "parsed" / f"{year}_detail.json"
                tmp.parent.mkdir(parents=True, exist_ok=True)
                tmp.write_text(json.dumps(out))
            return without_switches(out)
    cache = data / "parsed" / f"{year}_detail.json"
    out = {}
    _add_base(out, raw)
    _add_extras(out, raw)
    if out:
        cache.parent.mkdir(parents=True, exist_ok=True)
        cache.write_text(json.dumps(out))
    return without_switches(out)
