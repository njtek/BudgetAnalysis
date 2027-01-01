"""MoSPI National Accounts, 2022-23 base: nominal GDP and GVA by industry for the % of GDP ratios and sector shares.

configs/gdp_nas.json is built from the india-open-data `mospi-nas/` pages (MoSPI eSankhyiki API):

    python -m budget.nas [PAGES_DIR_OR_URL]   # default: the public data branch of njtek/india-open-data

GDP series used by the report (detail.gdp_table):
- "new" (default): MoSPI's 2022-23 base series (back series up to 2021-22, current series after) for every year MoSPI
  has published. A later year the Budget projects takes the Budget's own nominal growth on top of MoSPI's level, so a
  BE ratio sits on the same base as the history.
- "budget": the GDP printed in each Budget at a Glance footnote (2011-12 base up to the FY27 Budget), as before.
"""
from __future__ import annotations

import gzip
import json
import sys
import urllib.request
from datetime import UTC, datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
CFG = ROOT / "configs" / "gdp_nas.json"
RAW = "https://raw.githubusercontent.com/njtek/india-open-data/data/mospi-nas/pages/"
PAGE = "nas_2022-23_{series}_annually_{ind:02d}.json.gz"
GVA, GDP = 1, 5
# Estimate stages, least to most final; an unnamed stage (the back series) ranks as final.
STAGES = ("first advance", "second advance", "provisional", "first revised", "second revised", "third revised",
          "additional", "final")
# MoSPI industries grouped the way the report shows them.
SECTORS = {
    "Agriculture, Livestock, Forestry and Fishing": "Agriculture",
    "Mining and Quarrying": "Mining",
    "Manufacturing": "Manufacturing",
    "Electricity, Gas, Water Supply & Other Utility Services": "Utilities",
    "Construction": "Construction",
    "Trade, Repair, Hotels and Restaurants": "Trade, hotels, transport and communication",
    "Transport, Storage, Communication & Services Related to Broadcasting": "Trade, hotels, transport and communication",
    "Financial Services": "Finance, real estate and professional services",
    "Real Estate, Ownership of Dwelling & Professional Services": "Finance, real estate and professional services",
    "Public Administration and Defence": "Public administration and other services",
    "Other Services": "Public administration and other services",
}
# Group rows MoSPI gives in the current series beside their parts.
GROUPS = {
    "Trade, Hotels, Transport, Communication & Services Related to Broadcasting": "Trade, hotels, transport and communication",
    "Financial, Real Estate & Professional Services": "Finance, real estate and professional services",
    "Public Administration, Defence & Other Services": "Public administration and other services",
}
TOTAL_GVA = "Total Gross Value Added"


def fy_start(label: str) -> int:
    """'2021-22' or '1999-2000' -> 2021 / 1999."""
    return int(str(label)[:4])


def stage(rev) -> int:
    t = str(rev or "").lower()
    return next((i for i, s in enumerate(STAGES) if t.startswith(s)), len(STAGES))


def _num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def _best(rows):
    """One record per year: the latest estimate stage."""
    out = {}
    for r in rows:
        y = fy_start(r["year"])
        if y not in out or stage(r.get("revision")) >= stage(out[y].get("revision")):
            out[y] = r
    return out


def gdp_levels(back: list, current: list) -> dict:
    """{fy: {"nominal", "real", "stage"}}; the current series wins where both give a year."""
    out = {}
    for rows in (back, current):
        for y, r in _best(rows).items():
            out[y] = {"nominal": _num(r.get("current_price")), "real": _num(r.get("constant_price")),
                      "stage": r.get("revision") or "Back series"}
    return dict(sorted(out.items()))


def gva_sectors(back: list, current: list) -> dict:
    """{fy: {sector: nominal GVA}} at current prices, plus 'Total'. Industry totals only: no sub-industries or
    institutional sectors. The current series wins where both give a year; a group's own row wins over its parts."""
    def pick(rows):
        best = {}
        for r in rows:
            if r.get("subindustry") or r.get("institutional_sector") or r.get("quarter") or not r.get("industry"):
                continue
            k = (fy_start(r["year"]), r["industry"])
            if k not in best or stage(r.get("revision")) >= stage(best[k].get("revision")):
                best[k] = r
        return best
    rows = {**pick(back), **pick(current)}
    out: dict = {}
    for y in sorted({y for y, _ in rows}):
        inds = {i: _num(r.get("current_price")) for (yy, i), r in rows.items() if yy == y}
        sec: dict = {}
        for i, v in inds.items():
            if v is None:
                continue
            if i == TOTAL_GVA:
                sec["Total"] = v
            elif i in GROUPS:
                sec[GROUPS[i]] = v
            elif i in SECTORS and not any(g in inds and GROUPS[g] == SECTORS[i] for g in GROUPS):
                sec[SECTORS[i]] = sec.get(SECTORS[i], 0.0) + v
        out[y] = sec
    return out


def _read(src: str, name: str) -> list:
    if src.startswith("http"):
        req = urllib.request.Request(src + name, headers={"User-Agent": "BudgetAnalysis"})
        with urllib.request.urlopen(req, timeout=60) as r:
            blob = r.read()
    else:
        p = Path(src) / name
        if not p.exists():
            return []
        blob = p.read_bytes()
    return json.loads(gzip.decompress(blob))


def build(src: str = RAW) -> dict:
    pages = {(s, i): _read(src, PAGE.format(series=s, ind=i)) for s in ("back", "current") for i in (GVA, GDP)}
    return {
        "_note": "MoSPI National Accounts, base 2022-23 (back series to 2021-22, current series after). Rs crore, FY start year.",
        "source": "MoSPI eSankhyiki API via njtek/india-open-data mospi-nas/",
        "built_at": datetime.now(UTC).isoformat(timespec="seconds"),
        "gdp": {str(y): v for y, v in gdp_levels(pages[("back", GDP)], pages[("current", GDP)]).items()},
        "gva": {str(y): v for y, v in gva_sectors(pages[("back", GVA)], pages[("current", GVA)]).items()},
    }


def load() -> dict:
    return json.loads(CFG.read_text()) if CFG.exists() else {}


def nominal() -> dict:
    """{fy: nominal GDP} on the 2022-23 base, MoSPI years only."""
    return {int(y): v["nominal"] for y, v in load().get("gdp", {}).items() if v.get("nominal")}


def rebase(budget: dict, mospi: dict | None = None) -> dict:
    """GDP table on the 2022-23 base: MoSPI's level where published, then the Budget's own growth for later years."""
    mospi = nominal() if mospi is None else mospi
    if not mospi:
        return dict(budget)
    out = {y: v for y, v in mospi.items() if y >= min(budget, default=y)} if budget else dict(mospi)
    last = max(mospi)
    for y in sorted(k for k in budget if k > last):
        prev = out.get(y - 1)
        if prev and budget.get(y - 1):
            out[y] = prev * budget[y] / budget[y - 1]
    return dict(sorted(out.items()))


def sector_shares(data: dict | None = None) -> dict:
    """{fy: {sector: % of total GVA}} on the 2022-23 base."""
    g = (data or load()).get("gva", {})
    return {int(y): {k: v / s["Total"] * 100 for k, v in s.items() if k != "Total"} for y, s in g.items() if s.get("Total")}


def old_vs_new() -> dict:
    """MoSPI's own comparison of the 2011-12 and 2022-23 bases by industry (press note of 27 Feb 2026, Annexure-I)."""
    p = ROOT / "configs" / "gdp_old_vs_new.json"
    return json.loads(p.read_text()) if p.exists() else {}


if __name__ == "__main__":
    out = build(sys.argv[1] if len(sys.argv) > 1 else RAW)
    if not out["gdp"]:
        raise SystemExit("No GDP pages found.")
    CFG.write_text(json.dumps(out, indent=1) + "\n")
    print(f"Wrote {CFG}: GDP {min(out['gdp'])}-{max(out['gdp'])}, GVA years {len(out['gva'])}")
