"""Download Budget documents into data/raw/<year>/ (cached)."""
import json
import sys
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

import requests

from . import docyear

ROOT = Path(__file__).resolve().parents[2]
CFG = ROOT / "configs" / "sources.json"


IST = timezone(timedelta(hours=5, minutes=30))


def today() -> date:
    """Date in India (servers run on UTC)."""
    return datetime.now(IST).date()


def budget_year(day: date | None = None) -> int:
    """FY start year of the latest Budget: from 1 Feb it is this year, else last year."""
    t = day or today()
    return t.year if t.month >= 2 else t.year - 1


def fy_label(year: int) -> str:
    """Year = FY start year (Apr-Mar). Budget of 1 Feb 2025 -> FY 2025-26."""
    return f"{year}-{(year + 1) % 100:02d}"


def prefix_for(year: int, current_year: int, cfg: dict) -> str:
    return (cfg["current_prefix"] if year == current_year
            else cfg["archive_prefix"].format(fy=fy_label(year)))


def candidates(year: int, current_year: int, cfg: dict) -> dict:
    """URLs to try per document, best first. Around 1 Feb the current and previous Budget may each sit
    at the main address or in the archive folder, so try both; docyear rejects the wrong one."""
    archive = cfg["archive_prefix"].format(fy=fy_label(year))
    if year >= current_year:
        order = [cfg["current_prefix"], archive]
    elif year == current_year - 1:
        order = [archive, cfg["current_prefix"]]
    else:
        order = [archive]
    return {k: [cfg["base"] + pre + p for pre in order] for k, p in cfg["docs"].items()}


def fetch_year(year: int, current_year: int, raw_dir: Path | None = None,
               only=None, session=None) -> dict:
    cfg = json.loads(CFG.read_text())
    raw = (raw_dir or ROOT / "data" / "raw") / str(year)
    raw.mkdir(parents=True, exist_ok=True)
    s = session or requests
    out = {}
    for key, pdf_urls in candidates(year, current_year, cfg).items():
        if only and key not in only:
            continue
        # Excel (published weeks after budget day) preferred; PDF is the fallback.
        cands = [(cfg["xlsx"][key].rsplit(".", 1)[1], cfg["xlsx"][key])] if key in cfg.get("xlsx", {}) else []
        cands += [("pdf", u) for u in pdf_urls]
        cached = next((raw / f"{key}.{e}" for e, _ in cands
                       if (raw / f"{key}.{e}").exists() and (raw / f"{key}.{e}").stat().st_size > 0), None)
        if cached:
            out[key] = cached
            continue
        for ext, u in cands:
            if not u.startswith("http"):
                u = cfg["base"] + prefix_for(year, current_year, cfg) + u
            try:
                r = s.get(u, timeout=60)
                r.raise_for_status()
            except Exception as e:  # try next format; report if none work
                print(f"WARN {year} {key}.{ext}: {e}", file=sys.stderr)
                continue
            dest = raw / f"{key}.{ext}"
            dest.write_bytes(r.content)
            why = docyear.mismatch(dest, key, year)
            if why:
                print(f"WARN {year} {key}.{ext}: {why} ({u})", file=sys.stderr)
                dest.unlink()
                continue
            out[key] = dest
            break
    return out


if __name__ == "__main__":
    y = int(sys.argv[1])
    cur = int(sys.argv[2]) if len(sys.argv) > 2 else y
    print(fetch_year(y, cur))
