"""Normalisation helpers. Year-to-year comparisons use % of nominal GDP, not Rs crore levels.

GDP per FY comes from detail.gdp_table() (newest budget's figure per FY wins, see pipeline).
Column order everywhere: actual (FY-2), BE (FY-1), RE (FY-1), BE (FY).
"""
import re
import textwrap

from .analyst import inr
from .detail import gdp_table


def num(v):
    """Rs crore with Indian digit grouping (15,74,431); negatives in brackets."""
    return "n/a" if v is None else inr(v) if v >= 0 else f"({inr(-v)})"


def signed(v, dp=2):
    """Signed number without a sign on zero: +0.04, -0.30, 0.00."""
    s = f"{v:+.{dp}f}"
    return s[1:] if not float(s) else s


_JUNK = re.compile(r"\s+(?:CENTRAL SECTOR|CENTRALLY SPONSORED) SCHEMES\b.*$|\s+Department of (?:Water Resources|Land Resources)\b.*$")


def short(name, width=72):
    """Scheme or ministry name without stray page headers, cut at a word boundary."""
    return textwrap.shorten(_JUNK.sub("", str(name)), width, placeholder=" ...")


def gdp_cols(year: int):
    """[GDP for actual, BE, RE, BE-current columns] or None when the current-year figure is missing."""
    gt = gdp_table()
    g = [gt.get(year - 2), gt.get(year - 1), gt.get(year - 1), gt.get(year)]
    return g if g[3] and g[2] else None


def gdp_years(years):
    """GDP per FY start year in `years`, None if fewer than 3 are known."""
    gt = gdp_table()
    g = [gt.get(y) for y in years]
    return g if sum(1 for x in g if x) >= 3 else None


def pct(v, g):
    return None if v is None or not g else v / g * 100


def cells(vals4, g4, dp=2):
    """['BE share of GDP', 'pp change vs RE'] as strings; blanks when data is missing."""
    if not g4:
        return ["", ""]
    cur, prv = pct(vals4[3], g4[3]), pct(vals4[2], g4[2])
    return ["" if cur is None else f"{cur:.{dp}f}%",
            "" if cur is None or prv is None else f"{signed(cur - prv, dp)} pp"]


def gdp_row(vals4, g4, dp=2):
    """Four '% of GDP' strings for the year columns."""
    return [("" if pct(v, g) is None else f"{pct(v, g):.{dp}f}%") for v, g in zip(vals4, g4 or [None] * 4)]
