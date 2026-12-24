"""Chart specs (native, editable Word charts). Each function returns an nchart.Chart; report code inserts it."""
from .metrics import fy, label, trend
from .nchart import PAL, Chart
from .norm import short

NAVY, MID, LIGHT, PALE = "1F3888", "2457C5", "9DC3E6", "DDEBF7"
ORANGE, PEACH = "C55A11", "F4B183"
GREEN, RED, AMBER, GREY = NAVY, ORANGE, MID, "A6A6A6"  # positive / negative / in-between / n.a. in the two-colour scheme
LINES = SHADES = PAL  # one series palette everywhere, in a fixed order
CMP = ["C9D3E3", "9DC3E6", "5B9BD5", NAVY]  # periods, oldest to newest: light to dark


def _hue(i, name=""):
    return PAL[-1] if name.startswith("Other (cash") else PAL[i % len(PAL)]


def _norm(series: dict, gdp):
    """Divide each series (Rs crore) by GDP per column; returns % of GDP, None where GDP missing."""
    return {k: [None if x is None or not g else x / g * 100 for x, g in zip(v, gdp)] for k, v in series.items()}


def _clean(series: dict):
    return {k: v for k, v in series.items() if v and any(x for x in v)}


def compare_bars(parsed: dict, year: int, keys: list, title: str) -> Chart | None:
    keys = [k for k in keys if k in parsed["items"]]
    if not keys:
        return None
    cols = [("actual", f"Actual-{fy(year-2)}"), ("be", f"BE-{fy(year-1)}"), ("re", f"RE-{fy(year-1)}"), ("be_next", f"BE-{fy(year)}")]
    g = parsed["items"].get("gdp") or {}
    if g.get("be_next"):
        ser = [(n, [((parsed["items"][k].get(c) or 0) / g[c] * 100) if g.get(c) else None for k in keys], CMP[i]) for i, (c, n) in enumerate(cols)]
        return Chart("bar", [label(k) for k in keys], ser, f"{title} (% of GDP)", "0.0")
    ser = [(n, [(parsed["items"][k].get(c) or 0) / 1e5 for k in keys], CMP[i]) for i, (c, n) in enumerate(cols)]
    return Chart("bar", [label(k) for k in keys], ser, f"{title} (Rs lakh crore)", "0.0")


def trend_line(parsed_by_year: dict, key: str, title: str) -> Chart | None:
    t = {y: v for y, v in trend(parsed_by_year, key).items() if v is not None}
    if len(t) < 2:
        return None
    return Chart("line", [fy(y) for y in t], [(label(key), [v / 1e5 for v in t.values()], NAVY)], title, "0.0")


def mix_bar(parsed: dict, year: int, keys: list, title: str) -> Chart | None:
    items = [(label(k), parsed["items"][k].get("be_next")) for k in keys if k in parsed["items"]]
    items = [(n, v / 1e5) for n, v in items if v]
    if not items:
        return None
    return Chart("barh", [n for n, _ in items], [("BE", [v for _, v in items], MID)], f"{title}, BE-{fy(year)} (Rs lakh crore)", "0.00")


def long_series(by_year: dict, keys: list, title: str, ratio_pairs=None) -> Chart | None:
    """Time series as % of GDP (keys) plus ratio pairs, all in %. Falls back to Rs lakh crore without GDP."""
    from . import series as S
    has_gdp = any("gdp" in p["items"] for p in by_year.values())
    sers = []
    for k in keys:
        s = S.ratio(by_year, k, "gdp") if has_gdp else S.build(by_year, k)
        if len(s) >= 3:
            sers.append((label(k), s, 100 if has_gdp else 1e-5))
    for name, num, den in (ratio_pairs or []):
        s = S.ratio(by_year, num, den)
        if len(s) >= 3:
            sers.append((name, s, 100))
    if not sers:
        return None
    ys = sorted({y for _, s, _ in sers for y in s})[-14:]
    out = []
    for i, (n, s, m) in enumerate(sers):
        out.append((n.replace(" (% of GDP)", ""), [s[y][0] * m if y in s else None for y in ys], _hue(i)))
    return Chart("line", [fy(y) for y in ys], out, title, "0.0", axis_title="" if not keys else "% of GDP" if has_gdp else "Rs lakh crore")


def stacked(cols: list, series: dict, title: str, ylabel="Rs lakh crore", gdp: list | None = None, total="Total") -> Chart | None:
    """gdp: nominal GDP per column; when given the chart shows % of GDP (year-to-year comparisons are normalised)."""
    series = _clean(series)
    if not series:
        return None
    if gdp:
        series, ylabel, fmt = _norm(series, gdp), "% of GDP", "0.0"
        return Chart("stack", cols, [(k, v, _hue(i, k)) for i, (k, v) in enumerate(series.items())], title, fmt, axis_title=ylabel, total=total)
    return Chart("stack", cols, [(k, [x / 1e5 for x in v], _hue(i, k)) for i, (k, v) in enumerate(series.items())], title, "0.0", axis_title=ylabel, total=total)


def hbar(items: list, title: str, xlabel="Rs lakh crore", n=12) -> Chart | None:
    items = [(l, v) for l, v in items if v][:n]
    if not items:
        return None
    return Chart("barh", [short(l, 48) for l, _ in items], [(xlabel, [v / 1e5 for _, v in items], PAL[0])], title, "0.00",
                 axis_title=xlabel)


def lines(years: list, series: dict, title: str, kinds: list | None = None, ylabel="Rs lakh crore", gdp: list | None = None) -> Chart | None:
    series = _clean(series)
    if not series:
        return None
    cats = [fy(y) + (f" {k}" if k in ("RE", "BE") else "") for y, k in zip(years, kinds or [""] * len(years))]
    if gdp:
        return Chart("line", cats, [(k, v, _hue(i, k)) for i, (k, v) in enumerate(_norm(series, gdp).items())], title, "0.0", axis_title="% of GDP")
    return Chart("line", cats, [(k, [x / 1e5 for x in v], _hue(i, k)) for i, (k, v) in enumerate(series.items())], title, "0.0", axis_title=ylabel)


def stacked_pct(cols: list, series: dict, title: str) -> Chart | None:
    series = {k: v for k, v in series.items() if v and any(abs(x) > 0.05 for x in v)}
    if not series:
        return None
    return Chart("stack", cols, [(k, v, _hue(i, k)) for i, (k, v) in enumerate(series.items())], title, "0", axis_title="% of deficit")


def pct_lines(cols: list, series: dict, title: str, last_be=True, ylabel="% of GDP") -> Chart | None:
    series = {k: v for k, v in series.items() if v and any(x is not None for x in v)}
    if not series:
        return None
    flat = [x for v in series.values() for x in v if x is not None] if len(series) == 1 else []
    lo = (min(flat) - (max(flat) - min(flat))) // 10 * 10 if flat else 0  # one labelled line: use the height for the movement
    return Chart("line", cols, [(k, v, _hue(i, k)) for i, (k, v) in enumerate(series.items())], title, "0.0", axis_title=ylabel, vmin=lo if lo > 0 else None, height=2.0 if flat else None)


def pct_bars(cols: list, series: dict, title: str) -> Chart | None:
    """Paired bars of values already in %, each with its number on top."""
    series = {k: v for k, v in series.items() if v and any(x is not None for x in v)}
    return Chart("bar", cols, [(k, v, PAL[i % len(PAL)]) for i, (k, v) in enumerate(series.items())], title, "0.0", gap=45) if series else None


def grouped(cols: list, series: dict, title: str, ylabel="Rs lakh crore", line: dict | None = None, scale=1e5, fmt="0.0", gdp: list | None = None) -> Chart | None:
    series = _clean(series)
    if not series:
        return None
    if gdp:
        return Chart("bar", cols, [(k, v, _hue(i, k)) for i, (k, v) in enumerate(_norm(series, gdp).items())], title, "0.0", axis_title="% of GDP")
    return Chart("bar", cols, [(k, [x / scale for x in v], _hue(i, k)) for i, (k, v) in enumerate(series.items())], title, fmt, axis_title=ylabel)


def growth_vs_gdp(labels: list, growth: list, colors: list, gdp_growth: float, title: str) -> Chart | None:
    if not labels:
        return None
    return Chart("barh", labels, [("Budgeted growth", [g * 100 for g in growth], MID)], f"{title} (nominal GDP growth {gdp_growth * 100:.1f}%)", '0.0"%"', pcolors=[c.lstrip("#") for c in colors])


def diverging(labels: list, values: list, title: str, xlabel="Net signal") -> Chart | None:
    if not labels:
        return None
    return Chart("barh", labels, [(xlabel, values, MID)], title, "0", pcolors=[GREEN if v > 0 else RED if v < 0 else "BFBFBF" for v in values])


def hit_bars(labels: list, ratios: list, title: str, note="") -> Chart | None:
    if not labels:
        return None
    lo = int(min(ratios) * 100 // 5 * 5) - 5
    return Chart("barh", labels, [("Actual as % of BE", [r * 100 for r in ratios], MID)], title, '0"%"', vmin=min(lo, 90), vmax=max(105, int(max(ratios) * 100) + 5),
                 pcolors=[GREEN if r >= 0.99 else AMBER if r >= 0.95 else RED for r in ratios], note=note)


def contributions(rows: list, title: str, note="") -> Chart | None:
    """Signed contributions that add up to a total: help in blue, harm in orange, the total in navy."""
    if not rows:
        return None
    tot = sum(v for _, v in rows)
    return Chart("barh", [k for k, _ in rows] + ["Change in the deficit"], [("pp of GDP", [round(v, 3) for _, v in rows] + [round(tot, 3)], PAL[0])], title, "+0.00;-0.00;0.00",
                 pcolors=[PAL[0] if v < 0 else PAL[1] for _, v in rows] + [NAVY], note=note)


def moves(labels: list, pcts: list, title: str, note="", highlight=()) -> Chart | None:
    """Percentage moves, falls in orange and rises in blue; `highlight` names (the benchmark) are grey."""
    if not labels:
        return None
    return Chart("barh", labels, [("Change, %", [round(p, 2) for p in pcts], PAL[0])], title, "+0.0;-0.0;0.0", note=note,
                 pcolors=["8C96A3" if l in highlight else PAL[0] if p >= 0 else PAL[1] for l, p in zip(labels, pcts)])


def shares(rows: list, cur: str, prev: str, title: str, n=6) -> Chart | None:
    """Two bars per item: % of GDP this year and last. rows = [(label, share, last year's share)], largest first."""
    rows = [r for r in rows if r[1] is not None][:n]
    if not rows:
        return None
    return Chart("barh", [r[0] for r in rows], [(cur, [r[1] for r in rows], PAL[0]), (prev, [r[2] for r in rows], "B4C7E7")], title, "0.00", axis_title="% of GDP")


def share_moves(rows: list, title: str) -> Chart | None:
    """Change in % of GDP per item: rises in blue, falls in orange."""
    if not rows:
        return None
    return Chart("barh", [k for k, _ in rows], [("Points of GDP", [round(v, 3) for _, v in rows], PAL[0])], title, "+0.00;-0.00;0.00", height=1.5, pcolors=[PAL[0] if v >= 0 else PAL[1] for _, v in rows])
