"""Sources of financing the fiscal deficit and the debt trend (Budget at a Glance, also published as bag2.pdf).

Stored in <year>_detail.json:
  "financing": {"rows": [{key, label, actual, be, re, be_next}], "total": {...}}  rows add up to total = fiscal deficit
  "debt_trend": [{"fy": 2017, "kind": "Actual"|"RE"|"BE", "frbm": 48.9, "liabilities": 48.2}, ...]  % of GDP, from a chart"""
import re

from .analyst import bps
from . import tabular as T

COLS = ["actual", "be", "re", "be_next"]
TITLE = r"Sources of Financ\w+ Fiscal Deficit"
ITEMS = [  # key, label, pattern on the printed label
    ("market", "Market borrowings (G-sec)", r"Market Borrowing"), ("tbill", "Short-term borrowing (T-bills)", r"Short[ -]?term"),
    ("small_savings", "Securities against small savings", r"Securities against|Small Savings"), ("spf", "State provident funds", r"Provident"),
    ("other", "Other receipts (internal debt and public account)", r"Other Receipts|Public Account"),
    ("external", "External debt", r"External Debt"), ("cash", "Draw-down of cash balance", r"Draw[ -]*Down"),
]
LABELS = {k: n for k, n, _ in ITEMS}
MARKET_ALL = "Market borrowings, including T-bills"


def parse_lines(lines) -> dict:
    """{} when the table is absent; raises when the rows do not add up to the published Grand Total."""
    ls = [T.clean(l) for l in lines]
    start = next((i for i, l in enumerate(ls) if re.search(TITLE, l, re.I)), None)
    if start is None:
        return {}
    found, labels, total, pending, provisional = {}, {}, None, "", False
    for line in ls[start + 1:]:
        provisional = provisional or (not found and "Provisional" in line)  # July 2024 had a fifth column
        n = 5 if provisional else 4
        line = re.sub(r"\(\s*-\s*\)\s*|(?<![\w)])-\s+(?=\d)", "-", line.replace("*", " "))
        r = T.split_row(line, n)
        if not r or re.fullmatch(r"(?:20\d\d\s*-?\s*)*", r[0]):
            pending = f"{pending} {line}".strip() if re.search(r"[A-Za-z]{3}", line) else pending
            continue
        label, nums = r
        if provisional:
            nums = nums[:3] + nums[4:]
        if re.search(r"Grand Total", label, re.I):
            total = dict(zip(COLS, nums))
            break
        for text in (label, f"{pending} {label}"):  # the label may wrap onto the lines above
            hit = next(((k, name) for k, name, p in ITEMS if re.search(p, text, re.I)), None)
            if hit:
                break
        pending = ""
        if not hit or hit[0] in found:
            continue  # "Debt Receipts (Net)" subtotal
        key, labels[key] = hit
        found[key] = nums
    if not total or len(found) < 5:
        return {}
    gap = [total[c] - sum(v[j] for v in found.values()) for j, c in enumerate(COLS)]
    if any(abs(g) > 10 for g in gap):  # published rows are rounded; more than that means a row was misread
        raise ValueError(f"deficit financing does not add up to the total: {gap}")
    if "tbill" not in found and "market" in found:
        labels["market"] = MARKET_ALL  # older Budgets print G-sec and T-bills as one line
    rows = [{"key": k, "label": labels[k], **dict(zip(COLS, found[k]))} for k, _, _ in ITEMS if k in found]
    return {"rows": rows, "total": total}


def _upright(words) -> list[tuple]:
    """Year labels printed sideways arrive as pieces stacked bottom-up, each written backwards: join them per column."""
    cols = []
    for w, x, t in sorted((p for p in words if re.fullmatch(r"[\d-]{1,2}|[RBE]{1,2}", p[0])), key=lambda p: p[1]):
        if not cols or x - cols[-1][0][1] > 3:
            cols.append([])
        cols[-1].append((w, x, t))
    out = []
    for col in cols:
        col.sort(key=lambda p: -p[2])
        m = re.search(r"20\d\d-\d\d(?:RE|BE)?", "".join(w[::-1] for w, _, _ in col))
        if m:
            out.append((m[0], col[0][1], col[0][2]))
    return out


def parse_chart(words) -> list[dict]:
    """Debt trend from the chart's text: words = [(text, x0, top)]. [] unless every year has its two values."""
    at = next((t for w, x, t in words if w == "DEBT" and any(o == "TRENDS" and abs(u - t) < 4 for o, _, u in words)), None)
    if at is None:
        return []
    below = [(w, x, t) for w, x, t in words if t > at]
    years = sorted((x, int(w[:4]), w[7:] or next((o for o, ox, u in below if o in ("RE", "BE") and abs(ox - x) < 30 and abs(u - t) < 20), "Actual"))
                   for w, x, t in below + _upright(below) if re.fullmatch(r"20\d\d-\d\d(?:RE|BE)?", w))
    pct = [(x, float(w[:-1])) for w, x, t in below if re.fullmatch(r"\d\d\.\d%", w)]
    if not pct or not years:
        return []
    axis = min(x for x, _ in pct)  # the axis labels are the leftmost column
    pct = sorted(p for p in pct if p[0] > axis + 5)
    if len(pct) != 2 * len(years):
        return []
    out = []
    for i, (_, y, kind) in enumerate(years):
        lo, hi = sorted(v for _, v in pct[2 * i:2 * i + 2])
        out.append({"fy": y, "kind": kind, "frbm": hi, "liabilities": lo})  # the FRBM definition adds off-budget debt
    return out


def chart_text(path) -> str:
    """Numbers and words with positions on the debt chart's page, for diagnosing a failed read."""
    import pdfplumber
    with pdfplumber.open(path) as pdf:
        for i, page in enumerate(pdf.pages):
            words = page.extract_words()
            if any("DEBT" in w["text"] for w in words) and sum("%" in w["text"] for w in words) > 20:
                low = [w for w in words if w["top"] > page.height * 0.45 and w["text"].isascii()]
                return f"page {i + 1}: " + " ".join(f"{w['text']}@{w['x0']:.0f},{w['top']:.0f}" for w in low)[:3500]
    return "no page with DEBT and percentages"


def read(path) -> dict:
    """{"financing": ..., "debt_trend": [...]} from a Budget at a Glance file (full booklet or bag2; PDF or Excel)."""
    if path.suffix in (".xlsx", ".xls"):
        from .parse import xlsx_lines
        fin = parse_lines(xlsx_lines(path))
        return {"financing": fin} if fin else {}
    import pdfplumber
    out = {}
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""
            if "financing" not in out and re.search(TITLE, text, re.I):
                fin = parse_lines(text.splitlines())
                if fin:
                    out["financing"] = fin
            if "debt_trend" not in out and re.search(r"TRENDS IN DEBT", text):
                chart = parse_chart([(w["text"], w["x0"], w["top"]) for w in page.extract_words()])
                if chart:
                    out["debt_trend"] = chart
    return out


def rows(detail) -> dict:
    """{key: row} of one Budget."""
    return {r["key"]: r for r in ((detail or {}).get("financing") or {}).get("rows") or []}


def merged(detail) -> dict:
    """{key: [actual, be, re, be_next]} with T-bills inside market borrowings, as older Budgets print them."""
    out = {}
    for k, r in rows(detail).items():
        k = "market" if k == "tbill" else k
        out[k] = [a + r[c] for a, c in zip(out.get(k) or [0] * 4, COLS)]
    return out


def history(details) -> tuple[dict, dict, dict]:
    """(kinds, labels, data): {fy: Actual/RE/BE}, {key: label}, {key: {fy: Rs crore}}. The newest Budget wins for each year."""
    kinds, data = {}, {}
    for y in sorted(details, reverse=True):
        m = merged(details[y])
        if not m:
            continue
        m["total"] = [details[y]["financing"]["total"][c] for c in COLS]
        for fy, j, kind in ((y, 3, "BE"), (y - 1, 2, "RE"), (y - 2, 0, "Actual")):
            if fy not in kinds:
                kinds[fy] = kind
                for k, v in m.items():
                    data.setdefault(k, {})[fy] = v[j]
    labels = {**LABELS, "market": MARKET_ALL, "total": "Fiscal deficit"}
    order = [k for k, _, _ in ITEMS] + ["total"]
    return kinds, labels, {k: data[k] for k in order if k in data}


def debt(detail, details=None) -> list[dict]:
    """The debt trend of the newest Budget that prints one, latest year last."""
    for y, d in [(None, detail), *sorted((details or {}).items(), reverse=True)]:
        if (d or {}).get("debt_trend"):
            return d["debt_trend"]
    return []


def debt_at(trend, year):
    return next((d for d in trend if d["fy"] == year), None)


def headline(detail) -> str:
    m, t = merged(detail), ((detail or {}).get("financing") or {}).get("total") or {}
    if not m or not t.get("be_next"):
        return "How the fiscal deficit is financed"
    s = m.get("market", [0] * 4)[3] / t["be_next"] * 100
    return f"Market borrowing funds {s:.0f}% of the fiscal deficit" + (f"; small savings {m['small_savings'][3] / t['be_next'] * 100:.0f}%" if "small_savings" in m else "")


def points(detail, year: int, cur: str, prev: str) -> list[tuple]:
    """(icon, heading, text) on the financing mix; cur/prev = FY labels of this and last year. **...** marks the point."""
    from .analyst import inr
    m, t = merged(detail), ((detail or {}).get("financing") or {}).get("total") or {}
    if not m or not t.get("be_next") or not t.get("re"):
        return []
    share = lambda k, j, c: m[k][j] / t[c] * 100 if k in m else 0
    signed = lambda v: f"Rs {inr(abs(v))} crore"
    out = []
    a, b = share("market", 3, "be_next"), share("market", 2, "re")
    extra = m["market"][3] - m["market"][2]
    out.append(("layers", "Market borrowing", f"Bonds and T-bills fund **{a:.0f}% of the deficit**, against {b:.0f}% in {prev}. The amount {'rises' if extra >= 0 else 'falls'} by {signed(extra)}."))
    if "small_savings" in m:
        out.append(("scale", "Small savings", f"Small savings fund {share('small_savings', 3, 'be_next'):.0f}% ({share('small_savings', 2, 're'):.0f}% in {prev}). **This reduces reliance on market borrowing.**"))
    if "cash" in m:
        c = m["cash"][3]
        out.append(("refresh-cw", "Cash balance", (f"The government plans to run down cash by {signed(c)}, or {c / t['be_next'] * 100:.1f}% of the deficit. **This reduces borrowing this year; cash balances are a finite source.**" if c > 0 else
                                                  f"The government plans to add {signed(c)} to its cash balance." if c < 0 else "No change in the cash balance is planned.")))
    gaps = {k: v[2] - v[1] for k, v in m.items() if v[2] - v[1]}
    if gaps:
        k = max(gaps, key=lambda k: abs(gaps[k]))
        name = (MARKET_ALL if k == "market" else LABELS[k]).split(",")[0].split(" (")[0].lower()
        out.append(("triangle-alert", f"Budget versus revised, {prev}", f"The largest change from the {prev} budget was in {name}: **{signed(gaps[k])} {'more' if gaps[k] > 0 else 'less'} than planned** ({inr(m[k][1])} budgeted, {inr(m[k][2])} revised)."))
    return out


def debt_points(trend, year: int) -> list[tuple]:
    """(icon, heading, text) on debt to GDP (FRBM definition)."""
    from .metrics import fy
    cur, prv = debt_at(trend, year), debt_at(trend, year - 1)
    if not cur or not prv:
        return []
    d = cur["frbm"] - prv["frbm"]
    past = [x for x in trend if x["fy"] <= year]
    peak, low = max(past, key=lambda x: x["frbm"]), min((x for x in past if x["fy"] < year), key=lambda x: x["frbm"])
    out = [("trending-down" if d <= 0 else "trending-up", "Debt to GDP", f"Central government debt is set at **{cur['frbm']:.1f}% of GDP in {fy(year)}**, {'down' if d < 0 else 'up'} {abs(d):.1f} points {bps(d, False)} from {prv['frbm']:.1f}%." if d else
            f"Central government debt holds at **{cur['frbm']:.1f}% of GDP**.")]
    if peak["fy"] < year:
        out.append(("gauge", "Change from the peak", f"The peak was {peak['frbm']:.1f}% in {fy(peak['fy'])}; {peak['frbm'] - cur['frbm']:.1f} points {bps(peak['frbm'] - cur['frbm'], False)} above the current level." +
                    (f" It is still **{cur['frbm'] - low['frbm']:.1f} points {bps(cur['frbm'] - low['frbm'], False)} above {fy(low['fy'])}**." if cur["frbm"] - low["frbm"] >= 0.5 else "")))
    out.append(("scale", "Two measures", f"On the Statement of Liabilities basis the figure is {cur['liabilities']:.1f}%. The FRBM measure is {cur['frbm'] - cur['liabilities']:.1f} points {bps(cur['frbm'] - cur['liabilities'], False)} higher because it values external debt at current exchange rates and adds extra-budgetary liabilities."))
    return out
