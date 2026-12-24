"""Expenditure of Major Items (Budget at a Glance, also published on its own as bag6.pdf).

Stored in <year>_detail.json as "major_items": {"rows": [{key, label, actual, be, re, be_next}], "total": {...},
"notes": [...]}. Rows follow the published order and add up to the total, except "of which" rows (memo = True)."""
import re

from .analyst import bps
from . import tabular as T

COLS = ["actual", "be", "re", "be_next"]
TITLE = r"Expenditure of Major Items"
ITEMS = [  # key, label, pattern on the printed label
    ("pension", "Pension", r"\bPensions?\b"), ("defence", "Defence", r"\bDefence\b"),
    ("fertiliser", "Subsidy: Fertiliser", r"\bFertili[sz]er\b"), ("food", "Subsidy: Food", r"\bFood\b"),
    ("petroleum", "Subsidy: Petroleum", r"\bPetroleum\b"),
    ("agriculture", "Agriculture and Allied Activities", r"\bAgriculture and Allied|PM-KISAN"),
    ("commerce", "Commerce and Industry", r"\bCommerce and Industry"), ("north_east", "Development of North East", r"\bNorth East"),
    ("education", "Education", r"\bEducation\b"), ("energy", "Energy", r"\bEnergy"), ("external", "External Affairs", r"\bExternal Affairs"),
    ("finance", "Finance", r"\bFinance\b"), ("health", "Health", r"\bHealth\b"), ("home", "Home Affairs", r"\bHome Affairs"),
    ("interest", "Interest", r"\bInterest\b"), ("telecom", "IT and Telecom", r"\bIT and Telecom"), ("planning", "Planning and Statistics", r"\bPlanning and Stat"),
    ("rural", "Rural Development", r"\bRural Development"), ("science", "Scientific Departments", r"\bScientific Dep"),
    ("welfare", "Social Welfare", r"\bSocial Welfare"), ("tax_admin", "Tax Administration", r"\bTax Administration"),
    ("gst_fund", "  of which transfer to GST Compensation Fund", r"\bGST Compensation"), ("states", "Transfer to States", r"\bTransfers? to States"),
    ("transport", "Transport", r"\bTransport\b"), ("uts", "Union Territories", r"\bUnion Territories"),
    ("urban", "Urban Development", r"\bUrban Development"), ("others", "Others", r"\bOthers\b"),
]
MEMO = {"gst_fund"}
RESERVE = "Net transfers to or from reserve funds"
SUBSIDY = ("fertiliser", "food", "petroleum")
# Budget FY26 folded some lines into others; add them up the same way so that years compare
MERGED = {"uts": "home", "states": "others", "planning": "others"}
MERGED_LABELS = {"home": "Home Affairs (incl. Union Territories)", "others": "Others (incl. transfers to States)"}


def _footnotes(lines) -> list[str]:
    words = [l for l in lines if len(re.findall(r"\b[A-Za-z]{3,}\b", l)) >= 5]
    return [n.strip() for n in re.split(r"(?=\b\d\. [A-Z])|(?=[#@*] \(?[A-Za-z+])", " ".join(words)) if len(n.strip()) > 25]


def parse_lines(lines) -> dict:
    """{} unless the rows add up to the published Grand Total in all four columns."""
    ls = [T.clean(l) for l in lines]
    start = next((i for i, l in enumerate(ls) if re.search(TITLE, l, re.I)), None)
    if start is None:
        return {}
    found, labels, total, reserve, prev, end = {}, {}, None, False, "", len(ls)
    for i, line in enumerate(ls[start + 1:], start + 1):
        if re.search(r"Net additional resources", line, re.I):  # blank cells and loose signs: worked out as the balance below
            reserve = True
            continue
        r = T.split_row(line, 4)
        if not r:
            prev = line if re.search(r"[A-Za-z]{3}", line) else prev
            continue
        label, nums = r
        if re.search(r"Grand Total", label, re.I):
            total, end = dict(zip(COLS, nums)), i
            break
        if re.fullmatch(r"(?:20\d\d\s*-?\s*)*", label) and all(2000 < abs(n) < 2100 for n in nums):
            continue  # year header
        if not re.search(r"[A-Za-z]{3}", label):  # the label wrapped onto the line above
            label = prev
        hit = next(((k, n) for k, n, p in ITEMS if re.search(p, label)), None)
        name = re.sub(r"^[^A-Za-z]+|[^A-Za-z)]+$", "", label)
        key, name = hit or (re.sub(r"\W+", "_", name).lower(), name)
        if key == "home" and "Union" in label:
            name = MERGED_LABELS["home"]
        labels[key] = name
        old = found.get(key) or [0] * 4
        found[key] = [a + b for a, b in zip(old, nums)]
        prev = ""
    if not total or len(found) < 10:
        return {}
    gap = [total[c] - sum(v[j] for k, v in found.items() if k not in MEMO) for j, c in enumerate(COLS)]
    if reserve:
        found["reserve"], labels["reserve"] = [g if abs(g) > 5 else 0 for g in gap], RESERVE
    elif any(abs(g) > 5 for g in gap):  # published rows are rounded; more than that means a row was missed
        raise ValueError(f"major items do not add up to the total: {gap}")
    rows = [{"key": k, "label": labels[k], **({"memo": True} if k in MEMO else {}), **dict(zip(COLS, v))} for k, v in found.items()]
    return {"rows": rows, "total": total, "notes": _footnotes(ls[end + 1:])}


def read(path) -> dict:
    """The table from a Budget at a Glance file (full booklet or bag6; PDF or Excel)."""
    if path.suffix in (".xlsx", ".xls"):
        from .parse import xlsx_lines
        return parse_lines(xlsx_lines(path))
    for text in T.pdf_pages_with(path, TITLE):
        out = parse_lines(text.splitlines())
        if out:
            return out
    return {}


def table(detail) -> dict:
    """{key: row} of one Budget, without the 'of which' rows."""
    return {r["key"]: r for r in ((detail or {}).get("major_items") or {}).get("rows") or [] if not r.get("memo")}


def merged(detail) -> dict:
    """{key: [actual, be, re, be_next]} on the current grouping, so that Budgets before and after FY26 compare."""
    out = {}
    for k, r in table(detail).items():
        k = MERGED.get(k, k)
        out[k] = [a + (r[c] or 0) for a, c in zip(out.get(k) or [0] * 4, COLS)]
    return out


def history(details) -> tuple[dict, dict, dict]:
    """(kinds, labels, data): {fy: Actual/RE/BE}, {key: label}, {key: {fy: Rs crore}}. The newest Budget wins for each year."""
    kinds, labels, data = {}, {}, {}
    names = {k: n for k, n, _ in ITEMS} | MERGED_LABELS
    for y in sorted(details, reverse=True):
        m = merged(details[y])
        if not m:
            continue
        m["total"] = [details[y]["major_items"]["total"][c] for c in COLS]
        for fy, j, kind in ((y, 3, "BE"), (y - 1, 2, "RE"), (y - 2, 0, "Actual")):
            if fy in kinds:
                continue
            kinds[fy] = kind
            for k, v in m.items():
                data.setdefault(k, {})[fy] = v[j]
        for k, r in table(details[y]).items():
            if k not in MERGED:
                labels.setdefault(k, names.get(k, r["label"]))
    data = {k: v for k, v in data.items() if any(v.values())}
    labels["total"] = "Grand Total"
    order = [k for k, _, _ in ITEMS] + [k for k in data if k not in names]
    return kinds, labels, {k: data[k] for k in sorted((k for k in data if k != "total"), key=order.index)} | ({"total": data["total"]} if data else {})


def _name(label: str) -> str:
    """Running-text name: 'Subsidy: Food' -> 'Food subsidy', 'Rural Development' -> 'Rural development'."""
    label = re.sub(r" \(incl.*?\)| and Allied Activities|^Development of (?=North East)", "", label)
    m = re.match(r"Subsidy: (.*)", label)
    return " ".join(w if i == 0 or w in ("IT", "East") else w.lower() for i, w in enumerate((f"{m[1]} subsidy" if m else label).split()))


def view(detail, gdp: dict | None) -> list[dict]:
    """Rows of the newest Budget with growth and, when GDP is known, % of GDP (share, share_re, pp change)."""
    g = gdp or {}
    out = []
    for r in table(detail).values():
        cur, prv, pbe = r["be_next"], r["re"], r["be"]
        s, p = (r[c] / g[c] * 100 if g.get(c) else None for c in ("be_next", "re"))
        out.append({**r, "name": _name(r["label"]),
                    "growth": cur / prv - 1 if prv and cur is not None else None, "used": prv / pbe if pbe else None,
                    "share": s, "share_re": p, "pp": s - p if None not in (s, p) else None})
    return out


def _lc(s):
    return s if s[:2].isupper() else s[0].lower() + s[1:]


def _join(xs):
    xs = list(xs)
    return xs[0] if len(xs) == 1 else ", ".join(xs[:-1]) + " and " + xs[-1]


def movers(rows, n=3) -> tuple[list, list]:
    """Items that gain and lose most as a share of GDP; the residual lines are left out."""
    xs = sorted((r for r in rows if r["pp"] is not None and r["key"] not in ("others", "reserve")), key=lambda r: r["pp"])
    return [r for r in xs[::-1][:n] if r["pp"] >= 0.005], [r for r in xs[:n] if r["pp"] <= -0.005]


def headline(rows) -> str:
    up, down = movers(rows, 2)
    if up and down:
        return f"{_join([up[0]['name']] + [_lc(r['name']) for r in up[1:]])} gain most as a share of GDP; {_join(_lc(r['name']) for r in down)} lose most"
    return "How the major items of expenditure move"


def points(rows, total: dict, gdp: dict | None, last: str, ng=None, notes=()) -> list[tuple]:
    """(icon, heading, text) on the major items. `last` = label of last year (FY26), ng = nominal GDP growth. **...** marks the point."""
    from .analyst import inr
    g, out = gdp or {}, []
    named = [r for r in rows if r["key"] not in ("others", "reserve")]
    big = sorted(named, key=lambda r: -(r["be_next"] or 0))[:5]
    if len(big) == 5 and total.get("be_next"):
        s = sum(r["be_next"] for r in big)
        out.append(("layers", "Largest heads", f"{_join([big[0]['name']] + [_lc(r['name']) for r in big[1:]])} take **{s / total['be_next'] * 100:.0f}% of all spending**" + (f", or {s / g['be_next'] * 100:.1f}% of GDP. " if g.get("be_next") else ". ") +
                    f"Interest alone is {next((r['be_next'] for r in named if r['key'] == 'interest'), 0) / total['be_next'] * 100:.0f}%."))
    up, down = movers(rows)
    f = lambda r: f"{_lc(r['name'])} ({r['pp']:+.2f} points {bps(r['pp'])} to {r['share']:.2f}%)"
    if up and down:
        rise, gain = [r for r in named if (r["growth"] or 0) > 0], [r for r in named if (r["pp"] or 0) >= 0.005]
        t = "Gains: " + _join(f(r) for r in up) + ". Losses: " + _join(f(r) for r in down) + "."
        out.append(("scale", "Share of GDP", t + f" In rupees {len(rise)} of {len(named)} items rise, but **only {len(gain)} grow faster than the economy**."))
    late = sorted((r for r in named if r["used"] and r["used"] < 0.85 and (r["growth"] or 0) > 0.15 and r["be"] >= 20000), key=lambda r: -r["be"])[:4]
    if late:
        b, p, n = (sum(r[c] for r in late) for c in ("be", "re", "be_next"))
        out.append(("refresh-cw", "Recovery from a low base", f"{_join([late[0]['name']] + [_lc(r['name']) for r in late[1:]])} spent {p / b * 100:.0f}% of the {last} budget. Together they rise {(n / p - 1) * 100:.0f}% over the revised figure but are **{'only ' if n > b else ''}{abs(n / b - 1) * 100:.0f}% {'above' if n >= b else 'below'} last year's budget**."))
    over = sorted((r for r in named if r["used"] and r["used"] > 1.05 and r["re"] - r["be"] > 5000), key=lambda r: r["be"] - r["re"])[:3]
    if over:
        t = _join(f"{_lc(r['name']) if i else r['name'] + ' overshot'} by Rs {inr(r['re'] - r['be'])} crore ({(r['used'] - 1) * 100:.0f}%)" for i, r in enumerate(over))
        a = max(over, key=lambda r: r["be_next"])
        out.append(("triangle-alert", f"Overruns in {last}", f"{t}. " + (f"{a['name']} now grows {a['growth'] * 100:.1f}%" + (f", below nominal GDP at {ng * 100:.1f}%, so **another overrun is possible**." if ng and a["growth"] < ng else " from that higher base.") if a["growth"] is not None and a["growth"] > 0 else "The new figures assume that the pressure ends.")))
    tax = next((r for r in named if r["key"] == "tax_admin"), None)
    if tax and tax["growth"] is not None and tax["growth"] < -0.2 and any("GST" in n and "phas" in n for n in notes):
        out.append(("receipt", "Tax administration", f"The {-tax['growth'] * 100:.0f}% fall mainly reflects smaller transfers to the GST compensation fund as the cess is phased out. It is **not a cut in tax collection work**."))
    return out
