"""Excel sheets that test the Budget's figures for the running year against CGA's monthly accounts.

CGA Monthly holds the data, CGA Seasonality how much of a year is usually done by the same month, and CGA vs Budget
uses both to judge the Budget's growth. Everything after the monthly figures is a live formula.
"""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as L

from .cga import MONTHS
from .excel import BOX, HDR, MID, NUMFMT, PCT, _body, _fy, _header, _title, _widths

TRACK, SEASON, MONTHLY = "CGA vs Budget", "CGA Seasonality", "CGA Monthly"
SKIP = {2020}  # FY21, the pandemic year: its months say nothing about a normal year
PAST = 5  # full years used for the usual pattern
EARLY = 0.1  # below this share of the year, a full-year estimate means little

# key, label, style, how the full year is estimated:
#   share = so far / usual share of the year; rest = so far + usual amount in the months left (one-off items such as
#   the RBI dividend and stake sales arrive early or late, so a share misleads); sum = from other rows
SECTIONS = [
    ("Receipts", [
        ("corporation_tax", "Corporation tax", "", "share"), ("income_tax", "Income tax (incl. STT)", "", "share"),
        ("gst", "GST (incl. compensation cess)", "", "share"), ("customs", "Customs", "", "share"),
        ("union_excise", "Union excise duties", "", "share"), ("gross_tax_revenue", "Gross tax revenue", "total", "share"),
        ("states_share", "Less: States' share", "", "sum"), ("tax_revenue_net", "Net tax revenue", "total", "sum"),
        ("non_tax_revenue", "Non-tax revenue", "", "rest"), ("revenue_receipts", "Revenue receipts", "total", "sum"),
        ("non_debt_capital_receipts", "Non-debt capital receipts", "", "rest"),
        ("disinvestment", "  of which disinvestment / misc.", "", "rest"),
        ("total_non_debt_receipts", "Total receipts excl. borrowing", "total", "sum")]),
    ("Spending", [
        ("revenue_expenditure", "Revenue expenditure", "", "share"), ("interest_payments", "  of which interest", "", "share"),
        ("capital_expenditure", "Capital expenditure", "", "share"), ("total_expenditure", "Total expenditure", "total", "sum")]),
    ("Deficits", [
        ("fiscal_deficit", "Fiscal deficit", "total", "sum"), ("revenue_deficit", "Revenue deficit", "", "sum"),
        ("primary_deficit", "Primary deficit", "", "sum")])]
ITEMS = [i for _, items in SECTIONS for i in items]
FIRST = 6
ROWS = {}
_r = FIRST
for _, _items in SECTIONS:  # the same row for an item on all three sheets
    _r += 1
    for _i in _items:
        ROWS[_i[0]] = _r
        _r += 1
LAST = _r - 1
NOTES = [
    "How to read this sheet",
    "Usual share is the median share of the full year that was collected or spent by this month over the last five full years, leaving out FY21 "
    "(pandemic). It allows for seasonality such as advance tax months, the RBI dividend in May and the March rush.",
    "How estimated shows the method on each row. So far ÷ usual share: the amount so far divided by the usual share; Low and High use the "
    "highest and lowest share of those years.",
    "So far + usual rest of year (non-tax revenue and capital receipts, which are lumpy): the amount so far plus the usual amount in the months left.",
    "Gross tax has its own usual share, so the tax heads above it may not add up to it exactly. States' share follows the gross tax estimate.",
    "Net tax, total receipts, total spending and deficits are added or subtracted from other estimates, so dividing their amount so far by their "
    "usual share gives a different figure. Their usual share is shown for comparison only.",
    "Deficits are a small gap between two large estimates: treat them as indicative. Spending is often cut or bunched near the year end.",
    "Growth needed is what the months left must grow over the same months last year to reach the Budget figure.",
    "CGA figures are provisional and unaudited.",
]


def budget(key: str, fy: int, parsed: dict, details: dict) -> tuple:
    """(BE, RE, next year's BE) of an item for the year fy, from whichever Budgets are loaded."""
    def one(year, col):
        p = (parsed.get(year) or {}).get("items", {})
        v = {k: (p.get(k) or {}).get(col) for k in p}
        if key in ("total_non_debt_receipts", "non_debt_capital_receipts"):
            parts = [v.get(k) for k in ("total_receipts", "borrowings_other_liabilities", "revenue_receipts")]
            if None in parts:
                return None
            return parts[0] - parts[1] - (parts[2] if key == "non_debt_capital_receipts" else 0)
        if v.get(key) is not None:
            return v[key]
        four = ((details.get(year) or {}).get("abstract") or {}).get(key)
        return four[["actual", "be", "re", "be_next"].index(col)] if four else None
    be = one(fy, "be_next")
    return be if be is not None else one(fy + 1, "be"), one(fy + 1, "re"), one(fy + 1, "be_next")


METHODS = {  # how each row worked out from other rows is described
    "states_share": "Gross tax estimate × Budget's share for States",
    "tax_revenue_net": "Gross tax - States' share - other deductions",
    "revenue_receipts": "Net tax + non-tax revenue",
    "total_non_debt_receipts": "Revenue receipts + capital receipts",
    "total_expenditure": "Revenue + capital expenditure",
    "fiscal_deficit": "Total expenditure - total receipts",
    "revenue_deficit": "Revenue expenditure - revenue receipts",
    "primary_deficit": "Fiscal deficit - interest"}


def _frame(ws, ncol):
    for r, (text, _) in zip([ROWS[items[0][0]] - 1 for _, items in SECTIONS], SECTIONS):
        for c in range(1, ncol + 1):
            cell = ws.cell(row=r, column=c, value=text if c == 1 else None)
            cell.font, cell.border, cell.fill = HDR, BOX, PatternFill("solid", fgColor=MID)
    for key, label, style, _ in ITEMS:
        _body(ws, ROWS[key], 1, label, bold=style == "total", band=ROWS[key] % 2 == 0)
    ws.freeze_panes = "B6"
    ws.row_dimensions[5].height = 50


def _put(ws, key, c, v, fmt):
    return _body(ws, ROWS[key], c, v, fmt, bold=next(i[2] for i in ITEMS if i[0] == key) == "total", band=ROWS[key] % 2 == 0)


def _band(ws, c0, c1, text):
    ws.merge_cells(start_row=4, start_column=c0, end_row=4, end_column=c1)
    t = ws.cell(row=4, column=c0, value=text)
    t.font, t.fill, t.alignment = HDR, PatternFill("solid", fgColor=MID), Alignment(horizontal="center")


def _monthly(wb, data, years, n):
    """Month by month, latest first. Returns {year: (column so far, column full year)}."""
    ws, where, heads, c = wb.create_sheet(MONTHLY), {}, ["Item"], 2
    _title(ws, "CGA monthly accounts", "Rs crore, provisional. Each year: total up to the latest month, full year, then the months, latest first.")
    ws.block_cols = {}
    for y in years:
        full = y != data["fy"] or n == 12
        count, start = 12 if full else n, c
        first = c + 1 + full  # column of the latest month
        cols = {m: first + count - 1 - m for m in range(count)}
        heads += [f"April to {MONTHS[n - 1][:3]} {_fy(y)}"] + ([f"Full year {_fy(y)}"] if full else [])
        heads += [f"{MONTHS[m][:3]} {y + (m > 8)}" for m in reversed(range(count))]
        for key, *_ in ITEMS:
            v = data["ytd"][str(y)][key]
            r = ROWS[key]
            for m in range(count):
                _put(ws, key, cols[m], round(v[m] - (v[m - 1] if m else 0), 2), NUMFMT)
            _put(ws, key, c, f"=SUM({L(cols[n - 1])}{r}:{L(cols[0])}{r})", NUMFMT)
            if full:
                _put(ws, key, c + 1, f"=SUM({L(first)}{r}:{L(cols[0])}{r})", NUMFMT)
        where[y], ws.block_cols[y] = (L(c), L(c + 1) if full else None), c
        c = first + count
        _band(ws, start, c - 1, f"{_fy(y)}")
    _header(ws, 5, heads)
    _frame(ws, c - 1)
    _widths(ws, first=40, rest=13, n=c - 1)
    return where


def _season(wb, where, past, n):
    """Share of the year done, and the amount still to come, in each past year."""
    ws, k = wb.create_sheet(SEASON), len(past)
    last = MONTHS[n - 1]
    _title(ws, f"Usual share of the year completed by the end of {last}", "From CGA monthly accounts. FY21 (pandemic) is left out.")
    heads = ["Item"]
    for c0, text, name in ((2, f"Share of the full year done by {last}", "share"), (5 + k, f"Rs crore still to come after {last}", "amount")):
        _band(ws, c0, c0 + 2 + k, text)
        heads += [f"Usual {name} (median)", "Lowest", "Highest"] + [_fy(y) for y in past]
        for key, *_ in ITEMS:
            r = ROWS[key]
            for j, y in enumerate(past):
                now, full = (f"'{MONTHLY}'!{x}{r}" for x in where[y])
                _put(ws, key, c0 + 3 + j, f"=IF({full}=0,\"\",{now}/{full})" if name == "share" else f"={full}-{now}", PCT if name == "share" else NUMFMT)
            span = f"{L(c0 + 3)}{r}:{L(c0 + 2 + k)}{r}"
            for j, fn in enumerate(("MEDIAN", "MIN", "MAX")):
                _put(ws, key, c0 + j, f"={fn}({span})", PCT if name == "share" else NUMFMT)
    _header(ws, 5, heads)
    _frame(ws, 7 + 2 * k)
    _widths(ws, first=40, rest=14, n=7 + 2 * k)
    return {"share": ("B", "C", "D"), "rest": tuple(L(5 + k + j) for j in range(3))}


def _estimates(est, t):
    """Full-year estimate of the rows worked out from other rows. est: column of the estimates; t: column holding the
    Budget's gross tax, States' share and net tax, or None when the Receipt Budget is not loaded."""
    def e(k):
        return f"{est}{ROWS[k]}"

    def b(k):
        return f"{t}{ROWS[k]}"

    def join(first, sign, second):  # blank, not zero, when a part is unknown
        return f'=IF(COUNT({e(first)},{e(second)})<2,"",{e(first)}{sign}{e(second)})'
    f = {"revenue_receipts": join("tax_revenue_net", "+", "non_tax_revenue"),
         "total_non_debt_receipts": join("revenue_receipts", "+", "non_debt_capital_receipts"),
         "total_expenditure": join("revenue_expenditure", "+", "capital_expenditure"),
         "fiscal_deficit": join("total_expenditure", "-", "total_non_debt_receipts"),
         "revenue_deficit": join("revenue_expenditure", "-", "revenue_receipts"),
         "primary_deficit": join("fiscal_deficit", "-", "interest_payments")}
    if t:
        g, s, net = "gross_tax_revenue", "states_share", "tax_revenue_net"
        f[s] = f'=IF({e(g)}="","",{b(s)}*{e(g)}/{b(g)})'
        f[net] = f'=IF({e(g)}="","",{e(g)}-{e(s)}-({b(g)}-{b(s)}-{b(net)}))'
    return f


def add(wb, data: dict | None, parsed: dict, details: dict) -> dict:
    """Add the CGA sheets when the accounts belong to the newest loaded Budget's year or the year before it.
    Returns {sheet: years covered}."""
    if not data or not parsed or data["fy"] not in (max(parsed), max(parsed) - 1):
        return {}
    fy, n = data["fy"], data["months"]
    past = [y for y in range(fy - 1, fy - 9, -1) if y not in SKIP and str(y) in data["ytd"]][:PAST]
    figs = {k: budget(k, fy, parsed, details) for k, *_ in ITEMS}
    if len(past) < 3 or fy - 1 not in past or figs["total_expenditure"][0] is None:
        return {}
    ws = wb.create_sheet(TRACK)
    where = _monthly(wb, data, [fy] + past, n)
    use = _season(wb, where, past, n)
    wb.move_sheet(SEASON, -1)

    revised = figs["total_expenditure"][1] is not None  # the next Budget is out: judge its revised estimates
    est_name = "RE" if revised else "BE"
    now, last = f"April to {MONTHS[n - 1][:3]}", f"{_fy(fy - 1)}"
    cols = [("act", f"{now} {_fy(fy)}"), ("prev", f"{now} {last}"), ("gy", "Growth so far"),
            ("tgt", f"{est_name} {_fy(fy)}"), ("full", f"Full year {last} (CGA)"), ("gb", f"Growth in {est_name} {_fy(fy)}"),
            ("need", f"Growth needed, {MONTHS[n][:3]} to Mar" if n < 11 else "Growth needed, rest of year"),
            ("done", f"Share of {est_name} done"), ("usual", "Usual share by now"),
            ("how", "How estimated"), ("est", f"Full-year estimate {_fy(fy)}"), ("low", "Low"), ("high", "High"), ("gest", "Growth in estimate"),
            ("gap", f"Estimate vs {est_name}"), ("read", "Reading")]
    if revised:
        cols += [("be", f"BE {_fy(fy)}"), ("nxt", f"BE {_fy(fy + 1)}"), ("gnxt", f"Growth in BE {_fy(fy + 1)} over RE"),
                 ("gnest", f"Growth in BE {_fy(fy + 1)} over estimate")]
    at = {k: i for i, (k, _) in enumerate(cols, 2)}
    c = {k: L(i) for k, i in at.items()}
    _title(ws, f"{_fy(fy)} {'revised estimate' if revised else 'Budget'} against CGA accounts",
           f"Rs crore. CGA accounts for April to {MONTHS[n - 1]} {fy + (n > 9)} against the Budget, adjusted for seasonality.")
    _header(ws, 5, ["Item"] + [h for _, h in cols])
    split = [col for col, i in ((c["tgt"], 1 if revised else 0), (c.get("be"), 0))
             if col and all(figs[k][i] for k in ("gross_tax_revenue", "states_share", "tax_revenue_net"))]
    sums = _estimates(c["est"], split[0] if split else None)
    ytd = data["ytd"]
    for key, _, _, how in ITEMS:
        r = ROWS[key]
        x = {k: f"{v}{r}" for k, v in c.items()}
        shares = [ytd[str(y)][key][n - 1] / ytd[str(y)][key][11] if ytd[str(y)][key][11] else 0 for y in past]
        early = how != "sum" and min(shares) < EARLY
        be, re_, nxt = figs[key]
        ref = [f"'{SEASON}'!{q}{r}" for q in use["rest" if how == "rest" else "share"]]
        f = {"act": f"='{MONTHLY}'!{where[fy][0]}{r}", "prev": f"='{MONTHLY}'!{where[fy - 1][0]}{r}",
             "full": f"='{MONTHLY}'!{where[fy - 1][1]}{r}", "tgt": re_ if revised else be, "be": be, "nxt": nxt,
             "usual": f"='{SEASON}'!B{r}"}
        for k, a, b in (("gy", "act", "prev"), ("gb", "tgt", "full"), ("gest", "est", "full"), ("gap", "est", "tgt"), ("gnxt", "nxt", "tgt"), ("gnest", "nxt", "est")):
            f[k] = f'=IF(OR({x.get(a)}="",{x.get(b)}="",{x.get(b)}=0),"",{x.get(a)}/{x.get(b)}-1)'
        f["done"] = f'=IF({x["tgt"]}="","",{x["act"]}/{x["tgt"]})'
        f["need"] = f'=IF(OR({x["tgt"]}="",{x["full"]}<={x["prev"]}),"",({x["tgt"]}-{x["act"]})/({x["full"]}-{x["prev"]})-1)'
        if key.endswith("deficit"):
            f["need"] = None  # deficits turn negative in some months: growth over them means nothing
        if early:
            f["read"] = "Too early to judge"
        elif how == "share":
            f.update(est=f'={x["act"]}/{ref[0]}', low=f'={x["act"]}/{ref[2]}', high=f'={x["act"]}/{ref[1]}')
        elif how == "rest":
            f.update(est=f'={x["act"]}+{ref[0]}', low=f'={x["act"]}+{ref[1]}', high=f'={x["act"]}+{ref[2]}')
        elif key in sums:
            f["est"] = f'={x["act"]}' if n == 12 else sums[key]
        if "low" in f:
            f["read"] = (f'=IF({x["tgt"]}="","",IF({x["tgt"]}>{x["high"]},"{est_name} looks high",'
                         f'IF({x["tgt"]}<{x["low"]},"{est_name} looks low","{est_name} in usual range")))')
        elif key.endswith("deficit"):
            f["read"] = "Indicative only"
        if "est" in f:
            if how == "share":
                f["how"] = "So far ÷ usual share"
            elif how == "rest":
                f["how"] = "So far + usual rest of year"
            else:
                f["how"] = "Full-year actual" if n == 12 else METHODS[key]
        for k, i in at.items():
            pct = k in ("gy", "gb", "need", "done", "usual", "gest", "gap", "gnxt", "gnest")
            cell = _put(ws, key, i, f.get(k), PCT if pct else NUMFMT)
            if k in ("how", "read"):
                cell.alignment = Alignment(horizontal="left")
    _frame(ws, len(cols) + 1)
    warn = PatternFill("solid", bgColor="FCE4D6")
    ws.conditional_formatting.add(f"{c['read']}{FIRST}:{c['read']}{LAST}",
                                  FormulaRule(formula=[f'ISNUMBER(SEARCH("looks",{c["read"]}{FIRST}))'], fill=warn, font=Font(bold=True, color="C55A11")))
    for i, text in enumerate(NOTES):
        ws.cell(row=LAST + 2 + i, column=1, value=text).font = Font(name="Arial", size=11, bold=i == 0, italic=i > 0)
    _widths(ws, first=40, rest=15, n=len(cols) + 1)
    ws.column_dimensions[c["how"]].width = 44
    ws.column_dimensions[c["read"]].width = 24
    return {TRACK: [fy], SEASON: past, MONTHLY: [fy] + past}
