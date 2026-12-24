"""Excel sheets from the Receipt Budget and Expenditure Profile (data/parsed/<year>_detail.json).

details: {year: detail dict}. Every block shows the latest year first: BE (FY), RE (FY-1), BE (FY-1), actual (FY-2).
"""
import re

from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as L

from . import deficit, major
from .excel import BOX, COLS, HDR, MID, NAVY, NUMFMT, PCT, _body, _fy, _header, _title, _widths

C4 = ["actual", "be", "re", "be_next"]  # order of the four numbers in the stored tables
SHOW = [C4.index(k) for k, _ in COLS]  # order of the columns in the sheets
GROW = '=IF(OR({b}{r}="",{b}{r}=0,{c}{r}=""),"",{c}{r}/{b}{r}-1)'

TAX = [("corporation_tax", "Corporation tax"), ("income_tax", "Income tax"), ("gst", "GST (incl. compensation cess)"),
       ("union_excise", "Union excise duties"), ("customs", "Customs")]
NONTAX = [("dividends_profits", "Dividends and profits"), ("interest_receipts", "Interest receipts")]
CAPITAL = [("disinvestment_misc_capital", "Disinvestment / misc. capital receipts"), ("market_loans_net", "Market loans (net)"),
           ("t_bills", "Treasury bills (net)"), ("small_savings", "Securities against small savings")]
SPEND = [("establishment", "Establishment"), ("central_sector_schemes", "Central sector schemes"),
         ("other_central_expenditure", "Other central (interest, defence, etc.)"),
         ("centrally_sponsored_schemes", "Centrally sponsored schemes"),
         ("finance_commission_transfers", "Finance Commission transfers"), ("other_transfers", "Other transfers")]
TRANSFERS = [("important", "Important transfers"), ("finance_commission", "Finance Commission grants"),
             ("other_states", "Transfers to States (schemes and others)"), ("uts", "Transfers to Delhi, J&K and Puducherry")]
TREND = [("Receipts", [("gross_tax_revenue", "Gross tax revenue"), ("states_share", "Less: States' share"),
                       ("tax_revenue_net", "Net tax revenue"), ("non_tax_revenue", "Non-tax revenue"),
                       ("revenue_receipts", "Revenue receipts"), ("capital_receipts", "Capital receipts")]),
         ("Borrowing", [("gross_market_borrowings", "Gross market borrowings"), ("repayments", "Less: repayments"),
                        ("net_market_borrowings", "Net market borrowings"), ("short_term_borrowings", "Short-term borrowings (T-bills)"),
                        ("small_savings_net", "Small savings (net)")]),
         ("Deficits", [("revenue_deficit", "Revenue deficit"), ("fiscal_deficit", "Fiscal deficit"), ("primary_deficit", "Primary deficit")])]
KIND = {"actual": "Actual", "actuals": "Actual", "revised": "RE", "re": "RE", "budget": "BE", "be": "BE"}


def _vals(d):
    """Four numbers from either a list or an {actual, be, re, be_next} dict."""
    return [None] * 4 if not d else list(d) if isinstance(d, (list, tuple)) else [d.get(c) for c in C4]


def _section(ws, r, text, ncol):
    for c in range(1, ncol + 1):
        cell = ws.cell(row=r, column=c, value=text if c == 1 else None)
        cell.fill, cell.border = PatternFill("solid", fgColor=MID), BOX
        cell.font = HDR


def _blocks(wb, name, title, sub, years, lines, gdp=None, filt=False):
    """Items down, one block of columns per Budget year (newest first).

    lines: (label, values, style). values is {year: four numbers}, or a formula template using {c} for the
    column letter; style is "", "total" or "section". gdp: {year: [four GDP figures]} adds % of GDP columns.
    """
    ws = wb.create_sheet(name)
    _title(ws, title, sub)
    gdp = {y: g for y, g in (gdp or {}).items() if g and g[3]}
    w = 9 if gdp else 6
    ncol, first, last = 1 + w * len(years), 6, 5 + len(lines)
    grow = last + 2
    _header(ws, 5, ["Item"])
    for i, y in enumerate(years):
        c0 = 2 + i * w
        ws.merge_cells(start_row=4, start_column=c0, end_row=4, end_column=c0 + w - 1)
        t = ws.cell(row=4, column=c0, value=f"Budget {_fy(y)}")
        t.font, t.fill, t.alignment = HDR, PatternFill("solid", fgColor=MID), Alignment(horizontal="center")
        heads = [f"BE {_fy(y)}", f"RE {_fy(y - 1)}", f"BE {_fy(y - 1)}", f"Actual {_fy(y - 2)}", f"vs RE {_fy(y - 1)}", f"vs BE {_fy(y - 1)}"]
        for j, h in enumerate(heads + ([f"BE {_fy(y)}, % of GDP", f"vs RE {_fy(y - 1)} (pp)", f"vs RE {_fy(y - 1)} (bps)"] if gdp else [])):
            c = ws.cell(row=5, column=c0 + j, value=h)
            c.font, c.border, c.fill = HDR, BOX, PatternFill("solid", fgColor=NAVY)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for r, (label, vals, style) in enumerate(lines, first):
        if style == "section":
            _section(ws, r, label, ncol)
            continue
        kw = {"band": r % 2 == 0, "bold": style == "total"}
        _body(ws, r, 1, label, **kw)
        for i, y in enumerate(years):
            c0 = 2 + i * w
            if isinstance(vals, str):
                four = [vals.format(c=L(c0 + j)) for j in range(4)]
            else:
                four = _vals(vals.get(y))
                four = [four[k] for k in SHOW]
            for j, v in enumerate(four):
                _body(ws, r, c0 + j, v, NUMFMT, **kw)
            cur, re_, be = L(c0), L(c0 + 1), L(c0 + 2)
            _body(ws, r, c0 + 4, GROW.format(b=re_, c=cur, r=r), PCT, **kw)
            _body(ws, r, c0 + 5, GROW.format(b=be, c=cur, r=r), PCT, **kw)
            if gdp:
                g, p = f"{cur}${grow}", f"{re_}${grow}"
                _body(ws, r, c0 + 6, f'=IF(OR({cur}{r}="",{g}=""),"",{cur}{r}/{g}*100)', "0.00", **kw)
                _body(ws, r, c0 + 7, f'=IF(OR({cur}{r}="",{re_}{r}="",{g}="",{p}=""),"",{cur}{r}/{g}*100-{re_}{r}/{p}*100)',
                      "+0.00;-0.00;0.00", **kw)
                _body(ws, r, c0 + 8, f'=IF({L(c0 + 7)}{r}="","",{L(c0 + 7)}{r}*100)', "+0;-0;0", **kw)
    if gdp:
        _body(ws, grow, 1, "Nominal GDP (reference)")
        for i, y in enumerate(years):
            for j, v in enumerate((gdp.get(y) or [None] * 4)[k] for k in SHOW):
                _body(ws, grow, 2 + i * w + j, v, NUMFMT)
    if filt:
        ws.auto_filter.ref = f"A5:{L(ncol)}{last}"
    ws.freeze_panes = "B6"
    ws.row_dimensions[5].height = 34
    _widths(ws, first=52, rest=14, n=ncol)
    ws.block_cols = {y: 2 + i * w for i, y in enumerate(years)}  # read by the navigation links
    return ws


def _pick(details, key, test=bool):
    return [y for y in sorted(details, reverse=True) if test(details[y].get(key))]


def revenue(wb, details, unit, gdp):
    years = _pick(details, "abstract", lambda a: a and "gross_tax_revenue" in a)
    if not years:
        return
    ab = {y: details[y]["abstract"] for y in years}
    lines, at = [], {}

    def add(key, label, vals, style=""):
        at[key] = 6 + len(lines)
        lines.append((label, vals, style))

    def get(key):
        return {y: ab[y].get(key) for y in years}
    add("s1", "Tax revenue", {}, "section")
    for k, lab in TAX:
        add(k, lab, get(k))
    gross = at["customs"] + 2
    add("other", "Other taxes and levies (balance)", f"={{c}}{gross}-SUM({{c}}{at['corporation_tax']}:{{c}}{at['customs']})")
    add("gross", "Gross tax revenue", get("gross_tax_revenue"), "total")
    add("share", "Less: States' share", get("states_share"))
    net = at["share"] + 2
    add("nccf", "Less: transfer to disaster funds (balance)", f"={{c}}{gross}-{{c}}{at['share']}-{{c}}{net}")
    add("net", "Net tax revenue to Centre", get("net_tax_revenue"), "total")
    add("s2", "Non-tax revenue", {}, "section")
    for k, lab in NONTAX:
        add(k, lab, get(k))
    ntr = at["interest_receipts"] + 2
    add("nto", "Other non-tax revenue (balance)", f"={{c}}{ntr}-SUM({{c}}{at['dividends_profits']}:{{c}}{at['interest_receipts']})")
    add("ntr", "Total non-tax revenue", get("non_tax_revenue"), "total")
    add("rev", "Total revenue receipts", f"={{c}}{net}+{{c}}{ntr}", "total")
    if any("capital_receipts" in a for a in ab.values()):
        add("s3", "Capital receipts (main items)", {}, "section")
        for k, lab in CAPITAL:
            add(k, lab, get(k))
        add("cap", "Total capital receipts", get("capital_receipts"), "total")
    _blocks(wb, "Revenue", "Revenue: tax, non-tax and capital receipts", f"{unit}. Source: Receipt Budget, Abstract of Receipts", years, lines, gdp)
    return years


def trend(wb, details, unit):
    """One column per FY. The newest Budget wins; older ones fill a gap only at the same stage (Actual/RE/BE)."""
    kinds, data = {}, {}
    for y in sorted(details, reverse=True):
        t = details[y].get("trends") or {}
        a2 = details[y].get("annex2") or {}
        ks = {fy: KIND.get(str(k).lower(), "") for fy, k in zip(t.get("years") or [], t.get("kinds") or [])}
        for fy, k in ks.items():
            kinds.setdefault(fy, k)
        for src in (a2, t):  # Annex 2 first: it ties to the abstract where Annex 1 has a misprint
            for key, vals in (src.get("rows") or {}).items():
                key = {"net_tax_revenue": "tax_revenue_net"}.get(key, key)
                for fy, v in zip(src.get("years") or [], vals):
                    if ks.get(fy) and ks[fy] == kinds.get(fy):
                        data.setdefault(key, {}).setdefault(fy, v)
        ab = details[y].get("abstract") or {}
        for key in ("gross_tax_revenue", "states_share"):
            for fy, i, k in ((y - 2, 0, "Actual"), (y - 1, 2, "RE"), (y, 3, "BE")):
                if ab.get(key) and kinds.get(fy) == k:
                    data.setdefault(key, {}).setdefault(fy, ab[key][i])
    fys = sorted(kinds, reverse=True)
    if not fys:
        return
    ws = wb.create_sheet("Receipts Trend")
    _title(ws, "Receipts, borrowing and deficits over time", f"{unit}. Source: Receipt Budget, Annexes 1 and 2. Latest published figure for each year")
    _header(ws, 4, ["Item"] + [f"{_fy(y)} {kinds[y]}" for y in fys])
    r = 5
    for sec, keys in TREND:
        keys = [(k, lab) for k, lab in keys if k in data]
        if not keys:
            continue
        _section(ws, r, sec, 1 + len(fys))
        for k, lab in keys:
            r += 1
            _body(ws, r, 1, lab, band=r % 2 == 0)
            for c, y in enumerate(fys, 2):
                _body(ws, r, c, data[k].get(y), NUMFMT, band=r % 2 == 0)
        r += 1
    ws.freeze_panes = "B5"
    _widths(ws, n=1 + len(fys))
    return fys


def cesses(wb, details, unit):
    years = _pick(details, "taxlines")
    if not years:
        return
    head = {"0020": "corporation tax", "0021": "income tax", "0028": "other taxes", "0037": "customs", "0038": "excise",
            "0044": "service tax", "0009": "GST", "0045": "other levies"}
    rows = {}
    for y in years:
        for x in details[y]["taxlines"]:
            if any(x.get(c) for c in C4):
                lab = x["label"] if "GST" in x["label"] else f"{x['label']} ({head.get(x['head'], x['head'])})"
                rows.setdefault(lab, {})[y] = x
    if not rows:
        return
    lines = [(k, v, "") for k, v in sorted(rows.items(), key=lambda kv: -max(_vals(kv[1].get(years[0]) or {})[3] or 0, 0))]
    lines.append(("Total cesses and surcharges", f"=SUM({{c}}6:{{c}}{5 + len(lines)})", "total"))
    _blocks(wb, "Cesses", "Cesses and surcharges", f"{unit}. Source: Receipt Budget, Tax Revenue. Lines with no collection are left out", years, lines)
    wb["Cesses"].column_dimensions["A"].width = 70
    return years


def expenditure(wb, details, unit, gdp):
    years = _pick(details, "summary", lambda s: s and "total_through_budget" in s)
    if not years:
        return
    s = {y: details[y]["summary"] for y in years}

    def part(suffix):
        return [(lab, {y: s[y].get(k + suffix) for y in years}, "") for k, lab in SPEND]
    lines = [("Total expenditure (revenue + capital)", {}, "section")] + part("")
    lines.append(("Total expenditure", {y: s[y]["total_through_budget"] for y in years}, "total"))
    tot = 5 + len(lines)
    lines += [("Capital part", {}, "section")] + part("_capital")
    lines.append(("Total capital expenditure", {y: s[y].get("total_through_budget_capital") for y in years}, "total"))
    lines.append(("Total revenue expenditure", f"={{c}}{tot}-{{c}}{5 + len(lines)}", "total"))
    sub = {y: details[y].get("subsidies") or {} for y in years}
    if any(x.get("total") for x in sub.values()):
        lines.append(("Subsidies", {}, "section"))
        heads = list(dict.fromkeys(k for y in years for k in sub[y].get("majors") or {}))
        lines += [(k, {y: (sub[y].get("majors") or {}).get(k) for y in years}, "") for k in heads]
        bal = {}
        for y in years:
            t, m = sub[y].get("total"), sub[y].get("majors") or {}
            if t:
                gap = [t[c] - sum(v[c] for v in m.values()) for c in C4]
                if any(abs(g) > 1 for g in gap):
                    bal[y] = gap
        if bal:
            lines.append(("Not split by head in stored data (balance)", bal, ""))
        lines.append(("Total subsidies", {y: sub[y].get("total") for y in years}, "total"))
    _blocks(wb, "Expenditure", "Expenditure: composition, capital spending and subsidies", f"{unit}. Source: Expenditure Profile, Statements 1 and 7", years, lines, gdp)
    return years


def major_items(wb, details, unit, gdp):
    years = _pick(details, "major_items", lambda m: m and m.get("rows"))
    if not years:
        return
    rows, labels = {}, {}
    for y in years:
        for x in details[y]["major_items"]["rows"]:
            labels.setdefault(x["key"], x["label"])
            rows.setdefault(x["key"], {})[y] = x
    rank = {k: i for i, (k, _, _) in enumerate(major.ITEMS)}
    order = sorted(rows, key=lambda k: rank.get(k, len(rank)))  # published order; lines new to the Budget go last
    lines = [(labels[k], rows[k], "") for k in order]
    lines.append(("Grand Total", {y: details[y]["major_items"]["total"] for y in years}, "total"))
    ws = _blocks(wb, "Major Items", "Expenditure of major items", f"{unit}, with % of GDP. Source: Budget at a Glance, Expenditure of Major Items", years, lines, gdp)
    r = ws.max_row + 2
    text = ["Blank = not shown separately in that Budget. From Budget FY26, Union Territories are inside Home Affairs, and Transfer to States and Planning are inside Others.",
            *(f"Budget {_fy(years[0])} note: {re.sub(r'^[0-9]. ', '', n)}" for n in details[years[0]]["major_items"].get("notes") or [])]
    for t in text:
        ws.cell(row=r, column=1, value=t).font = Font(name="Arial", size=11, italic=True)
        r += 1
    return years


def major_gdp(wb, details, unit, gdp):
    """Major items over time: % of GDP as formulas on the Rs crore block below, one column per FY."""
    kinds, labels, data = major.history(details)
    g = {}
    for y in sorted(gdp or {}, reverse=True):
        for fy, j in ((y, 3), (y - 1, 2), (y - 2, 0)):
            if gdp[y] and gdp[y][j]:
                g.setdefault(fy, gdp[y][j])
    fys = [fy for fy in sorted(kinds, reverse=True) if g.get(fy)]
    if not fys:
        return
    ws = wb.create_sheet("Major Items % of GDP")
    _title(ws, "Major items of expenditure as % of GDP", f"Latest published figure for each year. {unit} in the lower block. Source: Budget at a Glance, Expenditure of Major Items")
    n, w = len(data), 1 + len(fys)
    _header(ws, 4, ["Item"] + [f"{_fy(y)} {kinds[y]}" for y in fys])
    _section(ws, 5, "% of nominal GDP", w)
    _section(ws, 7 + n, unit, w)
    grow = 8 + 2 * n
    for i, (k, vals) in enumerate(data.items()):
        for r in (6 + i, 8 + n + i):
            kw = {"band": r % 2 == 0, "bold": k == "total"}
            _body(ws, r, 1, labels[k], **kw)
            for c, y in enumerate(fys, 2):
                low = f"{L(c)}{8 + n + i}"
                if r == 6 + i:
                    _body(ws, r, c, f'=IF({low}="","",{low}/{L(c)}${grow}*100)', "0.00", **kw)
                else:
                    _body(ws, r, c, vals.get(y), NUMFMT, **kw)
    _body(ws, grow, 1, "Nominal GDP (reference)")
    for c, y in enumerate(fys, 2):
        _body(ws, grow, c, g[y], NUMFMT)
    ws.cell(row=grow + 2, column=1, value="Home Affairs includes Union Territories, and Others includes transfers to States and Planning, in every year, so that years compare.").font = Font(name="Arial", size=11, italic=True)
    ws.freeze_panes = "B5"
    _widths(ws, first=52, n=w)
    return fys


def financing(wb, details, unit, gdp):
    years = _pick(details, "financing", lambda f: f and f.get("rows"))
    if not years:
        return
    rows = {}
    for y in years:
        for k, r in deficit.rows(details[y]).items():
            rows.setdefault(k, {})[y] = r
    labels = {k: r["label"] for y in years[::-1] for k, r in deficit.rows(details[y]).items()}  # newest wording wins
    lines = [(labels[k], rows[k], "") for k, _, _ in deficit.ITEMS if k in rows]
    lines.append(("Fiscal deficit (total financing)", {y: details[y]["financing"]["total"] for y in years}, "total"))
    ws = _blocks(wb, "Deficit Financing", "Sources of financing the fiscal deficit", f"{unit}, with % of GDP. Source: Budget at a Glance, Sources of Financing Fiscal Deficit", years, lines, gdp)
    ws.cell(row=ws.max_row + 2, column=1, value="Blank = not shown separately: older Budgets include T-bills in market borrowings. A negative figure reduces the financing.").font = Font(name="Arial", size=11, italic=True)
    return years


def debt_trend(wb, details):
    trend = deficit.debt({}, details)
    if not trend:
        return
    ws = wb.create_sheet("Debt Trend")
    _title(ws, "Central government debt, % of GDP", "Latest year first. Source: Budget at a Glance, Trends in Debt")
    _header(ws, 4, ["Year", "Estimate", "FRBM Act definition", "Change, points", "Statement of Liabilities"])
    for r, x in enumerate(trend[::-1], 5):
        band = r % 2 == 0
        _body(ws, r, 1, _fy(x["fy"]), band=band)
        _body(ws, r, 2, x["kind"], band=band)
        _body(ws, r, 3, x["frbm"], "0.0", band=band)
        _body(ws, r, 4, f"=C{r}-C{r + 1}" if r < 4 + len(trend) else "", "+0.0;-0.0;0.0", band=band)
        _body(ws, r, 5, x["liabilities"], "0.0", band=band)
    ws.cell(row=6 + len(trend), column=1, value="The FRBM Act definition values external debt at current exchange rates and adds extra-budgetary liabilities.").font = Font(name="Arial", size=11, italic=True)
    ws.freeze_panes = "B5"
    _widths(ws, first=16, rest=24, n=5)
    return [x["fy"] for x in trend]


def _key(name):
    return re.sub(r"\W+", " ", re.sub(r"\(.*?\)", "", name)).strip().lower()


def ministries(wb, details, unit):
    years = _pick(details, "ministries")
    if not years:
        return
    names = {}  # demand number -> name, to repair rows where the PDF text gave a page number instead
    for y in years:
        for m in details[y]["ministries"]:
            if not m["name"].strip().isdigit():
                names.setdefault(m["demand"], m["name"])
    rows, labels = {}, {}
    for y in years:
        for m in details[y]["ministries"]:
            n = names.get(m["demand"], f"Demand {m['demand']}") if m["name"].strip().isdigit() else m["name"]
            labels.setdefault(_key(n), n)
            rows.setdefault(_key(n), {})[y] = m
    order = sorted(rows, key=lambda k: -((rows[k].get(years[0]) or {}).get("be_next") or 0))
    lines = [(labels[k], rows[k], "") for k in order]
    ws = _blocks(wb, "Ministries", "Allocation by ministry and department", f"{unit}, revenue plus capital, largest first. Source: Expenditure Profile, Statement 3", years, lines, filt=True)
    r = 7 + len(lines)  # blank row keeps the total out of the filter
    _body(ws, r, 1, "Total expenditure", bold=True)
    for c0 in ws.block_cols.values():
        for j in range(4):
            _body(ws, r, c0 + j, f"=SUM({L(c0 + j)}6:{L(c0 + j)}{r - 2})", NUMFMT, bold=True)
        for j in (1, 2):
            _body(ws, r, c0 + 3 + j, GROW.format(b=L(c0 + j), c=L(c0), r=r), PCT, bold=True)
    return years


PAGE_HEAD = re.compile(r"(?:\s+\d{1,3})?\s+(?:CENTRAL SECTOR SCHEMES|CENTRALLY SPONSORED SCHEMES)\b")
NEXT_DEPT = re.compile(r"\s+(?:Department (?:of|for) .*|Atomic Energy|Police|Law and Justice|Indirect Taxes|Capital Outlay on Defence Services)$")
DEDUCT = re.compile(r"\s+\d+\.\s+Amount met from\s+(.*)$")


def clean_schemes(rows):
    """Scheme rows with page headers and the next department's heading cut from names.
    A deduction ('Amount met from <fund>') that was read as part of a name becomes its own negative row."""
    out = []
    for x in rows or []:
        name, extra = x["name"], None
        m = DEDUCT.search(name)
        if m:
            nums = [float(t.replace(",", "")) for t in re.findall(r"-[\d,]+\.\d+", m.group(1))]
            if len(nums) == 8:  # capital and total for each of the four columns
                extra = {"name": "Less: amount met from reserve fund", **dict(zip(C4, nums[1::2]))}
            name = name[:m.start()]
        h = PAGE_HEAD.search(name)
        dept = NEXT_DEPT.search(name)
        cut = min([z.start() for z in (h, dept) if z and z.start()] or [len(name)])
        out.append({**x, "name": name[:cut].strip()})
        if extra:
            out.append(extra)
    return out


def schemes(wb, details, unit):
    years = [y for y in sorted(details, reverse=True) if details[y].get("css") or details[y].get("cs_schemes")]
    if not years:
        return
    ws = wb.create_sheet("Schemes")
    _title(ws, "Scheme-wise allocation", f"{unit}, revenue plus capital. Use the filters to pick a Budget year or type. Source: Expenditure Profile, Statements 4A and 4B")
    _header(ws, 4, ["Scheme", "Budget year", "Type", "BE (Budget year)", "RE (previous year)", "BE (previous year)", "Actual (2 years before)", "vs previous RE", "vs previous BE"])
    r = 4
    ws.year_rows = {}
    for y in years:
        ws.year_rows[y] = r + 1
        for key, stmt, kind in (("css", "centrally_sponsored_schemes", "Centrally sponsored"), ("cs_schemes", "central_sector_schemes", "Central sector")):
            rows = clean_schemes(details[y].get(key))
            tot = (details[y].get("summary") or {}).get(stmt)
            if not rows:
                continue
            rows = sorted(rows, key=lambda x: -(x.get("be_next") or 0))
            if tot:
                gap = {c: round(tot[c] - sum(x.get(c) or 0 for x in rows), 2) for c in C4}
                if any(abs(v) > 1 for v in gap.values()):
                    rows.append({"name": "Balance to published total (scheme list incomplete in stored data)", **gap})
            for x in rows:
                r += 1
                for c, v in enumerate([x["name"], _fy(y), kind], 1):
                    _body(ws, r, c, v)
                for c, (k, _) in enumerate(COLS, 4):
                    _body(ws, r, c, x.get(k), NUMFMT)
                _body(ws, r, 8, GROW.format(b="E", c="D", r=r), PCT)
                _body(ws, r, 9, GROW.format(b="F", c="D", r=r), PCT)
    ws.auto_filter.ref = f"A4:I{r}"
    ws.freeze_panes = "B5"
    ws.row_dimensions[4].height = 34
    _widths(ws, first=80, rest=17, n=9)
    ws.column_dimensions["C"].width = 22
    return years


def states(wb, details, unit):
    years = [y for y in sorted(details, reverse=True) if ((details[y].get("states") or {}).get("be") or {}).get("states") or details[y].get("transfers")]
    if not years:
        return
    ws = wb.create_sheet("States")
    _title(ws, "Transfers to States", f"{unit}. Source: Receipt Budget, Annexes 4 and 4A; Expenditure Profile, Statement 18")
    r = 4
    ws.year_rows = {}
    for y in years:
        ws.year_rows[y] = r
        d, C, P = details[y], _fy(y), _fy(y - 1)
        st = d.get("states") or {}
        be, re_ = st.get("be") or {}, st.get("re") or {}
        if be.get("states"):
            prev = {s["state"]: s["gross"] for s in re_.get("states") or []}
            _header(ws, r, [f"Tax devolution, Budget {C}", f"Share {C}, %", f"BE {C}", f"RE {P}", f"vs RE {P}"])
            r0 = r + 1
            for s in sorted(be["states"], key=lambda s: -s["gross"]):
                r += 1
                kw = {"band": r % 2 == 0}
                _body(ws, r, 1, s["state"], **kw)
                _body(ws, r, 2, s["share"], "0.000", **kw)
                _body(ws, r, 3, s["gross"], NUMFMT, **kw)
                _body(ws, r, 4, prev.get(s["state"]), NUMFMT, **kw)
                _body(ws, r, 5, GROW.format(b="D", c="C", r=r), PCT, **kw)
            r += 1
            _body(ws, r, 1, "All States", bold=True)
            for c, f in ((2, "0.000"), (3, NUMFMT), (4, NUMFMT)):
                _body(ws, r, c, f"=SUM({L(c)}{r0}:{L(c)}{r - 1})", f, bold=True)
            _body(ws, r, 5, GROW.format(b="D", c="C", r=r), PCT, bold=True)
            r += 2
        tr = d.get("transfers") or {}
        if tr:
            _header(ws, r, [f"Grants, loans and scheme transfers, Budget {C}", f"BE {C}", f"RE {P}", f"BE {P}", f"Actual {_fy(y - 2)}", f"vs RE {P}"])
            for k, lab in TRANSFERS + [("total", "Total transfers other than devolution")]:
                if k in tr:
                    r += 1
                    kw = {"bold": k == "total", "band": r % 2 == 0}
                    _body(ws, r, 1, lab, **kw)
                    for c, v in enumerate((_vals(tr[k])[i] for i in SHOW), 2):
                        _body(ws, r, c, v, NUMFMT, **kw)
                    _body(ws, r, 6, GROW.format(b="C", c="B", r=r), PCT, **kw)
            r += 2
    ws.freeze_panes = "B4"
    _widths(ws, first=56, rest=16, n=6)
    return years


def add_all(wb, details: dict, unit: str, gdp: dict | None = None) -> tuple[dict, list]:
    """Add every sheet that has data. Returns ({sheet name: years covered}, notes on sheets that failed)."""
    details = {y: d for y, d in (details or {}).items() if d}
    jobs = [("Revenue", lambda: revenue(wb, details, unit, gdp)), ("Receipts Trend", lambda: trend(wb, details, unit)),
            ("Cesses", lambda: cesses(wb, details, unit)), ("Expenditure", lambda: expenditure(wb, details, unit, gdp)),
            ("Major Items", lambda: major_items(wb, details, unit, gdp)), ("Major Items % of GDP", lambda: major_gdp(wb, details, unit, gdp)),
            ("Ministries", lambda: ministries(wb, details, unit)), ("Schemes", lambda: schemes(wb, details, unit)),
            ("States", lambda: states(wb, details, unit)),
            ("Deficit Financing", lambda: financing(wb, details, unit, gdp)), ("Debt Trend", lambda: debt_trend(wb, details))]
    out, failed = {}, []
    for name, job in jobs:
        try:
            years = job()
        except Exception as e:  # a changed layout in a new Budget must not stop the whole report
            if name in wb.sheetnames:
                del wb[name]
            failed.append(f"{name} sheet left out: {type(e).__name__}: {e}")
            continue
        if years:
            out[name] = years
    return out, failed
