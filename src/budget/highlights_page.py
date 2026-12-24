"""Analyst-style 'Highlights' page: key-point bullets plus the summary table."""
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

from . import analyst as A
from .datapoints import rich

ORANGE = RGBColor(0xC5, 0x5A, 0x11)
TITLE = RGBColor(0x1F, 0x38, 0x88)
BLUEC = RGBColor(0x1F, 0x38, 0x88)
GREYC = RGBColor(0x6B, 0x6B, 0x6B)


def fs(year: int) -> str:
    """Budget year (FY start) -> short label: 2025 -> FY26."""
    return f"FY{(year + 1) % 100:02d}"


def _g(a, b):
    return None if a is None or not b else a / b - 1


def values(parsed: dict) -> dict:
    """Row key -> {actual,be,re,be_next}, including derived rows."""
    it = parsed["items"]
    cols = ["actual", "be", "re", "be_next"]
    v = {k: dict(x) for k, x in it.items()}
    def get(k, c):
        return it.get(k, {}).get(c)
    for c in cols:
        cr, mc, bo = get("capital_receipts", c), get("disinvestment", c), get("borrowings_other_liabilities", c)
        if None not in (cr, mc, bo):
            v.setdefault("recovery_of_loans", {})[c] = cr - mc - bo
        rd, erd = get("revenue_deficit", c), get("effective_revenue_deficit", c)
        if None not in (rd, erd):
            v.setdefault("grants_capital_assets", {})[c] = rd - erd
        g, cx = v.get("grants_capital_assets", {}).get(c), get("capital_expenditure", c)
        if g is not None and cx is not None:
            v.setdefault("effective_capex", {})[c] = g + cx
    return v


ROWS = [
    ("1. Revenue Receipts", "revenue_receipts", "key+gdp"),
    ("2. Tax Revenue (Net to Centre)", "tax_revenue_net", "gdp"),
    ("3. Non Tax Revenue", "non_tax_revenue", ""),
    ("4. Capital Receipts", "capital_receipts", "key"),
    ("5. Recovery of Loans", "recovery_of_loans", ""),
    ("6. Other Receipts", "disinvestment", ""),
    ("7. Borrowings and Other Liabilities", "borrowings_other_liabilities", ""),
    ("8. Total Receipts (1+4)", "total_receipts", "key"),
    ("9. Total Expenditure (10+13)", "total_expenditure", "key+gdp"),
    ("10. On Revenue Account", "revenue_expenditure", ""),
    ("11. Interest Payments", "interest_payments", "italic+gdp"),
    ("12. Grants in Aid for creation of capital assets", "grants_capital_assets", ""),
    ("13. On Capital Account", "capital_expenditure", "gdp"),
    ("14. Effective Capital Expenditure (12+13)", "effective_capex", "key+gdp"),
    ("Revenue Deficit", "revenue_deficit", "gdp-"),
    ("Primary Deficit", "primary_deficit", "gdp-"),
    ("Fiscal Deficit", "fiscal_deficit", "key+gdp-"),
]


def _shade(cell, hex_):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), hex_)
    tcPr.append(shd)


def _borders(table, color="D9E2F3"):
    tbl = table._tbl
    pr = tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for e in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{e}")
        el.set(qn("w:val"), "single" if e == "insideH" else "nil"); el.set(qn("w:sz"), "4"); el.set(qn("w:space"), "0"); el.set(qn("w:color"), color)
        b.append(el)
    pr.append(b)


def _cell(cell, text, bold=False, italic=False, color=None, align="right", size=10):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    p.alignment = {"right": WD_ALIGN_PARAGRAPH.RIGHT, "left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER}[align]
    r = p.add_run(text)
    r.bold, r.italic, r.font.size = bold, italic, Pt(size)
    if color is not None:
        r.font.color.rgb = color


def _pct(x, d=1):
    return "n/a" if x is None else f"{x * 100:.{d}f}%"


def summary_table(doc, year, parsed):
    v = values(parsed)
    y = year
    from . import design
    design.caption(doc, "Summary Budget Table (Rs crore)").paragraph_format.page_break_before = True
    heads = [f"Actual-{fs(y-2)}", f"BE-{fs(y-1)}", f"RE-{fs(y-1)}", f"BE-{fs(y)}",
             f"BE-{fs(y)} over RE-{fs(y-1)}", f"RE-{fs(y-1)} over BE-{fs(y-1)}", f"RE-{fs(y-1)} over Actual-{fs(y-2)}"]
    t = doc.add_table(rows=1, cols=8)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    _borders(t)
    _cell(t.rows[0].cells[0], "Rs crore", bold=True, align="left")
    for i, h in enumerate(heads, 1):
        _cell(t.rows[0].cells[i], h, bold=True, align="center", size=10)
    for c in t.rows[0].cells:
        _shade(c, "1F3888")
        for pp in c.paragraphs:
            for rr in pp.runs:
                rr.font.color.rgb = RGBColor(255, 255, 255)
    gdp = parsed["items"].get("gdp", {})
    cols4 = ("actual", "be", "re", "be_next")

    def gdp_row(d, neg):
        r_ = [((-1 if neg else 1) * d.get(c) / gdp[c] if d.get(c) is not None and gdp.get(c) else None) for c in cols4]
        row = t.add_row().cells
        _cell(row[0], "as % of GDP", italic=True, color=GREYC, align="left")
        for i, val in enumerate(r_, 1):
            _cell(row[i], "n/a" if val is None else f"{val * 100:.2f}%", italic=True, color=GREYC)
        for i, (n, dn) in enumerate(((r_[3], r_[2]), (r_[2], r_[1]), (r_[2], r_[0])), 5):
            _cell(row[i], _pct(_g(n, dn)), italic=True, color=GREYC)

    for label, key, style in ROWS:
        d = v.get(key, {})
        a, be, re_, nx = (d.get(k) for k in cols4)
        row = t.add_row().cells
        key_row, ital = "key" in style, "italic" in style.split("+")[0]
        col = BLUEC if key_row else None
        _cell(row[0], label, bold=key_row, italic=ital, color=col, align="left")
        for i, val in enumerate((a, be, re_, nx), 1):
            _cell(row[i], A.inr(val), bold=key_row, italic=ital, color=col)
        for i, (n, dn) in enumerate(((nx, re_), (re_, be), (re_, a)), 5):
            _cell(row[i], _pct(_g(n, dn)), bold=key_row, italic=ital, color=col)
        if key_row:
            for c in row:
                _shade(c, "EDF2FB")
        if "gdp" in style and gdp:
            gdp_row(d, style.endswith("gdp-"))
    cm = OxmlElement("w:tblCellMar")
    for side in ("left", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), "40"); el.set(qn("w:type"), "dxa"); cm.append(el)
    t._tbl.tblPr.append(cm)
    t.autofit = False
    widths = [Pt(126)] + [Pt(54)] * 7
    lay = OxmlElement("w:tblLayout")
    lay.set(qn("w:type"), "fixed")
    t._tbl.tblPr.append(lay)
    for col, w in zip(t.columns, widths):
        col.width = w
    for r in t.rows:
        for c, w in zip(r.cells, widths):
            c.width = w
    design.source(doc, "BE: Budget Estimates; RE: Revised Estimates; all figures in Rs crore. Deficits are shown as a negative % of GDP. "
                  "Row 5 = 4 - 6 - 7; row 12 = revenue deficit - effective revenue deficit; row 14 = 12 + 13.")


def bullets(year, parsed, detail, extras=None, market=None, prev_detail=None, live=None) -> list[list[tuple[str, str]]]:
    """Each bullet = list of (text, style); style 'key' = the point of the bullet, set bold; 'take' = our reading; '' plain."""
    from .detail import gdp_table
    v = values(parsed)
    g = parsed["items"].get("gdp", {}) or {}
    gt = gdp_table()
    C, P = fs(year), fs(year - 1)
    out = []
    # 1 GDP growth assumption
    if gt.get(year) and gt.get(year - 1) and gt.get(year - 2):
        gc, gp = gt[year] / gt[year - 1] - 1, gt[year - 1] / gt[year - 2] - 1
        out.append([(f"{C} nominal GDP growth assumed at {gc * 100:.2f}%", ""),
                    (f" vs {gp * 100:.2f}% in {P}.", "")])
        if parsed["items"].get("fiscal_deficit", {}).get("be_next"):
            r = parsed["items"]["fiscal_deficit"]["be_next"] / gt[year] * 100
            out[-1].append((f" If growth were one point lower, this would raise the deficit ratio by about {r * 0.01 / (1 + gc) :.2f} pp ({r * 1 / (1 + gc):.0f}bps) on its own.", ""))
    fd = v.get("fiscal_deficit", {})
    # 2 FD prev year RE vs BE
    if fd.get("re") and fd.get("be"):
        pb = f"{fd['be'] / g['be'] * 100:.1f}%" if g.get("be") else None
        pr = f"{fd['re'] / g['re'] * 100:.1f}%" if g.get("re") else None
        word = "lower" if fd["re"] < fd["be"] else "higher" if fd["re"] > fd["be"] else "in line"
        if pb and pr and pb == pr:
            word = "in line"
        pct = (f" at {pr} of GDP (BE was {pb})" if pr != pb else f" at {pr} of GDP") if pr and pb else ""
        out.append([(f"Fiscal deficit for {P} {"lower than" if word == "lower" else "higher than" if word == "higher" else "in line with"} BE{pct} or Rs {A.lakh(fd['re'])} lakh cr (BE: Rs {A.lakh(fd['be'])} lakh cr).", "")])
    # 3 FD current year
    if fd.get("be_next"):
        cur = fd["be_next"] / g["be_next"] if g.get("be_next") else None
        prv = fd["re"] / g["re"] if g.get("re") and fd.get("re") else None
        seg = [(f"Fiscal deficit for {C} projected at {cur * 100:.1f}% of GDP" if cur else f"Fiscal deficit for {C} projected at Rs {A.lakh(fd['be_next'])} lakh cr", "key"),
               ((f" or Rs {A.lakh(fd['be_next'])} lakh cr" if cur else "") + (f", vs {prv * 100:.1f}% in RE-{P}." if prv else "."), "")]
        if cur is not None and prv is not None:
            if cur < prv - 0.0005:
                n_ = ((detail.get("trends") or {}).get("rows") or {}).get("net_market_borrowings") or [0, 0]
                heavy = len(n_) > 1 and n_[-2] and n_[-1] / n_[-2] - 1
                seg.append((f" The lower ratio supports bonds, although {heavy * 100:.0f}% higher net supply offsets this." if heavy and heavy > 0.05 else " Supportive for bonds.", "take"))
            elif cur > prv + 0.0005:
                seg.append((" Adverse for bonds.", "take"))
            else:
                seg.append((" Neutral for bonds.", "take"))
        out.append(seg)
    # 4 / 5 borrowing from Receipt Budget Annex 1
    tr = (detail.get("trends") or {}).get("rows") or {}
    def last2(k):
        x = tr.get(k) or []
        return (x[-1], x[-2]) if len(x) >= 2 else (None, None)
    nb, nbp = last2("net_market_borrowings")
    if nb and nbp:
        up = nb > nbp
        out.append([(f"Net G-sec (market) borrowing for BE-{C} at Rs {A.inr(nb)} cr, {'up' if up else 'down'} from Rs {A.inr(nbp)} cr in RE-{P}.", ""),
                    ])
    gb, gbp = last2("gross_market_borrowings")
    if gb and gbp:
        from .analysis import weekly_supply
        wk = weekly_supply(detail, prev_detail)
        seg = [(f"Gross market borrowing for BE-{C} at Rs {A.lakh(gb)} lakh cr, {'up' if gb > gbp else 'down'} from Rs {A.lakh(gbp)} lakh cr in RE-{P}.", "")]
        if wk and wk["prev_be"]:
            seg.append((f" Gross supply is about Rs {A.inr(wk['cur'])} cr a week, against Rs {A.inr(wk['prev_be'])} cr budgeted last year and Rs {A.inr(wk['prev'])} cr in the latest estimate.", ""))
        out.append(seg)
    # 6 capex
    cx = v.get("capital_expenditure", {})
    if cx.get("re") and cx.get("be"):
        seg = [(f"Capex for {P} revised to Rs {A.lakh(cx['re'])} lakh cr from Rs {A.lakh(cx['be'])} lakh cr in BE.", "")]
        out.append(seg)
    if cx.get("be_next") and cx.get("re"):
        out.append([(f"Centre's capex growth for BE-{C} at {(cx['be_next'] / cx['re'] - 1) * 100:.1f}%", "key"),
                    (f" or Rs {A.lakh(cx['be_next'])} lakh cr over Rs {A.lakh(cx['re'])} lakh cr in RE-{P}.", "")])
    ec = v.get("effective_capex", {})
    if ec.get("be_next") and ec.get("re"):
        out.append([(f"Effective capex (capex plus grants for capital assets) at Rs {A.lakh(ec['be_next'])} lakh cr in BE-{C}, {(ec['be_next'] / ec['re'] - 1) * 100:+.1f}% vs RE-{P}.", "")])
    # 8 tax buoyancy
    tx = v.get("tax_revenue_net", {})
    if tx.get("be_next") and tx.get("re") and gt.get(year) and gt.get(year - 1):
        tg, gg = tx["be_next"] / tx["re"] - 1, gt[year] / gt[year - 1] - 1
        b = tg / gg if gg else None
        seg = [(f"Net tax revenue budgeted to grow {tg * 100:.1f}% in BE-{C} over RE-{P} against nominal GDP growth of {gg * 100:.1f}%" + (f" (buoyancy {b:.2f})." if b else "."), "")]
        if b and b > 1.05:
            seg.append((" The revenue assumption is ambitious relative to nominal growth.", "take"))
        elif b and b < 0.95:
            seg.append((" The aggregate assumption is modest; individual taxes are assessed in the revenue section.", "take"))
        out.append(seg)
    # 9 interest burden
    ip, rr = v.get("interest_payments", {}), v.get("revenue_receipts", {})
    if all(ip.get(k) and rr.get(k) for k in ("be_next", "re")):
        a, b = ip["be_next"] / rr["be_next"], ip["re"] / rr["re"]
        seg = [(f"Interest payments take {a * 100:.1f}% of revenue receipts", "key"), (f" in BE-{C} (RE {P}: {b * 100:.1f}%).", "")]
        out.append(seg)
    # 10 disinvestment
    di = v.get("disinvestment", {})
    if di.get("be_next") and di.get("re"):
        out.append([(f"Disinvestment and miscellaneous capital receipts targeted at Rs {A.inr(di['be_next'])} cr in BE-{C} vs Rs {A.inr(di['re'])} cr in RE-{P}.", "")])
    day = (live or {}).get("day") or {}
    if "Nifty 50" in day and not any("budget-day" in k.lower() for k in market or {}):
        from . import live_market as LM
        sect = sorted((n for n in LM.SHOW if n in day and n != "Nifty 50"), key=lambda n: day[n][1])
        bd = LM.bonds(live)
        out.append([(f"Markets: the Nifty 50 moved {day['Nifty 50'][1]:+.1f}% on Budget day", "key"),
                    ((f", from {sect[-1]} at {day[sect[-1]][1]:+.1f}% to {sect[0]} at {day[sect[0]][1]:+.1f}%." if sect else ".")
                     + (f" 10-year G-sec prices moved {bd[1]:+.2f}% in the first bond session." if bd else ""), "")])
    # market reaction if entered
    mk = {k: x for k, x in (market or {}).items() if "budget-day" in k.lower()}
    if mk:
        def fmt(k, x):
            name = k.split(": ")[-1]
            return f"{name[:-2]} {x}%" if name.endswith(" %") else f"{name[:-4]} {x} bps" if name.endswith(" bps") else f"{name} {x}"
        out.append([("Budget-day market reaction: ", "key"), ("; ".join(fmt(k, x) for k, x in mk.items()) + ".", "")])
    return out[:12]


def add_page(doc, year, parsed, detail, extras=None, market=None, speeches=None, prev_detail=None, live=None):
    doc.add_heading("Highlights", 1).paragraph_format.page_break_before = True
    for segs in bullets(year, parsed, detail, extras, market, prev_detail, live):
        p = doc.add_paragraph(style="List Bullet")
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_after = Pt(3)
        for text, style in segs:
            rich(p, f"**{text}**" if style == "key" else text)
    from . import speech_insights
    speech_insights.section(doc, year, speeches, detail, parsed)
    summary_table(doc, year, parsed)
