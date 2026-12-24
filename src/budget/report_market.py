"""Report sections: fiscal math, financing and bond market, banks, revenue realism, market announcements, sectors."""
import re
import json
from pathlib import Path

from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

from . import analysis as AN
from . import analyst, charts, design
from . import series as S
from .analyst import inr
from .datapoints import ORANGE, rich, signal_color
from .markets import names_for
from .metrics import fy
from . import norm as NC

CFG = Path(__file__).resolve().parents[2] / "configs"


def _img(doc, png):
    from .report import add_image
    add_image(doc, png)


def _shade(cell, hex_):
    from .report import _shade as sh
    sh(cell, hex_)


_SPLIT = re.compile(r"(?:(?<=[.!?])|(?<=[.!?]\*\*))\s+(?=(?:\*\*)?[A-Z])")
_ABBR = re.compile(r"(?:\bvs|\be\.g|\bi\.e|\bNo|\bRs|\bFY\d*|\bapprox|\betc)\.$")


def sentences(text):
    """Split prose into sentences, keeping abbreviations such as 'vs.' and 'e.g.' intact."""
    out = []
    for s in _SPLIT.split(re.sub(r"\s+", " ", str(text)).strip()):
        if out and _ABBR.search(out[-1]):
            out[-1] += " " + s
        elif s:
            out.append(s)
    return out


def para(doc, text, size=None, italic=False, after=6):
    """Commentary as concise bullets, one per sentence."""
    p = None
    for s in sentences(text):
        p = bullet(doc, s, size=size)
        if italic:
            for r in p.runs:
                r.italic = True
    return p


def bullet(doc, text, lead=None, size=None):
    """lead: a short label in italics. Bold is kept for the **marked** point of the text."""
    p = doc.add_paragraph(style="List Bullet")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_after = Pt(4)
    if lead:
        r = p.add_run(lead + " ")
        r.italic = True
    rich(p, text, size=size)
    return p


def note(doc, text):
    design.source(doc, text)


def headline(doc, text):
    """Bold one-line key message under a section heading, as in sell-side notes."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.bold, r.font.size, r.font.color.rgb = True, Pt(12), RGBColor(0xC5, 0x5A, 0x11)
    design.setfont(r, design.FONT)


def lcf(s):
    """Lower-case the first letter unless the word is an acronym or hyphenated capital (G-sec, T-bills, FPI)."""
    return s if len(s) < 2 or s[:2].isupper() else s[0].lower() + s[1:]


def join_and(xs):
    xs = list(xs)
    return xs[0] if len(xs) == 1 else ", ".join(xs[:-1]) + " and " + xs[-1]


def tbl(doc, heads, rows, widths=None, size=10, sig_cols=(), left_cols=(0,), bold_rows=(), title=None, src=None, lead="bold"):
    if title:
        design.exhibit(doc, title)
    t = doc.add_table(rows=1, cols=len(heads))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(heads):
        c = t.rows[0].cells[i]
        c.text = ""
        r = c.paragraphs[0].add_run(h)
        r.bold, r.font.size, r.font.color.rgb = True, Pt(size), RGBColor(255, 255, 255)
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER if i else WD_ALIGN_PARAGRAPH.LEFT
        _shade(c, "1F3888")
    for n, row in enumerate(rows):
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = ""
            p = cells[i].paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if i in left_cols else WD_ALIGN_PARAGRAPH.RIGHT
            if i in sig_cols:
                first, _, rest = str(v).partition("\n")
                col = signal_color(first)
                r = p.add_run(first + (":" if rest else ""))
                r.bold, r.font.size = True, Pt(size)
                if col is not None:
                    r.font.color.rgb = col
                if rest:
                    r2 = p.add_run(" " + rest)
                    r2.font.size = Pt(size)
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT if rest else WD_ALIGN_PARAGRAPH.CENTER
            elif isinstance(v, tuple):  # (names, the reason that covers them all)
                p.add_run(v[0]).font.size = Pt(size)
                q = cells[i].add_paragraph()
                q.paragraph_format.space_after, q.alignment = Pt(0), p.alignment
                rich(q, v[1], size=size, italic=True)
            elif i in left_cols and (i > 0 or "\n" in str(v)):
                lines = str(v).split("\n")
                if len(lines) > 1:  # first line = label, rest = description
                    r0 = p.add_run(lines[0] + ": ")
                    r0.bold, r0.italic, r0.font.size = lead == "bold", lead == "italic", Pt(size)
                    rich(p, " ".join(lines[1:]), size=size)
                else:
                    rich(p, v, size=size)
            else:
                r = p.add_run(str(v))
                r.font.size, r.bold = Pt(size), n in bold_rows or (i == 0 and lead == "italic")
                if i == 0 and n in bold_rows:
                    r.bold = True
    for n in bold_rows:
        if n + 1 < len(t.rows):
            for c in t.rows[n + 1].cells:
                _shade(c, "EDF2FB")
                for pp in c.paragraphs:
                    for rr in pp.runs:
                        rr.bold = True
                        if rr.font.color.rgb is None:
                            rr.font.color.rgb = RGBColor(0x1F, 0x38, 0x88)
    if widths:
        k = 504.0 / sum(widths)
        widths = [w * k for w in widths]
        t.autofit = False
        lay = OxmlElement("w:tblLayout")
        lay.set(qn("w:type"), "fixed")
        t._tbl.tblPr.append(lay)
        for col, w in zip(t.columns, widths):
            col.width = Pt(w)
        for r in t.rows:
            for c, w in zip(r.cells, widths):
                c.width = Pt(w)
    if src:
        design.source(doc, src)
    return t


def _n(v):
    return NC.num(v)


def _p(v, d=1):
    return "n/a" if v is None else f"{v * 100:.{d}f}%"


def _lc(v):
    return f"Rs {v / 1e5:,.2f} lakh cr"


def _label(y, k):
    return fy(y) + (" " + k if k in ("RE", "BE") else "")


# ------------------------------------------------------------------ fiscal math
def _lcn(v):
    return "n/a" if v is None else f"{v / 1e5:,.2f}" if v >= 0 else f"({-v / 1e5:,.2f})"


SRC_RB = "Source: Union Budget documents; Receipt Budget, Annex 1."


def fiscal(doc, year, parsed, by_year, detail, secs, extras=None):
    from .metrics import SECTIONS
    from .report import RATIOS, add_table
    it = parsed["items"]
    g = it.get("gdp", {})
    C, P = fy(year), fy(year - 1)
    doc.add_heading("Fiscal Math", 1)
    fd, rd_ = it.get("fiscal_deficit", {}), it.get("revenue_deficit", {})
    has_gdp = any("gdp" in p["items"] for p in by_year.values())
    ser = S.ratio(by_year, "fiscal_deficit", "gdp") if has_gdp else {}
    if ser and year in ser and year - 1 in ser:
        pk = max(ser, key=lambda y: ser[y][0])
        cur, prv = ser[year][0] * 100, ser[year - 1][0] * 100
        yrs_n = max(year - 1 - pk, 1)
        avg = (ser[pk][0] * 100 - prv) / yrs_n
        step = prv - cur
        slow = step < avg * 0.6
        headline(doc, f"The deficit narrows {step:.1f} pp {NC.bps(step, False)} to {cur:.1f}% of GDP, " + (f"below the average annual reduction of {avg:.1f} pp {NC.bps(avg, False)} since {fy(pk)}" if slow else f"in line with the average annual reduction of {avg:.1f} pp {NC.bps(avg, False)} since {fy(pk)}"))
        para(doc, f"The ratio has fallen from {ser[pk][0] * 100:.1f}% in {fy(pk)} to {cur:.1f}% in {C}. " +
             ("As the pace of consolidation slows, **delivery depends more on revenue growth**; the revenue section assesses these assumptions." if slow else "The consolidation path is broadly maintained."))
    add_table(doc, parsed, year, SECTIONS["fiscal"], gdp_rows=bool(g), title="Deficit measures")
    if has_gdp and ser:
        ys = sorted(ser)[-14:]
        rs, ps = S.ratio(by_year, "revenue_deficit", "gdp"), S.ratio(by_year, "primary_deficit", "gdp")
        _img(doc, charts.pct_lines([fy(y) + (" BE" if ser[y][1] == "BE" else "") for y in ys],
                                   {"Fiscal deficit": [ser[y][0] * 100 for y in ys],
                                    "Revenue deficit": [rs[y][0] * 100 if y in rs else None for y in ys],
                                    "Primary deficit": [ps[y][0] * 100 if y in ps else None for y in ys]}, "Deficits as % of GDP"))
    drv = AN.deficit_drivers(parsed)
    if drv:
        tot = sum(v for _, v in drv)
        down, up = sorted((x for x in drv if x[1] < -0.02), key=lambda x: x[1]), sorted((x for x in drv if x[1] > 0.02), key=lambda x: -x[1])
        doc.add_heading("Change in the deficit", 2)
        spend = sum(v for k, v in drv if k in ("Interest payments", "Capital expenditure", "Other revenue spending"))
        txt = f"The deficit {'narrows' if tot < 0 else 'widens'} by {abs(tot):.2f} pp {NC.bps(tot, False)} of GDP. "
        if down:
            txt += f"{join_and([down[0][0]] + [lcf(k) for k, _ in down[1:3]])} drive{'s' if len(down[:3]) == 1 else ''} the reduction ({', '.join(NC.pp(v) for _, v in down[:3])}). "
        if up:
            txt += f"{join_and([up[0][0]] + [lcf(k) for k, _ in up[1:3]])} partly offset{'s' if len(up[:3]) == 1 else ''} it ({', '.join(NC.pp(v) for _, v in up[:3])})."
        para(doc, txt)
        if tot < 0 and spend < 0:
            cap = next(v for k, v in drv if k == "Capital expenditure")
            bullet(doc, "**The adjustment comes mainly from expenditure restraint rather than higher revenue**" + (", with capital expenditure largely protected." if cap > -0.03 else ", with capital expenditure absorbing part of it."), lead="Quality.")
        sale = next(v for k, v in drv if k.startswith("Asset sales"))
        if sale < -0.05:
            bullet(doc, f"Asset sales and loan recoveries contribute {-sale:.2f} pp {NC.bps(sale, False)}, {'more than the whole improvement' if -sale > -tot > 0 else 'a sizeable part'}. These receipts carry the most uncertainty.", lead="Key risk.")
        _img(doc, charts.contributions(drv, f"Change in the deficit by component, RE-{P} to BE-{C} (pp of GDP)", "Source: Union Budget documents; staff calculations. Bars to the left narrow the deficit."))
    doc.add_heading("Deficit composition", 2)
    cx = it.get("capital_expenditure", {})
    if fd.get("be_next") and rd_.get("be_next") and fd.get("re") and rd_.get("re") and cx.get("be_next"):
        a, b = rd_["be_next"] / fd["be_next"] * 100, rd_["re"] / fd["re"] * 100
        txt = (f"{a:.0f}% of {C} borrowing funds revenue spending ({b:.0f}% in {P}), and capex takes {cx['be_next'] / fd['be_next'] * 100:.0f}%.")
        ip, nom = it.get("interest_payments", {}), AN.ngdp(year)[0]
        if ip.get("be_next") and ip.get("re") and nom:
            gi = ip["be_next"] / ip["re"] - 1
            txt += f" Interest payments grow {gi * 100:.1f}% against nominal GDP growth of {nom * 100:.1f}%, " + ("so **interest payments continue to grow faster than the economy**." if gi > nom else "so the interest burden eases marginally.")
        para(doc, txt)
    rows_ = []

    def ratio(num, den, col):
        a, b = it.get(num, {}).get(col), (it.get(den, {}) if den != "gdp" else g).get(col)
        return None if a is None or not b else a / b
    for lab, num, den in (("Revenue deficit / fiscal deficit", "revenue_deficit", "fiscal_deficit"),
                          ("Capex / fiscal deficit", "capital_expenditure", "fiscal_deficit"),
                          ("Capex / total expenditure", "capital_expenditure", "total_expenditure"),
                          ("Interest / revenue receipts", "interest_payments", "revenue_receipts"),
                          ("Interest / total expenditure", "interest_payments", "total_expenditure"),
                          ("Net tax revenue / GDP", "tax_revenue_net", "gdp"),
                          ("Primary deficit / GDP", "primary_deficit", "gdp")):
        vals = [ratio(num, den, c) for c in ("actual", "be", "re", "be_next")]
        if any(v is not None for v in vals):
            chg = None if vals[2] is None or vals[3] is None else (vals[3] - vals[2]) * 100
            rows_.append([lab] + [_p(v) for v in vals] + ["n/a" if chg is None else NC.pp(chg)])
    tbl(doc, ["Ratio", f"Actual-{fy(year-2)}", f"BE-{P}", f"RE-{P}", f"BE-{C}", f"BE-{C} vs RE-{P}"], rows_, widths=[150, 58, 58, 58, 58, 78],
        title="Deficit ratios", src="Source: Union Budget documents; staff calculations.")
    _img(doc, charts.long_series(by_year, [], "Fiscal structure ratios (%)", RATIOS[:2] + RATIOS[3:]))
    tx = it.get("tax_revenue_net", {})
    if tx.get("be_next") and g.get("be_next") and fd.get("be_next"):
        doc.add_heading("Sensitivity analysis", 2)
        rows_ = []
        for pct in (1, 2, 3):
            gap = tx["be_next"] * pct / 100
            rows_.append([f"Net tax revenue {pct}% short", _n(gap), f"{(fd['be_next'] + gap) / g['be_next'] * 100:.2f}%", NC.pp(gap / g['be_next'] * 100)])
        gap = g["be_next"] * 0.01
        rows_.append(["Nominal GDP 1% lower", "0", f"{fd['be_next'] / (g['be_next'] - gap) * 100:.2f}%", NC.pp((fd['be_next'] / (g['be_next'] - gap) - fd['be_next'] / g['be_next']) * 100)])
        tbl(doc, ["Scenario, no offsetting cut", "Extra borrowing (Rs crore)", f"{C} deficit (% of GDP)", "Change"], rows_, widths=[190, 110, 100, 70],
            title="Sensitivity of the deficit to revenue and GDP", src="Source: Union Budget documents; staff calculations. Spending is assumed unchanged.")
    if secs.get("fiscal_math"):
        from .report import add_text
        add_text(doc, secs["fiscal_math"])


# ------------------------------------------------------------------ financing, bond market, treasury
def financing(doc, year, parsed, detail, rev, extras, secs, bonds=None, market=None, prev_detail=None, live=None):
    from .report_detail import bonds_section
    C, P = fy(year), fy(year - 1)
    fin, brow = AN.financing(detail), AN.borrowing_rows(detail)
    if not fin and not brow:
        return None
    doc.add_heading("Financing Pattern", 1)
    if fin:
        yrs, kinds = fin["years"], fin["kinds"] or [""] * len(fin["years"])
        labs = [_label(y, k) for y, k in zip(yrs, kinds)]
        pct = fin["pct"]
        nm = pct["Net G-sec (dated)"]
        netv = fin["abs"]["Net G-sec (dated)"]
        gg = (netv[-1] / netv[-2] - 1) * 100 if netv[-2] else 0
        headline(doc, f"G-secs fund {nm[-1]:.0f}% of the deficit, and net supply {'rises' if gg >= 0 else 'falls'} {abs(gg):.0f}% to Rs {netv[-1] / 1e5:.2f} lakh cr")
        para(doc, f"Dated securities carried {nm[-2]:.0f}% of the {P} deficit (RE) and have ranged between {min(nm):.0f}% and {max(nm):.0f}% over {len(yrs)} years. "
                  f"Small savings fund {pct['Small savings (net)'][-1]:.0f}% of the {C} deficit and T-bills {pct['T-bills / short-term'][-1]:.0f}%. " +
             ("Cash balances, external loans and other liabilities fill the rest." if abs(pct['Other (cash balance, external, etc.)'][-1]) >= 1 else "Cash balances and other sources contribute almost nothing."))
        _img(doc, charts.stacked_pct(labs, pct, "Financing of the fiscal deficit (% of deficit)"))
        rows_ = [[k] + [_lcn(v) for v in vs] for k, vs in fin["abs"].items()] + [["Total: fiscal deficit"] + [_lcn(v) for v in fin["fd"]]]
        tbl(doc, ["Rs lakh crore"] + labs, rows_, widths=[125] + [38] * len(yrs), bold_rows=(len(rows_) - 1,),
            title="Financing of the fiscal deficit, Rs lakh crore", src=SRC_RB + " 'Other' is the residual after net G-secs, small savings and short-term borrowings.")
    if brow:
        yrs, kinds, rws = brow
        labs = [_label(y, k) for y, k in zip(yrs, kinds or [""] * len(yrs))]
        doc.add_heading("Market Borrowing", 1)

        def fmt(v, f, name):
            if v is None:
                return "n/a"
            return f"{v * 100:.1f}%" if f == "p" else _lcn(v)
        tbl(doc, ["Rs lakh crore"] + labs, [[a.replace(" (Rs crore)", "")] + [fmt(v, f, a) for v in b] for a, b, f in rws],
            widths=[125] + [38] * len(yrs), bold_rows=(0, 4), title="Market borrowing programme",
            src=SRC_RB + " GDP as in the Budget at a Glance. Net = gross less repayments. Switches are excluded.")
        r = {a: b for a, b, _ in rws}
        gr, rp, nt = r["Gross market borrowings (Rs crore)"], r.get("Less: repayments"), r.get("Net market borrowings (Rs crore)")
        if rp and nt:
            _img(doc, charts.stacked(labs, {"Net borrowing": nt, "Repayments": rp}, "Gross G-sec borrowing, split into net supply and repayments (Rs lakh crore)", total="Gross"))
        nf, ng = r.get("Net G-sec as % of fiscal deficit"), r.get("Net as % of GDP")
        if nf and ng:
            _img(doc, charts.pct_lines(labs, {"Net G-sec as % of fiscal deficit": [v * 100 if v else None for v in nf]}, "Share of the fiscal deficit funded by G-secs (%)", ylabel="% of fiscal deficit"))
            _img(doc, charts.pct_bars(labs, {"Gross borrowing": [v * 100 if v else None for v in r.get("Gross as % of GDP", [None] * len(labs))],
                                             "Net borrowing": [v * 100 if v else None for v in ng]}, "Gross and net G-sec supply as % of GDP"))
    expect = AN.expectations(market)
    items, label, score = AN.scorecard(year, parsed, detail, rev, extras, expect)
    doc.add_heading("Bond market: Analysis", 2)
    yld = next((v for k, v in (market or {}).items() if "10y yield" in k.lower() and "budget-day" in k.lower()), None)
    pos = [lcf(a) for a, _, c, _ in items if c == "positive"]
    neg = [lcf(a) for a, _, c, _ in items if c == "negative"]
    if expect:
        txt = {"Supportive": "Against consensus the Budget is a modest positive for G-secs.", "Cautious": "Against consensus the Budget is a modest negative for G-secs.",
               "Neutral": "The Budget lands close to what the market expected."}[label]
        txt += " Yields respond to the gap between plan and expectation, so the consensus lines carry more weight than the year-on-year changes."
    else:
        txt = ("No consensus figures were supplied, so the table measures the Budget against last year's plan rather than against market expectations. "
               "Treat the signals as direction, not as a view on yields.")
        if neg:
            txt += f" On that basis **supply is the principal risk**: {join_and(neg[:4])} all point to higher issuance."
        if pos:
            txt += f" {join_and(pos[:2]).capitalize()} offsets part of it."
    from . import live_market as LM
    moved = LM.bonds(live)
    if yld:
        txt += f" On the day, the 10-year yield moved {yld} bps."
    elif moved:
        txt += (f" In the first bond session after the Budget ({moved[0].day} {moved[0]:%B}) the 10-year benchmark price index {'rose' if moved[1] > 0 else 'fell'} {abs(moved[1]):.2f}%, "
                f"so yields {'eased' if moved[1] > 0 else 'rose'}.")
    para(doc, txt)
    tbl(doc, ["Factor", "Reading", "Read against", "Signal"], [[a, b, "Consensus" if d == "expectation" else "Last year", c.capitalize()] for a, b, c, d in items],
        widths=[105, 235, 55, 55], sig_cols=(3,), left_cols=(0, 1, 2), title="Bond-market factors in the Budget",
        src="Source: Union Budget documents; staff calculations. Positive = supportive for G-secs; negative = adds to supply or fiscal risk.")
    wk = AN.weekly_supply(detail, prev_detail)
    if wk:
        up = lambda base: f"{abs(wk['cur'] / base - 1) * 100:.0f}% {'more' if wk['cur'] >= base else 'less'}"
        kind = "actually issued" if str(wk["prev_kind"]).lower().startswith("actual") else f"in RE-{P}"
        txt = f"Spread evenly, gross G-sec supply is about Rs {inr(wk['cur'])} crore a week."
        cmp_ = ([f"{up(wk['prev_be'])} than the Rs {inr(wk['prev_be'])} crore a week budgeted for {P}"] if wk["prev_be"] else []) + \
               ([f"{up(wk['prev'])} than the Rs {inr(wk['prev'])} crore {kind}"] if wk["prev"] else [])
        if cmp_:
            txt += f" That is {' and '.join(cmp_)}."
        if wk["prev"] and wk["prev_be"]:
            txt += (f" {P} supply came in below plan, so **the effective increase in supply is larger than the Budget Estimates imply**." if wk["prev"] < wk["prev_be"] * 0.98 and wk["cur"] > wk["prev"]
                    else f" {P} supply overran its plan, so this year's figure carries some upside risk too." if wk["prev"] > wk["prev_be"] * 1.02 else "")
        bullet(doc, txt, lead="Weekly supply.")
        lines = [(f"BE-{C}", wk["cur"]), (f"{'Actual' if 'actually' in kind else 'RE'}-{P}", wk["prev"]), (f"BE-{P}", wk["prev_be"])]
        tbl(doc, ["New G-sec supply", "Full year, Rs crore", "Average a week, Rs crore", f"BE-{C} against it"],
            [[n, inr(v * 52), inr(v), "" if n == f"BE-{C}" else f"{(wk['cur'] / v - 1) * 100:+.1f}%"] for n, v in lines if v], widths=[150, 110, 130, 110], bold_rows=(0,),
            title="Weekly G-sec supply against last year", src=SRC_RB + " Gross borrowing, excluding switches, divided by 52; auctions are bunched, so actual weeks differ.")
    bullet(doc, "State development loans, RBI open market operations, liquidity and index-linked foreign demand sit outside the Budget but decide how much of this supply the market absorbs at current yields.")
    bullet(doc, "A shortfall in tax revenue or disinvestment would show up as extra borrowing or T-bills during the year.")
    if secs.get("borrowing"):
        from .report import add_text
        add_text(doc, secs["borrowing"])
    treasury(doc, year, parsed, detail, label)
    bonds_section(doc, bonds, year)
    return label, score


def treasury(doc, year, parsed, detail, label):
    C, P = fy(year), fy(year - 1)
    yrs, kinds, r = AN.trend_rows(detail)
    gt = gdp_table()
    nt, rp = (r.get("net_market_borrowings") or [None])[-1], (r.get("repayments") or [None])[-1]
    tb, tbp = (r.get("short_term_borrowings") or [None, None])[-1], (r.get("short_term_borrowings") or [None, None])[-2]
    doc.add_heading("Treasury portfolios and market liquidity", 2)
    if nt and rp:
        gdp = gt.get(year)
        para(doc, f"Rs {rp / 1e5:.2f} lakh cr of redemptions returns to holders during {C}, so a good part of gross supply is reinvestment rather than fresh demand. "
                  f"Portfolios have to absorb the net Rs {nt / 1e5:.2f} lakh cr" + (f" ({nt / gdp * 100:.1f}% of GDP)." if gdp else ".") +
             ((f" T-bills add Rs {inr(tb)} crore at the front end after Rs {inr(tbp)} crore in {P}" + (", which tightens short-term liquidity at the margin." if tb > tbp + 20000 else ", so money-market supply stays light.")) if tb is not None and tbp is not None else ""))


from .detail import gdp_table  # noqa: E402


# ------------------------------------------------------------------ revenue
def revenue(doc, year, parsed, detail, rev, secs, by_year=None):
    if not rev:
        return
    C, P = fy(year), fy(year - 1)
    over = f"BE-{C} over RE-{P}"
    it = parsed["items"]
    doc.add_heading("Revenue: Analysis", 1)
    rows = rev["rows"]
    tax = [x for x in rows if x["key"] in AN.KEYS]
    st = [x["label"] for x in rows if x["view"].startswith("Ambitious") and x["key"] in AN.KEYS]
    cons = [x["label"] for x in rows if x["view"].startswith("Conservative") and x["key"] in AN.KEYS]
    if st or cons:
        why = [x["label"] for x in rows if x["view"] == "Ambitious, part explained" and x["key"] in AN.KEYS]
        headline(doc, (f"{join_and([st[0]] + [lcf(s) for s in st[1:]])} appear{'s' if len(st) == 1 else ''} ambitious" + (", though announcements explain part of it" if why == st else "") if st else "") + ("; " if st and cons else "") +
                 (f"{join_and(cons)} {'is' if len(cons) == 1 else 'are'} set conservatively" if cons else ""))
    else:
        headline(doc, "Tax assumptions sit close to trend and nominal GDP growth")
    rr = it.get("revenue_receipts", {})
    ng = rev["ngdp"]
    tg = AN.tax_gdp(parsed)
    if rr.get("be_next") and rr.get("re"):
        txt = f"Revenue receipts are budgeted to grow {(rr['be_next'] / rr['re'] - 1) * 100:.1f}% ({over}) against nominal GDP growth of {ng * 100:.1f}%."
        if len(tg) == 2:
            txt += f" Net tax revenue eases to {tg['be_next']:.1f}% of GDP from {tg['re']:.1f}%, " + ("so the plan does not rely on a higher tax-to-GDP ratio." if tg["be_next"] <= tg["re"] else "so the plan does assume a higher tax-to-GDP ratio.")
        para(doc, txt)
    gross = next((x for x in rows if x["key"] == "gross_tax_revenue"), None)
    ab = detail.get("abstract") or {}
    if tax:
        cols = [f"Actual-{fy(year-2)}", f"BE-{P}", f"RE-{P}", f"BE-{C}"]
        _img(doc, charts.stacked(cols, {x["label"]: x["vals"] for x in tax}, "Gross tax revenue by source", gdp=NC.gdp_cols(year)))
        gtot = gross["vals"][3] if gross else None
        out = []
        for x in tax + [y for y in rows if y["key"] in ("gross_tax_revenue", "net_tax_revenue")]:
            v = x["vals"]
            out.append([x["label"], _lcn(v[2]), _lcn(v[3]), _p(v[3] / gtot) if gtot and x["key"] in AN.KEYS else "", _p(x["g_be"]),
                        "n/a" if x["bu"] is None else f"{x['bu']:.2f}", f"{x['hit'] * 100:.0f}% ({x['hit_n']} yrs)" if x["hit"] else "n/a", x["view"]])
        out[-2][0] = "Total: gross tax revenue"
        tbl(doc, ["Rs lakh crore", f"RE-{P}", f"BE-{C}", "Share of gross tax", f"Growth, {over}", "Buoyancy", "Actual as % of BE, median", "View"], out,
            widths=[96, 40, 40, 44, 66, 52, 72, 72], sig_cols=(7,), bold_rows=(len(out) - 2,), title="Tax revenue: breakup, budgeted growth and past collections",
            src=f"Source: Union Budget documents (Receipt Budget abstracts). Buoyancy = growth in the head / nominal GDP growth ({ng * 100:.1f}%). "
                "Brackets show the number of years in the median. View compares budgeted growth with nominal GDP and the head's own record, then checks it against the announcements.")
        backed = [x for x in tax if x["found"]]
        if backed:
            sign = lambda e: "Adds" if e > 0 else "Reduces" if e < 0 else "Timing"
            tbl(doc, ["Head", "Growth", "Announcements that move collections", "Arithmetic says", "After announcements"],
                [[x["label"], _p(x["g_be"]), "; ".join(f"{sign(f['effect'])}: {f['what']}" for f in x["found"]), x["verdict"], x["view"]] for x in backed],
                widths=[84, 44, 220, 76, 86], left_cols=(0, 2), sig_cols=(3, 4), title="Announcements and budgeted growth by tax",
                src="Source: Union Budget Speech, Part B; Receipt Budget; staff analysis. The Budget does not publish a revenue estimate for each measure, so direction is shown, not size.")
        pts = [x for x in tax + [y for y in rows if y["key"] == "net_tax_revenue"] if x["g_be"] is not None]
        cmap = {"Ambitious": "C55A11", "Realistic": "2F56B0", "Conservative": "5B9BD5", "n/a": "8C96A3"}
        _img(doc, charts.growth_vs_gdp([x["label"] for x in pts], [x["g_be"] for x in pts], [cmap[x["verdict"]] for x in pts], ng, f"Budgeted growth, {over}"))
        hits = [x for x in pts if x["hit"]]
        if hits:
            _img(doc, charts.hit_bars([x["label"] for x in hits], [x["hit"] for x in hits], "Actual collections as % of Budget Estimate (median)",
                                      f"Source: Union Budget documents. Median over {min(x['hit_n'] for x in hits)}{'' if min(x['hit_n'] for x in hits) == max(x['hit_n'] for x in hits) else '-' + str(max(x['hit_n'] for x in hits))} years, depending on the head."))
        for x in pts:
            p = doc.add_paragraph(style="List Bullet")
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            r = p.add_run(f"{x['label']} ({x['view'].lower()}). ")
            r.bold = True
            rich(p, x["why"] + " " + (x["because"] or _comment(x, ng)))
        if gross and ab.get("states_share"):
            sh = ab["states_share"]
            nt_ = next((y for y in rows if y["key"] == "net_tax_revenue"), None)
            bullet(doc, f"States take {sh[3] / gross['vals'][3] * 100:.1f}% of gross tax revenue in {C} ({sh[2] / gross['vals'][2] * 100:.1f}% in RE-{P}), so the Centre's net tax growth of {_p(nt_['g_be'] if nt_ else None)} differs from gross growth of {_p(gross['g_be'])}.")
    nt = [x for x in rows if x["key"] in ("dividends_profits", "interest_receipts", "non_tax_revenue", "disinvestment_misc_capital")]
    if nt:
        doc.add_heading("Non-tax and capital receipts", 2)
        out = [[x["label"], _lcn(x["vals"][2]), _lcn(x["vals"][3]), _p(x["g_be"]), f"{x['hit'] * 100:.0f}% ({x['hit_n']} yrs)" if x["hit"] else "n/a", x["view"]] for x in nt]
        tbl(doc, ["Rs lakh crore", f"RE-{P}", f"BE-{C}", f"Growth, {over}", "Actual as % of BE, median", "View"], out, widths=[146, 50, 50, 70, 78, 72], sig_cols=(5,),
            title="Non-tax and capital receipts", src="Source: Union Budget documents (Receipt Budget abstracts).")
    stx = [x for x in rows if x["verdict"] == "Ambitious" and x["key"] in AN.KEYS + ["dividends_profits", "disinvestment_misc_capital"]]
    if stx:
        short = 0
        for x in stx:
            base = x["vals"][2] * (1 + (x["hist_g"] if x["hist_g"] is not None else ng))
            short += max(x["vals"][3] - base, 0)
        gd, fdn = it.get("gdp", {}).get("be_next"), it.get("fiscal_deficit", {}).get("be_next")
        para(doc, f"If {join_and(lcf(x['label']) for x in stx)} grow only at their recent median pace, **receipts fall short by about Rs {inr(short)} crore**" +
             (f" ({short / gd * 100:.2f}% of GDP), taking the {C} deficit to about {(fdn + short) / gd * 100:.2f}% of GDP unless spending is cut." if gd and fdn else "."))
    if by_year:
        _img(doc, charts.long_series(by_year, ["tax_revenue_net", "non_tax_revenue", "revenue_receipts"], "Receipts as % of GDP"))
    if secs.get("receipts"):
        from .report import add_text
        add_text(doc, secs["receipts"])


def _comment(x, ng):
    k = x["key"]
    if x["verdict"] == "Ambitious":
        return "The target exceeds both nominal GDP growth and the historical trend for this head; monthly collections are the early indicator."
    if x["verdict"] == "Conservative":
        return "Collections could exceed the estimate if activity holds."
    if k == "gst":
        return "The phase-out of the compensation cess and rate changes complicate the comparison."
    return "Target and trend are in line."


def spending_intro(doc, year, parsed):
    it = parsed["items"]
    cx, ip, te = it.get("capital_expenditure", {}), it.get("interest_payments", {}), it.get("total_expenditure", {})
    if all(x.get("be_next") and x.get("re") for x in (cx, ip, te)):
        gc, gi, gt_ = cx["be_next"] / cx["re"] - 1, ip["be_next"] / ip["re"] - 1, te["be_next"] / te["re"] - 1
        headline(doc, f"Capex grows {gc * 100:.1f}% and interest {gi * 100:.1f}%, against {gt_ * 100:.1f}% for total expenditure")
        g = it.get("gdp") or {}
        if g.get("re") and g.get("be_next"):
            C, P = fy(year), fy(year - 1)
            sh = lambda x, c: x[c] / g[c] * 100
            free = lambda c: te[c] - ip[c]
            bullet(doc, f"Expenditure relative to GDP {'declines' if sh(te, 'be_next') < sh(te, 're') else 'rises'}: total spending is {sh(te, 'be_next'):.1f}% of GDP against {sh(te, 're'):.1f}% in RE-{P}. "
                   f"Capital expenditure is {sh(cx, 'be_next'):.2f}% against {sh(cx, 're'):.2f}%.", lead="Size.")
            bullet(doc, f"Interest takes Rs {ip['be_next'] / te['be_next'] * 100:.0f} of every Rs 100 spent. After interest, {cx['be_next'] / free('be_next') * 100:.0f}% of what remains goes to capital expenditure ({cx['re'] / free('re') * 100:.0f}% in RE-{P})"
                   + (", indicating **a shift in discretionary spending towards capital assets**." if cx["be_next"] / free("be_next") > cx["re"] / free("re") + 0.002 else "."), lead="Mix.")
            if cx.get("be"):
                miss = cx["re"] / cx["be"] - 1
                bullet(doc, f"{P} capital expenditure was revised {'down' if miss < 0 else 'up'} {abs(miss) * 100:.1f}% from its Budget level" +
                       (f", so **the {C} target needs growth of {gc * 100:.1f}% on a base that fell short of Budget**." if miss < -0.01 else f", which supports the {C} target of {gc * 100:.1f}% growth."), lead="Delivery.")


# ------------------------------------------------------------------ market announcements and sectors
def announcements(doc, year, rows, label=None, score=0, speech=True, live=None):
    from . import live_market as LM
    doc.add_heading("Financial Markets: Announcements and Impact", 1)
    if not rows:
        para(doc, "The Budget Speech was not loaded for this edition, so capital-market proposals are not covered here." if not speech
             else "The Speech has no proposals that touch capital markets or financial intermediaries directly.")
        return
    uniq = lambda xs: list(dict.fromkeys(xs))
    easing = uniq(r["theme"] for r in rows if r["signal"] == "Positive")
    tight = uniq(r["theme"] for r in rows if r["signal"] == "Negative")
    headline(doc, ("Most proposals lower the cost of investing" if len(easing) > len(tight) else "The proposals mostly raise costs for market participants") +
             (f"; {lcf(join_and(tight[:2]))} {'gets' if len(tight[:2]) == 1 else 'get'} costlier" if tight else ""))
    bench = LM.move(live, "Nifty 50")
    seen = {}
    for r in rows:
        m = LM.move(live, LM.THEME.get(r["theme"], ""))
        if m is not None and bench is not None and r["theme"] in LM.THEME and "G-Sec" not in LM.THEME[r["theme"]]:
            seen.setdefault(r["theme"], (r["signal"], LM.THEME[r["theme"]], m, m - bench))
    said = [(t, *v) for t, v in seen.items() if v[0] in ("Positive", "Negative") and abs(v[3]) >= 0.5]
    for t, sig, idx, m, rel in sorted(said, key=lambda x: -abs(x[4]))[:3]:
        agree = (sig == "Positive") == (rel > 0)
        bullet(doc, f"{idx} moved {m:+.1f}% on the day, **{abs(rel):.1f} points {NC.bps(rel, False)} {'better' if rel > 0 else 'worse'} than the Nifty 50**. "
               + ("The market response was consistent with this assessment." if agree else "The initial market response did not follow, which suggests other news or implementation questions carried more weight."), lead=f"{t}.")
    if easing:
        good = next(r for r in sorted(rows, key=lambda r: -r["score"]) if r["signal"] == "Positive")
        bullet(doc, f"{len(easing)} of the {len(set(r['theme'] for r in rows))} market themes in the Speech move in investors' favour. The measures on {lcf(good['theme'])} are specific and quantified." if good["score"]
               else f"{len(easing)} of the {len(set(r['theme'] for r in rows))} market themes in the Speech move in investors' favour, a constructive signal.", lead="Balance.")
    out = []
    for r in sorted(rows, key=lambda r: (r["segment"], r["theme"])):
        up, dn = names_for(r)
        out.append([r["segment"], r["theme"] + "\n" + r["text"], f"{r['signal']}\n{r['why']}", up, dn])
    tbl(doc, ["Segment", "Announcement", "Impact and reason", "Positive impact", "Negative impact"], out, widths=[62, 188, 90, 86, 78], sig_cols=(2,), left_cols=(0, 1, 3, 4), lead="italic",
        title="Budget proposals that touch the financial markets",
        src="Source: Union Budget Speech; staff analysis. Companies are indicative Nifty 200 names. Direction follows the wording of each proposal; check against the Finance Bill.")


def sector_table(doc, sect, live=None):
    from . import live_market as LM
    doc.add_heading("Sector Impact Analysis", 2)
    if not sect:
        para(doc, "Sector impact is not covered in this edition because the Budget Speech was not loaded.")
        return
    ordered = sorted(sect, key=lambda s: (-abs(s["net"]), -s["mentions"]))
    ups = [s["sector"] for s in ordered if s["signal"] == "Positive"][:3]
    dns = [s["sector"] for s in ordered if s["signal"] == "Negative"][:2]
    if ups or dns:
        headline(doc, (f"{join_and(ups)} gain most from the Budget's wording" if ups else "") + ("; " if ups and dns else "") + (f"{join_and(dns)} {'is' if len(dns) == 1 else 'are'} the clearest negative{'s' if len(dns) > 1 else ''}" if dns else ""))
    bench = LM.move(live, "Nifty 50")
    rel = {s["sector"]: (m := LM.move(live, s["index"])) is not None and bench is not None and m - bench for s in ordered}
    if bench is not None:
        same = [s for s in ordered if s["signal"] == "Positive" and rel[s["sector"]] and rel[s["sector"]] > 0.3]
        off = [s for s in ordered if s["signal"] == "Positive" and rel[s["sector"]] and rel[s["sector"]] < -0.3]
        if same or off:
            bullet(doc, " ".join(x for x in (f"Price performance was consistent for {join_and(lcf(s['sector']) for s in same[:4])}, which beat the Nifty 50 on the day." if same else "",
                                             f"They did not on {join_and(lcf(s['sector']) for s in sorted(off, key=lambda s: rel[s['sector']])[:4])}, where supportive wording met selling." if off else "") if x)
                   + " Divergence between policy support and price performance merits further analysis.", lead="Policy and price performance.")
    out = []
    for s in ordered:
        if s["signal"] == "Neutral" and s["mentions"] < 2:
            continue
        core, watch = ", ".join(s["core"][:5]), ", ".join(s["watch"][:3])
        ev = analyst.third_person(s["top"][0]["text"], 260) if s["top"] else ""
        main, side = (core, s["why"]), (watch, s["watch_why"]) if watch else "None identified"
        if s["signal"] == "Negative":
            ben, hurt = side if s["watch_why"].startswith("Less affected") else "None identified", main
        else:
            ben, hurt = main, side
        m = LM.move(live, s["index"])
        out.append([f"{s['sector']}\n{ev}", s["signal"]] + ([] if bench is None else ["n/a" if m is None else f"{NC.signed(m, 1)}%"]) + [ben, hurt])
    k = 0 if bench is None else 1
    tbl(doc, ["Sector and announcement", "Impact"] + ["Index move on the day"] * k + ["Positive impact", "Negative impact"], out, widths=[190, 52] + [50] * k + [112, 100], sig_cols=(1,), left_cols=(0, 2 + k, 3 + k),
        title="Sector Impact Analysis",
        src="Source: Union Budget Speech; staff analysis. Impact weighs supportive wording (outlay, incentive, duty cut) against adverse wording (levy, duty rise) in the Speech paragraphs that name a sector. Companies are indicative Nifty 200 names; one reason covers all names in a cell. Names under negative impact face a cost or gain less, as the reason states."
            + (f" The index move is the closest NSE sector index; the Nifty 50 moved {bench:+.1f}%." if bench is not None else ""))
    quiet = [s["sector"] for s in sect if s["signal"] == "Neutral" and s["mentions"] < 2]
    if quiet:
        note(doc, "No clear Budget trigger: " + ", ".join(quiet) + ".")
