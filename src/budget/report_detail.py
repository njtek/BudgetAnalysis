"""Detail sections for the Word report, built from receipts / expenditure profile tables."""
import re

from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

_LEAD = re.compile(r"^[\d.]+\s*")
from . import analyst, charts, design
from . import norm as NC
from .analyst import inr
from .norm import gdp_cols, gdp_years
from .metrics import fy
from .report import _shade, add_image
from .report_market import bullet as _bullet


def _hdr(t, heads, size=10):
    for i, h in enumerate(heads):
        c = t.rows[0].cells[i]
        c.text = ""
        r = c.paragraphs[0].add_run(h)
        r.bold, r.font.size, r.font.color.rgb = True, Pt(size), RGBColor(255, 255, 255)
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        _shade(c, "1F3888")


def table(doc, heads, rows_, size=10, widths=None, title=None, src=None, strong=()):
    if title:
        design.exhibit(doc, title)
    t = doc.add_table(rows=1, cols=len(heads))
    t.style, t.alignment = "Table Grid", WD_TABLE_ALIGNMENT.CENTER
    _hdr(t, heads, size)
    for n, row in enumerate(rows_):
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = ""
            run = cells[i].paragraphs[0].add_run(str(v))
            run.font.size = Pt(size)
            if i:
                cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    ncol = len(heads)
    first = widths[0] if widths else (150 if ncol >= 5 else 240)
    ws = widths or [first] + [(504 - first) / (ncol - 1)] * (ncol - 1)
    t.autofit = False
    lay = OxmlElement("w:tblLayout")
    lay.set(qn("w:type"), "fixed")
    t._tbl.tblPr.append(lay)
    for col, w in zip(t.columns, ws):
        col.width = Pt(w)
    for row in t.rows:
        for c, w in zip(row.cells, ws):
            c.width = Pt(w)
    for n in strong:
        for c in t.rows[n + 1].cells:
            _shade(c, "EDF2FB")
            for pp in c.paragraphs:
                for rr in pp.runs:
                    rr.bold, rr.font.color.rgb = True, RGBColor(0x1F, 0x38, 0x88)
    if src:
        design.source(doc, src)
    return t


def _n(v):
    return NC.num(v)


def _g(cur, base):
    return "n/a" if not base or cur is None else f"{NC.signed((cur / base - 1) * 100, 1)}%"


def _cols(year):
    return [f"Actual-{fy(year-2)}", f"BE-{fy(year-1)}", f"RE-{fy(year-1)}", f"BE-{fy(year)}"]


def _gh(year, g4):
    return [f"BE-{fy(year)}, % of GDP", "Change vs RE, pp"] if g4 else []


def note(doc, text):
    design.source(doc, text)


def borrowing(doc, year, detail):
    tr = detail.get("trends") or {}
    rows_ = tr.get("rows") or {}
    if not rows_:
        return
    yrs, kinds = tr["years"], tr.get("kinds")
    doc.add_heading("Borrowing programme, 10-year view", 2)
    add_image(doc, charts.lines(yrs, {"Gross market borrowings": rows_.get("gross_market_borrowings", []),
                                      "Net market borrowings": rows_.get("net_market_borrowings", []),
                                      "Fiscal deficit": rows_.get("fiscal_deficit", [])},
                                "Market borrowing vs fiscal deficit", kinds, gdp=gdp_years(yrs)))
    add_image(doc, charts.stacked([fy(y) for y in yrs],
                                  {"Net market borrowings": rows_.get("net_market_borrowings", []),
                                   "Small savings (net)": rows_.get("small_savings_net", []),
                                   "Short-term (T-bills)": [max(x, 0) for x in rows_.get("short_term_borrowings", [])]},
                                  "Financing mix (positive items)", gdp=gdp_years(yrs)))
    keys = [("gross_market_borrowings", "Gross market borrowings"), ("fresh_borrowings", "  of which fresh"),
            ("switching", "  of which switching"), ("repayments", "Less repayments"),
            ("net_market_borrowings", "Net market borrowings"), ("short_term_borrowings", "Short-term borrowings (T-bills)"),
            ("small_savings_net", "Small savings (net)"), ("fiscal_deficit", "Fiscal deficit")]
    heads = ["Rs crore"] + [fy(y) + (" " + k if k and k != "Actual" else "") for y, k in zip(yrs, kinds or [""] * len(yrs))]
    gy = gdp_years(yrs)
    body = []
    for k, lab in keys:
        if k in rows_:
            body.append([lab] + [_n(v) for v in rows_[k]])
            if gy and k in ("gross_market_borrowings", "net_market_borrowings", "fiscal_deficit"):
                body.append(["   as % of GDP"] + [("" if v is None or not g else f"{v / g * 100:.2f}%") for v, g in zip(rows_[k], gy)])
    table(doc, heads, body, title="Financing of the fiscal deficit", strong=[i for i, r in enumerate(body) if not r[0].startswith("   as %")] if gy else ())
    note(doc, "Source: Receipt Budget, Annex 1. RE = revised estimate, BE = budget estimate." + (" Year-to-year comparison is in % of nominal GDP; Rs crore levels are for reference." if gy else ""))


def tax_mix(doc, year, detail):
    ab = detail.get("abstract") or {}
    keys = [("corporation_tax", "Corporation tax"), ("income_tax", "Income tax"), ("gst", "GST (incl. cess)"),
            ("union_excise", "Union excise duties"), ("customs", "Customs")]
    if not all(k in ab for k, _ in keys[:3]):
        return
    doc.add_heading("Where the tax rupee comes from", 2)
    add_image(doc, charts.stacked(_cols(year), {l: ab[k] for k, l in keys if k in ab}, "Gross tax revenue by source", gdp=gdp_cols(year)))
    rows_ = []
    g4 = NC.gdp_cols(year)
    for k, lab in keys + [("gross_tax_revenue", "Gross tax revenue"), ("states_share", "Less: states' share"),
                          ("net_tax_revenue", "Centre's net tax revenue")]:
        if k in ab:
            v = ab[k]
            rows_.append([lab] + [_n(x) for x in v] + [_g(v[3], v[2])] + NC.cells(v, g4))
    table(doc, ["Rs crore"] + _cols(year) + [f"BE-{fy(year)} over RE-{fy(year-1)}"] + _gh(year, g4), [r[:6 if not g4 else 8] for r in rows_], title="Gross tax revenue by source")
    nt = [(k, lab) for k, lab in (("dividends_profits", "Dividends and profits"), ("interest_receipts", "Interest receipts"),
                                  ("disinvestment_misc_capital", "Disinvestment / misc. capital receipts")) if k in ab]
    if nt:
        doc.add_paragraph()
        table(doc, ["Non-tax and capital items"] + _cols(year) + [f"BE-{fy(year)} over RE-{fy(year-1)}"] + _gh(year, g4),
              [[lab] + [_n(x) for x in ab[k]] + [_g(ab[k][3], ab[k][2])] + (NC.cells(ab[k], g4) if g4 else []) for k, lab in nt], title="Non-tax and capital receipts")
    note(doc, "Source: Receipt Budget, Abstract of Receipts.")


def spending_mix(doc, year, detail, gdp=None):
    s = detail.get("summary") or {}
    keys = [("establishment", "Establishment"), ("central_sector_schemes", "Central sector schemes"),
            ("other_central_expenditure", "Other central (interest, defence pensions etc.)"),
            ("centrally_sponsored_schemes", "Centrally sponsored schemes"),
            ("finance_commission_transfers", "Finance Commission transfers"), ("other_transfers", "Other transfers")]
    if not s or "total_through_budget" not in s:
        return
    doc.add_heading("Expenditure composition", 2)
    cols = ["actual", "be", "re", "be_next"]
    add_image(doc, charts.stacked(_cols(year), {l: [s[k][c] for c in cols] for k, l in keys if k in s},
                                  "Expenditure composition", gdp=NC.gdp_cols(year)))
    tot = s["total_through_budget"]
    rows_ = []
    for k, lab in keys + [("total_through_budget", "Total expenditure through budget")]:
        if k in s:
            v = s[k]
            share = f"{v['be_next'] / tot['be_next'] * 100:.1f}%" if tot["be_next"] else ""
            rows_.append([lab] + [_n(v[c]) for c in cols] + [_g(v["be_next"], v["re"]), share])
            if gdp:
                rows_.append(["   as % of GDP"] + [f"{v[c] / gdp[c] * 100:.2f}%" if gdp.get(c) and v.get(c) is not None else "" for c in cols] + ["", ""])
    table(doc, ["Rs crore"] + _cols(year) + [f"BE-{fy(year)} over RE-{fy(year-1)}", "Share of BE"], rows_, title="Expenditure by type", strong=[i for i, r in enumerate(rows_) if not r[0].startswith("   as %")] if gdp else ())
    cap = s.get("total_through_budget_capital")
    if cap:
        note(doc, "Capital part of total expenditure: " + ", ".join(f"{h} {_n(cap[c])}" for h, c in zip(_cols(year), cols)))
    note(doc, "Source: Expenditure Profile, Statement 1.")


def ministries(doc, year, detail, n=15, gdp=None):
    m = [x for x in detail.get("ministries") or [] if x.get("be_next")]
    if not m:
        return
    m = sorted(m, key=lambda x: -x["be_next"])
    doc.add_heading("Allocations by ministry", 2)
    add_image(doc, charts.hbar([(x["name"], x["be_next"]) for x in m], f"Largest allocations, BE-{fy(year)}", n=n))
    g4 = NC.gdp_cols(year)
    table(doc, ["Ministry / department"] + _cols(year) + [f"BE-{fy(year)} over RE-{fy(year-1)}"] + _gh(year, g4),
          [[NC.short(x["name"])] + [_n(x[c]) for c in ("actual", "be", "re", "be_next")] + [_g(x["be_next"], x["re"])] + (NC.cells([x[c] for c in ("actual", "be", "re", "be_next")], g4) if g4 else [])
           for x in m[:n]], title="Ministry allocations, Rs crore")
    movers = sorted([x for x in m if x["re"] and x["re"] > 2000], key=lambda x: x["be_next"] / x["re"])
    if movers:
        up, down = movers[-3:][::-1], movers[:3]
        _bullet(doc, "; ".join(f"{x['name']} ({_g(x['be_next'], x['re'])})" for x in up), lead="Biggest rises vs RE (allocation above Rs 2,000 crore):")
        _bullet(doc, "; ".join(f"{x['name']} ({_g(x['be_next'], x['re'])})" for x in down), lead="Biggest cuts:")
    note(doc, "Source: Expenditure Profile, Statement 3. Revenue plus capital.")


def schemes(doc, year, detail, n=12):
    for key, title, src, head in (("css", "Largest centrally sponsored schemes", "Statement 4A", "Largest centrally sponsored schemes"),
                                  ("cs_schemes", "Largest central sector schemes", "Statement 4B", "Largest expenditure segments")):
        sc = sorted([x for x in detail.get(key) or [] if x.get("be_next")], key=lambda x: -x["be_next"])
        if not sc:
            continue
        doc.add_heading(head, 2)
        g4 = NC.gdp_cols(year)
        table(doc, ["Scheme"] + _cols(year) + [f"BE-{fy(year)} over RE-{fy(year-1)}"] + _gh(year, g4),
              [[NC.short(x["name"])] + [_n(x[c]) for c in ("actual", "be", "re", "be_next")] + [_g(x["be_next"], x["re"])] + (NC.cells([x[c] for c in ("actual", "be", "re", "be_next")], g4) if g4 else []) for x in sc[:n]], title=title)
        note(doc, f"Source: Expenditure Profile, {src}.")


def subsidies(doc, year, detail):
    s = (detail.get("subsidies") or {})
    maj = s.get("majors") or {}
    if not maj:
        return
    doc.add_heading("Subsidies", 2)
    cols = ["actual", "be", "re", "be_next"]
    add_image(doc, charts.stacked(_cols(year), {k: [v[c] for c in cols] for k, v in maj.items()}, "Subsidy bill by head", gdp=NC.gdp_cols(year)))
    g4 = NC.gdp_cols(year)
    ex = lambda v: NC.cells([v[c] for c in cols], g4) if g4 else []
    rows_ = [[k] + [_n(v[c]) for c in cols] + [_g(v["be_next"], v["re"])] + ex(v) for k, v in maj.items()]
    t = s.get("total")
    if t:
        rows_.append(["Grand total"] + [_n(t[c]) for c in cols] + [_g(t["be_next"], t["re"])] + ex(t))
    table(doc, ["Rs crore"] + _cols(year) + [f"BE-{fy(year)} over RE-{fy(year-1)}"] + _gh(year, g4), rows_, title="Subsidy bill, Rs crore")
    note(doc, "Source: Expenditure Profile, Statement 7.")


def bonds_section(doc, bonds, year=None):
    year_s = fy(year) if year else "latest"
    if not bonds or not bonds.get("hits"):
        return
    summ = {c: v for c, v in bonds["summary"].items() if v["hits"]}
    if not summ:
        return
    doc.add_heading("Special bonds and securities", 2)
    names = {"sovereign_green_bonds": "Sovereign green bonds", "sgb": "Sovereign gold bonds", "oil_bonds": "Oil bonds",
             "recap_bonds": "Bank recapitalisation bonds", "special_securities": "Special securities (FCI, fertiliser)",
             "gst_compensation": "GST compensation / back-to-back loans"}
    table(doc, ["Category", "Mentions", "Documents"],
          [[names.get(c, c), v["hits"], ", ".join(v["docs"])] for c, v in summ.items()])
    doc.add_paragraph()
    from . import tabular as T
    for c in summ:
        shown = 0
        for h in bonds["hits"]:
            if c not in h["categories"] or shown >= 2:
                continue
            line = T.clean(h["line"])
            r12 = T.split_row(line, 12)
            r4 = None if r12 else T.split_row(line, 4)
            if r12 and r12[0]:
                text = f"{_LEAD.sub('', r12[0])}: BE {year_s} Rs {inr(r12[1][-1])} crore (total)"
            elif r4 and r4[0]:
                text = f"{_LEAD.sub('', r4[0])}: Rs {inr(r4[1][-1])} crore"
            elif not any(ch.isdigit() for ch in line[-12:]) and len(line) > 60:
                text = analyst.third_person(line, 260)
            else:
                continue
            p = doc.add_paragraph(style="List Bullet")
            r = p.add_run(names.get(c, c) + ": ")
            r.bold = True
            p.add_run(text)
            shown += 1


def at_a_glance(doc, year, parsed, detail, extras):
    """First-page key numbers readers look for."""
    it = parsed["items"]
    g = it.get("gdp", {})
    def v(k, c="be_next"):
        return it.get(k, {}).get(c)
    rows_ = []
    gdp = g.get("be_next")
    for k, lab in (("fiscal_deficit", "Fiscal deficit"), ("revenue_deficit", "Revenue deficit"), ("primary_deficit", "Primary deficit")):
        cur, prev = v(k), v(k, "re")
        if cur is None:
            continue
        pg = f"{cur / gdp * 100:.1f}%" if gdp else "n/a"
        pp = f"{prev / g['re'] * 100:.1f}%" if prev and g.get("re") else "n/a"
        rows_.append([lab, _n(cur), pg, _n(prev), pp])
    ex = (extras or {}).get("fiscal_pct") or {}
    tr = (detail.get("trends") or {}).get("rows") or {}
    if tr.get("gross_market_borrowings"):
        rows_.append(["Gross market borrowings", _n(tr["gross_market_borrowings"][-1]), "", _n(tr["gross_market_borrowings"][-2]), ""])
        rows_.append(["Net market borrowings", _n(tr["net_market_borrowings"][-1]), "", _n(tr["net_market_borrowings"][-2]), ""])
    for k, lab in (("capital_expenditure", "Capital expenditure"), ("interest_payments", "Interest payments"),
                   ("tax_revenue_net", "Net tax revenue"), ("total_expenditure", "Total expenditure")):
        cur, prev = v(k), v(k, "re")
        if cur is None:
            continue
        pg = f"{cur / gdp * 100:.1f}%" if gdp else "n/a"
        pp = f"{prev / g['re'] * 100:.1f}%" if prev and g.get("re") else "n/a"
        rows_.append([lab, _n(cur), pg, _n(prev), pp])
    if not rows_:
        return
    doc.add_heading("Budget at a glance", 1)
    table(doc, ["Rs crore", f"BE-{fy(year)}", "% of GDP", f"RE-{fy(year-1)}", "% of GDP"], rows_)
    notes = []
    if ex.get("debt_gdp_pct"):
        notes.append(f"Debt-to-GDP stated in the Speech: {ex['debt_gdp_pct']}%.")
    if gdp:
        notes.append(f"GDP used: Rs {inr(gdp)} crore (nominal, as in the Budget at a Glance).")
    note(doc, " ".join(notes))


def _bullets(doc, title, items, level=3):
    if not items:
        return
    from .report import add_point
    doc.add_heading(title, level)
    for it in items:
        add_point(doc, it["text"])


def reader_sections(doc, extras, sectors_):
    """Markets-tax, personal tax, cheaper/costlier, sector mentions."""
    if extras:
        if extras.get("personal_tax"):
            doc.add_heading("Personal taxes, duties and compliance", 2)
        _bullets(doc, "Personal income tax and compliance", extras.get("personal_tax"))
        if extras.get("cheaper") or extras.get("costlier"):
            doc.add_heading("What gets cheaper and what costs more (customs, excise, GST)", 2)
        _bullets(doc, "Relief and exemptions", extras.get("cheaper"))
        _bullets(doc, "Duty or rate increases", extras.get("costlier"))


def market_reaction(doc, year, market):
    reaction = {k: v for k, v in (market or {}).items() if "budget-day" in k.lower() or "change" in k.lower()}
    if not reaction:
        return
    doc.add_heading("Budget-day market reaction", 2)
    table(doc, ["Measure", "Change"], [[k.split(": ")[-1], v] for k, v in reaction.items()])
