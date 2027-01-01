"""Build the Word report: Calibri, blue theme."""
import io
import re

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

from . import analyst, brand, charts, design
from .datapoints import rich
from . import highlights_page as hp
from . import series as S
from . import norm as NC
from .metrics import SECTIONS, auto_summary, fy, label, rows

NAVY, MID = RGBColor(0x1F, 0x38, 0x88), RGBColor(0x24, 0x57, 0xC5)
TITLES = [
    ("executive_summary", "Executive Summary"), ("fiscal_math", "Fiscal math"),
    ("borrowing", "Borrowing and Bond Market"), ("receipts", "Receipts"),
    ("spending", "Spending"), ("income_tax", "Personal Income Tax Changes"),
    ("schemes", "Major Schemes and Announcements"), ("sector_impact", "Sector impact (Nifty)"),
    ("market_view", "Market View"),
    ("faq", "Frequently Asked Questions"), ("what_to_watch", "What to Watch Next"),
]
KPIS = {
    "fiscal_math": (["fiscal_deficit", "revenue_deficit", "primary_deficit"], ["Fiscal deficit", "Revenue deficit", "Primary deficit"]),
    "borrowing": (["borrowings_other_liabilities", "fiscal_deficit"], ["Borrowings and other liabilities", "Fiscal deficit"]),
    "receipts": (["tax_revenue_net", "non_tax_revenue", "revenue_receipts", "total_receipts"], ["Net tax revenue", "Non-tax revenue", "Revenue receipts", "Total receipts"]),
    "spending": (["total_expenditure", "revenue_expenditure", "capital_expenditure", "interest_payments"], ["Total expenditure", "Revenue expenditure", "Capital expenditure", "Interest payments"]),
}
TABLE_FOR = {"fiscal_math": "fiscal", "borrowing": "borrowing", "receipts": "receipts", "spending": "spending"}


def _font(style, size, bold=False, color=None, name=design.FONT):
    style.font.name = name
    style.element.rPr.rFonts.set(qn("w:eastAsia"), name)
    style.element.rPr.rFonts.set(qn("w:cs"), name)
    style.font.size = Pt(size)
    style.font.bold = bold
    if color is not None:
        style.font.color.rgb = color


def _shade(cell, hex_):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), hex_)
    tcPr.append(shd)


def _num(v):
    return NC.num(v)


def _pct(v):
    return "n/a" if v is None else f"{v*100:.1f}%"


def _fixed(t, widths):
    t.autofit = False
    lay = OxmlElement("w:tblLayout")
    lay.set(qn("w:type"), "fixed")
    t._tbl.tblPr.append(lay)
    for col, w in zip(t.columns, widths):
        col.width = Pt(w)
    for row in t.rows:
        for c, w in zip(row.cells, widths):
            c.width = Pt(w)


def add_table(doc, parsed, year, keys, gdp_rows=False, title=None):
    rs = rows(parsed, keys)
    if not rs:
        return
    if title:
        design.exhibit(doc, title)
    C, P = fy(year), fy(year - 1)
    hdr = ["Rs crore", f"Actual-{fy(year-2)}", f"BE-{P}", f"RE-{P}", f"BE-{C}", f"BE-{C} over BE-{P}", f"BE-{C} over RE-{P}"]
    t = doc.add_table(rows=1, cols=len(hdr))
    t.style, t.alignment = "Table Grid", WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(hdr):
        c = t.rows[0].cells[i]
        c.text = ""
        r = c.paragraphs[0].add_run(h); r.bold = True; r.font.size = Pt(10); r.font.color.rgb = RGBColor(255, 255, 255)
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        _shade(c, "1F3888")
    g = parsed["items"].get("gdp", {})  # always show % of GDP: year-to-year comparison is normalised
    for n, r_ in enumerate(rs):
        cells = t.add_row().cells
        vals = [r_["label"], _num(r_["actual"]), _num(r_["prev_be"]), _num(r_["prev_re"]),
                _num(r_["cur_be"]), _pct(r_["vs_be"]), _pct(r_["vs_re"])]
        for i, v in enumerate(vals):
            cells[i].text = ""
            run = cells[i].paragraphs[0].add_run(v); run.font.size = Pt(10)
            if g:
                run.bold, run.font.color.rgb = True, NAVY
                _shade(cells[i], "EDF2FB")
            if i:
                cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
        if g:
            gc = t.add_row().cells
            raw = parsed["items"][r_["key"]]
            gv = ["as % of GDP"] + [("" if raw.get(c) is None or not g.get(c) else f"{raw[c] / g[c] * 100:.2f}%") for c in ("actual", "be", "re", "be_next")] + ["", ""]
            cur_ = (raw["be_next"] / g["be_next"] * 100) if raw.get("be_next") and g.get("be_next") else None
            prv_ = (raw["re"] / g["re"] * 100) if raw.get("re") and g.get("re") else None
            pb_ = (raw["be"] / g["be"] * 100) if raw.get("be") and g.get("be") else None
            gv[5] = "" if cur_ is None or pb_ is None else NC.bp(cur_ - pb_)
            gv[6] = "" if cur_ is None or prv_ is None else NC.bp(cur_ - prv_)
            for i, v in enumerate(gv):
                gc[i].text = ""
                run = gc[i].paragraphs[0].add_run(v); run.font.size = Pt(10); run.italic = True; run.font.color.rgb = RGBColor(0x6B, 0x6B, 0x6B)
                gc[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _fixed(t, [120, 56, 56, 56, 56, 80, 80])
    design.source(doc, "Source: Union Budget, Budget at a Glance. Actual column is for reference." + (" Italic rows give each item as % of nominal GDP, with the change in basis points (bps) in the last two columns; Rs crore growth columns are for reference." if g else ""))


def add_text(doc, text):
    """Commentary as bullets: '- ' lines stay as written, prose splits into one bullet per sentence;
    'Q:' / 'A:' pairs become a bold question bullet with its answer beneath."""
    from .report_market import bullet, sentences
    for line in str(text).splitlines():
        line = line.strip()
        if not line:
            continue
        if line.startswith(("- ", "* ", "• ")):
            bullet(doc, line[2:].strip())
        elif re.match(r"^Q\s*[:.]", line):
            bullet(doc, re.sub(r"^Q\s*[:.]\s*", "", line)).runs[0].bold = True
        elif re.match(r"^A\s*[:.]", line):
            for s in sentences(re.sub(r"^A\s*[:.]\s*", "", line)):
                p = bullet(doc, s)
                p.paragraph_format.left_indent = design.BULLET + design.HANG * 2
        else:
            for s in sentences(line):
                bullet(doc, s)


def add_image(doc, png):
    from .nchart import Chart, insert
    if isinstance(png, Chart):
        insert(doc, png)
        return
    if png:
        doc.add_picture(io.BytesIO(png), width=Inches(6.2))
        doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER


HIST_KEYS = ["fiscal_deficit", "revenue_deficit", "primary_deficit", "tax_revenue_net", "total_expenditure", "capital_expenditure", "interest_payments"]
RATIOS = [("Capex share of expenditure", "capital_expenditure", "total_expenditure"),
          ("Interest share of revenue receipts", "interest_payments", "revenue_receipts"),
          ("Tax share of total receipts", "tax_revenue_net", "total_receipts"),
          ("Fiscal deficit share of expenditure", "fiscal_deficit", "total_expenditure")]


def add_history_table(doc, by_year, keys=HIST_KEYS, last=8, title=None):
    ser = {k: S.build(by_year, k) for k in keys}
    yrs = sorted({y for s_ in ser.values() for y in s_})[-last:]
    if len(yrs) < 3:
        return
    if title:
        design.exhibit(doc, title)
    kind = {y: next((v[1] for s_ in ser.values() for yy, v in s_.items() if yy == y), "A") for y in yrs}
    t = doc.add_table(rows=1, cols=len(yrs) + 1)
    t.style, t.alignment = "Table Grid", WD_TABLE_ALIGNMENT.CENTER
    gy = NC.gdp_years(yrs)
    gmap = dict(zip(yrs, gy)) if gy else {}
    for i, h in enumerate(["% of GDP" if gy else "Rs lakh crore"] + [fy(y) + ("" if kind[y] == "A" else " " + kind[y]) for y in yrs]):
        c = t.rows[0].cells[i]; c.text = ""
        r = c.paragraphs[0].add_run(h); r.bold = True; r.font.size = Pt(10); r.font.color.rgb = RGBColor(255, 255, 255)
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        _shade(c, "1F3888")
    for n, k in enumerate(keys):
        cells = t.add_row().cells
        cells[0].text = ""
        cells[0].paragraphs[0].add_run(label(k)).font.size = Pt(10)
        for i, y in enumerate(yrs, 1):
            v = ser[k].get(y)
            cells[i].text = ""
            txt = "" if v is None else (f"{v[0] / gmap[y] * 100:.2f}" if gy and gmap.get(y) else "" if gy else f"{v[0]/1e5:,.2f}")
            run = cells[i].paragraphs[0].add_run(txt); run.font.size = Pt(10)
            cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _fixed(t, [118] + [48.25] * len(yrs))
    design.source(doc, "Source: Union Budget documents. All items are % of nominal GDP, so years are comparable. No suffix = actual; RE = revised estimate; BE = budget estimate; blank = year not available.")


ORANGE = RGBColor(0xC5, 0x5A, 0x11)


def add_point(doc, text, maxlen=300):
    """Bullet in analyst style: third person; the money or rate change it announces in bold."""
    t = analyst.third_person(text, maxlen)
    if not t:
        return
    p = doc.add_paragraph(style="List Bullet")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    rich(p, analyst.mark_key(t))


_FISCAL = re.compile(r"Revised Estimates?|fiscal deficit|non-debt receipts|debt[- ]to[- ]GDP|market borrowing|net tax receipts|fiscal consolidation", re.I)


def add_highlights(doc, hl, seen=frozenset()):
    """Speech highlights not already covered elsewhere (fiscal statements and market proposals have their own sections)."""
    if not hl:
        return
    doc.add_heading("Other Announcements in the Speech", 1)
    done = set()
    for key, title in (("announcements", "Key announcements and schemes"),
                       ("direct_tax", "Direct tax proposals"), ("indirect_tax", "Indirect tax (customs, GST, excise) proposals")):
        items = []
        for i in hl.get(key) or []:
            sig = i["text"][:60]
            if i["para"] in seen or sig in done or _FISCAL.search(i["text"][:200]):
                continue
            done.add(sig)
            items.append(i)
        if not items:
            continue
        doc.add_heading(title, 2)
        for it in items:
            add_point(doc, it["text"])


def section_chart(key, parsed, year, by_year):
    if key == "fiscal_math":
        return [charts.compare_bars(parsed, year, SECTIONS["fiscal"], "Deficits")]
    if key == "borrowing":
        return [charts.long_series(by_year, ["fiscal_deficit", "borrowings_other_liabilities"], "Deficit and borrowing")]
    if key == "receipts":
        return [charts.mix_bar(parsed, year, ["tax_revenue_net", "non_tax_revenue", "capital_receipts", "disinvestment"], "Receipts mix")]
    if key == "spending":
        return [charts.compare_bars(parsed, year, ["revenue_expenditure", "capital_expenditure", "interest_payments"], "Spending")]
    return []


GDP_PAIRS = [("Fiscal deficit (% of GDP)", "fiscal_deficit", "gdp"), ("Revenue deficit (% of GDP)", "revenue_deficit", "gdp"),
             ("Primary deficit (% of GDP)", "primary_deficit", "gdp"), ("Net tax revenue (% of GDP)", "tax_revenue_net", "gdp"),
             ("Capital expenditure (% of GDP)", "capital_expenditure", "gdp"), ("Interest payments (% of GDP)", "interest_payments", "gdp")]


def _border_bottom(paragraph, color="2457C5", sz="8"):
    pPr = paragraph._p.get_or_add_pPr()
    pb = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    b.set(qn("w:val"), "single"); b.set(qn("w:sz"), sz); b.set(qn("w:space"), "1"); b.set(qn("w:color"), color)
    pb.append(b)
    pPr.append(pb)


def _style_headings(doc):
    st = doc.styles
    h1, h2, h3 = st["Heading 1"], st["Heading 2"], st["Heading 3"]
    _font(h1, 18, True, NAVY)
    _font(h2, 14, True, MID)
    _font(h3, 12, True, ORANGE)
    pPr = h1.element.get_or_add_pPr()
    pb = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    b.set(qn("w:val"), "single"); b.set(qn("w:sz"), "10"); b.set(qn("w:space"), "2"); b.set(qn("w:color"), "F4B183")
    pb.append(b)
    pPr.append(pb)


def _field(new_run, instr):
    """Word field built from separate runs, so its result keeps the surrounding size and colour."""
    for kind in ("begin", "instr", "separate", "result", "end"):
        r = new_run("1" if kind == "result" else "")
        if kind == "instr":
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = f" {instr} "
        elif kind != "result":
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), kind)
        else:
            continue
        r._r.append(el)


def _header_footer(doc, year):
    """Brand name and title in the header (not on the cover, which has its own masthead); page numbers on every page."""
    title = f"Union Budget FY{(year + 1) % 100:02d}"

    def line(p, edge):
        p.text, p.alignment = "", WD_ALIGN_PARAGRAPH.LEFT
        pPr = p._p.get_or_add_pPr()
        tabs = OxmlElement("w:tabs")
        for val, pos in (("clear", "4320"), ("clear", "4680"), ("clear", "8640"), ("clear", "9360"), ("right", "10080")):
            tb = OxmlElement("w:tab"); tb.set(qn("w:val"), val); tb.set(qn("w:pos"), pos); tabs.append(tb)
        pPr.append(tabs)
        design.rule(p, edge, 4, "9DB5E0", 4)

        def run(text=""):
            r = p.add_run(text)
            r.font.size, r.font.color.rgb = Pt(9), design.GREYTXT
            design.setfont(r, design.FONT)
            return r
        return run

    for sec in doc.sections:
        sec.different_first_page_header_footer = True
        run = line(sec.header.paragraphs[0], "bottom")
        brand.name(run())
        run(f"\t{title}")
        for foot in (sec.footer, sec.first_page_footer):
            run = line(foot.paragraphs[0], "top")
            run("India Macro & Fiscal Research\tPage ")
            _field(run, "PAGE")
            run(" of ")
            _field(run, "NUMPAGES")


def GDP_RATIOS(by_year):
    return GDP_PAIRS if any("gdp" in p["items"] for p in by_year.values()) else []


def _dash_blanks(doc):
    """A missing figure shows as - in tables."""
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for r in p.runs:
                        if r.text == "n/a":
                            r.text = "-"


def build(year: int, parsed: dict, commentary: dict, by_year: dict | None = None,
          market: dict | None = None, warnings: list | None = None, highlights: dict | None = None,
          detail: dict | None = None, bonds: dict | None = None, extras: dict | None = None,
          sectors_: list | None = None, details: dict | None = None, speech: str | None = None,
          market_rows: list | None = None, speeches: dict | None = None, live: dict | None = None) -> Document:
    from . import analysis as AN
    from . import quality
    by_year = quality.trusted(by_year or {year: parsed}, year)
    detail = detail or {}
    details = dict(details or {})
    details.setdefault(year, detail)
    doc = Document()
    for s in doc.sections:
        s.left_margin = s.right_margin = Inches(0.75)
        s.top_margin, s.bottom_margin = Inches(0.95), Inches(0.8)
        s.header_distance = s.footer_distance = Inches(0.45)
    _font(doc.styles["Normal"], design.BODY)
    for name, size in (("Title", 28), ("Heading 1", 18), ("Heading 2", 14)):
        _font(doc.styles[name], size, True, NAVY)
    _font(doc.styles["List Bullet"], design.BODY)
    _style_headings(doc)
    design.style_headings(doc)
    _header_footer(doc, year)
    design.cover(doc, year, parsed)
    keep = list(doc.tables)
    hp.add_page(doc, year, parsed, detail, extras, market, speeches or ({year: speech} if speech else {}), details.get(year - 1), live)
    lv = {k: v for k, v in (market or {}).items() if not k.startswith("Expected")}
    if lv:
        doc.add_heading("Market levels at the time of the Budget", 2)
        rd.table(doc, ["Measure", "Level"], [[k, f"{v:,}" if isinstance(v, (int, float)) else v] for k, v in lv.items()])
    secs = commentary.get("sections", {})
    if secs.get("executive_summary"):
        doc.add_heading("Executive Summary", 1)
        add_text(doc, secs["executive_summary"])
    # 1. fiscal math, then financing and bond market, revenue
    rm.fiscal(doc, year, parsed, by_year, detail, secs, extras)
    rg.section(doc, year, parsed, detail)
    rev = AN.revenue(year, detail, details, speech)
    res = rm.financing(doc, year, parsed, detail, rev, extras, secs, bonds, market, details.get(year - 1), live)
    label, score = res if res else ("Unscored", 0)
    rd.financing(doc, year, detail, details)
    rm.revenue(doc, year, parsed, detail, rev, secs, by_year)
    rx.cesses(doc, year, detail)
    rx.states(doc, year, detail)
    rx.maturity(doc, year, detail)
    rx.arrears(doc, year, detail)
    if not rev:
        doc.add_heading("Receipts", 1)
        add_table(doc, parsed, year, SECTIONS["receipts"], title="Receipts at a glance")
        add_image(doc, charts.long_series(by_year, ["tax_revenue_net", "non_tax_revenue", "revenue_receipts"], "Receipts as % of GDP"))
    # 2. markets and sectors
    rd.market_reaction(doc, year, market, live)
    rm.announcements(doc, year, market_rows or [], label, score, speech=bool(speech), live=live)
    rm.sector_table(doc, sectors_, live)
    # 3. spending
    gdp = parsed["items"].get("gdp") or None
    doc.add_heading("Expenditure", 1)
    rm.spending_intro(doc, year, parsed)
    add_table(doc, parsed, year, SECTIONS["spending"], gdp_rows=bool(gdp), title="Expenditure at a glance")
    rd.major_items(doc, year, detail, details)
    add_image(doc, charts.long_series(by_year, ["total_expenditure", "revenue_expenditure", "capital_expenditure", "interest_payments"], "Expenditure as % of GDP"))
    if secs.get("spending"):
        add_text(doc, secs["spending"])
    add_history_table(doc, by_year, title="Deficit and expenditure, eight-year history")
    rd.spending_mix(doc, year, detail, gdp)
    rd.ministries(doc, year, detail, gdp=gdp)
    rd.schemes(doc, year, detail)
    rd.subsidies(doc, year, detail)
    rx.revisions(doc, year, detail)
    # 4. other announcements and taxes
    seen = {i["para"] for k in ("capital_markets", "personal_tax", "cheaper", "costlier") for i in (extras or {}).get(k, [])}
    seen |= {r["para"] for r in (market_rows or []) if r.get("para")}
    add_highlights(doc, highlights, seen)
    rd.reader_sections(doc, extras, None)
    for key, title in TITLES:
        if key in ("income_tax", "schemes", "market_view", "faq", "what_to_watch") and secs.get(key):
            doc.add_heading(title, 1)
            add_text(doc, secs[key])
    srcs = (commentary or {}).get("sources") or []
    if srcs:
        doc.add_heading("Web Sources", 1)
        for x in srcs[:12]:
            add_point(doc, f"{x['title']} ({x['url']})", 400)
    gaps = []
    if not speech:
        gaps.append("the Budget Speech (personal income tax, duty changes, market proposals and sector read-through)")
    for k, nm in (("taxlines", "Receipt Budget"), ("redemptions", "Annexure 14"), ("ministries", "Expenditure Profile")):
        if k not in detail:
            gaps.append(nm)
    if gaps:
        doc.add_heading("Coverage", 1)
        rm.bullet(doc, "This edition does not use: " + "; ".join(gaps) + ". Related sections are omitted or limited.")
    d = doc.add_paragraph()
    d.paragraph_format.space_before = Pt(18)
    r = d.add_run("Disclaimer: This report is based on the Union Budget documents published at indiabudget.gov.in and is for "
                  "information only. It is not investment advice. Figures are in Rs crore unless stated. Company names are indicative "
                  "Nifty 200 examples drawn from rule-based sector mapping, not recommendations.")
    r.italic, r.font.size, r.font.color.rgb = True, Pt(9), design.GREYTXT
    design.rule(d, "top", 4, "9DB5E0", 6)
    design.restyle_tables(doc, skip=keep)
    design.polish(doc)
    design.contents(doc)
    design.document_settings(doc, f"Union Budget FY{(year + 1) % 100:02d}: macro and fiscal analysis")
    design.normalize(doc)
    _dash_blanks(doc)
    return doc


from . import report_extra as rx  # noqa: E402
from . import report_market as rm  # noqa: E402
from . import report_detail as rd  # noqa: E402  (late import: report_detail imports helpers above)
from . import report_gdp as rg  # noqa: E402


def apply_font(doc, name=design.FONT):
    """Force one font everywhere (styles, doc defaults, theme fallbacks, runs in body, tables, headers, footers). Sizes untouched."""
    def fix(rpr_parent):
        rpr = rpr_parent.get_or_add_rPr() if hasattr(rpr_parent, "get_or_add_rPr") else None
        if rpr is None:
            return
        rf = rpr.find(qn("w:rFonts"))
        if rf is None:
            rf = OxmlElement("w:rFonts"); rpr.insert(0, rf)
        for a in list(rf.attrib):
            if "Theme" in a:
                del rf.attrib[a]
        for a in ("ascii", "hAnsi", "eastAsia", "cs"):
            rf.set(qn(f"w:{a}"), name)
    for st in doc.styles.element.iter(qn("w:rPr")):
        rf = st.find(qn("w:rFonts"))
        if rf is None:
            rf = OxmlElement("w:rFonts"); st.insert(0, rf)
        for a in list(rf.attrib):
            if "Theme" in a:
                del rf.attrib[a]
        for a in ("ascii", "hAnsi", "eastAsia", "cs"):
            rf.set(qn(f"w:{a}"), name)
    parts = [doc.element.body] + [x for s in doc.sections for hf in (s.header, s.footer, s.first_page_header, s.first_page_footer) for x in [hf._element]]
    for root in parts:
        for r in root.iter(qn("w:r")):
            fix(type("R", (), {"get_or_add_rPr": lambda self, r=r: _rpr(r)})())


def _rpr(r):
    rpr = r.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr"); r.insert(0, rpr)
    return rpr


def to_bytes(doc) -> bytes:
    apply_font(doc)
    b = io.BytesIO(); doc.save(b); return b.getvalue()
