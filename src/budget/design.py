"""Research-note visual design: cover page, KPI tiles, callouts, section bars."""
import re as _re

from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor

from . import brand
from . import highlights_page as hp
from .metrics import fy, rows

NAVY, BLUE, PALE, ORANGE_HEX = "1F3888", "2457C5", "DDEBF7", "C55A11"
WHITE = RGBColor(255, 255, 255)
W = 7.0  # text width, inches


def shade(cell, hex_):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:shd")):
        tcPr.remove(old)
    s = OxmlElement("w:shd")
    s.set(qn("w:val"), "clear"); s.set(qn("w:color"), "auto"); s.set(qn("w:fill"), hex_)
    tcPr.append(s)


def cell_borders(cell, **edges):
    """edges: top/left/bottom/right = (size, hex) or None for no border."""
    tcPr = cell._tc.get_or_add_tcPr()
    b = OxmlElement("w:tcBorders")
    for e in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{e}")
        v = edges.get(e)
        if v:
            el.set(qn("w:val"), "single"); el.set(qn("w:sz"), str(v[0])); el.set(qn("w:color"), v[1])
        else:
            el.set(qn("w:val"), "nil")
        b.append(el)
    tcPr.append(b)


def _margins(cell, top=80, bottom=80, left=140, right=140):
    tcPr = cell._tc.get_or_add_tcPr()
    m = OxmlElement("w:tcMar")
    for k, v in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        el = OxmlElement(f"w:{k}")
        el.set(qn("w:w"), str(v)); el.set(qn("w:type"), "dxa")
        m.append(el)
    tcPr.append(m)


def _fixed(table, widths):
    pr = table._tbl.tblPr
    cap = OxmlElement("w:tblCaption"); cap.set(qn("w:val"), "design"); pr.append(cap)
    lay = OxmlElement("w:tblLayout"); lay.set(qn("w:type"), "fixed"); pr.append(lay)
    for i, w in enumerate(widths):
        table.columns[i].width = Inches(w)
        for c in table.columns[i].cells:
            c.width = Inches(w)


FONT = "Calibri"
BODY, TABLE = 11, 10  # point sizes
BULLET, HANG = Cm(1), Cm(0.6)  # bullets sit at 1 cm on the ruler, their text 0.6 cm further in
GREYTXT = RGBColor(0x59, 0x59, 0x59)
RNAVY, RBLUE, RORANGE = RGBColor(0x1F, 0x38, 0x88), RGBColor(0x24, 0x57, 0xC5), RGBColor(0xC5, 0x5A, 0x11)


def setfont(run, name):
    run.font.name = name
    rPr = run._r.get_or_add_rPr()
    rf = rPr.find(qn("w:rFonts"))
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(a), name)


def _para(cell, text, size, bold=False, color=None, italic=False, first=False, align=None, after=0, before=0, font=FONT):
    p = cell.paragraphs[0] if first else cell.add_paragraph()
    p.paragraph_format.space_after, p.paragraph_format.space_before = Pt(after), Pt(before)
    p.paragraph_format.line_spacing = 1.0
    if align is not None:
        p.alignment = align
    r = p.add_run(text)
    r.bold, r.italic, r.font.size = bold, italic, Pt(size)
    setfont(r, font)
    if color is not None:
        r.font.color.rgb = color
    return r


def _tile_vals(parsed):
    out = []
    for key, name in (("fiscal_deficit", "Fiscal Deficit"), ("capital_expenditure", "Capital Expenditure"),
                      ("tax_revenue_net", "Net Tax Revenue"), ("total_expenditure", "Total Expenditure")):
        x = next(iter(rows(parsed, [key])), None)
        if x and x["cur_be"] is not None:
            g = x["vs_re"]
            sub = "" if g is None else f"{'▲' if g >= 0 else '▼'} {abs(g) * 100:.1f}% vs prev RE"
            out.append((name, f"Rs {x['cur_be'] / 1e5:,.2f} lakh cr", sub))
    return out


def rule(p, edge="bottom", sz=8, color=ORANGE_HEX, space=4):
    pPr = p._p.get_or_add_pPr()
    pb = OxmlElement("w:pBdr")
    el = OxmlElement(f"w:{edge}")
    el.set(qn("w:val"), "single"); el.set(qn("w:sz"), str(sz)); el.set(qn("w:space"), str(space)); el.set(qn("w:color"), color)
    pb.append(el); pPr.append(pb)


def kpi_strip(doc, tiles):
    """Navy label row, then value row and change row on a pale fill."""
    tiles = tiles[:4]
    if not tiles:
        return None
    n = len(tiles)
    t = doc.add_table(rows=3, cols=n)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    _fixed(t, [W / n] * n)
    for i, (lab, val, sub) in enumerate(tiles):
        h, v, c = t.rows[0].cells[i], t.rows[1].cells[i], t.rows[2].cells[i]
        shade(h, NAVY); _margins(h, 50, 50, 100, 60)
        cell_borders(h)
        _para(h, lab, 10.5, True, WHITE, first=True)
        for cc in (v, c):
            shade(cc, "EDF2FB"); _margins(cc, 50, 50, 100, 60); cell_borders(cc, bottom=(4, "D9E2F3") if cc is v else None)
        _para(v, val, 15, True, RNAVY, first=True)
        _para(c, sub, 9.5, False, GREYTXT, first=True)
    gap = doc.add_paragraph(); gap.paragraph_format.space_after = Pt(4)
    return t


def callout(doc, title, text):
    t = doc.add_table(rows=1, cols=1)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    _fixed(t, [W])
    c = t.rows[0].cells[0]
    shade(c, "FDF0E6"); _margins(c, 110, 110, 200, 160)
    cell_borders(c, left=(36, ORANGE_HEX))
    _para(c, title.upper(), 9.5, True, RORANGE, first=True)
    _para(c, text, 10.5, False, RGBColor(0x26, 0x26, 0x26), before=2, font=FONT)
    gap = doc.add_paragraph(); gap.paragraph_format.space_after = Pt(4)
    return t


def cover(doc, year, parsed):
    lab = f"FY{(year + 1) % 100:02d}"
    t = doc.add_table(rows=1, cols=2)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    _fixed(t, [W - 2, 2])
    left, right = t.rows[0].cells
    for c in (left, right):
        c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        _margins(c, 0, 80, 0, 0)
    brand.name(_para(left, brand.NAME, 16, True, RNAVY, first=True))
    right.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    right.paragraphs[0].paragraph_format.space_after = Pt(0)
    brand.logo(right.paragraphs[0])
    p = doc.add_paragraph()
    p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(0), Pt(6)
    rule(p, "top", 36, NAVY, 6)
    r = p.add_run("INDIA  |  MACRO & FISCAL RESEARCH"); r.bold, r.font.size, r.font.color.rgb = True, Pt(10.5), RORANGE
    setfont(r, FONT)
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(f"Union Budget {lab}"); r.bold, r.font.size, r.font.color.rgb = True, Pt(32), RNAVY
    setfont(r, FONT)
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run("Fiscal arithmetic, borrowing programme, tax changes and what they mean for markets")
    r.italic, r.font.size, r.font.color.rgb = True, Pt(13), RBLUE
    setfont(r, FONT)
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(10)
    r = p.add_run("Budget Analysis  ·  Source: Union Budget documents, indiabudget.gov.in")
    r.font.size, r.font.color.rgb = Pt(9.5), GREYTXT
    setfont(r, FONT)
    rule(p, "bottom", 8, ORANGE_HEX, 6)
    _para_h(doc, "Budget at a Glance")
    p = doc.paragraphs[-1]
    p.paragraph_format.tab_stops.add_tab_stop(Inches(W), WD_TAB_ALIGNMENT.RIGHT)
    r = p.add_run("\tAll figures in Rs Cr (Rs crore) unless stated")
    r.font.size, r.font.color.rgb = Pt(10), GREYTXT
    setfont(r, FONT)
    kpi_strip(doc, _tile_vals(parsed))
    t = doc.add_table(rows=2, cols=2)  # filled by contents() once every section exists
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    _fixed(t, [W / 2] * 2)
    head = t.rows[0].cells[0].merge(t.rows[0].cells[1])
    _para(head, "INSIDE THIS REPORT", 10, True, RORANGE, first=True)
    for c in (head, *t.rows[1].cells):
        shade(c, "FDF0E6")
        _margins(c, 100 if c is head else 20, 20 if c is head else 110, 200, 100)
    cell_borders(head, left=(36, ORANGE_HEX))
    cell_borders(t.rows[1].cells[0], left=(36, ORANGE_HEX))
    doc._contents = t
    gap = doc.add_paragraph(); gap.paragraph_format.space_after = Pt(0)


def contents(doc):
    """Fill the cover's contents box with a link to every section that is really in the report."""
    t = getattr(doc, "_contents", None)
    heads = [p for p in doc.paragraphs if p.style.name == "Heading 1"]
    if t is None or not heads:
        return
    half = (len(heads) + 1) // 2
    for i, h in enumerate(heads):
        name = f"_Section{i + 1}"
        start, end = OxmlElement("w:bookmarkStart"), OxmlElement("w:bookmarkEnd")
        for el in (start, end):
            el.set(qn("w:id"), str(9000 + i))
        start.set(qn("w:name"), name)
        h.runs[0]._r.addprevious(start)
        h.runs[-1]._r.addnext(end)
        cell = t.rows[1].cells[0 if i < half else 1]
        q = cell.paragraphs[0] if i in (0, half) else cell.add_paragraph()
        q.paragraph_format.left_indent, q.paragraph_format.first_line_indent = Pt(10), Pt(-10)
        q.paragraph_format.space_after, q.paragraph_format.line_spacing = Pt(2), 1.0
        r = q.add_run("▪  "); r.font.size, r.font.color.rgb = Pt(9), RORANGE
        r = q.add_run(h.text); r.font.size, r.font.color.rgb = Pt(10.5), RBLUE
        setfont(r, FONT)
        link = OxmlElement("w:hyperlink")
        link.set(qn("w:anchor"), name); link.set(qn("w:history"), "1")
        r._r.addprevious(link)
        link.append(r._r)


def document_settings(doc, title):
    """File properties, and current Word layout instead of the template's compatibility mode."""
    cp = doc.core_properties
    cp.title, cp.author, cp.subject, cp.comments = title, "Budget Analysis", "Union Budget of India", ""
    brand.set_company(doc)
    st = doc.settings.element
    zoom = st.find(qn("w:zoom"))
    if zoom is not None and zoom.get(qn("w:percent")) is None:
        zoom.set(qn("w:percent"), "100")  # required by the schema, missing in the template
    compat = st.find(qn("w:compat"))
    if compat is None:
        return
    for old in compat.findall(qn("w:compatSetting")):
        if old.get(qn("w:name")) == "compatibilityMode":
            compat.remove(old)
    el = OxmlElement("w:compatSetting")
    for k, v in (("name", "compatibilityMode"), ("uri", "http://schemas.microsoft.com/office/word"), ("val", "15")):
        el.set(qn(f"w:{k}"), v)
    compat.append(el)


def _para_h(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(8), Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text); r.bold = True; r.font.size = Pt(12); r.font.color.rgb = RNAVY
    setfont(r, FONT)


def section_kpis(doc, parsed, keys, names):
    tiles = []
    for k, n in zip(keys, names):
        x = next(iter(rows(parsed, [k])), None)
        if x and x["cur_be"] is not None:
            g = x["vs_re"]
            sub = "" if g is None else f"{'▲' if g >= 0 else '▼'} {abs(g) * 100:.1f}% vs prev RE"
            tiles.append((n, f"Rs {x['cur_be'] / 1e5:,.2f} lakh cr", sub))
    kpi_strip(doc, tiles)


def _stylefont(style, name, size, bold, color, italic=False):
    style.font.name = name
    rPr = style.element.get_or_add_rPr()
    rf = rPr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts"); rPr.append(rf)
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(a), name)
    for a in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
        if rf.get(qn(a)) is not None:
            del rf.attrib[qn(a)]
    style.font.size, style.font.bold, style.font.italic = Pt(size), bold, italic
    style.font.color.rgb = color


def style_headings(doc):
    """H1 = navy with a thin orange rule. H2 = bold blue. H3 = bold charcoal."""
    st = doc.styles
    h1 = st["Heading 1"]
    _stylefont(h1, FONT, 18, True, RNAVY)
    pPr = h1.element.get_or_add_pPr()
    for old in pPr.findall(qn("w:pBdr")) + pPr.findall(qn("w:shd")):
        pPr.remove(old)
    pb = OxmlElement("w:pBdr")
    el = OxmlElement("w:bottom"); el.set(qn("w:val"), "single"); el.set(qn("w:sz"), "8"); el.set(qn("w:space"), "3"); el.set(qn("w:color"), ORANGE_HEX)
    pb.append(el); pPr.append(pb)
    h1.paragraph_format.left_indent = Inches(0)
    h1.paragraph_format.space_before, h1.paragraph_format.space_after = Pt(30), Pt(10)
    h1.paragraph_format.keep_with_next = True
    h2 = st["Heading 2"]
    _stylefont(h2, FONT, 13, True, RBLUE)
    p2 = h2.element.get_or_add_pPr()
    for old in p2.findall(qn("w:pBdr")):
        p2.remove(old)
    h2.paragraph_format.space_before, h2.paragraph_format.space_after = Pt(20), Pt(6)
    h2.paragraph_format.keep_with_next = True
    h3 = st["Heading 3"]
    _stylefont(h3, FONT, 11.5, True, RGBColor(0x26, 0x26, 0x26))
    h3.paragraph_format.space_before, h3.paragraph_format.space_after = Pt(14), Pt(4)
    h3.paragraph_format.keep_with_next = True


def caption(doc, title):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(14), Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.bold, r.font.size, r.font.color.rgb = True, Pt(10.5), RNAVY
    setfont(r, FONT)
    return p


def exhibit(doc, title):
    """'Exhibit n: title' caption above a table or chart."""
    n = getattr(doc, "_exh", 0) + 1
    doc._exh = n
    caption(doc, f"Exhibit {n}: {title}")
    return n


def source(doc, text="Source: Union Budget documents."):
    """Small italic grey source / notes line under an exhibit."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(3), Pt(14)
    r = p.add_run(text)
    r.italic, r.font.size, r.font.color.rgb = True, Pt(9), GREYTXT
    setfont(r, FONT)
    return p


def restyle_tables(doc, skip=()):
    """Plain navy header, hairline row separators, no banding, tight padding."""
    skip_ids = {id(t._tbl) for t in skip}
    for t in doc.tables:
        if id(t._tbl) in skip_ids or t._tbl.tblPr.find(qn("w:tblCaption")) is not None:
            continue
        pr = t._tbl.tblPr
        for old in pr.findall(qn("w:tblBorders")):
            pr.remove(old)
        b = OxmlElement("w:tblBorders")
        for e, sz, col in (("top", "0", "FFFFFF"), ("bottom", "8", NAVY), ("insideH", "4", "D9E2F3"),
                           ("left", "0", "FFFFFF"), ("right", "0", "FFFFFF"), ("insideV", "0", "FFFFFF")):
            el = OxmlElement(f"w:{e}")
            el.set(qn("w:val"), "single" if sz != "0" else "nil"); el.set(qn("w:sz"), sz); el.set(qn("w:space"), "0"); el.set(qn("w:color"), col)
            b.append(el)
        pr.append(b)
        side = 40 if len(t.columns) >= 10 else 70  # year-by-year tables need the room
        for row in t.rows:
            for c in row.cells:
                tcPr = c._tc.get_or_add_tcPr()
                if tcPr.find(qn("w:tcMar")) is None:
                    m = OxmlElement("w:tcMar")
                    for k, v in (("top", 45), ("left", side), ("bottom", 45), ("right", side)):
                        el = OxmlElement(f"w:{k}"); el.set(qn("w:w"), str(v)); el.set(qn("w:type"), "dxa"); m.append(el)
                    tcPr.append(m)
        for c in t.rows[0].cells:
            shade(c, NAVY)
            cell_borders(c, left=(4, NAVY), right=(4, NAVY))
        for row in t.rows[1:]:
            for c in row.cells:
                tcPr = c._tc.get_or_add_tcPr()
                sh = tcPr.find(qn("w:shd"))
                if sh is not None and sh.get(qn("w:fill")) in ("DDEBF7", "EAF2FA"):
                    tcPr.remove(sh)


def frame_pictures(doc):
    for p in doc.paragraphs:
        if p._p.xpath(".//pic:pic"):
            pPr = p._p.get_or_add_pPr()
            pb = OxmlElement("w:pBdr")
            for e in ("top", "left", "bottom", "right"):
                el = OxmlElement(f"w:{e}"); el.set(qn("w:val"), "single"); el.set(qn("w:sz"), "4")
                el.set(qn("w:space"), "4"); el.set(qn("w:color"), "BDD7EE"); pb.append(el)
            pPr.append(pb)
            p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(6), Pt(10)


_ORDER = {
    "pPr": "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs "
           "suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd "
           "snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment "
           "textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange".split(),
    "tcPr": "cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark".split(),
    "tblPr": "tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing tblInd "
             "tblBorders shd tblLayout tblCellMar tblLook tblCaption tblDescription".split(),
    "pBdr": "top left bottom right between bar".split(),
    "tblBorders": "top left start bottom right end insideH insideV".split(),
    "tcBorders": "top left start bottom right end insideH insideV tl2br tr2bl".split(),
    "tcMar": "top left start bottom right end".split(),
    "rPr": "rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish "
           "webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang "
           "eastAsianLayout specVanish oMath".split(),
}


def normalize(doc):
    """Word ignores (or repairs) properties that are out of schema order, which dropped the
    shading and colours. Re-sort every property block and drop duplicate elements."""
    roots = [doc.element, doc.styles.element]
    for sec in doc.sections:
        roots += [sec.header._element, sec.footer._element, sec.first_page_header._element, sec.first_page_footer._element]
    for root in roots:
        for tag, order in _ORDER.items():
            rank = {n: i for i, n in enumerate(order)}
            for el in root.iter(qn(f"w:{tag}")):
                kids = list(el)
                seen, keep = set(), []
                for k in reversed(kids):  # last one wins for duplicates
                    name = k.tag.split("}")[1]
                    if name in seen and name not in ("rPr", "sectPr"):
                        continue
                    seen.add(name)
                    keep.append(k)
                keep.reverse()
                keep.sort(key=lambda k: rank.get(k.tag.split("}")[1], 999))
                for k in kids:
                    el.remove(k)
                for k in keep:
                    el.append(k)


TEXT_W = 504.0  # page width less margins, in points (8.5in - 2 x 0.75in)


def _keep_hyphens(t_el):
    """'BE-FY27' must not break at its hyphen: swap in Word's no-break hyphen."""
    parts = _re.split(r"(?<=\b[BR]E)-(?=FY)", t_el.text or "")
    at = t_el
    t_el.text = parts[0]
    for x in parts[1:]:
        nb, nxt = OxmlElement("w:noBreakHyphen"), OxmlElement("w:t")
        nxt.text = x
        at.addnext(nb); nb.addnext(nxt)
        at = nxt
    for el in t_el.getparent().findall(qn("w:t")):
        el.set(qn("xml:space"), "preserve")


_PERIOD = _re.compile(r"^(?:(Actual|BE|RE)-)?FY(\d\d)(?: (RE|BE))?$")


def latest_first(t):
    """Put the year columns of a table newest first. Any run of neighbouring columns headed 'BE-FY27', 'FY24' or
    'FY26 RE' counts, so every table follows the rule without its builder having to."""
    heads = [_PERIOD.match(c.text.replace("\n", " ").strip()) for c in t.rows[0].cells]
    i = 0
    while i < len(heads):
        j = i
        while j < len(heads) and heads[j]:
            j += 1
        if j - i > 1:
            rank = lambda k: (int(heads[k][2]) + (0 if int(heads[k][2]) < 90 else -100), {"BE": 0, "RE": 1, "Actual": 2, None: 3}[heads[k][1] or heads[k][3]])
            order = sorted(range(i, j), key=rank, reverse=True)
            if order != list(range(i, j)):
                for row in t.rows:
                    tcs = list(row._tr.tc_lst)
                    after = tcs[i - 1] if i else None
                    for k in order:
                        if after is None:
                            tcs[i].addprevious(tcs[k])
                        else:
                            after.addnext(tcs[k])
                        after = tcs[k]
        i = max(j, i + 1)


def _justify_cells(t):
    """Sentences in table cells are justified too; short entries and narrow columns keep their edge."""
    for row in t.rows[1:]:
        for c in row.cells:
            for p in c.paragraphs:
                if len(p.text) > 70 and _re.search(r"[.:](\s|$)", p.text) and (c.width or 0) >= Pt(105) and p.alignment != WD_ALIGN_PARAGRAPH.RIGHT:
                    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY


def _header_row(t):
    """Column heads line up with the figures below them and sit on the bottom edge."""
    if len(t.rows) < 2:
        return
    for i, (h, below) in enumerate(zip(t.rows[0].cells, t.rows[1].cells)):
        for t_el in list(h._tc.iter(qn("w:t"))):
            _keep_hyphens(t_el)
        h.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.BOTTOM
        h.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT if i == 0 else below.paragraphs[0].alignment


def _keep_rows(t):
    """Short tables stay on one page; longer ones never leave a stray row or two behind. The source line follows the last row."""
    n = len(t.rows)
    short = n <= 11 and sum(len(c.text) for r in t.rows for c in r.cells) < 1000
    nxt = t._tbl.getnext()
    follows = nxt is not None and nxt.tag == qn("w:p") and "".join(x.text or "" for x in nxt.iter(qn("w:t"))).startswith("Source")
    rows_ = list(t.rows)
    pair = [i + 1 < n and rows_[i + 1].cells[0].text.strip().lower().startswith("as % of gdp") for i in range(n)]
    for i, row in enumerate(rows_):
        if (i < n - 1 and (short or pair[i] or i < 3 or i >= n - 3)) or (i == n - 1 and follows):
            for c in row.cells:
                for p in c.paragraphs:
                    p.paragraph_format.keep_with_next = True


def polish(doc):
    """Professional-report finish: single spacing, justified body text, one table size, tables fitted to the page width,
    breathing room around tables."""
    for name in ("Normal", "List Bullet", "Heading 1", "Heading 2", "Heading 3"):
        try:
            doc.styles[name].paragraph_format.line_spacing = 1.0
        except KeyError:
            pass
    doc.styles["Normal"].paragraph_format.space_after = Pt(6)
    lb = doc.styles["List Bullet"]
    lb.paragraph_format.space_after = Pt(4)
    lb.paragraph_format.left_indent, lb.paragraph_format.first_line_indent = BULLET + HANG, -HANG
    for el in lb.element.xpath("./w:pPr/w:contextualSpacing"):  # it cancels the gap between bullets
        el.getparent().remove(el)
    for p in doc.paragraphs:
        p.paragraph_format.line_spacing = 1.0
        if p.style.name in ("Normal", "List Bullet") and p.text.strip() and p.alignment is None and not p.paragraph_format.keep_with_next and not p._p.xpath(".//w:drawing"):
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    TOTAL = _re.compile(r"^\s*(?:\d+\.\s*)?(total|grand total)\b", _re.I)
    for t in doc.tables:
        if t._tbl.tblPr.find(qn("w:tblCaption")) is not None:  # cover tiles, contents box and callouts set their own type
            continue
        latest_first(t)
        _header_row(t)
        _justify_cells(t)
        _keep_rows(t)
        for ri, row in enumerate(t.rows):
            trPr = row._tr.get_or_add_trPr()
            if trPr.find(qn("w:cantSplit")) is None:
                trPr.append(OxmlElement("w:cantSplit"))
            if ri == 0 and trPr.find(qn("w:tblHeader")) is None and len(t.rows) > 3:
                trPr.append(OxmlElement("w:tblHeader"))
            first = (row.cells[0].text or "").strip() if row.cells else ""
            is_total = bool(ri and first and TOTAL.match(first))
            is_gdp = bool(ri and first.lower().startswith("as % of gdp"))
            if is_total:
                for c in row.cells:
                    shade(c, "EDF2FB")
                    for p in c.paragraphs:
                        for r in p.runs:
                            r.bold = True
                            if r.font.color is None or r.font.color.rgb is None:
                                r.font.color.rgb = RNAVY
            for c in row.cells:
                for p in c.paragraphs:
                    p.paragraph_format.line_spacing = 1.0
                    p.paragraph_format.space_before = p.paragraph_format.space_after = Pt(0)
                    for r in p.runs:
                        setfont(r, FONT)
                        r.font.size = Pt(TABLE)
                        if is_gdp:
                            r.italic = True
                            r.bold = False
                            r.font.color.rgb = RGBColor(0x6B, 0x6B, 0x6B)
            if is_gdp:
                p = row.cells[0].paragraphs[0]
                p.runs[0].text = p.runs[0].text.strip()
                p.alignment, p.paragraph_format.left_indent = WD_ALIGN_PARAGRAPH.LEFT, Pt(8)
        tbl = t._tbl
        pr = tbl.tblPr
        fixed = pr.find(qn("w:tblLayout")) is not None and pr.find(qn("w:tblLayout")).get(qn("w:type")) == "fixed"
        for old in pr.findall(qn("w:tblW")):
            pr.remove(old)
        w = OxmlElement("w:tblW")
        if fixed:
            grid = tbl.tblGrid.findall(qn("w:gridCol"))
            tot = sum(int(g.get(qn("w:w"))) for g in grid) or 1
            k = TEXT_W * 20 / tot
            for g in grid:
                g.set(qn("w:w"), str(int(int(g.get(qn("w:w"))) * k)))
            for tc in tbl.iter(qn("w:tc")):
                tcw = tc.find(qn("w:tcPr") + "/" + qn("w:tcW")) if tc.find(qn("w:tcPr")) is not None else None
                if tcw is not None and tcw.get(qn("w:w")):
                    tcw.set(qn("w:w"), str(int(int(tcw.get(qn("w:w"))) * k)))
            w.set(qn("w:w"), str(int(TEXT_W * 20))); w.set(qn("w:type"), "dxa")
        else:
            w.set(qn("w:w"), "5000"); w.set(qn("w:type"), "pct")
        pr.append(w)
    # gaps: a paragraph after every table, and breathing room before the text that follows
    body = doc.element.body
    for el in list(body.iterchildren(qn("w:tbl"))):
        nxt = el.getnext()
        if nxt is None or nxt.tag == qn("w:tbl") or nxt.tag == qn("w:sectPr"):
            sp = OxmlElement("w:p")
            el.addnext(sp)
            from docx.text.paragraph import Paragraph
            pp = Paragraph(sp, doc._body)
            pp.paragraph_format.space_after = Pt(4)
        elif nxt.tag == qn("w:p"):
            from docx.text.paragraph import Paragraph
            pp = Paragraph(nxt, doc._body)
            if pp.paragraph_format.space_before is None or pp.paragraph_format.space_before < Pt(6):
                pp.paragraph_format.space_before = Pt(6)
