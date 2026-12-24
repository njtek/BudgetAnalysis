"""PowerPoint building blocks: theme, slide layouts, native charts, tables and text, in the Word report's blue scheme.

Fonts, colours, the brand name and page numbers live in the theme, master and layouts, so a reader can rebrand
the whole deck in one place (View > Slide Master)."""
import io
import math
import re
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_MARKER_STYLE, XL_TICK_LABEL_POSITION, XL_TICK_MARK
from pptx.enum.dml import MSO_THEME_COLOR as T
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from .brand import NAME

FONT = "Calibri"
ICONS = Path(__file__).resolve().parent / "assets" / "icons"  # Lucide, ISC licence
THEME = {"dk1": "262626", "lt1": "FFFFFF", "dk2": "1F3888", "lt2": "EDF2FB", "accent1": "1F3888", "accent2": "2457C5",
         "accent3": "9DC3E6", "accent4": "C55A11", "accent5": "F4B183", "accent6": "7F9FBF", "hlink": "2457C5", "folHlink": "7F9FBF"}
NAVY, BLUE, LIGHT, ORANGE, PEACH, STEEL = T.ACCENT_1, T.ACCENT_2, T.ACCENT_3, T.ACCENT_4, T.ACCENT_5, T.ACCENT_6
WHITE, PALE, INK = T.BACKGROUND_1, T.BACKGROUND_2, T.TEXT_1
GREY = RGBColor(0x59, 0x59, 0x59)
W, H, M = 13.333, 7.5, 0.5              # slide size and side margin, inches
TOP, BOTTOM, CW = 1.42, 6.68, W - 2 * M  # content area
TAG, SOURCE = 13, 14                    # placeholder numbers on the layouts


# ------------------------------------------------------------------ theme, master, layouts
def _xfrm(x, y, w, h):
    e = [int(Inches(v)) for v in (x, y, w, h)]
    return f'<a:xfrm><a:off x="{e[0]}" y="{e[1]}"/><a:ext cx="{e[2]}" cy="{e[3]}"/></a:xfrm>'


def _ph(n, name, ph, box, size, color, prompt, bold=False, italic=False, anchor="t", algn="l", bullet=False, caps=0):
    """One placeholder for a layout or the master, with its own position and text style."""
    ppr = (f'<a:lvl1pPr marL="228600" indent="-228600" algn="{algn}"><a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="900"/></a:spcAft>'
           '<a:buClr><a:schemeClr val="accent2"/></a:buClr><a:buFont typeface="Arial"/><a:buChar char="&#8226;"/>' if bullet else
           f'<a:lvl1pPr marL="0" indent="0" algn="{algn}"><a:spcBef><a:spcPts val="0"/></a:spcBef><a:buNone/>')
    font = "+mj-lt" if ph.startswith('type="title"') or ph.startswith('type="ctrTitle"') else "+mn-lt"
    return (f'<p:sp {nsdecls("p", "a")}><p:nvSpPr><p:cNvPr id="{n}" name="{name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph {ph}/></p:nvPr></p:nvSpPr>'
            f'<p:spPr>{_xfrm(*box)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
            f'<p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" anchor="{anchor}"><a:normAutofit/></a:bodyPr><a:lstStyle>{ppr}'
            f'<a:defRPr sz="{int(size * 100)}" b="{int(bold)}" i="{int(italic)}" spc="{caps}"><a:solidFill><a:schemeClr val="{color}"/></a:solidFill>'
            f'<a:latin typeface="{font}"/></a:defRPr></a:lvl1pPr></a:lstStyle><a:p><a:r><a:rPr lang="en-GB"/><a:t>{prompt}</a:t></a:r></a:p></p:txBody></p:sp>')


def _footers(color="595959", brand=((M, 7.1, 4, 0.22), 10, False), rest=True):
    """PowerPoint's own footer fields, so Insert > Header & Footer edits them on every slide at once:
    Footer = brand name, Date (fixed text) = name of the Budget, Slide number."""
    (box_, size, bold), grey = brand, f'<a:srgbClr val="{color}"/>'
    out = [_ph(32, "Footer", 'type="ftr" sz="quarter" idx="11"', box_, size, "tx1", NAME, bold=bold, anchor="ctr")]
    if rest:
        out += [_ph(31, "Date", 'type="dt" sz="half" idx="10"', (4.67, 7.1, 4, 0.22), 10, "tx1", "Budget", anchor="ctr", algn="ctr"),
                _ph(33, "Slide number", 'type="sldNum" sz="quarter" idx="12"', (W - M - 2, 7.1, 2, 0.22), 10, "tx1", "1", anchor="ctr", algn="r").replace(
                    '<a:r><a:rPr lang="en-GB"/><a:t>1</a:t></a:r>', _NUM)]
    return [x.replace('<a:schemeClr val="tx1"/>', grey) for x in out]


_NUM = '<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="en-GB"/><a:t>1</a:t></a:fld>'


def add_slide(prs, layout):
    """New slide with the layout's footer fields switched on (python-pptx leaves them out)."""
    lay = prs.layouts[layout]
    s = prs.slides.add_slide(lay)
    for ph in lay._element.cSld.spTree.iter(qn("p:ph")):
        kind = ph.get("type")
        if kind not in ("ftr", "dt", "sldNum"):
            continue
        text = {"ftr": NAME, "dt": prs.budget}.get(kind)
        body = f'<a:r><a:rPr lang="en-GB"/><a:t>{text}</a:t></a:r>' if text else _NUM
        attrs = " ".join(f'{k}="{v}"' for k, v in ph.attrib.items())
        s.shapes._spTree.append(parse_xml(
            f'<p:sp {nsdecls("p", "a")}><p:nvSpPr><p:cNvPr id="{s.shapes._next_shape_id}" name="{ph.getparent().getparent().find(qn("p:cNvPr")).get("name")}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
            f'<p:nvPr><p:ph {attrs}/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p>{body}</a:p></p:txBody></p:sp>'))
    return s


def _bar(n, x, h):
    """One column of the quiet bar-chart motif on the cover."""
    return (f'<p:sp {nsdecls("p", "a")}><p:nvSpPr><p:cNvPr id="{n}" name="Motif {n}" descr=""/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr>'
            f'<p:spPr>{_xfrm(x, H - h, 0.45, h)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="accent2"><a:alpha val="70000"/></a:schemeClr></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-GB"/></a:p></p:txBody></p:sp>')


def _fill_tree(part, shapes, name=None):
    tree = part.shapes._spTree
    for el in list(tree)[2:]:
        tree.remove(el)
    for x in shapes:
        tree.append(parse_xml(x))
    if name:
        part._element.cSld.set("name", name)


def _theme(prs):
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    part = prs.slide_master.part.part_related_by(RT.THEME)
    root = parse_xml(part.blob)
    root.set("name", "Budget report")
    scheme = root.find(".//" + qn("a:clrScheme"))
    scheme.set("name", "Budget report")
    for k, v in THEME.items():
        el = scheme.find(qn(f"a:{k}"))
        for c in list(el):
            el.remove(c)
        el.append(parse_xml(f'<a:srgbClr {nsdecls("a")} val="{v}"/>'))
    for f in ("majorFont", "minorFont"):
        root.find(f".//{qn('a:' + f)}/{qn('a:latin')}").set("typeface", FONT)
    from lxml import etree
    part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def new_deck(budget: str) -> Presentation:
    """Empty 16:9 deck with three layouts: Cover, Title only, Closing."""
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(W), Inches(H)
    _theme(prs)
    title = _ph(2, "Title", 'type="title"', (M, 0.6, CW, 0.74), 22, "tx2", "Key message", bold=True)
    tag = _ph(3, "Section", f'type="body" sz="quarter" idx="{TAG}"', (M, 0.32, CW, 0.24), 10.5, "accent4", "SECTION", bold=True, caps=60)
    src = _ph(4, "Source", f'type="body" sz="quarter" idx="{SOURCE}"', (M, 6.76, CW, 0.22), 9, "accent6", "Source", italic=True, anchor="b").replace('<a:schemeClr val="accent6"/>', '<a:srgbClr val="595959"/>')
    _fill_tree(prs.slide_master, [
        title, _ph(3, "Text", 'type="body" idx="1"', (M, TOP, CW, BOTTOM - TOP), 15, "tx1", "Text", bullet=True),
        *_footers()])
    for el in prs.slide_master._element.findall(qn("p:hf")):
        prs.slide_master._element.remove(el)
    L = list(prs.slide_layouts)
    dark = lambda s, y, sub: [
        _ph(2, "Title", 'type="ctrTitle"', (0.9, y, 8.0 if s > 40 else 9.6, 1.0), s, "bg1", "Title", bold=True, anchor="b"),
        _ph(3, "Subtitle", 'type="subTitle" idx="1"', (0.9, y + 1.15, 7.4, sub), 18, "accent3", "Subtitle")]
    bars = [_bar(20 + i, 9.0 + i * 0.62, h) for i, h in enumerate((1.2, 1.7, 1.5, 2.3, 2.9, 3.7))]
    _fill_tree(L[0], bars + dark(48, 2.5, 0.9) + _footers("FFFFFF", ((0.9, 0.7, 7, 0.5), 18, True), rest=False) + [_ph(6, "Logo", 'type="pic" idx="17"', (W - 0.9 - 2.2, 0.6, 2.2, 0.7), 12, "accent3", "Click to add your logo", anchor="ctr", algn="ctr")], "Cover")
    _fill_tree(L[5], [title, tag, src, *_footers()], "Title only")
    _fill_tree(L[2], dark(36, 0.7, 5.0)[:1] + [_ph(3, "Text", 'type="body" idx="1"', (0.9, 2.1, W - 1.8, 4.6), 14, "bg1", "Text", algn="l"), *_footers("FFFFFF")], "Closing")
    for i in (0, 2):
        c = L[i]._element.cSld
        c.insert(0, parse_xml(f'<p:bg {nsdecls("p", "a")}><p:bgPr><a:solidFill><a:schemeClr val="tx2"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'))
        L[i]._element.set("showMasterSp", "0")
    for i, kind in ((5, "titleOnly"), (2, "obj"), (0, "title")):
        L[i]._element.set("type", kind)
    for i in (10, 9, 8, 7, 6, 4, 3, 1):
        prs.slide_layouts.remove(L[i])
    prs.layouts = {"cover": L[0], "title": L[5], "closing": L[2]}
    prs.budget = budget
    return prs


# ------------------------------------------------------------------ text
def lines(text, width_in, size) -> int:
    """Estimated number of lines Calibri text needs (a little generous)."""
    per = max(width_in * 72 / (size * 0.43) - 2, 1)
    return sum(max(1, math.ceil(len(p) / per)) for p in str(text).split("\n"))


def _color(target, c):
    if isinstance(c, RGBColor):
        target.rgb = c
    else:
        target.theme_color = c


def write(p, parts, size=None, color=None, bold=None):
    """parts: a string, or [(text, bold)] runs."""
    for t, b in ([(parts, bold)] if isinstance(parts, str) else parts):
        r = p.add_run()
        r.text = t
        if size:
            r.font.size = Pt(size)
        if b is not None:
            r.font.bold = b
        if color is not None:
            _color(r.font.color, color)
    return p


def box(slide, x, y, w, h, name, fill=None, shape=MSO_SHAPE.RECTANGLE):
    """Text box, or a filled panel that can hold text."""
    if fill is None:
        s = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        pad = 0
    else:
        s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
        s.fill.solid()
        _color(s.fill.fore_color, fill)
        s.line.fill.background()
        s._element.remove(s._element.find(qn("p:style")))  # its theme effects would add a shadow
        pad = 0.18
    s.name = name
    tf = s.text_frame
    tf.word_wrap, tf.vertical_anchor = True, MSO_ANCHOR.TOP
    tf.margin_left = tf.margin_right = Inches(pad)
    tf.margin_top = tf.margin_bottom = Inches(pad * 0.7)
    return s


def fit(text, w, h, sizes=(12, 11.5, 11, 10.5)):
    """(text, size) that fits a box: the largest size that does, else the smallest with closing sentences left out."""
    tall = lambda x, s: lines(x, w, s) * s * 1.2 / 72
    for s in sizes:
        if tall(text, s) <= h:
            return text, s
    parts = re.split(r"(?<=[.!?])\s+(?=[A-Z])", text)
    while len(parts) > 1 and tall(" ".join(parts), sizes[-1]) > h:
        parts.pop()
    text = " ".join(parts)
    return text, next((s for s in sizes if tall(text, s) <= h), sizes[-1])


def icon(slide, name, x, y, d=0.4, fill=NAVY):
    """White line icon on a coloured disc; fill=None for the bare icon."""
    if fill is not None:
        c = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(d), Inches(d))
        c.name = f"Icon disc {name}"
        c._element.remove(c._element.find(qn("p:style")))
        c.fill.solid()
        _color(c.fill.fore_color, fill)
        c.line.fill.background()
        x, y, d = x + d * 0.22, y + d * 0.22, d * 0.56
    p = slide.shapes.add_picture(str(ICONS / f"{name}.png"), Inches(x), Inches(y), Inches(d), Inches(d))
    p.name = f"Icon {name}"
    p._element.nvPicPr.cNvPr.set("descr", "")
    return p


HEAD = 0.54  # height of a card's icon and heading


def card(slide, x, y, w, h, icon_, head, text, value=None, tone=NAVY, share=None, sizes=(12, 11.5, 11, 10.5)):
    """Pale panel: icon and heading on top, an optional large figure, then the text. share draws a progress bar at the foot."""
    box(slide, x, y, w, h, f"Card {head}", PALE)
    icon(slide, icon_, x + 0.12, y + 0.11, 0.38, tone)
    hs = 13 if lines(head, w - 0.75, 13) == 1 else 11.5
    b = box(slide, x + 0.6, y + 0.08, w - 0.7, 0.44, head)
    b.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    write(b.text_frame.paragraphs[0], head, hs, tone, True)
    top = y + HEAD
    if value:
        v = box(slide, x + 0.14, top, w - 0.28, 0.36, head + " figure")
        write(v.text_frame.paragraphs[0], value, 19, NAVY, True)
        top += 0.38
    foot = y + h - (0.24 if share is not None else 0.06)
    text, size = fit(text, w - 0.28, foot - top, sizes)
    write(box(slide, x + 0.14, top, w - 0.28, foot - top, head + " text").text_frame.paragraphs[0], text, size, INK)
    if share is not None:
        full = w - 0.28
        box(slide, x + 0.14, y + h - 0.17, full, 0.07, head + " bar track", WHITE)
        if share > 0:
            box(slide, x + 0.14, y + h - 0.17, max(full * min(share, 1), 0.04), 0.07, head + " bar", tone)


def cards(slide, x, y, w, h, items, cols, gap=0.14):
    """Grid of cards. items = [(icon, heading, text)] or [(icon, heading, text, figure)]."""
    items = [i for i in items if i]
    if not items:
        return
    cols = min(cols, len(items))
    n = math.ceil(len(items) / cols)
    ch = (h - gap * (n - 1)) / n
    in_row = lambda i: cols if i // cols < n - 1 else len(items) - cols * (n - 1)  # a short last row spreads out
    wide = [(w - gap * (in_row(i) - 1)) / in_row(i) for i in range(len(items))]
    room = lambda it: ch - HEAD - 0.06 - (0.38 if len(it) > 3 else 0)
    size = min(fit(it[2], cw - 0.28, room(it))[1] for it, cw in zip(items, wide))  # one text size for the whole grid
    for i, (it, cw) in enumerate(zip(items, wide)):
        card(slide, x + i % cols * (cw + gap), y + i // cols * (ch + gap), cw, ch, it[0], it[1], it[2], it[3] if len(it) > 3 else None, sizes=tuple(dict.fromkeys((size, 10.5))))


def strip(slide, text, label="Our read", y=None, h=0.6):
    """Navy band at the foot of the content with the conclusion."""
    y = BOTTOM - h if y is None else y
    box(slide, M, y, CW, h, "Conclusion", NAVY)
    icon(slide, "lightbulb", M + 0.16, y + h / 2 - 0.15, 0.3, None)
    a = box(slide, M + 0.58, y, 1.0, h, "Conclusion label")
    t = box(slide, M + 1.6, y, CW - 1.8, h, "Conclusion text")
    a.text_frame.vertical_anchor = t.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    write(a.text_frame.paragraphs[0], label, 13, PEACH, True)
    text, size = fit(text, CW - 1.8, h - 0.06, (13, 12, 11))
    write(t.text_frame.paragraphs[0], text, size, WHITE)


def heading(slide, x, y, w, text):
    write(box(slide, x, y, w, 0.26, text).text_frame.paragraphs[0], text, 12, NAVY, True)


# ------------------------------------------------------------------ tables
def _edge(cell, color="D9E2F3", w=6350):
    pr = cell._tc.get_or_add_tcPr()
    for e in ("lnL", "lnR", "lnT", "lnB"):
        inner = f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>' if e == "lnB" else "<a:noFill/>"
        pr.append(parse_xml(f'<a:{e} {nsdecls("a")} w="{w if e == "lnB" else 0}">{inner}</a:{e}>'))


def table(slide, x, y, widths, heads, rows, name, size=11.5, left=(0,), strong=(), focus=None, signal=None, height=None):
    """Navy header, hairline rows. strong = bold rows, focus = highlighted column, signal = column of Positive/Negative words.
    Rows past the available height are left out, so a table never runs off the slide."""
    height = height or BOTTOM - y
    lh, pad = size * 1.2 / 72, 0.1
    need = lambda r: max(lines(v, w - 0.16, size) for v, w in zip(r, widths)) * lh + pad
    hh = need(heads)
    keep, used = [], hh
    for r in rows:
        if used + need(r) > height:
            break
        keep.append(r)
        used += need(r)
    gf = slide.shapes.add_table(len(keep) + 1, len(heads), Inches(x), Inches(y), Inches(sum(widths)), Inches(used))
    gf.name = name
    t = gf.table
    t.horz_banding = False
    for c, w in zip(t.columns, widths):
        c.width = Inches(w)
    for i, r in enumerate([heads] + keep):
        t.rows[i].height = Inches(need(r))
        for j, v in enumerate(r):
            c = t.cell(i, j)
            c.margin_left = c.margin_right = Inches(0.08)
            c.margin_top = c.margin_bottom = Inches(0.03)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            fill = NAVY if i == 0 else PALE if (j == focus or i - 1 in strong) else WHITE
            c.fill.solid()
            c.fill.fore_color.theme_color = fill
            _edge(c)
            p = c.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if j in left else PP_ALIGN.CENTER if j == signal else PP_ALIGN.RIGHT
            tone = {"Positive": BLUE, "Conservative": BLUE, "Negative": ORANGE, "Ambitious": ORANGE}.get(str(v).split(",")[0]) if j == signal and i else None
            write(p, str(v), size, WHITE if i == 0 else tone or (NAVY if i - 1 in strong else INK), bold=i == 0 or i - 1 in strong or j == focus or tone is not None)
    return gf


# ------------------------------------------------------------------ native charts
_KIND = {"bar": XL_CHART_TYPE.COLUMN_CLUSTERED, "stack": XL_CHART_TYPE.COLUMN_STACKED, "barh": XL_CHART_TYPE.BAR_CLUSTERED, "line": XL_CHART_TYPE.LINE}


def _room(kind, series, fmt, size, w, h, two_rows):
    """(axis minimum, axis maximum) with space past the longest bars, so no label is pushed back onto a bar."""
    vals = [v for _, vs, _ in series for v in vs if v is not None] or [0]
    lo, hi = min(0, *vals), max(0, *vals)
    if hi == lo:
        return None, None
    places = len(re.sub(r"[^0].*", "", fmt.split(".")[1])) if "." in fmt else 0
    if kind == "barh":
        wide = max(len(f"{abs(v):.{places}f}") for v in vals) + ("+" in fmt or lo < 0) + ("%" in fmt)
        need = (wide * size * 0.56 + 8) / (w * 72 * 0.6)
    else:
        need = size * 1.9 / (h * 72 * (0.72 if two_rows else 0.85))
    need = min(need, 0.3)
    span = (hi - lo) / (1 - need * ((hi > 0) + (lo < 0)))
    return (lo - need * span if lo < 0 else 0), (hi + need * span if hi > 0 else 0)


def _end_labels(ch, series, h, size):
    """Line charts: each line's last value to the right of its end, moved apart where two would touch, and the highest point of the top line."""
    top, tall, right = 0.15, 0.72, 0.075
    frame = OxmlElement("c:layout")
    m = OxmlElement("c:manualLayout")
    for tag, v in (("layoutTarget", "inner"), ("xMode", "edge"), ("yMode", "edge"), ("x", 0.07), ("y", top), ("w", 1 - 0.07 - right), ("h", tall)):
        e = OxmlElement(f"c:{tag}")
        e.set("val", str(v))
        m.append(e)
    frame.append(m)
    area = ch._chartSpace.chart.plotArea
    old = area.find(qn("c:layout"))
    if old is not None:
        area.remove(old)
    area.insert(0, frame)
    known = [[(k, v) for k, v in enumerate(vs) if v is not None] for _, vs, _ in series]
    flat = [v for vs in known for _, v in vs]
    lo, hi = min(0, *flat), max(0, *flat)
    step = next(s for s in (0.5, 1, 2, 5, 10, 20, 50, 100, 10 ** 9) if (hi - lo) / s <= 6)
    lo, hi = math.floor(lo / step) * step, math.ceil(hi * 1.1 / step) * step
    va = ch.value_axis
    va.minimum_scale, va.maximum_scale, va.major_unit = lo, hi, step
    at = {i: top + tall * (hi - vs[-1][1]) / (hi - lo) for i, vs in enumerate(known)}  # height of each line's end, share of the chart
    gap, put, prev = size * 1.25 / (h * 72), {}, None
    for i in sorted(at, key=at.get):
        put[i] = at[i] if prev is None else max(at[i], prev + gap)
        prev = put[i]
    over = max(prev - (top + tall), 0)
    peak = max(range(len(known)), key=lambda i: max(v for _, v in known[i]))
    for i, s in enumerate(ch.plots[0].series):
        ks = {known[i][-1][0]: XL_LABEL_POSITION.RIGHT}
        if i == peak:
            ks.setdefault(max(known[i], key=lambda t: t[1])[0], XL_LABEL_POSITION.ABOVE)
        for k, pos in ks.items():
            dl = s.points[k].data_label
            dl.has_text_frame = False
            dl.position = pos
            dl.font.size, dl.font.bold = Pt(size), True
            _color(dl.font.color, series[i][2])
            dl._dLbl.find(qn("c:showVal")).set("val", "1")
            dy = put[i] - over - at[i]
            if pos == XL_LABEL_POSITION.RIGHT and abs(dy) > 0.005:
                lay, man = OxmlElement("c:layout"), OxmlElement("c:manualLayout")
                for tag, v in (("x", 0), ("y", round(dy, 4))):
                    e = OxmlElement(f"c:{tag}")
                    e.set("val", str(v))
                    man.append(e)
                lay.append(man)
                dl._dLbl.find(qn("c:idx")).addnext(lay)


def chart(slide, kind, cats, series, x, y, w, h, name, fmt="0.0", labels=True, points=None, title=None, size=10.5, vmin=None, vmax=None):
    """Editable chart. series = [(name, values, theme colour)]; points = colour per bar of a single series."""
    if title:
        heading(slide, x, y, w, title)
        y, h = y + 0.28, h - 0.28
    cd = CategoryChartData(number_format=fmt)
    cd.categories = cats
    for n, v, _ in series:
        cd.add_series(n, v)
    gf = slide.shapes.add_chart(_KIND[kind], Inches(x), Inches(y), Inches(w), Inches(h), cd)
    gf.name = name
    gf._element.nvGraphicFramePr.cNvPr.set("descr", f"{title or name}. " + "; ".join(n for n, _, _ in series))
    ch = gf.chart
    ch.font.size, ch.font.name = Pt(size), FONT
    ch.font.color.rgb = GREY
    ch.has_title = False
    ch.has_legend = len(series) > 1
    if ch.has_legend:
        ch.legend.position, ch.legend.include_in_layout = XL_LEGEND_POSITION.TOP, False
        ch.legend.font.size = Pt(size)
    ca, va, plot = ch.category_axis, ch.value_axis, ch.plots[0]
    ca.format.line.color.rgb = RGBColor(0xBF, 0xBF, 0xBF)
    ca.major_tick_mark = va.major_tick_mark = XL_TICK_MARK.NONE
    ca.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    ca.has_major_gridlines = False
    va.format.line.fill.background()
    all_labels = labels and kind != "line"
    va.has_major_gridlines = not all_labels
    va.visible = not all_labels
    if not all_labels:
        va.major_gridlines.format.line.color.rgb = RGBColor(0xE7, 0xE6, 0xE6)
        va.major_gridlines.format.line.width = Pt(0.5)
        va.tick_labels.number_format, va.tick_labels.number_format_is_linked = fmt, False
    if all_labels and kind != "stack":
        a, b = _room(kind, series, fmt, size, w, h, len(series) > 1)
        vmin, vmax = a if vmin is None else vmin, b if vmax is None else vmax
    if vmin is not None:
        va.minimum_scale = vmin
    if vmax is not None:
        va.maximum_scale = vmax
    if kind == "barh":
        ca.reverse_order = True
    if kind != "line":
        plot.gap_width = (25 if len(cats) * len(series) > 20 else 45) if kind == "barh" else 55
        plot.overlap = 100 if kind == "stack" else 0 if len(series) == 1 else -5
    for s, (_, _, col) in zip(plot.series, series):
        if kind == "line":
            s.smooth = False
            s.format.line.width = Pt(2.25)
            _color(s.format.line.color, col)
            s.marker.style = XL_MARKER_STYLE.NONE
        else:
            s.invert_if_negative = False
            s.format.fill.solid()
            _color(s.format.fill.fore_color, col)
            if points and len(series) == 1:
                for k, c in enumerate(points):
                    f = s.points[k].format.fill
                    f.solid()
                    _color(f.fore_color, c)
                    inv = OxmlElement("c:invertIfNegative")  # without it PowerPoint draws a negative bar hollow
                    inv.set("val", "0")
                    s._element.get_or_add_dPt_for_point(k).find(qn("c:idx")).addnext(inv)
            if all_labels:
                dl = s.data_labels
                dl.show_value, dl.number_format, dl.number_format_is_linked = True, fmt, False
                dl.font.size = Pt(size)
                dl.position = XL_LABEL_POSITION.CENTER if kind == "stack" else XL_LABEL_POSITION.OUTSIDE_END
                if kind == "stack":
                    _color(dl.font.color, INK if col in (LIGHT, PEACH) else WHITE)
                else:
                    dl.font.color.rgb = RGBColor(0x40, 0x40, 0x40)
    if kind == "line" and labels:
        _end_labels(ch, series, h, size)
    return gf


def to_bytes(prs) -> bytes:
    b = io.BytesIO()
    prs.save(b)
    return b.getvalue()
