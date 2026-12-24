"""PowerPoint building blocks: theme, slide layouts, native charts, tables and text, in the Word report's blue scheme.

Fonts, colours, the brand name and page numbers live in the theme, master and layouts, so a reader can rebrand
the whole deck in one place (View > Slide Master)."""
import io
import math

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_TICK_LABEL_POSITION, XL_TICK_MARK
from pptx.enum.dml import MSO_THEME_COLOR as T
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Inches, Pt

from .brand import NAME

FONT = "Calibri"
THEME = {"dk1": "262626", "lt1": "FFFFFF", "dk2": "1F3888", "lt2": "EDF2FB", "accent1": "1F3888", "accent2": "2457C5",
         "accent3": "9DC3E6", "accent4": "C55A11", "accent5": "F4B183", "accent6": "7F9FBF", "hlink": "2457C5", "folHlink": "7F9FBF"}
NAVY, BLUE, LIGHT, ORANGE, PEACH, STEEL = T.ACCENT_1, T.ACCENT_2, T.ACCENT_3, T.ACCENT_4, T.ACCENT_5, T.ACCENT_6
WHITE, PALE, INK = T.BACKGROUND_1, T.BACKGROUND_2, T.TEXT_1
GREY = RGBColor(0x59, 0x59, 0x59)
W, H, M = 13.333, 7.5, 0.6              # slide size and side margin, inches
TOP, BOTTOM, CW = 1.75, 6.55, W - 2 * M  # content area
TAG, SOURCE, BODY, BRAND = 13, 14, 15, 16  # placeholder numbers on the layouts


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


def _static(n, name, box, runs, algn="l"):
    return (f'<p:sp {nsdecls("p", "a")}><p:nvSpPr><p:cNvPr id="{n}" name="{name}"/><p:cNvSpPr txBox="1"/><p:nvPr userDrawn="1"/></p:nvSpPr>'
            f'<p:spPr>{_xfrm(*box)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
            f'<p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="{algn}"/>{runs}</a:p></p:txBody></p:sp>')


def _bar(n, x, h):
    """One column of the quiet bar-chart motif on the cover."""
    return (f'<p:sp {nsdecls("p", "a")}><p:nvSpPr><p:cNvPr id="{n}" name="Motif {n}" descr=""/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr>'
            f'<p:spPr>{_xfrm(x, H - h, 0.45, h)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="accent2"><a:alpha val="70000"/></a:schemeClr></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-GB"/></a:p></p:txBody></p:sp>')


_SMALL = '<a:rPr lang="en-GB" sz="1000"><a:solidFill><a:srgbClr val="595959"/></a:solidFill></a:rPr>'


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


def new_deck(footer: str) -> Presentation:
    """Empty 16:9 deck with four layouts: Cover, Title only, Chart and commentary, Closing."""
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(W), Inches(H)
    _theme(prs)
    title = _ph(2, "Title", 'type="title"', (M, 0.72, CW, 0.9), 24, "tx2", "Key message", bold=True)
    tag = _ph(3, "Section", f'type="body" sz="quarter" idx="{TAG}"', (M, 0.4, CW, 0.27), 11, "accent4", "SECTION", bold=True, caps=60)
    src = _ph(4, "Source", f'type="body" sz="quarter" idx="{SOURCE}"', (M, 6.66, CW, 0.3), 10, "accent6", "Source", italic=True, anchor="b").replace('<a:schemeClr val="accent6"/>', '<a:srgbClr val="595959"/>')
    body = _ph(5, "Commentary", f'type="body" sz="half" idx="{BODY}"', (8.55, TOP, W - M - 8.55, BOTTOM - TOP), 15, "tx1", "Commentary", bullet=True)
    _fill_tree(prs.slide_master, [
        title, _ph(3, "Text", 'type="body" idx="1"', (M, TOP, CW, BOTTOM - TOP), 15, "tx1", "Text", bullet=True),
        _static(10, "Brand name", (M, 7.05, 4, 0.22), f"<a:r>{_SMALL}<a:t>{NAME}</a:t></a:r>"),
        _static(11, "Footer", (4.67, 7.05, 4, 0.22), f"<a:r>{_SMALL}<a:t>{footer}</a:t></a:r>", "ctr"),
        _static(12, "Page number", (W - M - 2, 7.05, 2, 0.22), f'<a:fld id="{{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}}" type="slidenum">{_SMALL}<a:t>1</a:t></a:fld>', "r")])
    for el in prs.slide_master._element.findall(qn("p:hf")):
        prs.slide_master._element.remove(el)
    L = list(prs.slide_layouts)
    dark = lambda s, y, sub: [
        _ph(2, "Title", 'type="ctrTitle"', (0.9, y, 8.0 if s > 40 else 9.6, 1.0), s, "bg1", "Title", bold=True, anchor="b"),
        _ph(3, "Subtitle", 'type="subTitle" idx="1"', (0.9, y + 1.15, 7.4, sub), 18, "accent3", "Subtitle"),
        _ph(4, "Brand name", f'type="body" sz="quarter" idx="{BRAND}"', (0.9, 0.7, 7, 0.5), 18, "bg1", "Your brand name", bold=True, anchor="ctr")]
    bars = [_bar(20 + i, 9.0 + i * 0.62, h) for i, h in enumerate((1.2, 1.7, 1.5, 2.3, 2.9, 3.7))]
    _fill_tree(L[0], bars + dark(48, 2.5, 0.9) + [_ph(6, "Logo", 'type="pic" idx="17"', (W - 0.9 - 2.2, 0.6, 2.2, 0.7), 12, "accent3", "Click to add your logo", anchor="ctr", algn="ctr")], "Cover")
    _fill_tree(L[5], [title, tag, src], "Title only")
    _fill_tree(L[1], [title, tag, src, body], "Chart and commentary")
    _fill_tree(L[2], dark(36, 0.7, 5.0)[:1] + [_ph(3, "Text", 'type="body" idx="1"', (0.9, 2.1, W - 1.8, 4.6), 14, "bg1", "Text", algn="l")], "Closing")
    for i in (0, 2):
        c = L[i]._element.cSld
        c.insert(0, parse_xml(f'<p:bg {nsdecls("p", "a")}><p:bgPr><a:solidFill><a:schemeClr val="tx2"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'))
        L[i]._element.set("showMasterSp", "0")
    for i, kind in ((5, "titleOnly"), (1, "obj"), (2, "obj"), (0, "title")):
        L[i]._element.set("type", kind)
    for i in (10, 9, 8, 7, 6, 4, 3):
        prs.slide_layouts.remove(L[i])
    prs.layouts = {"cover": L[0], "title": L[5], "chart": L[1], "closing": L[2]}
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


def bullets(ph, items, height=BOTTOM - TOP):
    """Fill the commentary placeholder; the last points drop off if they would not fit."""
    width, used, first = ph.width / 914400 - 0.25, 0, True
    for it in items:
        parts = [(it, None)] if isinstance(it, str) else it
        need = lines("".join(t for t, _ in parts), width, 15) * 15 * 1.2 / 72 + 0.125
        if used + need > height and not first:
            break
        used += need
        p = ph.text_frame.paragraphs[0] if first else ph.text_frame.add_paragraph()
        p.alignment, first = PP_ALIGN.JUSTIFY, False
        write(p, parts)


# ------------------------------------------------------------------ tables
def _edge(cell, color="D9E2F3", w=6350):
    pr = cell._tc.get_or_add_tcPr()
    for e in ("lnL", "lnR", "lnT", "lnB"):
        inner = f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>' if e == "lnB" else "<a:noFill/>"
        pr.append(parse_xml(f'<a:{e} {nsdecls("a")} w="{w if e == "lnB" else 0}">{inner}</a:{e}>'))


def table(slide, x, y, widths, heads, rows, name, size=13, left=(0,), strong=(), focus=None, signal=None, height=None):
    """Navy header, hairline rows. strong = bold rows, focus = highlighted column, signal = column of Positive/Negative words.
    Rows past the available height are left out, so a table never runs off the slide."""
    height = height or BOTTOM - y
    lh, pad = size * 1.2 / 72, 0.13
    need = lambda r: max(lines(v, w - 0.2, size) for v, w in zip(r, widths)) * lh + pad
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
            c.margin_left = c.margin_right = Inches(0.1)
            c.margin_top = c.margin_bottom = Inches(0.05)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            fill = NAVY if i == 0 else PALE if (j == focus or i - 1 in strong) else WHITE
            c.fill.solid()
            c.fill.fore_color.theme_color = fill
            _edge(c)
            p = c.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if j in left else PP_ALIGN.CENTER if j == signal else PP_ALIGN.RIGHT
            tone = {"Positive": BLUE, "Conservative": BLUE, "Negative": ORANGE, "Stretch": ORANGE}.get(v) if j == signal and i else None
            write(p, str(v), size, WHITE if i == 0 else tone or (NAVY if i - 1 in strong else INK), bold=i == 0 or i - 1 in strong or j == focus or tone is not None)
    return gf


# ------------------------------------------------------------------ native charts
_KIND = {"bar": XL_CHART_TYPE.COLUMN_CLUSTERED, "stack": XL_CHART_TYPE.COLUMN_STACKED, "barh": XL_CHART_TYPE.BAR_CLUSTERED, "line": XL_CHART_TYPE.LINE}


def chart(slide, kind, cats, series, x, y, w, h, name, fmt="0.0", labels=True, points=None, title=None, size=11, vmin=None, vmax=None):
    """Editable chart. series = [(name, values, theme colour)]; points = colour per bar of a single series."""
    if title:
        tb = box(slide, x, y, w, 0.28, name + " title")
        write(tb.text_frame.paragraphs[0], title, 13, NAVY, True)
        y, h = y + 0.33, h - 0.33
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
    if vmin is not None:
        va.minimum_scale = vmin
    if vmax is not None:
        va.maximum_scale = vmax
    if kind == "barh":
        ca.reverse_order = True
    if kind != "line":
        plot.gap_width = 45 if kind == "barh" else 55
        plot.overlap = 100 if kind == "stack" else 0 if len(series) == 1 else -5
    ends = [next((v for v in reversed(vs) if v is not None), 0) for _, vs, _ in series]
    for i, (s, (_, vals, col)) in enumerate(zip(plot.series, series)):
        if kind == "line":
            s.smooth = False
            s.format.line.width = Pt(2.5)
            _color(s.format.line.color, col)
            from pptx.enum.chart import XL_MARKER_STYLE
            s.marker.style = XL_MARKER_STYLE.NONE
            last = max(k for k, v in enumerate(vals) if v is not None)
            for k in {last, max((k for k, v in enumerate(vals) if v is not None), key=lambda k: vals[k])} if labels else {last}:
                dl = s.points[k].data_label
                dl.has_text_frame = False
                near = [e for n, e in enumerate(ends) if n != i and k == last and abs(e - ends[i]) < 0.12 * max(map(abs, ends))]
                dl.position = XL_LABEL_POSITION.BELOW if near and ends[i] < max(near) else XL_LABEL_POSITION.ABOVE
                dl.font.size, dl.font.bold = Pt(size), True
                _color(dl.font.color, col)
                el = dl._dLbl
                for tag in ("c:showVal",):
                    el.find(qn(tag)).set("val", "1")
        else:
            s.invert_if_negative = False
            s.format.fill.solid()
            _color(s.format.fill.fore_color, col)
            if points and len(series) == 1:
                for k, c in enumerate(points):
                    f = s.points[k].format.fill
                    f.solid()
                    _color(f.fore_color, c)
            if all_labels:
                dl = s.data_labels
                dl.show_value, dl.number_format, dl.number_format_is_linked = True, fmt, False
                dl.font.size = Pt(size)
                dl.position = XL_LABEL_POSITION.CENTER if kind == "stack" else XL_LABEL_POSITION.OUTSIDE_END
                if kind == "stack":
                    _color(dl.font.color, INK if col in (LIGHT, PEACH) else WHITE)
                else:
                    dl.font.color.rgb = RGBColor(0x40, 0x40, 0x40)
    return gf


def to_bytes(prs) -> bytes:
    b = io.BytesIO()
    prs.save(b)
    return b.getvalue()
