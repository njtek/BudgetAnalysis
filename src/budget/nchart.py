"""Native, editable Word charts: DrawingML chart part + embedded workbook, McKinsey-style (no frame, light grid, direct labels)."""
import io
from dataclasses import dataclass, field
from xml.sax.saxutils import escape

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import parse_xml
from docx.shared import Inches, Pt, RGBColor
from openpyxl import Workbook

PAL = ["1F3888", "2457C5", "9DC3E6", "C55A11", "F4B183", "7F9FBF", "5B9BD5"]
GREY, GRID = "595959", "E7E6E6"
FONT = "Calibri"
NS = ('xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')
CT_CHART = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
CT_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


@dataclass
class Chart:
    kind: str                      # bar | stack | barh | stackh | line
    cats: list
    series: list                   # [(name, values, hex colour or None)]
    title: str = ""
    fmt: str = "0.0"
    labels: bool | None = None     # None = automatic
    pcolors: list | None = None    # per-point colours for a single series
    axis_title: str = ""
    height: float | None = None
    vmin: float | None = None
    vmax: float | None = None
    note: str = ""
    extra: dict = field(default_factory=dict)


def qa(x):
    return escape(x, {'"': "&quot;"})


def _col(i):
    return chr(ord("A") + i)


def _fill(hexv):
    return f'<a:solidFill><a:srgbClr val="{hexv}"/></a:solidFill>'


def _txpr(sz=1000, color=GREY, bold=False, rot=None):
    r = f' rot="{rot}" vert="horz"' if rot is not None else ""
    return (f'<c:txPr><a:bodyPr{r}/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="{sz}" b="{1 if bold else 0}">{_fill(color)}'
            f'<a:latin typeface="{FONT}"/><a:cs typeface="{FONT}"/></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>')


def _strcache(vals):
    pts = "".join(f'<c:pt idx="{i}"><c:v>{escape(str(v))}</c:v></c:pt>' for i, v in enumerate(vals))
    return f'<c:ptCount val="{len(vals)}"/>{pts}'


def _numcache(vals, fmt):
    pts = "".join(f'<c:pt idx="{i}"><c:v>{v!r}</c:v></c:pt>' for i, v in enumerate(vals) if v is not None)
    return f'<c:formatCode>{escape(fmt)}</c:formatCode><c:ptCount val="{len(vals)}"/>{pts}'


def _dlbl_flags(val=1):
    return (f'<c:showLegendKey val="0"/><c:showVal val="{val}"/><c:showCatName val="0"/><c:showSerName val="0"/>'
            f'<c:showPercent val="0"/><c:showBubbleSize val="0"/>')


def _end_pos(ch, i, k):
    """Label position for the last point of line i: beside it, or above/below when another line ends close by."""
    ends = [vs[k] for _, vs, _ in ch.series if k < len(vs) and vs[k] is not None]
    pool = [v for _, vs, _ in ch.series for v in vs if v is not None]
    mine, gap = ch.series[i][1][k], (max(pool) - min(min(pool), 0)) * 0.07
    near = [v for v in ends if v != mine and abs(v - mine) < gap]
    return "r" if not near else "t" if mine > max(near) else "b" if mine < min(near) else "r"


def _ser_xml(i, name, vals, color, ch, n, line):
    cat = (f'<c:cat><c:strRef><c:f>Sheet1!$A$2:$A${n + 1}</c:f><c:strCache>{_strcache(ch.cats)}</c:strCache></c:strRef></c:cat>')
    val = (f'<c:val><c:numRef><c:f>Sheet1!${_col(i + 1)}$2:${_col(i + 1)}${n + 1}</c:f><c:numCache>{_numcache(vals, ch.fmt)}</c:numCache></c:numRef></c:val>')
    tx = f'<c:tx><c:strRef><c:f>Sheet1!${_col(i + 1)}$1</c:f><c:strCache>{_strcache([name])}</c:strCache></c:strRef></c:tx>'
    stacked = ch.kind in ("stack", "stackh")
    pos = "ctr" if stacked else ("t" if line else "outEnd")
    lbl_txt = _txpr(1000, "FFFFFF" if stacked else "404040")
    show_all = ch.labels if ch.labels is not None else (not line and not stacked and n * len(ch.series) <= 24)
    dl = ""
    if show_all:
        dl = f'<c:dLbls><c:numFmt formatCode="{qa(ch.fmt)}" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>{lbl_txt}<c:dLblPos val="{pos}"/>{_dlbl_flags(1)}</c:dLbls>'
    elif line:  # label the last point only
        last = max((k for k, v in enumerate(vals) if v is not None), default=None)
        if last is not None:
            dl = (f'<c:dLbls><c:dLbl><c:idx val="{last}"/><c:numFmt formatCode="{qa(ch.fmt)}" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>'
                  f'{_txpr(1000, color, True)}<c:dLblPos val="{_end_pos(ch, i, last)}"/>{_dlbl_flags(1)}</c:dLbl>'
                  f'<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>{_flags0()}</c:dLbls>')
    if line:
        sp = f'<c:spPr><a:ln w="25400" cap="rnd">{_fill(color)}<a:round/></a:ln></c:spPr>'
        mk = '<c:marker><c:symbol val="none"/></c:marker>'
        last = max((k for k, v in enumerate(vals) if v is not None), default=None)
        dpt = ""
        if last is not None:
            dpt = (f'<c:dPt><c:idx val="{last}"/><c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr>{_fill(color)}<a:ln><a:noFill/></a:ln></c:spPr></c:marker>'
                   f'<c:bubble3D val="0"/></c:dPt>')
        return f'<c:ser><c:idx val="{i}"/><c:order val="{i}"/>{tx}{sp}{mk}{dpt}{dl}{cat}{val}<c:smooth val="0"/></c:ser>'
    sp = f'<c:spPr>{_fill(color)}<a:ln><a:noFill/></a:ln></c:spPr>'
    dpt = ""
    if ch.pcolors and len(ch.series) == 1:
        dpt = "".join(f'<c:dPt><c:idx val="{k}"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/><c:spPr>{_fill(c)}<a:ln><a:noFill/></a:ln></c:spPr></c:dPt>' for k, c in enumerate(ch.pcolors))
    return f'<c:ser><c:idx val="{i}"/><c:order val="{i}"/>{tx}{sp}<c:invertIfNegative val="0"/>{dpt}{dl}{cat}{val}</c:ser>'


def _flags0():
    return _dlbl_flags(0)


def chart_xml(ch: Chart, rid: str) -> str:
    n = len(ch.cats)
    horiz = ch.kind in ("barh", "stackh")
    line = ch.kind == "line"
    stacked = ch.kind in ("stack", "stackh")
    sers = "".join(_ser_xml(i, nm, v, c or PAL[i % len(PAL)], ch, n, line) for i, (nm, v, c) in enumerate(ch.series))
    # fix per-series colours for later use in dLbl text
    ax1, ax2 = "111111111", "222222222"
    if line:
        body = f'<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>{sers}<c:marker val="1"/><c:axId val="{ax1}"/><c:axId val="{ax2}"/></c:lineChart>'
    else:
        grouping = "stacked" if stacked else "clustered"
        overlap = '<c:overlap val="100"/>' if stacked else '<c:overlap val="-10"/>'
        gap = "45" if horiz else "70"
        body = (f'<c:barChart><c:barDir val="{"bar" if horiz else "col"}"/><c:grouping val="{grouping}"/><c:varyColors val="0"/>{sers}'
                f'<c:gapWidth val="{gap}"/>{overlap}<c:axId val="{ax1}"/><c:axId val="{ax2}"/></c:barChart>')
    rot = -2700000 if (not horiz and n > 11) else 0 if not horiz else None
    cat_pos, val_pos = ("l", "b") if horiz else ("b", "l")
    orient = "maxMin" if horiz else "minMax"
    scal = '<c:scaling><c:orientation val="minMax"/>' + (f'<c:max val="{ch.vmax}"/>' if ch.vmax is not None else "") + (f'<c:min val="{ch.vmin}"/>' if ch.vmin is not None else "") + '</c:scaling>'
    hide_val = horiz and (ch.labels is not False)
    grid = "" if hide_val else f'<c:majorGridlines><c:spPr><a:ln w="6350">{_fill(GRID)}</a:ln></c:spPr></c:majorGridlines>'
    vtitle = ""
    if ch.axis_title and not hide_val:
        vtitle = (f'<c:title><c:tx><c:rich><a:bodyPr rot="{"0" if horiz else "-5400000"}" vert="horz"/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1000" b="0">{_fill(GREY)}</a:defRPr></a:pPr>'
                  f'<a:r><a:rPr lang="en-US" sz="1000" b="0">{_fill(GREY)}<a:latin typeface="{FONT}"/></a:rPr><a:t>{escape(ch.axis_title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>')
    cat_ax = (f'<c:catAx><c:axId val="{ax1}"/><c:scaling><c:orientation val="{orient}"/></c:scaling><c:delete val="0"/><c:axPos val="{cat_pos}"/>'
              f'<c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/>'
              f'<c:spPr><a:ln w="9525">{_fill("BFBFBF")}</a:ln></c:spPr>{_txpr(1000, "404040", rot=rot)}'
              f'<c:crossAx val="{ax2}"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>')
    val_ax = (f'<c:valAx><c:axId val="{ax2}"/>{scal}<c:delete val="{1 if hide_val else 0}"/><c:axPos val="{val_pos}"/>{grid}{vtitle}'
              f'<c:numFmt formatCode="{qa(ch.fmt)}" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>'
              f'<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>{_txpr(1000)}<c:crossAx val="{ax1}"/><c:crosses val="{"max" if horiz else "autoZero"}"/><c:crossBetween val="between"/></c:valAx>')
    legend = ""
    if len(ch.series) > 1:
        legend = f'<c:legend><c:legendPos val="t"/><c:overlay val="0"/>{_txpr(1000, "404040")}</c:legend>'
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace {NS}><c:date1904 val="0"/><c:roundedCorners val="0"/>'
            f'<c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/>{body}{cat_ax}{val_ax}<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>'
            f'{legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>'
            f'<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>{_txpr(1000)}'
            f'<c:externalData r:id="{rid}"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>')


def workbook_blob(ch: Chart) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.cell(1, 1, "")
    for j, (name, vals, _) in enumerate(ch.series, 2):
        ws.cell(1, j, name)
        for i, v in enumerate(vals, 2):
            if v is not None:
                ws.cell(i, j, v)
    for i, c in enumerate(ch.cats, 2):
        ws.cell(i, 1, str(c))
    ws.column_dimensions["A"].width = 32
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def insert(doc, ch: Chart, width_in=6.9):
    """Insert caption + native chart at the end of the document."""
    n = len(ch.cats)
    height = ch.height or (0.27 * n + 0.6 if ch.kind in ("barh", "stackh") else 2.8)
    height = min(max(height, 1.8), 7.0)
    pkg = doc.part.package
    idx = getattr(doc, "_nchart_n", 0) + 1
    doc._nchart_n = idx
    xlsx = Part(PackURI(f"/word/embeddings/Microsoft_Excel_Sheet{idx}.xlsx"), CT_XLSX, workbook_blob(ch), pkg)
    cpart = Part(PackURI(f"/word/charts/chart{idx}.xml"), CT_CHART, b"", pkg)
    rid_x = cpart.relate_to(xlsx, RT.PACKAGE)
    cpart._blob = chart_xml(ch, rid_x).encode("utf-8")
    rid = doc.part.relate_to(cpart, RT.CHART)
    if ch.title:
        from .design import exhibit
        exhibit(doc, ch.title)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(0), Pt(0)
    p.paragraph_format.keep_with_next = True  # the source line stays with its chart
    cx, cy = int(Inches(width_in)), int(Inches(height))
    drawing = parse_xml(
        '<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>'
        f'<wp:docPr id="{5000 + idx}" name="Chart {idx}" descr="{escape(ch.title or "Chart", {chr(34): "&quot;"})}"/><wp:cNvGraphicFramePr/>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
        f'<c:chart r:id="{rid}"/></a:graphicData></a:graphic></wp:inline></w:drawing>')
    p.add_run()._r.append(drawing)
    from .design import source
    source(doc, ch.note or "Source: Union Budget documents.")
