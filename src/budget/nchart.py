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

PAL = ["2F56B0", "C55A11", "5B9BD5", "D99A2B", "8F6BC9", "8C96A3"]  # checked for colour-blind separation
GREY, GRID, INK = "6B7280", "E8EBF0", "374151"
SZ = 800  # chart text, hundredths of a point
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
    gap: int | None = None         # space between columns, % of a column
    total: str = ""                # stack only: name for the column total printed above each bar
    extra: dict = field(default_factory=dict)


def qa(x):
    return escape(x, {'"': "&quot;"})


def _col(i):
    return chr(ord("A") + i)


def _fill(hexv):
    return f'<a:solidFill><a:srgbClr val="{hexv}"/></a:solidFill>'


def _txpr(sz=SZ, color=GREY, bold=False, rot=None):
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


def _on(color):
    """Label ink that stays readable on a bar of this colour."""
    r, g, b = (int(color[i:i + 2], 16) for i in (0, 2, 4))
    return "FFFFFF" if 0.299 * r + 0.587 * g + 0.114 * b < 165 else INK


def _reach(ch):
    """Height of the tallest stack, or the largest value."""
    if ch.kind in ("stack", "stackh"):
        return max((sum(max(vs[k] or 0, 0) for _, vs, _ in ch.series) for k in range(len(ch.cats))), default=0)
    return max((abs(v) for _, vs, _ in ch.series for v in vs if v is not None), default=0)


def _labelled(ch):
    """Whether every bar carries its value: automatic when the bars leave room for the numbers."""
    if ch.labels is not None:
        return ch.labels
    n = len(ch.cats)
    if ch.kind == "line":
        return len(ch.series) == 1 and n <= 12
    return n <= 12 if ch.kind == "stack" else True if ch.kind in ("barh", "stackh") else n * len(ch.series) <= 24


_NOBOX = '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>'


def _ser_xml(i, name, vals, color, ch, n, line):
    cat = (f'<c:cat><c:strRef><c:f>Sheet1!$A$2:$A${n + 1}</c:f><c:strCache>{_strcache(ch.cats)}</c:strCache></c:strRef></c:cat>')
    val = (f'<c:val><c:numRef><c:f>Sheet1!${_col(i + 1)}$2:${_col(i + 1)}${n + 1}</c:f><c:numCache>{_numcache(vals, ch.fmt)}</c:numCache></c:numRef></c:val>')
    tx = f'<c:tx><c:strRef><c:f>Sheet1!${_col(i + 1)}$1</c:f><c:strCache>{_strcache([name])}</c:strCache></c:strRef></c:tx>'
    stacked = ch.kind in ("stack", "stackh")
    fmt = f'<c:numFmt formatCode="{qa(ch.fmt)}" sourceLinked="0"/>'
    last = max((k for k, v in enumerate(vals) if v is not None), default=None)
    dl = ""
    if _labelled(ch):
        pos = "ctr" if stacked else "t" if line else "outEnd"
        small = _reach(ch) * (0.1 if any((v or 0) < 0 for v in vals) or n > 6 else 0.08)  # thinner segments cannot hold a number
        drop = "".join(f'<c:dLbl><c:idx val="{k}"/><c:delete val="1"/></c:dLbl>' for k, v in enumerate(vals) if v is not None and abs(v) < small) if stacked else ""
        dl = f'<c:dLbls>{drop}{fmt}{_NOBOX}{_txpr(SZ, _on(color) if stacked else INK)}<c:dLblPos val="{pos}"/>{_dlbl_flags(1)}</c:dLbls>'
    elif line and last is not None:  # label the last point only
        dl = (f'<c:dLbls><c:dLbl><c:idx val="{last}"/>{fmt}{_NOBOX}'
              f'{_txpr(SZ, INK, True)}<c:dLblPos val="{_end_pos(ch, i, last)}"/>{_dlbl_flags(1)}</c:dLbl>{_NOBOX}{_flags0()}</c:dLbls>')
    if line:
        sp = f'<c:spPr><a:ln w="22225" cap="rnd">{_fill(color)}<a:round/></a:ln></c:spPr>'
        mk = '<c:marker><c:symbol val="none"/></c:marker>'
        dpt = ""
        if last is not None:
            dpt = (f'<c:dPt><c:idx val="{last}"/><c:marker><c:symbol val="circle"/><c:size val="6"/><c:spPr>{_fill(color)}<a:ln w="9525">{_fill("FFFFFF")}</a:ln></c:spPr></c:marker>'
                   f'<c:bubble3D val="0"/></c:dPt>')
        return f'<c:ser><c:idx val="{i}"/><c:order val="{i}"/>{tx}{sp}{mk}{dpt}{dl}{cat}{val}<c:smooth val="0"/></c:ser>'
    edge = f'<a:ln w="9525">{_fill("FFFFFF")}</a:ln>' if stacked else '<a:ln><a:noFill/></a:ln>'  # white hairline between segments
    sp = f'<c:spPr>{_fill(color)}{edge}</c:spPr>'
    dpt = ""
    if ch.pcolors and len(ch.series) == 1:
        dpt = "".join(f'<c:dPt><c:idx val="{k}"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/><c:spPr>{_fill(c)}<a:ln><a:noFill/></a:ln></c:spPr></c:dPt>' for k, c in enumerate(ch.pcolors))
    return f'<c:ser><c:idx val="{i}"/><c:order val="{i}"/>{tx}{sp}<c:invertIfNegative val="0"/>{dpt}{dl}{cat}{val}</c:ser>'


def _totals(ch):
    return [sum(vs[k] or 0 for _, vs, _ in ch.series) for k in range(len(ch.cats))]


def _total_xml(ch, n, axes):
    """Column totals above a stack: an invisible line that carries only the labels."""
    i, vals = len(ch.series), _totals(ch)
    return (f'<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/><c:ser><c:idx val="{i}"/><c:order val="{i}"/>'
            f'<c:tx><c:strRef><c:f>Sheet1!${_col(i + 1)}$1</c:f><c:strCache>{_strcache([ch.total])}</c:strCache></c:strRef></c:tx>'
            f'<c:spPr><a:ln w="9525"><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="none"/></c:marker>'
            f'<c:dLbls><c:numFmt formatCode="{qa(ch.fmt)}" sourceLinked="0"/>{_NOBOX}{_txpr(SZ, INK, True)}<c:dLblPos val="t"/>{_dlbl_flags(1)}</c:dLbls>'
            f'<c:cat><c:strRef><c:f>Sheet1!$A$2:$A${n + 1}</c:f><c:strCache>{_strcache(ch.cats)}</c:strCache></c:strRef></c:cat>'
            f'<c:val><c:numRef><c:f>Sheet1!${_col(i + 1)}$2:${_col(i + 1)}${n + 1}</c:f><c:numCache>{_numcache(vals, ch.fmt)}</c:numCache></c:numRef></c:val>'
            f'<c:smooth val="0"/></c:ser><c:marker val="1"/>{axes}</c:lineChart>')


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
        overlap = '<c:overlap val="100"/>' if stacked else '<c:overlap val="-8"/>'
        gap = "65" if horiz else str(ch.gap) if ch.gap else "80" if stacked and n > 6 else "150" if stacked else "60" if n > 6 else "90"
        body = (f'<c:barChart><c:barDir val="{"bar" if horiz else "col"}"/><c:grouping val="{grouping}"/><c:varyColors val="0"/>{sers}'
                f'<c:gapWidth val="{gap}"/>{overlap}<c:axId val="{ax1}"/><c:axId val="{ax2}"/></c:barChart>')
        if ch.total and ch.kind == "stack":
            body += _total_xml(ch, n, f'<c:axId val="{ax1}"/><c:axId val="{ax2}"/>')
    rot = -2700000 if (not horiz and n > 14) else 0 if not horiz else None
    cat_pos, val_pos = ("l", "b") if horiz else ("b", "l")
    orient = "maxMin" if horiz else "minMax"
    scal = '<c:scaling><c:orientation val="minMax"/>' + (f'<c:max val="{ch.vmax}"/>' if ch.vmax is not None else "") + (f'<c:min val="{ch.vmin}"/>' if ch.vmin is not None else "") + '</c:scaling>'
    hide_val = _labelled(ch) and not (ch.kind == "stack" and not ch.total)  # the numbers are on the bars
    grid = "" if hide_val else f'<c:majorGridlines><c:spPr><a:ln w="6350">{_fill(GRID)}</a:ln></c:spPr></c:majorGridlines>'
    cat_ax = (f'<c:catAx><c:axId val="{ax1}"/><c:scaling><c:orientation val="{orient}"/></c:scaling><c:delete val="0"/><c:axPos val="{cat_pos}"/>'
              f'<c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/>'
              f'<c:spPr><a:ln w="6350">{_fill("C3C9D3")}</a:ln></c:spPr>{_txpr(SZ, INK, rot=rot)}'
              f'<c:crossAx val="{ax2}"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>')
    val_ax = (f'<c:valAx><c:axId val="{ax2}"/>{scal}<c:delete val="{1 if hide_val else 0}"/><c:axPos val="{val_pos}"/>{grid}'
              f'<c:numFmt formatCode="{qa(ch.fmt)}" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>'
              f'<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>{_txpr(SZ)}<c:crossAx val="{ax1}"/><c:crosses val="{"max" if horiz else "autoZero"}"/><c:crossBetween val="between"/></c:valAx>')
    legend = ""
    if len(ch.series) > 1:
        hide = f'<c:legendEntry><c:idx val="{len(ch.series)}"/><c:delete val="1"/></c:legendEntry>' if ch.total and ch.kind == "stack" else ""
        legend = f'<c:legend><c:legendPos val="t"/>{hide}<c:overlay val="0"/>{_txpr(SZ, INK)}</c:legend>'
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace {NS}><c:date1904 val="0"/><c:roundedCorners val="0"/>'
            f'<c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/>{body}{cat_ax}{val_ax}<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>'
            f'{legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>'
            f'<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>{_txpr(SZ)}'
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
    if ch.total and ch.kind == "stack":
        ws.cell(1, len(ch.series) + 2, ch.total)
        for i, v in enumerate(_totals(ch), 2):
            ws.cell(i, len(ch.series) + 2, v)
    for i, c in enumerate(ch.cats, 2):
        ws.cell(i, 1, str(c))
    ws.column_dimensions["A"].width = 32
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def insert(doc, ch: Chart, width_in=6.9):
    """Insert caption + native chart at the end of the document."""
    n = len(ch.cats)
    height = ch.height or (0.235 * n + (0.55 if len(ch.series) > 1 else 0.25) if ch.kind in ("barh", "stackh") else 2.6)
    height = min(max(height, 1.3), 7.0)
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
        unit = ch.axis_title
        exhibit(doc, ch.title + (f" ({unit})" if unit and "(" not in ch.title and "%" not in ch.title else ""))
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
