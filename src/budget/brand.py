"""Brand placeholders for the Word report: a logo picture and a brand name the reader replaces in Word.

Every brand name is a content control bound to the file's Company property, so typing it once
(on the cover, in a header or a footer) changes it on every page."""
import io
from xml.sax.saxutils import escape

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches

NAME = "[Your brand name]"
_EXT = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
_CT = "application/vnd.openxmlformats-officedocument.extended-properties+xml"
_STORE = "{6668398D-A668-4E3E-A5EB-62B293D839F1}"  # Word's fixed id for the extended properties


def _control(run, alias, body):
    """Wrap a run in a content control."""
    sdt = parse_xml(f'<w:sdt {nsdecls("w")}><w:sdtPr><w:alias w:val="{alias}"/><w:tag w:val="{alias.lower().replace(" ", "_")}"/>{body}</w:sdtPr><w:sdtContent/></w:sdt>')
    run._r.addprevious(sdt)
    sdt.find(qn("w:sdtContent")).append(run._r)


def name(run):
    """Turn a run into the editable brand name."""
    run.text = NAME
    _control(run, "Brand name", f'<w:dataBinding w:prefixMappings="xmlns:ns0=\'{_EXT}\'" w:xpath="/ns0:Properties[1]/ns0:Company[1]" w:storeItemID="{_STORE}"/><w:text/>')


def _logo_png():
    from PIL import Image, ImageDraw, ImageFont
    w, h = 840, 264
    im = Image.new("RGB", (w, h), "#F3F5FA")
    d = ImageDraw.Draw(im)
    for x in range(0, w, 36):
        for y in (0, h - 6):
            d.rectangle((x, y, x + 20, y + 5), fill="#9DB5E0")
    for y in range(0, h, 36):
        for x in (0, w - 6):
            d.rectangle((x, y, x + 5, y + 20), fill="#9DB5E0")
    d.text((w / 2, h / 2), "YOUR LOGO", fill="#7F8FB5", font=ImageFont.load_default(76), anchor="mm")
    b = io.BytesIO()
    im.save(b, "PNG")
    b.seek(0)
    return b


def logo(paragraph):
    """Placeholder logo; in Word, click it to choose a picture."""
    run = paragraph.add_run()
    pic = run.add_picture(_logo_png(), width=Inches(1.75))
    pic._inline.docPr.set("descr", "Brand logo placeholder")
    _control(run, "Brand logo", "<w:picture/>")


def set_company(doc, value=NAME):
    """Store the brand name in the Company property that the controls read."""
    pkg = doc.part.package
    blob = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="{_EXT}">'
            f"<Application>Microsoft Office Word</Application><Company>{escape(value)}</Company></Properties>").encode()
    for rel in pkg.rels.values():
        if rel.reltype == RT.EXTENDED_PROPERTIES:
            rel.target_part._blob = blob
            return
    pkg.relate_to(Part(PackURI("/docProps/app.xml"), _CT, blob, pkg), RT.EXTENDED_PROPERTIES)
