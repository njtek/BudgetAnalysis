"""Highlight actual data points (amounts, percentages, rates, FY labels with numbers) in report text."""
import re

from docx.shared import Pt, RGBColor

ORANGE = RGBColor(0xC5, 0x5A, 0x11)
NAVY, BLUE, GREY = RGBColor(0x1F, 0x38, 0x88), RGBColor(0x24, 0x57, 0xC5), RGBColor(0x59, 0x59, 0x59)
UNIT = r"(?:\s?(?:lakh crore|lakh cr|crore|cr|billion|trillion|million|bn|mn|bps|basis points|percent|per cent|%))"
DATA = re.compile(
    r"(?:(?-i:Rs)\.?\s?|₹\s?|USD\s?|\$)\d[\d,]*(?:\.\d+)?" + UNIT + "?"
    r"|\d[\d,]*(?:\.\d+)?" + UNIT + r"(?!\w)"
    r"|\d{1,2}(?:st|nd|rd|th)? (?:January|February|March|April|May|June|July|August|September|October|November|December) \d{4}"
    r"|\b(?:FY|BE|RE)\s?\d{2}\b(?=[^.]{0,3}\d)" , re.I)
SIGNAL = {"positive": BLUE, "supportive": BLUE, "benefit": BLUE, "realistic": NAVY,
          "negative": ORANGE, "cautious": ORANGE, "adverse": ORANGE, "stretch": ORANGE,
          "mixed": BLUE, "watch": BLUE, "conservative": BLUE, "neutral": GREY}


def split(text: str) -> list[tuple[str, bool]]:
    """[(chunk, is_data)] covering the whole text."""
    out, pos = [], 0
    for m in DATA.finditer(text):
        s, e = m.span()
        if not re.search(r"\d", m.group()) or (e - s < 2 and not m.group().strip().startswith(("Rs", "₹"))):
            continue
        if s > pos:
            out.append((text[pos:s], False))
        out.append((text[s:e], True))
        pos = e
    if pos < len(text):
        out.append((text[pos:], False))
    return out


def rich(paragraph, text: str, size=None, bold=False, italic=False, color=None):
    """Add text to a paragraph; data points in bold navy."""
    text = re.sub(r"(?<![\w.)\-])-(?=\d)", "\u2212", str(text))  # a true minus sign stays with its number at a line end
    for chunk, is_data in split(text):
        r = paragraph.add_run(chunk)
        if size:
            r.font.size = Pt(size)
        r.italic = italic
        if is_data:
            r.bold, r.font.color.rgb = True, NAVY
        else:
            r.bold = bold
            if color is not None:
                r.font.color.rgb = color
    return paragraph


def signal_color(text: str):
    w = str(text).split()[0].lower().strip(":,.") if str(text).split() else ""
    return SIGNAL.get(w)
