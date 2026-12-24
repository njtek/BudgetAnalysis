"""Find data points (amounts, percentages, dates) in text, and set the key part of a sentence in bold."""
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


MARK = re.compile(r"\*\*(.+?)\*\*")


def rich(paragraph, text: str, size=None, italic=False):
    """Add text to a paragraph. The part between ** marks is set bold: use it for the point of a sentence, once at
    most in a bullet, and never for a lone figure."""
    text = re.sub(r"(?<![\w.)\-])-(?=\d)", "\u2212", str(text))  # a true minus sign stays with its number at a line end
    for i, chunk in enumerate(MARK.split(text)):
        chunk = chunk.replace("**", "")
        if not chunk:
            continue
        r = paragraph.add_run(chunk)
        r.bold, r.italic = bool(i % 2), italic
        if size:
            r.font.size = Pt(size)
    return paragraph


def signal_color(text: str):
    w = str(text).split()[0].lower().strip(":,.") if str(text).split() else ""
    return SIGNAL.get(w)
