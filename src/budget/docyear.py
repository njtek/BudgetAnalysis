"""Which Budget is a downloaded document from?

indiabudget.gov.in keeps the same URLs every year: until the new Budget is uploaded on 1 Feb they
still serve last year's PDFs, and afterwards last year's move to /budgetYYYY-YY/. So every download
is checked against the year we asked for. Years are FY start years (Budget Feb 2027 -> 2027).
"""
import re
from pathlib import Path

LABEL = r"(20\d\d)\s*[-\u2013\u2014]\s*(\d{4}|\d{2})\b"
HEADER = re.compile(r"\b(?:Receipt Budget|Expenditure Profile|Budget)\s*,?\s*" + LABEL, re.I)
PAGES = 8  # cover, contents and first tables carry the running header


def labels(text: str) -> list[int]:
    """FY start years of all well-formed labels (2027-28 or 2027-2028) in reading order."""
    return [int(a) for a, b in re.findall(LABEL, text) if (int(a) + 1) % 100 == int(b) % 100]


def of_text(text: str, key: str) -> int | None:
    """FY start year of the document, or None if the text does not say."""
    if key == "bag":  # the GDP footnote always covers the new Budget year; prose also names other years
        from . import gdp
        return max(gdp.extract(text.splitlines()), default=None)
    if key == "major_items":  # one table; its last column is the new Budget year
        return max(labels(text), default=None)
    m = HEADER.search(text)
    return int(m.group(1)) if m else None


def _text(path: Path, pages: int | None) -> str:
    from . import parse
    if path.suffix in (".xlsx", ".xls"):
        return "\n".join(parse.xlsx_lines(path))
    import pdfplumber
    with pdfplumber.open(path) as pdf:
        return "\n".join((p.extract_text() or "") for p in pdf.pages[:pages])


def mismatch(path: Path, key: str, year: int) -> str | None:
    """Reason the document is not from Budget `year`, or None if it fits or does not say."""
    try:
        text = _text(Path(path), None if key == "bag" else PAGES)
    except Exception as e:
        return f"unreadable file ({e})"
    found = of_text(text, key)
    if found is not None:
        return None if found == year else f"document is Budget {found}, not {year}"
    seen = labels(text)
    if seen and year not in seen:
        return f"document never mentions {year}-{(year + 1) % 100:02d}"
    return None


def same_figures(a: dict, b: dict) -> bool:
    """True if two parsed Budgets hold identical figures, i.e. one PDF saved under two years."""
    a, b = a.get("items", {}), b.get("items", {})
    common = [k for k in a if k in b]
    return len(common) >= 5 and all(a[k] == b[k] for k in common)
