import io
import json
import re
from pathlib import Path

import pytest
from pptx import Presentation

from budget import detail, quality, slides

DATA = Path(__file__).resolve().parents[1] / "data" / "parsed"
KEYS = ["fiscal_deficit", "revenue_deficit", "primary_deficit", "total_expenditure", "capital_expenditure", "interest_payments", "revenue_receipts", "tax_revenue_net"]
SPEECH = "\n".join([
    "1. I propose a Chip Growth Fund with an outlay of Rs 10,000 crore over 5 years. " + "Growth reaches every region. " * 5,
    "2. The outlay for the Rural Roads Mission is proposed to be raised to Rs 6,000 crore. " + "Growth reaches every region. " * 5,
    "3. I propose a Clean Ports Scheme with an outlay of Rs 3,000 crore. " + "Growth reaches every region. " * 5,
    "4. I propose to reduce TCS on overseas tours from 5 per cent to 2 per cent. " + "Growth reaches every region. " * 5])


@pytest.fixture(autouse=True)
def _gdp():
    old = detail.gdp_table()
    yield
    detail.set_gdp(old)


def _real(year, first=2019, shift=0):
    """Stored data for a Budget, optionally relabelled as a later year."""
    by, det = {}, {}
    for y in range(first, year + 1):
        by[y + shift] = json.loads((DATA / f"{y}.json").read_text())
        p = DATA / f"{y}_detail.json"
        det[y + shift] = json.loads(p.read_text()) if p.exists() else {}
        if shift and det[y + shift].get("trends"):
            det[y + shift]["trends"]["years"] = [x + shift for x in det[y + shift]["trends"]["years"]]
    gdp = {y + shift: v for y, v in detail.gdp_table().items()}
    detail.set_gdp(gdp)
    for y, p in by.items():
        p["items"]["gdp"] = {c: gdp[f] for c, f in (("actual", y - 2), ("be", y - 1), ("re", y - 1), ("be_next", y)) if f in gdp}
    return by, det


def _open(prs):
    return Presentation(io.BytesIO(slides.to_bytes(prs)))


def _text(p):
    out = []
    for s in p.slides:
        for x in s.shapes:
            if x.has_text_frame:
                out.append(x.text_frame.text)
            if x.has_table:
                out += [c.text for r in x.table.rows for c in r.cells]
    return "\n".join(out)


def test_slides_carry_cards_icons_and_a_reading():
    by, det = _real(2026)
    p = _open(slides.build(2026, by[2026], by, det[2026], det, SPEECH))
    body = [s for s in p.slides if any(x.name.startswith("Strip") or x.has_text_frame and x.text_frame.text == "Our read" for x in s.shapes)]
    assert len(body) >= 12
    assert sum(any(x.name.startswith("Card ") for x in s.shapes) for s in body) >= 10
    assert sum(any(x.name.startswith("Icon ") for x in s.shapes) for s in body) == len(body)


def _check_layout(p):
    for i, s in enumerate(p.slides, 1):
        assert s.shapes.title.text_frame.text, i
        for x in s.shapes:
            assert x.left >= 0 and x.top >= 0 and x.left + x.width <= p.slide_width and x.top + x.height <= p.slide_height, (i, x.name)


def test_full_deck_has_native_charts_and_latest_year_first():
    by, det = _real(2026)
    p = _open(slides.build(2026, by[2026], by, det[2026], det, SPEECH))
    _check_layout(p)
    assert len(p.slides) >= 14
    assert sum(x.has_chart for s in p.slides for x in s.shapes) >= 8
    t = next(x.table for s in p.slides for x in s.shapes if x.name == "Budget arithmetic")
    assert [c.text for c in t.rows[0].cells][1:5] == ["BE-FY27", "RE-FY26", "BE-FY26", "Actual-FY25"]
    text = _text(p)
    assert "Chip Growth Fund" in text and "nan" not in text.lower().split() and not re.search(r"\bNone\b(?! of)", text)


def test_next_budget_needs_no_code_change():
    by, det = _real(2026, shift=1)
    p = _open(slides.build(2027, by[2027], by, det[2027], det))
    _check_layout(p)
    text = _text(p)
    assert "Union Budget FY28" in text and "BE-FY28" in text and "BE-FY27" in text
    assert "Speech was not loaded" in text


def test_only_budget_at_a_glance():
    items = {k: {"actual": 900.0, "be": 1000.0, "re": 1100.0, "be_next": 1200.0} for k in KEYS}
    p = _open(slides.build(2031, {"items": items, "missing": []}, sections={"executive_summary": "AI **note**"}))
    _check_layout(p)
    assert p.slides[1].notes_slide.notes_text_frame.text == "AI note"
    assert len(_open(slides.build(2031, {"items": {}, "missing": []})).slides) >= 2


def test_misread_past_budget_is_not_charted():
    """A past table shifted by one column keeps only its own Budget Estimate in the history."""
    by, _ = _real(2026)
    for row in by[2024]["items"].values():
        row.update(actual=row["be"], be=row["re"])
    ok = quality.trusted(by, 2026)
    assert set(ok[2024]["items"]["total_expenditure"]) == {"be_next"} and "actual" in ok[2026]["items"]["total_expenditure"]


def test_speech_proposal_becomes_short_instruction():
    d = slides.Deck(2031, {"items": {}}, {}, {}, {}, SPEECH, None, None, None, None, None, None, None)
    assert d.action(4) == "Reduce TCS on overseas tours from 5% to 2%"


def test_footers_are_powerpoint_fields_and_bars_keep_their_labels_clear():
    by, det = _real(2026)
    p = _open(slides.build(2026, by[2026], by, det[2026], det, SPEECH))
    kinds = [{x.element.ph.get("type") for x in s.placeholders} for s in p.slides]
    assert all("ftr" in k for k in kinds) and all({"dt", "sldNum"} <= k for k in kinds[1:])
    assert all("ftr" in {x.element.ph.get("type") for x in l.placeholders} for l in p.slide_layouts)
    for c in (x.chart for s in p.slides for x in s.shapes if x.has_chart):
        xml = c._chartSpace.xml
        assert all("invertIfNegative" in d for d in xml.split("<c:dPt>")[1:])  # else PowerPoint draws negative bars hollow
        plot = c.plots[0]
        if type(plot).__name__ == "BarPlot" and plot.overlap != 100:
            top = max(v for q in plot.series for v in q.values if v is not None)
            assert c.value_axis.maximum_scale > top * 1.02 or top <= 0
