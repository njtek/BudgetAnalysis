"""Expenditure of Major Items: parsing of every published layout, year-to-year grouping, and use in all three files."""
import json
import re
from pathlib import Path

import pytest

from budget import autofetch, detail, excel, major, norm, report, slides

ROOT = Path(__file__).resolve().parents[1]
FIX = ROOT / "tests/fixtures"
YEARS = range(2019, 2027)


def text(y):
    return (FIX / f"major_items_{y}.txt").read_text().splitlines()


@pytest.mark.parametrize("year", YEARS)
def test_each_budget_adds_up_and_is_stored(year):
    m = major.parse_lines(text(year))
    for c in major.COLS:
        assert abs(sum(r[c] for r in m["rows"] if not r.get("memo")) - m["total"][c]) <= 5
    assert json.loads((ROOT / f"data/parsed/{year}_detail.json").read_text())["major_items"] == m


def test_newest_table_matches_the_published_page():
    t = major.table({"major_items": major.parse_lines(text(2026))})
    assert [t["defence"][c] for c in major.COLS] == [450733, 491732, 567855, 594585]
    assert t["agriculture"]["be_next"] == 162671 and t["finance"]["re"] == 112175 and len(t) == 23


def test_split_and_wrapped_rows():
    t23, t24 = (major.table({"major_items": major.parse_lines(text(y))}) for y in (2023, 2024))
    assert t23["agriculture"]["be"] == 83521 + 68000  # PM-KISAN was shown apart that year
    assert "gst_fund" not in t23 and round(t24["reserve"]["re"]) == 45100 and round(t24["reserve"]["be_next"]) == -13990


def test_missed_row_is_refused():
    with pytest.raises(ValueError, match="do not add up"):
        major.parse_lines([l for l in text(2026) if not l.startswith("Defence")])
    assert major.parse_lines(["Budget at a Glance", "Pension 1 2 3 4"]) == {}


def test_new_line_in_a_future_budget_is_kept():
    ls = [re.sub(r"^Others .*", "Others 439093 482554 486000 555921\nSpace Economy 100 100 100 100", l) for l in text(2026)]
    m = major.parse_lines("\n".join(ls).splitlines())
    assert major.table({"major_items": m})["space_economy"]["label"] == "Space Economy"


def test_old_and_new_grouping_agree():
    """FY25 BE as printed in Budget FY25 (separate lines) and in Budget FY26 (folded into others)."""
    a, b = (major.merged({"major_items": major.parse_lines(text(y))}) for y in (2024, 2025))
    assert a["home"][3] == b["home"][1] and a["others"][3] == b["others"][1]


def test_saved_copy_without_the_table_gets_it_from_the_app(tmp_path):
    (tmp_path / "parsed").mkdir()
    (tmp_path / "parsed/2026_detail.json").write_text(json.dumps({"ministries": [{"name": "saved"}]}))
    d = detail.load(2026, tmp_path)
    assert d["ministries"] == [{"name": "saved"}] and d["major_items"]["rows"]


def _inputs(first=2024):
    parsed = {y: json.loads((ROOT / f"data/parsed/{y}.json").read_text()) for y in range(first, 2027)}
    for y, p in parsed.items():
        g = norm.gdp_cols(y)
        p["items"]["gdp"] = dict(zip(major.COLS, g))
    return parsed, {y: detail.load(y, ROOT / "data") for y in parsed}


def test_all_three_files_carry_every_item_with_gdp_share():
    parsed, details = _inputs()
    want = [r["label"] for r in details[2026]["major_items"]["rows"]]
    wb = excel.build_workbook(parsed, details=details)
    assert {c.value for c in wb["Major Items"]["A"]} >= {*want, "Grand Total", "Nominal GDP (reference)"}
    assert [c.value for c in wb["Major Items % of GDP"][4]][1:4] == ["FY27 BE", "FY26 RE", "FY25 Actual"]
    assert str(wb["Major Items % of GDP"]["B6"].value).startswith("=")
    doc = report.build(2026, parsed[2026], {"sections": {}}, parsed, detail=details[2026], details=details)
    t = next(t for t in doc.tables if len(t.rows) > 5 and t.rows[1].cells[0].text == "Pension" and "crore" in t.rows[0].cells[0].text)
    assert len(t.rows) == len(want) + 2 and [c.text for c in t.rows[2].cells][1] == "5,94,585" and "1.56%" in [c.text for c in t.rows[2].cells]  # 2022-23 base GDP
    prs = slides.build(2026, parsed[2026], parsed, details[2026], details)
    s = next(s for s in prs.slides if any(x.name == "Major items, first half" for x in s.shapes))
    n = sum(len(x.table.rows) - 1 for x in s.shapes if x.has_table)
    assert n == len(want) + 1  # nothing dropped for lack of room


@pytest.mark.parametrize("year", YEARS)
def test_slide_table_never_loses_rows(year):
    parsed, details = _inputs(min(year, 2024) if year < 2024 else 2024)
    prs = slides.build(year, parsed[year], {year: parsed[year]}, details[year], details)
    got = sum(len(x.table.rows) - 1 for s in prs.slides for x in s.shapes if x.has_table and x.name.startswith("Major items,"))
    assert got == len(major.table(details[year])) + 1


def test_fetch_job_reads_the_pdf_even_when_stored(monkeypatch):
    m = major.parse_lines(text(2026))
    monkeypatch.setattr(major, "read", lambda p: m)
    msg, bad = autofetch.major_check(Path("bag.pdf"), {"major_items": m}, 2026)
    assert not bad and "23 major items" in msg and "same as stored" in msg
    other = json.loads(json.dumps(m))
    other["rows"][1]["be"] += 1
    assert autofetch.major_check(Path("bag.pdf"), {"major_items": other}, 2026) == (msg.replace("same as stored", "different from stored: defence"), True)
    monkeypatch.setattr(major, "read", lambda p: {})
    assert autofetch.major_check(Path("bag.pdf"), {}, 2027)[1]
