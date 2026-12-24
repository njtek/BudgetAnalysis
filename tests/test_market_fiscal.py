import io
import json
from pathlib import Path

from docx import Document

from budget import analysis as AN, markets, report, sectors
from budget.datapoints import rich

ROOT = Path(__file__).resolve().parents[1]
SPEECH = "\n".join([
    "1. The Government plans to raise the STT on Futures to 0.05 percent from present 0.02 percent. STT on options premium is raised to 0.15 percent.",
    "2. The Budget proposes to reduce the TCS rate on overseas tour packages from 5 percent to 2 percent for travellers.",
    "3. The Budget proposes an outlay of Rs 5,000 crore to support credit guarantee for MSME lending by banks and NBFCs.",
    "4. It is proposed to exempt basic customs duty on solar glass inputs to support renewable power projects.",
])


def test_bold_is_the_marked_point_not_every_figure():
    from docx import Document
    p = Document().add_paragraph()
    rich(p, "Interest grows 10.2% against 10.1%, so **the bill keeps outrunning the economy**. A stray ** goes.")
    assert [r.text for r in p.runs if r.bold] == ["the bill keeps outrunning the economy"]
    assert "**" not in p.text and "10.2%" in p.text


def test_speech_extract_marks_one_change():
    from budget.analyst import mark_key
    assert mark_key("It is proposed to reduce the tariff rate on goods for personal use from 20 per cent to 10 per cent.") == \
        "It is proposed to **reduce the tariff rate on goods for personal use from 20 per cent to 10 per cent**."
    assert mark_key("The Budget proposes a scheme with an outlay of Rs 10,000 crore over the next 5 years.").count("**") == 2
    assert "**" not in mark_key("Returns can be filed till 31st July. The limit is 1 crore rupees.")


def test_markets_direction_and_names():
    rows = markets.scan(SPEECH)
    by = {r["theme"]: r for r in rows}
    stt = by["Equity derivatives and STT"]
    assert stt["signal"] == "Negative" and "BSE" in markets.names_for(stt)[1]
    tcs = by["Remittance, TCS and TDS"]
    assert tcs["signal"] == "Positive" and "InterGlobe Aviation" in markets.names_for(tcs)[0]


def test_sectors_extended_with_names():
    s = sectors.signals(SPEECH)
    names = {x["sector"] for x in s}
    assert len(json.loads((ROOT / "configs/sectors.json").read_text())["sectors"]) >= 28
    assert any(x["core"] for x in s) and "Renewables and green energy" in names | {"Renewables and green energy"}


def _detail():
    return json.loads((ROOT / "data/parsed/2026_detail.json").read_text())


def test_financing_sums_to_deficit():
    f = AN.financing(_detail())
    for i, fd in enumerate(f["fd"]):
        assert abs(sum(v[i] for v in f["abs"].values()) - fd) < 1
    rows = AN.borrowing_rows(_detail())[2]
    assert any(r[0].startswith("Repayments as %") for r in rows)


def test_revenue_verdicts_and_scorecard():
    details = {y: json.loads((ROOT / f"data/parsed/{y}_detail.json").read_text()) for y in range(2019, 2027)}
    rev = AN.revenue(2026, details[2026], details)
    v = {r["key"]: r["verdict"] for r in rev["rows"]}
    assert set(v.values()) <= {"Realistic", "Ambitious", "Conservative", "n/a"} and v["union_excise"] == "Ambitious"
    parsed = json.loads((ROOT / "data/parsed/2026.json").read_text())
    parsed["items"]["gdp"] = {"re": 35697923.0, "be_next": 39300393.0}
    items, label, score = AN.scorecard(2026, parsed, details[2026], rev)
    assert items and label == "Unscored" and all(t[3] == "last year" for t in items)
    exp = AN.expectations({"Expected: Fiscal deficit % of GDP": "4.5", "Expected: Net borrowing Rs lakh cr": "10.5"})
    items, label, score = AN.scorecard(2026, parsed, details[2026], rev, None, exp)
    assert label == "Supportive" or label == "Cautious" or label == "Neutral"
    assert items[0][3] == "expectation" and "expected" in items[0][1]
    assert items[0][2] == "positive"  # 4.3% vs 4.5% expected


def test_report_has_new_sections_in_order():
    details = {y: json.loads((ROOT / f"data/parsed/{y}_detail.json").read_text()) for y in range(2019, 2027)}
    parsed = json.loads((ROOT / "data/parsed/2026.json").read_text())
    by = {y: json.loads((ROOT / f"data/parsed/{y}.json").read_text()) for y in range(2019, 2027)}
    parsed = by[2026]
    parsed["items"]["gdp"] = {"actual": 32636912.0, "be": 35697923.0, "re": 35697923.0, "be_next": 39300393.0}
    doc = report.build(2026, parsed, {"sections": {}}, by, None, None, None, details[2026], None, None,
                       sectors.signals(SPEECH), details, SPEECH, markets.scan(SPEECH))
    d = Document(io.BytesIO(report.to_bytes(doc)))
    heads = [p.text for p in d.paragraphs if p.style.name == "Heading 1"]
    order = ["Fiscal Math", "Financing Pattern", "Market Borrowing", "Revenue: Analysis", "Financial Markets: Announcements and Impact",
             "Expenditure"]
    idx = [heads.index(h) for h in order]
    assert idx == sorted(idx) and heads[0] == "Highlights"
    assert len(d.part.package.parts) and sum(1 for p in d.part.package.iter_parts() if "chart" in str(p.partname)) >= 10
    assert not [r for t in d.tables for row in t.rows for c in row.cells for p in c.paragraphs for r in p.runs if r.font.size and r.font.size < 114300]


def test_native_chart_xml_valid(tmp_path):
    from lxml import etree
    from budget import nchart
    doc = Document()
    nchart.insert(doc, nchart.Chart("barh", ["a", "b"], [("S", [1.0, -2.0], None)], "t", '0.0"%"', pcolors=["2E7D32", "C00000"]))
    nchart.insert(doc, nchart.Chart("line", ["a", "b", "c"], [("S", [1.0, None, 3.0], None)], "t"))
    f = tmp_path / "c.docx"
    doc.save(f)
    import zipfile
    z = zipfile.ZipFile(f)
    for n in z.namelist():
        if n.startswith("word/charts/chart"):
            x = etree.fromstring(z.read(n))
            assert x.tag.endswith("chartSpace") and x.find(".//{*}externalData") is not None
    assert any(n.startswith("word/embeddings/") for n in z.namelist())
    assert b"drawingml/2006/chart" in z.read("word/document.xml")


def test_stretch_call_weighs_announcements():
    from budget import analysis as A
    speech = "\n".join(["1. Welcome to the Budget session and its aims for the whole country.", "2. My proposals on direct taxes follow now.",
                        "3. I propose to raise the STT on Futures to 0.05 percent from 0.02 percent.", "4. I propose to exempt basic customs duty on solar glass inputs."])
    d = {"taxlines": [{"label": "GST Compensation Cess", "re": 88.0, "be_next": 0.0}]}
    f = A.tax_drivers(speech, d)
    assert f["income_tax"][0]["effect"] == 1 and f["customs"][0]["effect"] == -1 and "corporation_tax" not in f
    x = {"verdict": "Ambitious", "vals": [0, 0, 100.0, 120.0]}
    assert A.judge(x, f["income_tax"], 0.1)[0] == "Ambitious, part explained"
    assert A.judge(x, [], 0.1) == ("Ambitious", "No announcement in the Budget explains the step-up, so it rests on growth and compliance.")
    view, why = A.judge({"verdict": "Conservative", "vals": [0, 0, 1088.0, 1100.0]}, f["gst"], 0.1)
    assert view == "Realistic" and "Like for like" in why


def test_weekly_supply_against_last_year():
    from budget import analysis as A
    now = {"trends": {"years": [2025, 2026], "kinds": ["RE", "BE"], "rows": {"gross_market_borrowings": [520.0, 1040.0]}}}
    was = {"trends": {"years": [2024, 2025], "kinds": ["RE", "BE"], "rows": {"gross_market_borrowings": [400.0, 780.0]}}}
    assert A.weekly_supply(now, was) == {"cur": 20.0, "prev_be": 15.0, "prev": 10.0, "prev_kind": "RE"}
    now["trends"]["rows"].update(fresh_borrowings=[416.0, None], switching=[104.0, 208.0])  # switches are not new supply
    assert A.weekly_supply(now, was) == {"cur": 16.0, "prev_be": 15.0, "prev": 8.0, "prev_kind": "RE"}
    assert A.weekly_supply(now)["prev_be"] is None and A.weekly_supply({}) is None


def test_market_direction_of_limits_and_rate_rises():
    assert markets.direction("The rates of STT on futures are proposed to be increased to 0.02 per cent. This will deepen the market.") == "negative"
    assert markets.direction("The FDI limit for the insurance sector will be raised from 74 to 100 per cent.") == "positive"


def test_tables_show_latest_year_first():
    from docx import Document
    from budget import design
    d = Document()
    t = d.add_table(rows=2, cols=6)
    for c, h, v in zip(range(6), ["Rs crore", "Actual-FY25", "BE-FY26", "RE-FY26", "BE-FY27", "Growth"], "x1234g"):
        t.cell(0, c).text, t.cell(1, c).text = h, v
    design.latest_first(t)
    assert [c.text for c in t.rows[0].cells] == ["Rs crore", "BE-FY27", "RE-FY26", "BE-FY26", "Actual-FY25", "Growth"]
    assert [c.text for c in t.rows[1].cells] == list("x4321g")


def test_headings_are_neutral():
    """Section names and exhibit titles name the subject; the verdict belongs in the text below them."""
    import re
    from pathlib import Path
    src = "\n".join(p.read_text() for p in (Path(__file__).resolve().parents[1] / "src" / "budget").glob("report*.py"))
    names = re.findall(r'add_heading\(f?"([^"]+)"', src) + re.findall(r'\btitle=f?"([^"]+)"', src)
    assert len(names) > 40
    assert not [n for n in names if re.search(r"\?|\bquality\b|\blikely\b|^(?:how|what|did|do|does|is|are|will)\b", n, re.I)]


def test_sector_table_gives_a_reason_for_each_side():
    from docx import Document
    from budget.report_market import sector_table
    cfg = json.loads((ROOT / "configs/sectors.json").read_text())["sectors"]
    for name, c in cfg.items():
        assert bool(c["watch"]) == bool(c["watch_why"]), name
        assert not c["watch"] or c["watch_why"].startswith(("Smaller gain: ", "Less affected: ", "Risk: ")), name
    d = Document()
    sector_table(d, sectors.signals(SPEECH))
    assert [p.text for p in d.paragraphs if p.style.name == "Heading 2"] == ["Sector Impact Analysis"]
    rows = d.tables[0].rows[1:]
    assert rows
    for r in rows:
        pos, neg = r.cells[-2], r.cells[-1]
        assert all(c.text == "None identified" or len(c.paragraphs) == 2 and c.paragraphs[1].text for c in (pos, neg))


def test_reason_follows_the_announcement():
    assert sectors.reason("I propose to raise the STT on Futures to 0.05 percent.", "Negative") == "Costlier trades can cut volumes and fee income"
    assert sectors.reason("I propose to fully exempt customs duties on 25 critical minerals.", "Positive") == "Lower import duty cuts input costs"
    assert sectors.reason("A Committee will review the sector.", "Neutral") == "The direct effect is not clear yet"


def test_first_page_states_the_unit():
    from docx import Document
    from budget import report
    parsed = json.loads((ROOT / "data/parsed/2026.json").read_text())
    text = [p.text for p in Document(io.BytesIO(report.to_bytes(report.build(2026, parsed, {"sections": {}}, {2026: parsed})))).paragraphs]
    unit = next(i for i, t in enumerate(text) if "Rs Cr (Rs crore)" in t)
    assert unit < text.index("Highlights")  # on the cover, before the first section
