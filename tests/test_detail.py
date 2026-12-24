from pathlib import Path

from budget import expprofile as E
from budget import receipts as R

FX = Path(__file__).parent / "fixtures"


def L(n):
    return (FX / n).read_text().splitlines()


def test_trends():
    t = R.parse_trends(L("rcpt_trends_2026.txt"))
    assert t["years"][0] == 2017 and t["years"][-1] == 2026 and t["kinds"][-1] == "BE"
    r = t["rows"]
    assert r["gross_market_borrowings"][-1] == 1970000 and r["fiscal_deficit"][-2] == 1558492
    assert r["repayments"][-1] == 796790 and r["switching"][-1] == 250000


def test_abstract():
    a = R.parse_abstract(L("rcpt_abstract_2026.txt"))
    assert a["gst"][3] == 1019020 and a["corporation_tax"][0] == 986766.59 and a["net_tax_revenue"][3] == 2866921.87


def test_ministries_and_schemes():
    d = E.parse_demands(L("stmt3_2026_part1.txt"))
    assert d[0]["demand"] == 1 and "Agriculture" in d[0]["name"] and d[0]["be_next"] == 130561.38
    s = E.parse_schemes(L("stmt4b_2026.txt"))
    kisan = next(x for x in s if "PM-Kisan" in x["name"])
    assert kisan["be_next"] == 63500.0
    css = E.parse_schemes(L("stmt4a_2026.txt"))
    assert any("Samagra Shiksha" in x["name"] and x["be_next"] == 42100.02 for x in css)


def test_subsidies():
    s = E.parse_subsidies(L("stmt7_subsidies_2026.txt"))
    assert s["majors"]["Food"]["be_next"] == 227629.0 and s["majors"]["Fertiliser"]["be"] == 167887.2


def test_report_with_detail(tmp_path):
    import io
    from docx import Document
    from budget import report
    from test_report import PARSED
    detail = {
        "trends": R.parse_trends(L("rcpt_trends_2026.txt")),
        "abstract": R.parse_abstract(L("rcpt_abstract_2026.txt")),
        "ministries": E.parse_demands(L("stmt3_2026_part1.txt")),
        "css": E.parse_schemes(L("stmt4a_2026.txt")), "cs_schemes": E.parse_schemes(L("stmt4b_2026.txt")),
        "subsidies": E.parse_subsidies(L("stmt7_subsidies_2026.txt")),
        "summary": E.parse_lines(L("stmt3_2026_part1.txt")),
    }
    bonds = {"summary": {"oil_bonds": {"hits": 1, "docs": ["speech"]}},
             "hits": [{"categories": ["oil_bonds"], "line": "Oil bonds Rs 100 crore", "doc": "speech"}]}
    doc = report.build(2026, PARSED, {"sections": {}}, {2025: PARSED, 2026: PARSED}, None, None, None, detail, bonds)
    d = Document(io.BytesIO(report.to_bytes(doc)))
    heads = [p.text for p in d.paragraphs if p.style.name == "Heading 2"]
    for h in ("Allocations by ministry",
              "Largest centrally sponsored schemes", "Subsidies", "Special bonds and securities"):
        assert h in heads, h


def test_bonds_section_lines():
    import io
    from docx import Document
    from budget import report_detail as RD
    d = Document()
    hits = [{"categories": ["sgb"], "line": "2.16 Interest on Sovereign Gold Bond Scheme 2015 1051.55 0 1051.55 1227.79 0 1227.79 1500 0 1500 2345.47 0 2345.47"}]
    RD.bonds_section(d, {"summary": {"sgb": {"hits": 1, "docs": ["eb_all"]}}, "hits": hits}, 2026)
    txt = "\n".join(p.text for p in d.paragraphs)
    assert "Interest on Sovereign Gold Bond Scheme 2015: BE FY27 Rs 2,345 crore" in txt


def test_gross_borrowing_leaves_out_switches():
    from budget import detail
    d = detail.without_switches({"trends": {"rows": R.parse_trends(L("rcpt_trends_2026.txt"))["rows"]}})
    r = d["trends"]["rows"]
    assert r["gross_market_borrowings"][-1] == 1720000 and r["repayments"][-1] == 546790
    assert r["gross_market_borrowings"][-1] - r["repayments"][-1] == r["net_market_borrowings"][-1]
    assert "switching" not in r and detail.without_switches(d)["trends"]["rows"]["repayments"][-1] == 546790
