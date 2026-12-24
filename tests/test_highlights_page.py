import io

from docx import Document

from budget import analyst, highlights_page as HP, report
from test_report import PARSED


def test_third_person_and_no_para():
    t = analyst.third_person("I propose to reduce TCS rate to 2 percent. Our Government has done so. Jai Hind!")
    assert "reduce TCS" in t and t.startswith(("The Budget proposes to", "It is proposed to", "The Government plans to", "The Budget seeks to")) and " I " not in t and "Jai" not in t
    assert analyst.inr(2729036) == "27,29,036" and analyst.inr(-1234567) == "-12,34,567"


def test_derived_rows():
    p = {"items": {"capital_receipts": {"be_next": 100.0}, "disinvestment": {"be_next": 10.0}, "borrowings_other_liabilities": {"be_next": 60.0},
                   "revenue_deficit": {"be_next": 50.0}, "effective_revenue_deficit": {"be_next": 20.0}, "capital_expenditure": {"be_next": 70.0}}}
    v = HP.values(p)
    assert v["recovery_of_loans"]["be_next"] == 30.0 and v["grants_capital_assets"]["be_next"] == 30.0 and v["effective_capex"]["be_next"] == 100.0


def test_page_first_and_no_para_refs():
    hl = {"announcements": [{"para": 7, "text": "I propose to launch a mission for widgets with an outlay of Rs 5 crore over five years."}],
          "fiscal": [], "direct_tax": [], "indirect_tax": []}
    doc = report.build(2025, PARSED, {"sections": {}}, {2025: PARSED}, None, None, hl)
    d = Document(io.BytesIO(report.to_bytes(doc)))
    paras = [p.text for p in d.paragraphs if p.text.strip()]
    assert "Highlights" in paras[:12]
    body = "\n".join(paras)
    assert "Para 7" not in body and "launch a mission" in body
    assert any(len(t.rows[0].cells) > 1 and t.rows[0].cells[1].text.startswith("BE-FY26") for t in d.tables)


def test_apostrophes_and_clean_report():
    assert "India's engines" in analyst.third_person("Cities are India s engines of growth.")
    doc = report.build(2025, PARSED, {"sections": {}}, {2025: PARSED}, {"Nifty 50": "25000"}, None, None)
    d = Document(io.BytesIO(report.to_bytes(doc)))
    body = "\n".join(p.text for p in d.paragraphs)
    for bad in ("user-entered", "AI-generated", "keyword", "Check number", "API key", "Not found in source"):
        assert bad not in body
