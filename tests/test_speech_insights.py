import io

from docx import Document

from budget import report, speech_insights as I

KEYS = ["fiscal_deficit", "revenue_deficit", "total_expenditure", "capital_expenditure", "interest_payments", "revenue_receipts", "tax_revenue_net"]
PARSED = {"items": {k: {"actual": 900.0, "be": 1000.0, "re": 1100.0, "be_next": 1200.0} for k in KEYS}, "missing": []}

FILL = "The Budget supports growth in every region and builds capacity for the coming decade with steady reform. " * 4
OLD = "\n".join(f"{i}. Farmers and rural villages come first, with credit for crops. {FILL}" for i in range(1, 9))
NEW = """1. Semiconductor manufacturing and electronics lead the plan. {f}
2. I propose a Chip Growth Fund with an outlay of 10,000 crore over 5 years. {f}
3. The outlay for the Rural Roads Mission is being raised from Rs 2,000 crore to Rs 6,000 crore. {f}
4. We will map city economic regions (CER). An allocation of 5000 crore per CER is proposed. {f}
5. The fiscal deficit and market borrowing are estimated at 11.7 lakh crore. {f}
6. The limit for the fund disclosure scheme is proposed to be 100 crore. {f}
7. Technology and manufacturing of electronics will grow. {f}
""".format(f=FILL)


def test_money_named():
    got = {r["name"]: r["crore"] for r in I.money(NEW)}
    assert got == {"Chip Growth Fund": 10000, "Rural Roads Mission": 6000, "City economic regions (CER)": 5000}


DETAIL = {"cs_schemes": [{"name": "Chip-Growth Fund CENTRAL SECTOR SCHEMES", "actual": 0, "be": 0, "re": 0, "be_next": 500.0},
                         {"name": "Rural Roads Mission", "actual": 900.0, "be": 2000.0, "re": 500.0, "be_next": 2400.0}]}


def test_announced_money_against_provision():
    got = {a["name"]: a for a in I.funded(NEW, DETAIL)}
    assert got["Chip Growth Fund"]["be"] == 500.0 and got["Chip Growth Fund"]["years"] == 5 and "against 20%" in got["Chip Growth Fund"]["read"]
    assert got["Rural Roads Mission"]["read"].startswith("Substantial first-year funding")
    assert got["City economic regions (CER)"]["be"] is None
    kept = I.follow_through(NEW, DETAIL)
    assert {k["name"]: k["used"] for k in kept} == {"Chip Growth Fund": None, "Rural Roads Mission": 0.25}
    assert [k["read"] for k in kept if k["used"]] == ["Barely started; provision raised"]


def test_long_dated_and_delivery():
    t = "1. I propose a tax holiday till 2040 for new plants. Text follows here.\n2. Exemption from duty for 2 years is proposed.\n3. The GDP will grow till 2047.\n"
    assert [(r["para"], r["years"]) for r in I.long_dated(t, 2030)] == [(1, 10)]


def _heads(speeches):
    doc = report.build(2030, PARSED, {"sections": {}}, {2030: PARSED}, speech=speeches.get(2030), speeches=speeches, detail=DETAIL)
    d = Document(io.BytesIO(report.to_bytes(doc)))
    return [p.text for p in d.paragraphs if p.style.name == "Heading 1"], "\n".join(p.text for p in d.paragraphs)


def test_section_works_for_any_budget_year():
    """A future year needs no code change: with last year's speech, without it, and before the speech is out."""
    heads, text = _heads({2029: NEW, 2030: NEW})
    assert "Budget Speech: Analysis" in heads and "Track record." in text
    heads, text = _heads({2030: NEW})
    assert "Budget Speech: Analysis" in heads and "Track record." not in text
    assert "Budget Speech: Analysis" not in _heads({2029: OLD})[0]
