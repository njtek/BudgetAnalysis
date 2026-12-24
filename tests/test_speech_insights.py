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


def test_theme_shift_and_match_with_money():
    cur, prev = I.theme_rates(NEW), I.theme_rates(OLD)
    k = "Manufacturing and technology"
    assert cur[k] > prev[k] and cur["Farms and villages"] < prev["Farms and villages"]
    mins = [{"name": "Ministry of Electronics and Information Technology", "re": 100.0, "be_next": 101.0},
            {"name": "Department of Rural Development", "re": 100.0, "be_next": 130.0}]
    read = {r["theme"]: r["read"] for r in I.words_and_money(cur, prev, mins, 0.08)}
    assert read == {k: "More words, slower money", "Farms and villages": "Quiet spending"}
    assert I.theme_rates("1. Too short.") == {}


def _heads(speeches):
    doc = report.build(2030, PARSED, {"sections": {}}, {2030: PARSED}, speech=speeches.get(2030), speeches=speeches)
    d = Document(io.BytesIO(report.to_bytes(doc)))
    return [p.text for p in d.paragraphs if p.style.name == "Heading 1"], "\n".join(p.text for p in d.paragraphs)


def test_section_works_for_any_budget_year():
    """A future year needs no code change: with last year's speech, without it, and before the speech is out."""
    heads, text = _heads({2029: OLD, 2030: NEW})
    assert "What the Speech Says" in heads and "FY31 against FY30" in text
    heads, text = _heads({2030: NEW})
    assert "What the Speech Says" in heads and "against FY30" not in text
    assert "What the Speech Says" not in _heads({2029: OLD})[0]
