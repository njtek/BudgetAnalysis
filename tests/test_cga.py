import copy
import json
from datetime import date
from pathlib import Path

import pytest

from budget import cga, persist
from budget.excel import build_workbook
from budget.excel_cga import ROWS

DATA = Path(__file__).resolve().parents[1] / "data" / "parsed"


def _page(fy, n, base=100, only=None):
    """CGA-like page: cumulative figures, with a number split by Word markup and a footnote naming a month."""
    def table(title, k):
        rows = ""
        for m, name in enumerate(cga.MONTHS):
            a, b = k * base, k * (m + 1) * base
            digits = f"{b}"[0] + "</span><span lang=EN>" + f"{b}"[1:]
            cur = f"<td>{a}</td><td><span>{digits}</span></td>" if m < n else "<td>&nbsp;</td><td></td>"
            rows += f"<tr><td>{name}{' (Prov.)' if m == 11 else ''}</td>{cur}<td>{a}</td><td>{b}</td></tr>"
        return (f"<p>Monthly Trend</p><p>{title}</p><table><tr><td>Months</td><td>{fy}-{(fy + 1) % 100:02d}</td><td>{fy - 1}-{fy % 100:02d}</td></tr>"
                f"<tr><td>Monthly</td><td>Year to date</td></tr>{rows}</table><p>* Customs for July 2017 include 21,377</p>")
    if only == "tax":
        names = ["GROSS TAX REVENUE", "CORPORATE TAX", "TAXES ON INCOME OTHER THAN CORPORATE TAX", "SECURITIES TRANSACTION TAX", "CUSTOMS",
                 "CENTRAL GOODS AND SERVICES TAX", "UT GOODS AND SERVICE TAX", "UNION EXCISE DUTIES", "ASSIGNMENT TO STATES"]
        return "".join(table(f"Tax Revenue (Net) ({t}){'*' if 'STATES' in t else ''} (refer to details of Item No.2 of At A Glance)", 1) for t in names)
    size = {1: 5, 2: 3, 3: 2, 4: 1, 5: 1, 6: 0, 7: 6, 8: 7, 9: 2, 10: 3, 11: 1, 12: 10, 13: 4, 14: 2, 15: 2}
    return "".join(table(f"ITEM (refer to item No.{i} of At A Glance)", k) for i, k in size.items())


def _get(fy, n):
    glance, tax = cga.urls(fy, n)
    return {glance: _page(fy, n), tax: _page(fy, n, only="tax")}.get


def test_reads_split_numbers_and_adds_up_shared_lines():
    t = cga.tables(_page(2026, 7, only="tax"))
    assert t[2026]["customs"][6] == 700 and t[2026]["customs"][7] is None and t[2025]["customs"][11] == 1200
    assert t[2026]["income_tax"][6] == 1400  # income tax + securities transaction tax
    assert t[2026]["gst"][6] == 700  # Union Territory GST left out, as in the Budget


def test_update_finds_latest_month_and_keeps_history():
    old = {"fy": 2025, "months": 12, "ytd": {"2020": {"revenue_receipts": [1.0] * 12}}}
    new = cga.update(old, date(2026, 12, 24), _get(2026, 7))  # November not out yet
    assert (new["fy"], new["months"]) == (2026, 7) and set(new["ytd"]) == {"2020", "2025", "2026"}
    assert cga.update(old, date(2026, 5, 31), _get(2025, 12))["months"] == 12  # full year, published end of May
    assert cga.update(old, date(2026, 12, 24), lambda u: None) is None
    assert cga.urls(2025, 12)[0].endswith("/32026/DTL12526.HTM") and cga.urls(2026, 9)[1].endswith("/122026/DTL32627.HTM")


def test_misread_page_is_refused():
    page = _get(2026, 7)
    with pytest.raises(ValueError, match="does not add up"):  # two tables swapped
        cga.update(None, date(2026, 11, 30), lambda u: page(u) and page(u).replace("No.8 ", "No.0 ").replace("No.9 ", "No.8 ").replace("No.0 ", "No.9 "))
    with pytest.raises(ValueError, match="missing"):
        cga.update(None, date(2026, 11, 30), lambda u: page(u) and page(u).replace("(CUSTOMS)", "(SOMETHING NEW)"))


@pytest.fixture(scope="module")
def stored():
    return json.loads((DATA / "cga.json").read_text())


def test_stored_accounts_are_sound_and_match_the_budget(stored):
    ytd = {int(y): v for y, v in stored["ytd"].items()}
    assert cga.problems(ytd) == []
    actual = json.loads((DATA / "2026_detail.json").read_text())["abstract"]  # FY25 actuals printed in the FY27 Budget
    for k in ("gross_tax_revenue", "corporation_tax", "income_tax", "gst", "customs", "union_excise", "states_share"):
        assert ytd[2024][k][11] == pytest.approx(actual[k][0], abs=2)


def _books():
    return ({y: json.loads((DATA / f"{y}.json").read_text()) for y in (2025, 2026)},
            {2026: json.loads((DATA / "2026_detail.json").read_text())})


def _cell(ws, key, head):
    col = next(c.column for c in ws[5] if c.value and str(c.value).startswith(head))
    return ws.cell(ROWS[key], col).value


def test_sheets_before_the_next_budget(stored):
    parsed, details = _books()
    wb = build_workbook(parsed, details=details, accounts=stored)
    names = wb.sheetnames
    assert names[names.index("CGA vs Budget"):][:3] == ["CGA vs Budget", "CGA Seasonality", "CGA Monthly"]
    ws = wb["CGA vs Budget"]
    assert _cell(ws, "corporation_tax", "BE FY") == 1231000.0 and _cell(ws, "total_non_debt_receipts", "BE FY") == 3651547.0
    assert _cell(ws, "corporation_tax", "Full-year estimate").startswith("=") and _cell(ws, "fiscal_deficit", "Reading") == "Indicative only"
    assert _cell(ws, "corporation_tax", "How estimated") == "So far ÷ usual share"
    assert _cell(ws, "total_expenditure", "How estimated") == "Revenue + capital expenditure"
    assert "FY21" not in [c.value for c in wb["CGA Seasonality"][5]]  # pandemic year
    links = [c.hyperlink.location for s in wb for row in s.iter_rows() for c in row if c.hyperlink]
    assert all(wb[k.rsplit("!", 1)[0].strip("'")][k.rsplit("!", 1)[1]].value is not None for k in links)


def test_next_budget_judges_revised_estimates(stored):
    parsed, details = _books()
    wb = build_workbook({**parsed, 2027: parsed[2026]}, details={**details, 2027: details[2026]}, accounts=stored)
    ws = wb["CGA vs Budget"]
    assert _cell(ws, "corporation_tax", "RE FY27") == 1109000.0 and _cell(ws, "corporation_tax", "BE FY28") == 1231000.0
    # only Budget at a Glance is out: totals are still judged
    ws = build_workbook({**parsed, 2027: parsed[2026]}, details=details, accounts=stored)["CGA vs Budget"]
    assert _cell(ws, "revenue_receipts", "RE FY27") == 3342323.0 and _cell(ws, "corporation_tax", "RE FY27") is None


@pytest.mark.parametrize("n", [1, 12])
def test_first_and_last_month(stored, n):
    data = copy.deepcopy(stored)
    data["months"] = n
    data["ytd"]["2026"] = {k: [x if m < n else None for m, x in enumerate(v)] for k, v in data["ytd"]["2025"].items()}
    parsed, details = _books()
    wb = build_workbook(parsed, details=details, accounts=data)
    assert _cell(wb["CGA vs Budget"], "corporation_tax", "Reading") == "Too early to judge" if n == 1 else "CGA vs Budget" in wb.sheetnames


def test_left_out_for_an_older_budget_or_without_data(stored):
    parsed, details = _books()
    assert "CGA vs Budget" not in build_workbook({2024: parsed[2025]}, accounts=stored).sheetnames
    assert "CGA vs Budget" not in build_workbook(parsed, details=details).sheetnames
    wb = build_workbook(parsed, details=details, accounts={**stored, "ytd": {y: {} for y in stored["ytd"]}})
    assert not [n for n in wb.sheetnames if n.startswith("CGA")] and any("CGA sheets left out" in str(c.value) for c in wb["Cover"]["A"])


def test_app_reads_saved_accounts(tmp_path):
    class Fake:
        def get(self, name):
            return json.dumps({"fy": 2030, "months": 1, "ytd": {}}).encode()
    assert persist.pull_accounts(Fake(), tmp_path) and cga.load(tmp_path, DATA)["fy"] == 2030
    assert cga.load(tmp_path / "none") is None
