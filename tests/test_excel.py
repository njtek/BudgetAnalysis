import json
from pathlib import Path

import pytest
from openpyxl import load_workbook

from budget.excel import build_workbook, export, mismatches
from budget.excel_detail import clean_schemes


def _p(y, v):
    return {"items": {"fiscal_deficit": {"actual": v - 1, "be": v, "re": v, "be_next": v + 10}}, "missing": ["gross_borrowing"]}


def test_workbook(tmp_path):
    parsed = {2024: _p(2024, 100.0), 2025: _p(2025, 120.0)}
    wb = build_workbook(parsed)
    assert wb.sheetnames == ["Cover", "Comparison", "BE vs Prev BE-RE", "FY26", "FY25"]
    ws = wb["Comparison"]
    assert ws["B4"].value == "FY26" and ws["B5"].value == 130.0 and ws["C5"].value == 110.0 and ws["D5"].value.count("B5/C5") == 1 and ws["D5"].value.startswith("=IF(")
    assert ws["A5"].font.name == "Arial"
    assert ws["A4"].fill.fgColor.rgb.endswith("1F3864")
    assert ws.freeze_panes == "B5"


def test_export(tmp_path):
    for y in (2024, 2025):
        (tmp_path / f"{y}.json").write_text(json.dumps(_p(y, 5.0)))
    out = export([2024, 2025], tmp_path / "x.xlsx", tmp_path)
    assert [load_workbook(out)["FY25"][f"{c}5"].value for c in "BCDE"] == [15, 5, 5, 4]


def test_vs_prev():
    ws = build_workbook({2024: _p(2024, 100.0), 2025: _p(2025, 120.0)})["BE vs Prev BE-RE"]
    # newest year block first; within it current BE, prev RE, prev BE, actual
    assert [ws[f"{c}6"].value for c in "BCDE"] == [130.0, 120.0, 120.0, 119.0]
    assert "B6/C6" in ws["F6"].value and "B6/D6" in ws["G6"].value
    assert "FY24" in ws["E5"].value


DATA = Path(__file__).resolve().parents[1] / "data" / "parsed"


@pytest.fixture(scope="module")
def full():
    years = range(2018, 2027)
    parsed = {y: json.loads((DATA / f"{y}.json").read_text()) for y in years}
    details = {y: json.loads(p.read_text()) for y in years if (p := DATA / f"{y}_detail.json").exists()}
    return build_workbook(parsed, details=details)


def _row(ws, label):
    return next(r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == label)


def test_revenue_and_expenditure_sheets(full):
    assert full.sheetnames[:11] == ["Cover", "Comparison", "BE vs Prev BE-RE", "Revenue", "Receipts Trend", "Cesses",
                                    "Expenditure", "Major Items", "Ministries", "Schemes", "States"]
    rev, exp = full["Revenue"], full["Expenditure"]
    assert rev["B4"].value == "Budget FY27"
    assert rev.cell(_row(rev, "Corporation tax"), 2).value == 1231000.0
    assert exp.cell(_row(exp, "Total expenditure"), 2).value == 5347314.81
    assert exp.cell(_row(exp, "Food"), 2).value == 227629.0
    m = full["Ministries"]
    assert not any(str(m.cell(r, 1).value).isdigit() for r in range(6, m.max_row + 1))


def test_every_internal_link_resolves(full):
    links = [(ws.title, c.hyperlink.location) for ws in full for row in ws.iter_rows() for c in row if c.hyperlink]
    assert {t for t, _ in links} == set(full.sheetnames)
    for _, loc in links:
        sheet, cell = loc.rsplit("!", 1)
        assert full[sheet.strip("'")][cell].value is not None
    listed = {c.value for c in full["Cover"]["A"] if c.hyperlink}
    assert listed == set(full.sheetnames[1:])


def test_scheme_names_and_deduction():
    rows = clean_schemes([
        {"name": "Fisheries Science 26 CENTRAL SECTOR SCHEMES Revenue Capital Total", "actual": 1},
        {"name": "Civic Action Programme and Media Plan Police", "actual": 1},
        {"name": "Central Sector Scheme for Medicinal Plants Department of Fertilisers", "actual": 1},
        {"name": "Rail Kosh 565. Amount met from ...-10.00 -10.00 ...-20.00 -20.00 ...-30.00 -30.00 ...-40.00 -40.00", "actual": 10}])
    assert [r["name"] for r in rows[:4]] == ["Fisheries Science", "Civic Action Programme and Media Plan",
                                             "Central Sector Scheme for Medicinal Plants", "Rail Kosh"]
    assert [rows[4][k] for k in ("actual", "be", "re", "be_next")] == [-10, -20, -30, -40]


def test_warns_when_glance_and_profile_disagree():
    p = {2025: {"items": {"total_expenditure": {"actual": 200.0, "be_next": 100.0}}}}
    d = {2025: {"summary": {"total_through_budget": {"actual": 100.0, "be_next": 100.0}}}}
    assert mismatches(p, d) == [2025]
    d[2025]["summary"]["total_through_budget"]["actual"] = 200.0
    assert mismatches(p, d) == []


def _next_year(detail):
    """FY27 data relabelled as the following Budget."""
    parsed = json.loads((DATA / "2026.json").read_text())
    old = json.loads((DATA / "2026_detail.json").read_text())
    return build_workbook({2026: parsed, 2027: parsed}, details={2026: old, 2027: detail(old)})


def test_next_budget_rolls_forward():
    wb = _next_year(lambda d: d)
    for name in ("Revenue", "Expenditure", "Ministries"):
        assert wb[name]["B4"].value == "Budget FY28" and wb[name]["B5"].value == "BE FY28"
    assert "FY28" in wb.sheetnames


def test_next_budget_with_documents_missing_or_changed():
    wb = _next_year(lambda d: {})  # only Budget at a Glance is out
    assert wb["Revenue"]["B4"].value == "Budget FY27" and "FY28" in wb.sheetnames
    wb = _next_year(lambda d: {**d, "taxlines": [{"unexpected": 1}, {"actual": 1}]})
    assert "Cesses" not in wb.sheetnames and "Revenue" in wb.sheetnames
    assert any(str(c.value).startswith("Cesses sheet left out") for c in wb["Cover"]["A"])


def test_detail_adds_document_that_arrives_later(tmp_path, monkeypatch):
    from budget import detail
    (tmp_path / "parsed").mkdir()
    (tmp_path / "parsed" / "2050_detail.json").write_text(json.dumps({"ministries": [], "taxlines": [], "transfers": {}}))
    raw = tmp_path / "raw" / "2050"
    raw.mkdir(parents=True)
    (raw / "receipt.pdf").write_bytes(b"x")
    monkeypatch.setattr(detail.receipts, "trends", lambda p: {})
    monkeypatch.setattr(detail.receipts, "abstract", lambda p: {"gst": [1, 2, 3, 4]})
    assert detail.load(2050, tmp_path)["abstract"] == {"gst": [1, 2, 3, 4]}
    assert "abstract" in json.loads((tmp_path / "parsed" / "2050_detail.json").read_text())
