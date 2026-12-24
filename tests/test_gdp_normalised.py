import json
from types import SimpleNamespace

from budget import charts, commentary, excel, metrics, norm, report

G = {"actual": 10000.0, "be": 11000.0, "re": 11000.0, "be_next": 12000.0}
ITEMS = {k: {"actual": 900.0, "be": 1000.0, "re": 1100.0, "be_next": 1200.0} for k in ["fiscal_deficit", "total_expenditure", "capital_expenditure"]}
PARSED = {"items": {**ITEMS, "gdp": G}, "missing": [], "year": 2025}


def test_pp_changes_and_prompt():
    pc = metrics.pp_changes(PARSED, "fiscal_deficit")
    assert round(pc["vs_re"], 3) == round(10 - 10, 3) and round(pc["vs_be"], 3) == round(10 - 1000 / 11000 * 100, 3)
    t = metrics.gdp_prompt_table(PARSED, 2025)
    assert "% of GDP" in t and "pp" in t and "Fiscal Deficit: 9.00%" in t
    assert "% of nominal GDP" in commentary.build_prompt(2025, PARSED, None, None, None)
    assert "never as a change in rupee levels" in commentary.SYSTEM


def test_no_gdp_prompt_says_so():
    p = {"items": ITEMS, "missing": []}
    assert "GDP not available" in metrics.gdp_prompt_table(p, 2025)


def test_summary_uses_gdp_share():
    s = metrics.auto_summary(PARSED, 2025)
    assert "of GDP" in s and "pp" in s


def test_charts_normalised():
    c = charts.compare_bars(PARSED, 2025, ["fiscal_deficit"], "Deficits")
    assert "% of GDP" in c.title
    s = charts.stacked(["a", "b"], {"x": [100.0, 200.0]}, "t", gdp=[1000.0, 1000.0])
    assert s.axis_title == "% of GDP" and s.series[0][1] == [10.0, 20.0]


def test_norm_cells():
    g4 = [10000.0, 11000.0, 11000.0, 12000.0]
    assert norm.cells([900, 1000, 1100, 1200], g4) == ["10.00%", "0.00 pp (0bps)"]
    assert norm.cells([1, 2, 3, 4], None) == ["", ""]


def test_excel_gdp_sheet():
    wb = excel.build_workbook({2025: PARSED})
    assert "% of GDP" in wb.sheetnames
