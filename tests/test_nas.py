import gzip
import json

from budget import detail, nas, report_gdp

BACK = [{"year": "2021-22", "revision": None, "current_price": "200", "constant_price": "210"},
        {"year": "2022-23", "revision": None, "current_price": "250", "constant_price": "250"}]
CUR = [{"year": "2022-23", "revision": "First Revised Estimates", "current_price": "252", "constant_price": "252"},
       {"year": "2022-23", "revision": "Second Revised Estimates", "current_price": "255", "constant_price": "255"},
       {"year": "2023-24", "revision": "Provisional Estimates", "current_price": "280", "constant_price": "270"}]


def test_gdp_levels_take_the_latest_stage():
    g = nas.gdp_levels(BACK, CUR)
    assert [g[y]["nominal"] for y in (2021, 2022, 2023)] == [200.0, 255.0, 280.0]
    assert g[2021]["stage"] == "Back series" and nas.fy_start("1999-2000") == 1999


def test_rebase_uses_mospi_then_budget_growth():
    budget = {2022: 300.0, 2023: 330.0, 2024: 363.0}
    out = nas.rebase(budget, {2022: 250.0, 2023: 280.0})
    assert out[2022] == 250.0 and out[2023] == 280.0
    assert round(out[2024], 6) == round(280.0 * 1.1, 6)  # Budget's 10% growth on MoSPI's level
    assert nas.rebase(budget, {}) == budget


def test_gva_sectors_group_industries_and_skip_subindustries():
    rows = [{"year": "2019-20", "industry": "Manufacturing", "subindustry": None, "current_price": "30"},
            {"year": "2019-20", "industry": "Manufacturing", "subindustry": "Metal Products", "current_price": "9"},
            {"year": "2019-20", "industry": "Financial Services", "subindustry": None, "current_price": "10"},
            {"year": "2019-20", "industry": "Real Estate, Ownership of Dwelling & Professional Services", "subindustry": None, "current_price": "20"},
            {"year": "2019-20", "industry": "Total Gross Value Added", "subindustry": None, "current_price": "100"}]
    s = nas.gva_sectors(rows, [])[2019]
    assert s == {"Manufacturing": 30.0, "Finance, real estate and professional services": 30.0, "Total": 100.0}
    sh = nas.sector_shares({"gva": {"2019": s}})
    assert sh[2019]["Manufacturing"] == 30.0


def test_build_reads_pages(tmp_path):
    for series, rows in (("back", BACK), ("current", CUR)):
        (tmp_path / nas.PAGE.format(series=series, ind=5)).write_bytes(gzip.compress(json.dumps(rows).encode()))
    out = nas.build(str(tmp_path))
    assert out["gdp"]["2023"]["nominal"] == 280.0 and out["gva"] == {}


def test_series_switch_and_ratios():
    try:
        detail.set_series("budget")
        assert detail.gdp_table() == detail.budget_gdp_table()
    finally:
        detail.set_series("new")
    if nas.nominal():
        parsed = {"items": {"fiscal_deficit": {"be_next": 1_000_000.0}}}
        y = max(detail.budget_gdp_table())
        r = report_gdp.ratios(y, parsed)
        assert r and r[0][0] == "Fiscal deficit" and r[0][2] > r[0][1]  # smaller GDP on the new base


def test_gva_group_row_wins_over_its_parts():
    rows = [{"year": "2024-25", "industry": "Financial, Real Estate & Professional Services", "current_price": "75"},
            {"year": "2024-25", "industry": "Financial Services", "current_price": "18"},
            {"year": "2024-25", "industry": "Real Estate, Ownership of Dwelling & Professional Services", "current_price": "57"},
            {"year": "2024-25", "industry": None, "institutional_sector": "General Government", "current_price": "27"},
            {"year": "2024-25", "industry": "Total Gross Value Added", "current_price": "100"}]
    assert nas.gva_sectors([], rows)[2024] == {"Finance, real estate and professional services": 75.0, "Total": 100.0}
