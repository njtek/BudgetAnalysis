import json
from pathlib import Path

from budget.fetch import fetch_year, fy_label, candidates
from budget import parse, quality
from budget.parse import parse_lines, to_num

ROOT = Path(__file__).resolve().parents[1]
ITEMS = json.loads((ROOT / "configs/bag_items.json").read_text())["items"]


def test_to_num():
    assert to_num("1,23,456.7") == 123456.7
    assert to_num("(1,500)") == -1500


def test_parse_lines():
    lines = [
        "1 Revenue Receipts 2,000,000 2,500,000 2,600,000 2,900,000",
        "Fiscal Deficit 1,500,000 1,600,000 1,550,000 1,490,000",
        "Header with no numbers",
    ]
    out = parse_lines(lines, ITEMS)
    assert out["revenue_receipts"]["be"] == 2500000
    assert out["fiscal_deficit"] == {"actual": 1500000, "be": 1600000, "re": 1550000, "be_next": 1490000}
    assert "primary_deficit" not in out


def test_urls_and_cache(tmp_path, monkeypatch):
    monkeypatch.setattr("budget.docyear.mismatch", lambda *a: None)  # stub PDF has no text
    assert fy_label(2023) == "2023-24"
    cfg = json.loads((ROOT / "configs/sources.json").read_text())
    assert "/budget2023-24/" in candidates(2023, 2025, cfg)["bag"][0]
    assert "/budget20" not in candidates(2025, 2025, cfg)["bag"][0]

    class R:
        content = b"%PDF"
        def raise_for_status(self): pass

    class S:
        n = 0
        def get(self, u, timeout):
            S.n += 1
            return R()

    fetch_year(2025, 2025, tmp_path, only=["bag"], session=S())
    fetch_year(2025, 2025, tmp_path, only=["bag"], session=S())
    assert S.n == 1


def test_fy_label_2025():
    assert fy_label(2025) == "2025-26"  # budget of 1 Feb 2025 -> FY2025-26


def test_xlsx_preferred_and_pdf_fallback(tmp_path, monkeypatch):
    monkeypatch.setattr("budget.docyear.mismatch", lambda *a: None)
    import pandas as pd
    from budget.parse import parse_year
    cfg = json.loads((ROOT / "configs/sources.json").read_text())

    class R:
        content = b"%PDF"
        def raise_for_status(self): pass

    class S:
        def get(self, u, timeout):
            if u.endswith(".xlsx"):
                raise RuntimeError("404")
            return R()

    import budget.fetch as f
    orig = f.CFG
    cfg["xlsx"] = {"bag": "/doc/bag.xlsx"}
    c = tmp_path / "s.json"; c.write_text(json.dumps(cfg)); f.CFG = c
    try:
        out = f.fetch_year(2025, 2025, tmp_path / "raw", only=["bag"], session=S())
    finally:
        f.CFG = orig
    assert out["bag"].suffix == ".pdf"  # xlsx missing -> PDF fallback

    d = tmp_path / "raw2" / "2025"; d.mkdir(parents=True)
    pd.DataFrame([["Fiscal Deficit", 1, 2, 3, 4]]).to_excel(d / "bag.xlsx", header=False, index=False)
    p = parse_year(2025, tmp_path / "raw2", tmp_path / "out")
    r = json.loads(p.read_text())
    assert r["source"] == "xlsx" and r["items"]["fiscal_deficit"]["be"] == 2


def test_discover_links_and_download(tmp_path):
    from budget.discover import download_all, extract_links
    html = '<a href="doc/eb/a.xls">a</a> <a href="/budget2024-25/doc/b.xlsx?x=1">b</a> <a href="c.pdf">c</a> <a href="doc/eb/a.xls">dup</a>'
    links = extract_links(html, "https://x.gov.in/budget2024-25/index.php")
    assert links == ["https://x.gov.in/budget2024-25/doc/eb/a.xls",
                     "https://x.gov.in/budget2024-25/doc/b.xlsx?x=1"]

    class R:
        text = html
        content = b"x"
        def raise_for_status(self): pass

    class S:
        def get(self, u, timeout):
            return R()

    cfg = {"base": "https://x.gov.in", "index_pages": ["/budget{fy}/index.php"],
           "extra_files": ["/budget{fy}/doc/eb/allsbe.xls"]}
    files = download_all(2024, tmp_path, S(), cfg)
    assert sorted(f.name for f in files) == ["a.xls", "allsbe.xls", "b.xlsx"]


def test_two_level_discovery(tmp_path):
    from budget.discover import discover
    archive = '<a href="budget2024-25/index.php">Budget 2024-25</a> <a href="budget2023-24/index.php">2023-24</a>'
    page = '<a href="doc/eb/a.xls">a</a>'

    class R:
        def __init__(s, t): s.text = t
        def raise_for_status(s): pass

    class S:
        def get(self, u, timeout):
            return R(archive if u.endswith("previous_union_budget.php") else page)

    cfg = {"base": "https://x.gov.in", "archive_index": "/previous_union_budget.php"}
    assert discover(2024, S(), cfg) == ["https://x.gov.in/budget2024-25/doc/eb/a.xls"]


def test_bilingual_wrapped_rows():
    lines = [
        "1. \u0930\u093e\u091c\u0938\u094d\u0935 1. Revenue Receipts 3036619 3420409 3342323 3533150",
        "2. Tax Revenue (Net to",
        "1 Centre) 1",
        "2500039 2837409 2674661 2866922",
        "7. 7. Borrowings and Other 1574431 1568936 1558492 1695768",
        "Liabilities 2",
        "10. 10. On Revenue 3600914 3944255 3869087 4125494",
        "Account",
    ]
    out = parse_lines(lines, ITEMS)
    assert out["revenue_receipts"]["be"] == 3420409
    assert out["tax_revenue_net"]["actual"] == 2500039
    assert out["borrowings_other_liabilities"]["be_next"] == 1695768
    assert out["revenue_expenditure"]["be"] == 3944255


def test_ensure_year_uses_bundled_and_errors_cleanly(tmp_path, monkeypatch):
    import pytest
    from budget import fetch, pipeline
    monkeypatch.setattr(fetch, "fetch_year", lambda *a, **k: {})  # site blocked
    assert pipeline.ensure_year(2018, 2025, tmp_path)["items"]  # bundled JSON, no download
    with pytest.raises(RuntimeError, match="Upload"):
        pipeline.ensure_year(1990, 2025, tmp_path)


def test_provisional_actuals_column_is_left_out():
    """July 2024 had five columns: Actuals, BE, RE, Provisional Actuals, BE."""
    lines = ["Actuals Budget Revised Provisional Budget", "9. Total Expenditure (10+13) 4193157 4503097 4490486 4442542 4820512"]
    got = parse_lines(lines, {"total_expenditure": "^total expenditure"})
    assert got["total_expenditure"] == {"actual": 4193157.0, "be": 4503097.0, "re": 4490486.0, "be_next": 4820512.0}


def test_stored_budgets_reprint_the_previous_estimate():
    stored = {y: json.loads((parse.ROOT / "data" / "parsed" / f"{y}.json").read_text()) for y in range(2014, 2027)}
    assert [n for y in range(2015, 2027) for n in quality.continuity(stored[y], stored[y - 1])] == []
