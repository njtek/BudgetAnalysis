"""1 Feb switch-over: the main address first serves last year's PDFs, then the new Budget, and
last year's files move to /budgetYYYY-YY/. Uses small generated PDFs and a fake site."""
import json
import re
from datetime import date
from pathlib import Path

import pytest

from budget import autofetch, detail, docyear, fetch, persist, pipeline, quality

ROOT = Path(__file__).resolve().parents[1]
FIX = ROOT / "tests" / "fixtures"
COLS = ("actual", "be", "re", "be_next")
SITE = "https://www.indiabudget.gov.in"
LABELS = {"revenue_receipts": "Revenue Receipts", "tax_revenue_net": "Tax Revenue (Net to Centre)",
          "non_tax_revenue": "Non Tax Revenue", "capital_receipts": "Capital Receipts",
          "total_receipts": "Total Receipts", "total_expenditure": "Total Expenditure",
          "revenue_expenditure": "On Revenue Account", "capital_expenditure": "On Capital Account",
          "interest_payments": "Interest Payments", "revenue_deficit": "Revenue Deficit",
          "fiscal_deficit": "Fiscal Deficit", "primary_deficit": "Primary Deficit"}


def make_pdf(pages: list[list[str]]) -> bytes:
    objs = ["<< /Type /Catalog /Pages 2 0 R >>", "", "<< /Type /Font /Subtype /Type1 /BaseFont /Courier >>"]
    kids = []
    for lines in pages:
        esc = [re.sub(r"([\\()])", r"\\\1", l.encode("ascii", "ignore").decode()) for l in lines]
        body = "BT /F1 6 Tf 8 TL 20 1180 Td " + " ".join(f"({l}) Tj T*" for l in esc) + " ET"
        objs += [f"<< /Length {len(body)} >>\nstream\n{body}\nendstream",
                 f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 1400 1200] /Contents {len(objs) + 1} 0 R "
                 "/Resources << /Font << /F1 3 0 R >> >> >>"]
        kids.append(f"{len(objs)} 0 R")
    objs[1] = f"<< /Type /Pages /Kids [{' '.join(kids)}] /Count {len(kids)} >>"
    out, offs = b"%PDF-1.4\n", []
    for i, o in enumerate(objs, 1):
        offs.append(len(out))
        out += f"{i} 0 obj\n{o}\nendobj\n".encode()
    x = len(out)
    out += f"xref\n0 {len(objs) + 1}\n0000000000 65535 f \n".encode() + b"".join(b"%010d 00000 n \n" % o for o in offs)
    return out + f"trailer << /Size {len(objs) + 1} /Root 1 0 R >>\nstartxref\n{x}\n%%EOF".encode()


def bag_items(year: int) -> dict:
    """2026 = the real Budget; 2027 = made up: last year's BE/RE roll one column left, new BE is 8% up."""
    old = json.loads((ROOT / "data/parsed/2026.json").read_text())["items"]
    if year == 2026:
        return old
    return {k: {"actual": v["re"], "be": v["be_next"], "re": round(v["be_next"] * 0.99),
                "be_next": round(v["be_next"] * 1.08)} for k, v in old.items()}


def docs(year: int) -> dict:
    it, d = bag_items(year), year - 2026
    lab = lambda y: f"{y}-{y + 1}"
    bag = [f"{lab(year - 2)} {lab(year - 1)} {lab(year - 1)} {lab(year)}", "Actuals Budget Revised Budget"]
    bag += [f"{i}. {LABELS[k]} " + " ".join(str(int(it[k][c])) for c in COLS) for i, k in enumerate(LABELS, 1)]
    bag += [f"(i) GDP for BE {lab(year)} has been projected at {39300393 + 4000000 * d} crore assuming growth."]

    def shift(name):  # real FY27 page text with every year moved forward
        t = (FIX / name).read_text()
        return re.sub(r"\b(20[12]\d)-(20[12]\d|\d\d)\b",
                      lambda m: f"{int(m[1]) + d}-{str(int(m[1]) + d + 1)[-len(m[2]):]}", t).splitlines()
    speech = ["GOVERNMENT OF INDIA", f"BUDGET {lab(year)}", "SPEECH"]
    speech += [f"{i}. I propose to increase the outlay for scheme {i} to Rs. {i}000 crore in FY {lab(year)}." for i in range(1, 40)]
    return {"bag": make_pdf([bag]), "speech": make_pdf([speech]),
            "receipt": make_pdf([shift("rcpt_abstract_2026.txt"), shift("rcpt_trends_2026.txt")]),
            "expenditure_profile": make_pdf([[f"Expenditure Profile {lab(year)}"] + shift("stmt3_2026_part1.txt")]),
            "annex14": make_pdf([shift("annex14_2026.txt")])}


class Site:
    """stage: 'before' = FY27 at the main address; 'moving' = same address now FY28, no archive yet; 'after' = FY27 archived."""
    def __init__(self, stage, hold=()):
        path = json.loads(fetch.CFG.read_text())["docs"]
        old, new = docs(2026), docs(2027)
        self.files = {SITE + path[k]: b for k, b in (old if stage == "before" else new).items() if k not in hold}
        if stage == "after":
            self.files.update({f"{SITE}/budget2026-27{path[k]}": b for k, b in old.items()})

    def get(self, url, timeout=0):
        body = self.files.get(url)

        class R:
            content = body or b""

            def raise_for_status(self):
                if body is None:
                    raise IOError("404")
        return R()


@pytest.fixture
def feb(monkeypatch, tmp_path):
    """Release day with an empty data dir that already holds last year's parsed Budget."""
    monkeypatch.setattr(fetch, "today", lambda: date(2027, 2, 1))
    (tmp_path / "parsed").mkdir()
    (tmp_path / "parsed/2026.json").write_text((ROOT / "data/parsed/2026.json").read_text())

    def use(stage, hold=()):
        site = Site(stage, hold)
        monkeypatch.setattr(autofetch, "STRATEGIES", (("http", site.files.get),))
        monkeypatch.setattr(fetch, "requests", site)
        return tmp_path
    return use


def test_year_turns_over_on_1_feb_in_india():
    assert fetch.budget_year(date(2027, 1, 31)) == 2026
    assert fetch.budget_year(date(2027, 2, 1)) == 2027


def test_before_release_old_pdfs_are_rejected(feb):
    d = feb("before")
    r = autofetch.run(2027, data=d)
    assert r["got"] == {} and "2026" in r["wrong_year"]["bag"]
    assert not (d / "parsed/2027.json").exists() and not list((d / "raw/2027").glob("*.pdf"))
    assert autofetch.exit_code([r], date(2027, 2, 1)) == 0  # just waiting
    assert autofetch.exit_code([r], date(2026, 12, 24)) == 0  # rehearsal before release
    assert autofetch.exit_code([r], date(2027, 2, 5)) == 1  # something is wrong: tell the owner


def test_release_saves_new_budget(feb):
    d = feb("moving")
    r = autofetch.run(2027, data=d)
    assert set(r["got"]) == {"bag", "speech", "receipt", "expenditure_profile", "annex14"} and r["wrong_year"] == {}
    p = json.loads((d / "parsed/2027.json").read_text())
    assert p["items"]["total_expenditure"] == bag_items(2027)["total_expenditure"] and p["gdp"]["2027"] == 43300393
    det = json.loads((d / "parsed/2027_detail.json").read_text())
    assert det["trends"]["years"][-1] == 2027 and det["ministries"] and det["abstract"]["gross_tax_revenue"]
    assert "BUDGET 2027-2028" in (d / "speech/2027.txt").read_text()
    assert not [c for c in r["check"] if "misread" in c]


def test_moved_budget_is_found_in_archive_and_never_mixed_up(feb):
    d = feb("moving")  # FY27 gone from the main address, archive folder not there yet
    assert fetch.fetch_year(2026, 2027, d / "raw", only=["bag"]) == {}
    d = feb("after")
    got = fetch.fetch_year(2026, 2027, d / "raw", only=["bag", "receipt"])
    assert set(got) == {"bag", "receipt"} and docyear.mismatch(got["bag"], "bag", 2026) is None


def test_older_year_never_uses_main_address(feb):
    cfg = json.loads(fetch.CFG.read_text())
    assert all("/budget2024-25/" in u for us in fetch.candidates(2024, 2027, cfg).values() for u in us)


def test_app_report_on_release_day(feb):
    d = feb("moving")
    autofetch.run(2027, data=d)
    res = pipeline.run(2027, [2025, 2026], None, data=d, live=False)
    assert res["docx"][:2] == b"PK" and res["xlsx"][:2] == b"PK" and res["parsed"]["year"] == 2027
    import io
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(res["xlsx"]))
    assert any("FY28" in str(c.value) for ws in wb for row in ws.iter_rows() for c in row)


def test_app_report_with_only_glance_and_no_gdp_footnote(feb):
    d = feb("moving", hold=("receipt", "expenditure_profile", "annex14", "speech"))
    (d / "parsed/2027.json").write_text(json.dumps({"items": bag_items(2027), "missing": [], "gdp": {}, "year": 2027}))
    res = pipeline.run(2027, [2026], None, data=d, live=False)
    assert res["docx"][:2] == b"PK" and any("receipt PDF not available" in n for n in res["quality_notes"])


def test_app_before_release_says_not_available(feb):
    d = feb("before")
    with pytest.raises(RuntimeError, match="not available yet"):
        pipeline.run(2027, [2026], None, data=d, live=False)


def test_upload_wins_over_cache_and_wrong_year_is_refused(feb):
    d = feb("before")
    (d / "parsed/2027.json").write_text(json.dumps({"items": {}, "missing": ["x"], "gdp": {}, "year": 2027}))
    p = pipeline.ensure_year(2027, 2027, d, {"bag": ("new.pdf", docs(2027)["bag"])})
    assert p["items"]["fiscal_deficit"] == bag_items(2027)["fiscal_deficit"]
    with pytest.raises(RuntimeError, match="does not fit Budget 2027"):
        pipeline.ensure_year(2027, 2027, d, {"bag": ("old.pdf", docs(2026)["bag"])})


def test_later_documents_reach_an_app_that_cached_day_one(tmp_path):
    class Remote(persist.PublicStore):
        files = {"2027.json": b'{"items": {}, "missing": []}', "2027_detail.json": b'{"ministries": [1]}'}
        def get(self, name, dir=None): return self.files.get(name)
    st = Remote()
    persist.pull(st, 2027, tmp_path, refresh=True)
    st.files = {**st.files, "2027_detail.json": b'{"ministries": [1, 2], "trends": {"a": 1}}'}
    assert persist.pull(st, 2027, tmp_path) == []
    assert persist.pull(st, 2027, tmp_path, refresh=True) == ["2027_detail.json"]
    assert json.loads((tmp_path / "2027_detail.json").read_text())["trends"] == {"a": 1}


def test_later_run_with_fewer_documents_keeps_tables(tmp_path):
    src, dest = tmp_path / "s", tmp_path / "d"
    src.mkdir(); dest.mkdir()
    (dest / "2027_detail.json").write_text('{"trends": {"a": 1}, "ministries": [1]}')
    (dest / "2027.json").write_text('{"items": {"k": 1}, "missing": []}')
    (src / "2027_detail.json").write_text('{"trends": {}, "ministries": [2]}')
    (src / "2027.json").write_text('{"items": {}, "missing": ["k"]}')
    persist.merge_dirs(src, dest, ["2027"])
    assert json.loads((dest / "2027_detail.json").read_text()) == {"trends": {"a": 1}, "ministries": [2]}
    assert json.loads((dest / "2027.json").read_text())["items"] == {"k": 1}


def test_shifted_columns_are_reported():
    prev = {"items": bag_items(2026), "year": 2026}
    assert quality.continuity({"items": bag_items(2027), "year": 2027}, prev) == []
    bad = {k: {**v, "be": v["re"]} for k, v in bag_items(2027).items()}
    assert "misread" in quality.continuity({"items": bad, "year": 2027}, prev)[0]


@pytest.mark.parametrize("year", range(2014, 2025))
def test_year_detected_in_real_glance_text(year):
    assert docyear.of_text((ROOT / f"data/structure/bag_lines_{year}.txt").read_text(), "bag") == year
