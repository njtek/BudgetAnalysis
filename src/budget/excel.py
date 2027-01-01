"""Export parsed Budget data to a formatted .xlsx (blue theme, Arial)."""
import json
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink

from . import cga

ROOT = Path(__file__).resolve().parents[2]
COLS = [("be_next", "BE"), ("re", "RE"), ("be", "BE"), ("actual", "Actual")]  # latest year first, everywhere
NAVY, MID, LIGHT = "1F3864", "2E75B6", "DDEBF7"
HDR = Font(name="Arial", size=12, bold=True, color="FFFFFF")
BODY = Font(name="Arial", size=12)
THIN = Side(style="thin", color="9DC3E6")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
NUMFMT = '#,##0;(#,##0);"-"'
PCT = '0.0%;(0.0%);"-"'


def _fy(y):
    return f"FY{(y + 1) % 100:02d}"


def label(key: str) -> str:
    return key.replace("_", " ").title()


def _header(ws, row, titles, fill=NAVY):
    for i, t in enumerate(titles, 1):
        c = ws.cell(row=row, column=i, value=t)
        c.font, c.border = HDR, BOX
        c.fill = PatternFill("solid", fgColor=fill)
        c.alignment = Alignment(horizontal="center" if i > 1 else "left", vertical="center", wrap_text=True)


def _title(ws, text, sub):
    ws["A1"] = text
    ws["A1"].font = Font(name="Arial", size=16, bold=True, color=NAVY)
    ws["A2"] = sub
    ws["A2"].font = Font(name="Arial", size=12, italic=True, color=MID)
    ws.sheet_view.showGridLines = False


def _body(ws, r, c, v, fmt=None, bold=False, band=False):
    cell = ws.cell(row=r, column=c, value=v)
    cell.font = Font(name="Arial", size=12, bold=bold)
    cell.border = BOX
    if fmt:
        cell.number_format = fmt
        cell.alignment = Alignment(horizontal="right")
    if band:
        cell.fill = PatternFill("solid", fgColor=LIGHT)
    return cell


def _widths(ws, first=44, rest=16, n=8):
    ws.column_dimensions["A"].width = first
    for i in range(2, n + 1):
        ws.column_dimensions[get_column_letter(i)].width = rest


def add_year_sheet(wb, year: int, data: dict, unit: str):
    ws = wb.create_sheet(_fy(year))
    _title(ws, f"Budget at a Glance, {_fy(year)}", unit)
    _header(ws, 4, ["Item"] + [f"{t} {_fy(year - back)}" for (_, t), back in zip(COLS, (0, 1, 1, 2))])
    for r, (key, vals) in enumerate(data["items"].items(), 5):
        band = r % 2 == 0
        _body(ws, r, 1, label(key), band=band)
        for c, (k, _) in enumerate(COLS, 2):
            _body(ws, r, c, vals.get(k), NUMFMT, band=band)
    if data.get("missing"):
        ws.cell(row=6 + len(data["items"]), column=1,
                value="Not found in source: " + ", ".join(label(m) for m in data["missing"])).font = Font(name="Arial", size=11, italic=True)
    ws.freeze_panes = "B5"
    _widths(ws, n=5)


def add_comparison(wb, parsed: dict, col: str, unit: str):
    """Items x years for one column (e.g. BE), with YoY % growth as live formulas."""
    years = sorted(parsed, reverse=True)
    ws = wb.create_sheet("Comparison", 1)
    title = dict(COLS)[col]
    _title(ws, f"Multi-year comparison ({title})", unit)
    n = len(years)
    _header(ws, 4, ["Item"] + [_fy(y) for y in years] + [f"YoY {_fy(y)}" for y in years[:-1]])
    keys = list(dict.fromkeys(k for y in years for k in parsed[y]["items"]))
    for r, key in enumerate(keys, 5):
        band = r % 2 == 0
        _body(ws, r, 1, label(key), band=band)
        for c, y in enumerate(years, 2):
            _body(ws, r, c, parsed[y]["items"].get(key, {}).get(col), NUMFMT, band=band)
        for j in range(1, n):
            cur, prev = get_column_letter(1 + j), get_column_letter(2 + j)
            _body(ws, r, 1 + n + j, f'=IF(OR({prev}{r}="",{prev}{r}=0,{cur}{r}=""),"",{cur}{r}/{prev}{r}-1)', PCT, band=band)
    ws.freeze_panes = "B5"
    _widths(ws, n=2 * n)


def add_vs_prev(wb, parsed: dict, unit: str):
    """For each year Y's file: Current BE (be_next) vs Prev BE (be) and Prev RE (re).
    Info column: Actual of Y-2 (actual). One BAG file holds all four columns."""
    years = sorted(parsed, reverse=True)
    ws = wb.create_sheet("BE vs Prev BE-RE", 2)
    ws.block_cols = {y: 2 + i * 6 for i, y in enumerate(years)}
    _title(ws, "Current BE vs previous year's BE and RE", unit)
    keys = list(dict.fromkeys(k for y in years for k in parsed[y]["items"]))
    _header(ws, 5, ["Item"])
    for i, y in enumerate(years):
        c0 = 2 + i * 6
        ws.merge_cells(start_row=4, start_column=c0, end_row=4, end_column=c0 + 5)
        t = ws.cell(row=4, column=c0, value=f"{_fy(y)} vs {_fy(y - 1)}")
        t.font, t.fill = HDR, PatternFill("solid", fgColor=MID)
        t.alignment = Alignment(horizontal="center")
        for j, h in enumerate(["Current BE", "Prev RE", "Prev BE", f"Actual {_fy(y - 2)} (info)", "vs Prev RE %", "vs Prev BE %"]):
            c = ws.cell(row=5, column=c0 + j, value=h)
            c.font, c.border = HDR, BOX
            c.fill = PatternFill("solid", fgColor=NAVY)
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        for r, key in enumerate(keys, 6):
            band = r % 2 == 0
            v = parsed[y]["items"].get(key, {})
            _body(ws, r, 1, label(key), band=band)
            for j, (k, _) in enumerate(COLS):
                _body(ws, r, c0 + j, v.get(k), NUMFMT, band=band)
            cur = f"{get_column_letter(c0)}{r}"
            for j, base in ((4, c0 + 1), (5, c0 + 2)):
                b = f"{get_column_letter(base)}{r}"
                _body(ws, r, c0 + j, f'=IF(OR({b}="",{b}=0,{cur}=""),"",{cur}/{b}-1)', PCT, band=band)
    ws.freeze_panes = "B6"
    _widths(ws, n=1 + 6 * len(years))


def add_gdp_share(wb, parsed: dict):
    """Each year's BAG items as % of nominal GDP (live formulas) with pp change vs prev RE and prev BE."""
    years = [y for y in sorted(parsed, reverse=True) if parsed[y]["items"].get("gdp", {}).get("be_next")]
    if not years:
        return
    ws = wb.create_sheet("% of GDP", 3)
    ws.block_cols = {y: 2 + i * 8 for i, y in enumerate(years)}
    _title(ws, "Budget items as % of nominal GDP", "Percent of GDP; pp = percentage points; bps = basis points. Year-to-year comparisons use this sheet.")
    keys = [k for k in dict.fromkeys(k for y in years for k in parsed[y]["items"]) if k != "gdp"]
    for i, y in enumerate(years):
        c0 = 2 + i * 8
        ws.merge_cells(start_row=4, start_column=c0, end_row=4, end_column=c0 + 7)
        t = ws.cell(row=4, column=c0, value=f"{_fy(y)} vs {_fy(y - 1)}")
        t.font, t.fill = HDR, PatternFill("solid", fgColor=MID)
        t.alignment = Alignment(horizontal="center")
        for j, h in enumerate(["Current BE", "Prev RE", "Prev BE", f"Actual {_fy(y - 2)}", "vs Prev RE (pp)", "vs Prev BE (pp)", "vs Prev RE (bps)", "vs Prev BE (bps)"]):
            c = ws.cell(row=5, column=c0 + j, value=h)
            c.font, c.border = HDR, BOX
            c.fill = PatternFill("solid", fgColor=NAVY)
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        g = parsed[y]["items"]["gdp"]
        for r, key in enumerate(keys, 6):
            band = r % 2 == 0
            v = parsed[y]["items"].get(key, {})
            _body(ws, r, 1, label(key), band=band)
            for j, (k, _) in enumerate(COLS):
                x = None if v.get(k) is None or not g.get(k) else v[k] / g[k] * 100
                _body(ws, r, c0 + j, x, "0.00", band=band)
            cur = f"{get_column_letter(c0)}{r}"
            for j, base in ((4, c0 + 1), (5, c0 + 2)):
                b = f"{get_column_letter(base)}{r}"
                _body(ws, r, c0 + j, f'=IF(OR({b}="",{cur}=""),"",{cur}-{b})', "+0.00;-0.00;0.00", band=band)
                d = f"{get_column_letter(c0 + j)}{r}"
                _body(ws, r, c0 + j + 2, f'=IF({d}="","",{d}*100)', "+0;-0;0", band=band)
    ws.freeze_panes = "B6"
    _widths(ws, n=1 + 8 * len(years))


def add_gdp_series(wb):
    """Nominal GDP as the Budgets state it (2011-12 base) against MoSPI's 2022-23 base, and GVA sector shares."""
    from . import nas
    from .detail import budget_gdp_table, gdp_table
    b, n, m = budget_gdp_table(), gdp_table("new"), nas.nominal()
    if not m or "% of GDP" not in wb.sheetnames:
        return
    ws = wb.create_sheet("GDP Series", wb.sheetnames.index("% of GDP") + 1)
    _title(ws, "Nominal GDP: Budget figures and MoSPI's new series (base 2022-23)",
           "Rs crore. New series: MoSPI back series to 2021-22, current series after; years MoSPI has not estimated take the Budget's growth.")
    _header(ws, 4, ["FY", "GDP in Budget (2011-12 base)", "GDP, 2022-23 base", "Difference (%)", "Growth, Budget (%)", "Growth, new (%)", "Source of new figure"])
    ys = sorted(set(m) | set(n))
    for r, y in enumerate(ys, 5):
        band = r % 2 == 0
        _body(ws, r, 1, _fy(y), band=band)
        _body(ws, r, 2, b.get(y), "#,##0", band=band)
        _body(ws, r, 3, n.get(y) or m.get(y), "#,##0", band=band)
        _body(ws, r, 4, f'=IF(OR(B{r}="",C{r}=""),"",(C{r}/B{r}-1)*100)', "+0.0;-0.0;0.0", band=band)
        if r > 5:
            _body(ws, r, 5, f'=IF(OR(B{r}="",B{r - 1}=""),"",(B{r}/B{r - 1}-1)*100)', "0.0", band=band)
            _body(ws, r, 6, f'=IF(OR(C{r}="",C{r - 1}=""),"",(C{r}/C{r - 1}-1)*100)', "0.0", band=band)
        _body(ws, r, 7, "MoSPI" if y in m else "Budget growth on MoSPI level", band=band)
    sh = nas.sector_shares()
    if sh:
        r0 = len(ys) + 7
        secs = sorted({k for v in sh.values() for k in v})
        _header(ws, r0, ["FY, % of GVA (2022-23 base)"] + secs)
        for r, y in enumerate(sorted(sh), r0 + 1):
            _body(ws, r, 1, _fy(y), band=r % 2 == 0)
            for j, k in enumerate(secs, 2):
                _body(ws, r, j, sh[y].get(k), "0.0", band=r % 2 == 0)
    ws.freeze_panes = "B5"
    _widths(ws, first=30, n=8)


LINK = Font(name="Arial", size=12, underline="single", color="0563C1")
WARN = Font(name="Arial", size=12, bold=True, color="C00000")
# sheet: (group, what it shows, source)
ABOUT = {
    "Comparison": ("Summary", "Budget at a Glance items side by side for every year", "Budget at a Glance"),
    "BE vs Prev BE-RE": ("Summary", "Current BE against the previous year's BE and RE", "Budget at a Glance"),
    "% of GDP": ("Summary", "The same items as a share of GDP", "Budget at a Glance"),
    "Deficit Financing": ("Summary", "How the fiscal deficit is funded: borrowing, small savings, cash", "Budget at a Glance"),
    "GDP Series": ("Summary", "Nominal GDP on the Budget's figures and MoSPI's 2022-23 base, with sector shares", "Budget at a Glance, MoSPI"),
    "Debt Trend": ("Summary", "Central government debt as a share of GDP", "Budget at a Glance"),
    "Revenue": ("Revenue", "Tax by type, non-tax revenue, States' share and capital receipts", "Receipt Budget"),
    "Receipts Trend": ("Revenue", "Receipts, borrowing and deficits, one column per year", "Receipt Budget"),
    "Cesses": ("Revenue", "Each cess and surcharge", "Receipt Budget"),
    "Expenditure": ("Expenditure", "Spending by type, capital part and subsidies", "Expenditure Profile"),
    "Major Items": ("Expenditure", "Interest, defence, subsidies, transport and other major items, with % of GDP", "Budget at a Glance"),
    "Major Items % of GDP": ("Expenditure", "The same items over time as a share of GDP", "Budget at a Glance"),
    "Ministries": ("Expenditure", "All ministries and departments", "Expenditure Profile"),
    "Schemes": ("Expenditure", "Every scheme, with filters by year and type", "Expenditure Profile"),
    "CGA vs Budget": ("CGA actuals", "Running year's figures against the Budget, adjusted for seasonality", "CGA monthly accounts, Budget"),
    "CGA Seasonality": ("CGA actuals", "Share of a year usually done by the same month", "CGA monthly accounts"),
    "CGA Monthly": ("CGA actuals", "Receipts, spending and deficits month by month", "CGA monthly accounts"),
    "States": ("Expenditure", "Tax devolution by State, grants and loans", "Receipt Budget, Expenditure Profile"),
}
TABS = {"Summary": NAVY, "Revenue": "548235", "Expenditure": "C55A11", "CGA actuals": "7030A0",
        "Budget at a Glance by year": "7F7F7F"}


def _link(ws, ref, sheet, text=None, target="A1"):
    c = ws[ref]
    if text is not None:
        c.value = text
    ws[ref].hyperlink = Hyperlink(ref=ref, location=f"'{sheet}'!{target}", display=str(c.value))
    c.font = LINK


def _span(years):
    """'FY20-FY23, FY25' from FY start years."""
    runs = []
    for y in sorted(years):
        if runs and y == runs[-1][1] + 1:
            runs[-1][1] = y
        else:
            runs.append([y, y])
    return ", ".join(_fy(a) if a == b else f"{_fy(a)}-{_fy(b)}" for a, b in runs)


def mismatches(parsed: dict, details: dict) -> list:
    """Years whose Budget at a Glance total expenditure differs from Expenditure Profile Statement 1 in any column."""
    bad = []
    for y, p in parsed.items():
        a = p["items"].get("total_expenditure") or {}
        b = ((details.get(y) or {}).get("summary") or {}).get("total_through_budget") or {}
        if any(a.get(k) and b.get(k) and abs(a[k] / b[k] - 1) > 0.005 for k, _ in COLS):
            bad.append(y)
    return sorted(bad)


def add_navigation(wb, parsed: dict, unit: str, covers: dict):
    """Linked contents on the Cover, and on each sheet a link back plus jumps to each Budget year."""
    ws = wb["Cover"]
    _header(ws, 7, ["Sheet", "What it shows", "Years", "Source"])
    ws["A3"], ws["A3"].font = "Click a sheet name to open it. Every sheet has a link back here.", BODY
    r, group = 7, None
    by_fy = {_fy(y): y for y in parsed}
    for name in wb.sheetnames[1:]:
        s = wb[name]
        if name in ABOUT:
            g, text, src = ABOUT[name]
            years = covers.get(name) or list(getattr(s, "block_cols", None) or parsed)
        else:
            g, text, src, years = "Budget at a Glance by year", f"Budget at a Glance, {name}", "Budget at a Glance", [by_fy[name]]
        if g != group:
            group, r = g, r + 1
            for c in range(1, 5):
                cell = ws.cell(row=r, column=c, value=g if c == 1 else None)
                cell.font, cell.border, cell.fill = HDR, BOX, PatternFill("solid", fgColor=MID)
        r += 1
        for c, v in enumerate((name, text, _span(years), src), 1):
            _body(ws, r, c, v)
        _link(ws, f"A{r}", name)
        s.sheet_properties.tabColor = TABS[g]
        _link(s, "A3", "Cover", "\u2190 Contents")
        jumps = {y: f"{get_column_letter(c)}4" for y, c in getattr(s, "block_cols", {}).items()}
        jumps = jumps or {y: f"A{n}" for y, n in getattr(s, "year_rows", {}).items()}
        if len(jumps) > 1:
            for c, (y, target) in enumerate(jumps.items(), 2):
                _link(s, f"{get_column_letter(c)}3", name, f"Go to {_fy(y)}", target)
    ws.freeze_panes = "A8"
    for col, w in zip("ABCD", (30, 72, 26, 40)):
        ws.column_dimensions[col].width = w


def build_workbook(parsed: dict, col: str = "be_next", unit: str = "Rs crore (as published)", details: dict | None = None,
                   accounts: dict | None = None) -> Workbook:
    """parsed: {year: {"items": {...}, "missing": [...]}}; details: {year: detail.load(year)} adds revenue and expenditure sheets;
    accounts: cga.load() adds CGA's monthly accounts."""
    from . import excel_cga, excel_detail
    wb = Workbook()
    ws = wb.active
    ws.title = "Cover"
    _title(ws, "Union Budget Analysis", "Source: indiabudget.gov.in")
    ws["A4"] = "Years covered"
    ws["B4"] = ", ".join(_fy(y) for y in sorted(parsed))
    ws["A5"] = "Figures"
    ws["B5"] = unit + ". BE = budget estimate, RE = revised estimate"
    for a in ("A4", "A5"):
        ws[a].font = Font(name="Arial", size=12, bold=True, color=NAVY)
    for b in ("B4", "B5"):
        ws[b].font = BODY
    add_comparison(wb, parsed, col, unit)
    add_vs_prev(wb, parsed, unit)
    add_gdp_share(wb, parsed)
    add_gdp_series(wb)
    gdp = {y: [(p["items"].get("gdp") or {}).get(k) for k in excel_detail.C4] for y, p in parsed.items()}
    covers, failed = excel_detail.add_all(wb, details or {}, unit, gdp)
    before = list(wb.sheetnames)
    try:
        covers.update(excel_cga.add(wb, accounts, parsed, details or {}))
    except Exception as e:  # the Budget sheets must still reach the reader
        for name in set(wb.sheetnames) - set(before):
            del wb[name]
        failed.append(f"CGA sheets left out: {type(e).__name__}: {e}")
    if set(wb.sheetnames) - set(before):
        ws["A2"] = "Sources: indiabudget.gov.in, cga.nic.in"
    for y in sorted(parsed, reverse=True):
        add_year_sheet(wb, y, parsed[y], unit)
    add_navigation(wb, parsed, unit, covers)
    for y in mismatches(parsed, details or {}):
        text = (f"Check {_fy(y)}: Budget at a Glance columns do not match the Expenditure Profile (total expenditure differs). "
                "Use the Revenue and Expenditure sheets for that year.")
        for s in (ws, wb[_fy(y)]):
            c = s.cell(row=s.max_row + 2, column=1, value=text)
            c.font = WARN
    for text in failed:
        c = ws.cell(row=ws.max_row + 2, column=1, value=text)
        c.font = WARN
    return wb


def export(years: list[int], out: Path | None = None, parsed_dir: Path | None = None, col: str = "be_next") -> Path:
    d = parsed_dir or ROOT / "data" / "parsed"
    parsed = {y: json.loads((d / f"{y}.json").read_text()) for y in years}
    details = {y: json.loads(p.read_text()) for y in years if (p := d / f"{y}_detail.json").exists()}
    out = out or ROOT / "data" / "out" / f"budget_{min(years)}-{max(years)}.xlsx"
    out.parent.mkdir(parents=True, exist_ok=True)
    build_workbook(parsed, col, details=details, accounts=cga.load(d)).save(out)
    return out


if __name__ == "__main__":
    print(export([int(a) for a in sys.argv[1:]]))
