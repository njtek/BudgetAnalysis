"""Derive comparison rows and ratios from parsed Budget at a Glance data.

One BAG file for year Y holds: actual (FY Y-2), be + re (FY Y-1), be_next (FY Y = current BE).
"""
SECTIONS = {
    "fiscal": ["fiscal_deficit", "revenue_deficit", "effective_revenue_deficit", "primary_deficit"],
    "borrowing": ["borrowings_other_liabilities", "fiscal_deficit"],
    "receipts": ["tax_revenue_net", "non_tax_revenue", "revenue_receipts", "capital_receipts", "disinvestment", "total_receipts"],
    "spending": ["revenue_expenditure", "capital_expenditure", "interest_payments", "total_expenditure"],
}

LABELS = {"tax_revenue_net": "Net Tax Revenue", "non_tax_revenue": "Non-Tax Revenue"}


def label(key: str) -> str:
    return LABELS.get(key) or key.replace("_", " ").title()


def pct(cur, base):
    if cur is None or base in (None, 0):
        return None
    return cur / base - 1


def rows(parsed: dict, keys=None) -> list[dict]:
    """Comparison rows: actual(Y-2) info, prev BE, prev RE, current BE, growth vs BE and RE."""
    out = []
    for k, v in parsed["items"].items():
        if keys and k not in keys:
            continue
        out.append({
            "key": k, "label": label(k),
            "actual": v.get("actual"), "prev_be": v.get("be"), "prev_re": v.get("re"),
            "cur_be": v.get("be_next"),
            "vs_be": pct(v.get("be_next"), v.get("be")),
            "vs_re": pct(v.get("be_next"), v.get("re")),
        })
    return out


def _g(parsed, key, col):
    return parsed["items"].get(key, {}).get(col)


def ratios(parsed: dict) -> dict:
    """Shares in current BE (and prev RE for contrast). None when inputs missing."""
    def share(num, den, col):
        n, d = _g(parsed, num, col), _g(parsed, den, col)
        return None if n is None or not d else n / d
    r = {}
    for col, tag in (("be_next", "cur_be"), ("re", "prev_re")):
        r[f"capex_share_of_expenditure_{tag}"] = share("capital_expenditure", "total_expenditure", col)
        r[f"interest_share_of_revenue_receipts_{tag}"] = share("interest_payments", "revenue_receipts", col)
        r[f"tax_share_of_receipts_{tag}"] = share("tax_revenue_net", "total_receipts", col)
        r[f"fiscal_deficit_share_of_expenditure_{tag}"] = share("fiscal_deficit", "total_expenditure", col)
    return r


def trend(parsed_by_year: dict, key: str, col: str = "be_next") -> dict:
    return {y: p["items"].get(key, {}).get(col) for y, p in sorted(parsed_by_year.items())}


def fy(year: int) -> str:
    return f"FY{(year + 1) % 100:02d}"


GDP_COLS = ("actual", "be", "re", "be_next")


def gdp_share(parsed: dict, key: str, col: str):
    """Item as % of nominal GDP for one column; None when item or GDP missing."""
    g = parsed["items"].get("gdp", {}).get(col)
    v = parsed["items"].get(key, {}).get(col)
    return None if v is None or not g else v / g * 100


def pp_changes(parsed: dict, key: str) -> dict:
    """Change in % of GDP, percentage points: current BE vs prev BE and vs prev RE."""
    cur = gdp_share(parsed, key, "be_next")
    out = {}
    for tag, col in (("vs_be", "be"), ("vs_re", "re")):
        b = gdp_share(parsed, key, col)
        out[tag] = None if cur is None or b is None else cur - b
    return out


def gdp_prompt_table(parsed: dict, year: int) -> str:
    """Normalised comparison table for the commentary prompt: % of GDP and pp changes."""
    g = parsed["items"].get("gdp", {})
    if not g.get("be_next"):
        return "GDP not available: compare years using growth rates and shares of totals only, not rupee levels."
    lines = [f"Nominal GDP, Rs crore: {fy(year-2)} {g.get('actual', 0):,.0f} | {fy(year-1)} {g.get('re', 0):,.0f} | {fy(year)} {g['be_next']:,.0f}",
             f"% of GDP. Columns: Actual {fy(year-2)} | BE {fy(year-1)} | RE {fy(year-1)} | BE {fy(year)} (current) | change vs prev BE (pp) | change vs prev RE (pp)"]
    f = lambda x: "n/a" if x is None else f"{x:.2f}%"
    d = lambda x: "n/a" if x is None else f"{x:+.2f} pp"
    for k in parsed["items"]:
        if k == "gdp":
            continue
        s = [gdp_share(parsed, k, c) for c in GDP_COLS]
        if any(x is not None for x in s):
            pc = pp_changes(parsed, k)
            lines.append(f"{label(k)}: " + " | ".join(f(x) for x in s) + f" | {d(pc['vs_be'])} | {d(pc['vs_re'])}")
    return "\n".join(lines)


def as_prompt_table(parsed: dict, year: int) -> str:
    lines = [f"Rs crore, reference levels only; compare years with the % of GDP table. Columns: Actual {fy(year-2)} | BE {fy(year-1)} | RE {fy(year-1)} | BE {fy(year)} (current) | growth vs prev BE | vs prev RE"]
    f = lambda x: "n/a" if x is None else f"{x:,.0f}"
    p = lambda x: "n/a" if x is None else f"{x*100:.1f}%"
    for r in rows(parsed):
        lines.append(f"{r['label']}: {f(r['actual'])} | {f(r['prev_be'])} | {f(r['prev_re'])} | {f(r['cur_be'])} | {p(r['vs_be'])} | {p(r['vs_re'])}")
    return "\n".join(lines)


def auto_summary(parsed: dict, year: int) -> str:
    """Key-number bullets from data only (no AI)."""
    def r(key):
        return next((x for x in rows(parsed, [key])), None)
    def money(v):
        return "n/a" if v is None else f"Rs {v/1e5:,.2f} lakh crore"
    def chg(v):
        return "" if v is None else f" ({'up' if v >= 0 else 'down'} {abs(v)*100:.1f}%)"
    out = []
    for key, name in (("fiscal_deficit", "Fiscal deficit"), ("revenue_deficit", "Revenue deficit"),
                      ("primary_deficit", "Primary deficit"), ("tax_revenue_net", "Net tax revenue"),
                      ("capital_expenditure", "Capital expenditure"), ("interest_payments", "Interest payments"),
                      ("total_expenditure", "Total expenditure"), ("disinvestment", "Disinvestment / misc. capital receipts")):
        x = r(key)
        if x and x["cur_be"] is not None:
            g = lambda v: "n/a" if v is None else f"{'up' if v >= 0 else 'down'} {abs(v)*100:.1f}%"
            sh, pc = gdp_share(parsed, key, "be_next"), pp_changes(parsed, key)
            if sh is not None and pc["vs_re"] is not None:
                pb = f" and {abs(pc['vs_be']):.2f} pp {'above' if pc['vs_be'] >= 0 else 'below'} the previous BE" if pc["vs_be"] is not None else ""
                out.append(f"- {name}, {fy(year)} BE: {sh:.2f}% of GDP ({money(x['cur_be'])}), {abs(pc['vs_re']):.2f} pp {'above' if pc['vs_re'] >= 0 else 'below'} {fy(year-1)} RE{pb}.")
            else:
                out.append(f"- {name}, {fy(year)} BE: {money(x['cur_be'])}. Vs {fy(year-1)} RE ({money(x['prev_re'])}): {g(x['vs_re'])}. Vs previous BE: {g(x['vs_be'])}.")
    rt = ratios(parsed)
    c, p = rt.get("capex_share_of_expenditure_cur_be"), rt.get("capex_share_of_expenditure_prev_re")
    if c is not None and p is not None:
        out.append(f"- Capex is {c*100:.1f}% of total expenditure (RE {fy(year-1)}: {p*100:.1f}%).")
    c, p = rt.get("interest_share_of_revenue_receipts_cur_be"), rt.get("interest_share_of_revenue_receipts_prev_re")
    if c is not None and p is not None:
        out.append(f"- Interest takes {c*100:.1f}% of revenue receipts (RE {fy(year-1)}: {p*100:.1f}%).")
    return "\n".join(out)
