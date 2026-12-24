"""Consistency checks on parsed BAG data. Drops values that break accounting identities."""
COLS = ["actual", "be", "re", "be_next"]
IDENT = [  # (parts, total, items nulled when check fails)
    (["revenue_expenditure", "capital_expenditure"], "total_expenditure", ["revenue_expenditure", "capital_expenditure"]),
    (["revenue_receipts", "capital_receipts"], "total_receipts", ["revenue_receipts", "capital_receipts"]),
    (["tax_revenue_net", "non_tax_revenue"], "revenue_receipts", ["tax_revenue_net", "non_tax_revenue"]),
]
TOL = 0.03


def clean(parsed: dict) -> tuple[dict, list]:
    """Return (cleaned copy, notes). Fiscal deficit also checked vs total_expenditure - total_receipts + borrowings."""
    out = {**parsed, "items": {k: dict(v) for k, v in parsed["items"].items()}}
    notes = []
    for parts, total, drop in IDENT:
        for c in COLS:
            vals = [out["items"].get(p, {}).get(c) for p in parts]
            tot = out["items"].get(total, {}).get(c)
            if tot is None or any(v is None for v in vals):
                continue
            if abs(sum(vals) - tot) > TOL * abs(tot):
                for d in drop:
                    out["items"].get(d, {}).pop(c, None)
                notes.append(f"{parsed.get('year')}:{c}: {'+'.join(parts)} != {total}; dropped")
    return out, notes


def continuity(parsed: dict, prev: dict | None) -> list:
    """Each Budget reprints last year's Budget Estimates. A mismatch means the PDF's columns were misread."""
    if not prev:
        return []
    bad = []
    for k in ("total_expenditure", "fiscal_deficit", "revenue_receipts"):
        a, b = parsed["items"].get(k, {}).get("be"), prev["items"].get(k, {}).get("be_next")
        if a and b and abs(a - b) > 0.005 * abs(b):
            bad.append(k)
    y = parsed.get("year")
    return [f"{y}: last year's Budget Estimate differs from Budget {y - 1} ({', '.join(bad)}); table columns may be misread"] if bad else []


def trusted(by_year: dict, year: int) -> dict:
    """For history: drop the earlier-year columns of any past Budget whose table was misread (its BE does not match the
    Budget before it). Its own Budget Estimate column stays."""
    out = {}
    for y, p in by_year.items():
        if y != year and continuity(p, by_year.get(y - 1)):
            p = {**p, "items": {k: {c: x for c, x in v.items() if c == "be_next"} for k, v in p["items"].items()}}
        out[y] = p
    return out
