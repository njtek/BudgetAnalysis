"""Rule-based fiscal, financing, bond-market, revenue-realism and bank-treasury analysis from Budget tables.

All inputs are parsed Budget numbers (Rs crore). Nothing here needs an API key.
"""
from statistics import median

from .analyst import inr
from .detail import gdp_table

KEYS = ["corporation_tax", "income_tax", "gst", "union_excise", "customs"]
HEADS = {"corporation_tax": "Corporation tax", "income_tax": "Income tax", "gst": "GST (incl. cess)",
         "union_excise": "Union excise duties", "customs": "Customs duty", "gross_tax_revenue": "Gross tax revenue",
         "net_tax_revenue": "Net tax revenue (Centre)", "dividends_profits": "Dividends and profits (incl. RBI)",
         "interest_receipts": "Interest receipts", "non_tax_revenue": "Total non-tax revenue",
         "disinvestment_misc_capital": "Disinvestment / misc. capital receipts"}


def _g(a, b):
    return None if a is None or not b else a / b - 1


def ngdp(year):
    gt = gdp_table()
    return _g(gt.get(year), gt.get(year - 1)), _g(gt.get(year - 1), gt.get(year - 2))


# ---------- financing and borrowing ----------
def trend_rows(detail):
    tr = detail.get("trends") or {}
    return tr.get("years") or [], tr.get("kinds"), tr.get("rows") or {}


def financing(detail):
    """Per year: FD split into net G-sec, small savings, T-bills, other (residual) in Rs crore and % of FD."""
    yrs, kinds, r = trend_rows(detail)
    if not yrs or not all(k in r for k in ("fiscal_deficit", "net_market_borrowings")):
        return None
    out = {"years": yrs, "kinds": kinds, "abs": {"Net G-sec (dated)": [], "Small savings (net)": [], "T-bills / short-term": [], "Other (cash balance, external, etc.)": []}, "fd": r["fiscal_deficit"]}
    for i in range(len(yrs)):
        fd, nm = r["fiscal_deficit"][i], r["net_market_borrowings"][i]
        ss = r.get("small_savings_net", [0] * len(yrs))[i]
        tb = r.get("short_term_borrowings", [0] * len(yrs))[i]
        for k, v in zip(out["abs"], (nm, ss, tb, fd - nm - ss - tb)):
            out["abs"][k].append(v)
    out["pct"] = {k: [v / f * 100 if f else 0 for v, f in zip(vs, r["fiscal_deficit"])] for k, vs in out["abs"].items()}
    return out


def borrowing_rows(detail):
    """Full market-borrowing table incl. derived ratios. Returns (years, kinds, [(label, [values], fmt)])."""
    yrs, kinds, r = trend_rows(detail)
    if not yrs or "gross_market_borrowings" not in r:
        return None
    gt = gdp_table()
    n = len(yrs)
    gdp = [gt.get(y) for y in yrs]
    gr, nt, rp, fd = r["gross_market_borrowings"], r.get("net_market_borrowings", [0] * n), r.get("repayments", [0] * n), r.get("fiscal_deficit", [0] * n)
    yoy = lambda xs: [None] + [_g(xs[i], xs[i - 1]) for i in range(1, n)]
    div = lambda a, b: [x / y if x is not None and y else None for x, y in zip(a, b)]
    rows = [("Gross market borrowings (Rs crore)", gr, "n"), ("  of which fresh", r.get("fresh_borrowings"), "n"),
            ("  of which switching", r.get("switching"), "n"), ("Less: repayments", rp, "n"),
            ("Net market borrowings (Rs crore)", nt, "n"), ("T-bills / short-term, net", r.get("short_term_borrowings"), "n"),
            ("Small savings, net", r.get("small_savings_net"), "n"), ("Fiscal deficit", fd, "n"),
            ("Gross, growth y/y", yoy(gr), "p"), ("Net, growth y/y", yoy(nt), "p"),
            ("Gross as % of GDP", div(gr, gdp), "p"), ("Net as % of GDP", div(nt, gdp), "p"),
            ("Net G-sec as % of fiscal deficit", div(nt, fd), "p"), ("Repayments as % of gross (rollover load)", div(rp, gr), "p"),
            ("Switching as % of gross", div(r.get("switching") or [0] * n, gr), "p")]
    return yrs, kinds, [(a, b, c) for a, b, c in rows if b]


def _f(x):
    try:
        return float(str(x).replace("%", "").replace(",", "").strip())
    except (TypeError, ValueError):
        return None


def expectations(market):
    """Consensus numbers typed in the app form: fiscal deficit % GDP, gross and net borrowing (Rs lakh crore)."""
    m = market or {}
    return {k: _f(m.get(f"Expected: {lab}")) for k, lab in (("fd", "Fiscal deficit % of GDP"), ("gross", "Gross borrowing Rs lakh cr"), ("net", "Net borrowing Rs lakh cr"))
            if _f(m.get(f"Expected: {lab}")) is not None}


def scorecard(year, parsed, detail, rev=None, extras=None, expect=None):
    """Bond-market read. Returns (items, label, score). items = [(factor, reading, signal, basis)].
    With consensus numbers the surprise items drive the label; without them the label is 'Unscored'."""
    it = parsed["items"]
    g = it.get("gdp", {})
    yrs, kinds, r = trend_rows(detail)
    out = []
    expect = expect or {}

    def last(k, i=-1):
        x = r.get(k)
        return x[i] if x and len(x) >= 2 else None
    fd = it.get("fiscal_deficit", {})
    surprise = []
    if expect.get("fd") is not None and fd.get("be_next") and g.get("be_next"):
        c = fd["be_next"] / g["be_next"] * 100
        d = c - expect["fd"]
        s_ = "positive" if d < -0.05 else "negative" if d > 0.05 else "neutral"
        surprise.append(("Fiscal deficit vs consensus", f"{c:.1f}% of GDP against {expect['fd']:.1f}% expected ({d:+.2f} pp).", s_, "expectation"))
    for key, lab, k in (("net", "Net borrowing vs consensus", "net_market_borrowings"), ("gross", "Gross borrowing vs consensus", "gross_market_borrowings")):
        v = last(k)
        if expect.get(key) is not None and v:
            d = v / 1e5 - expect[key]
            tol = 0.1 * expect[key]
            s_ = "negative" if d > tol * 0.5 else "positive" if d < -tol * 0.5 else "neutral"
            surprise.append((lab, f"Rs {v / 1e5:.2f} lakh cr against Rs {expect[key]:.2f} lakh cr expected ({d:+.2f}).", s_, "expectation"))
    out.extend(surprise)
    if fd.get("be_next") and fd.get("re") and g.get("be_next") and g.get("re"):
        c, p = fd["be_next"] / g["be_next"] * 100, fd["re"] / g["re"] * 100
        s = "positive" if c < p - 0.05 else "negative" if c > p + 0.05 else "neutral"
        out.append(("Fiscal deficit path", f"{c:.1f}% of GDP in BE vs {p:.1f}% in RE ({c - p:+.2f} pp).", s))
    nt, ntp = last("net_market_borrowings"), last("net_market_borrowings", -2)
    if nt and ntp:
        gg = nt / ntp - 1
        s = "negative" if gg > 0.10 else "positive" if gg < -0.03 else "neutral"
        out.append(("Net G-sec supply", f"Rs {nt/1e5:.2f} lakh cr, {gg*100:+.1f}% vs RE (Rs {ntp/1e5:.2f} lakh cr).", s))
    gb, gbp = last("gross_market_borrowings"), last("gross_market_borrowings", -2)
    rp, rpp = last("repayments"), last("repayments", -2)
    if gb and gbp:
        gg = gb / gbp - 1
        s = "negative" if gg > 0.12 else "positive" if gg < -0.03 else "neutral"
        txt = f"Rs {gb/1e5:.2f} lakh cr, {gg*100:+.1f}% vs RE."
        if rp and gb:
            txt += f" Repayments are {rp/gb*100:.0f}% of gross, so the rollover load is {'rising' if rpp and rp / gb > rpp / gbp else 'easing'}."
        out.append(("Gross supply and rollover", txt, s))
    fdv = fd.get("be_next"), fd.get("re")
    if nt and ntp and all(fdv):
        a, b = nt / fdv[0] * 100, ntp / fdv[1] * 100
        s = "negative" if a > b + 2 else "positive" if a < b - 2 else "neutral"
        out.append(("Reliance on the G-sec market", f"Net G-secs fund {a:.0f}% of the fiscal deficit (RE: {b:.0f}%).", s))
    tb, tbp = last("short_term_borrowings"), last("short_term_borrowings", -2)
    if tb is not None and tbp is not None and (tb or tbp):
        s = "negative" if tb > tbp + 20000 else "positive" if tb < tbp - 20000 else "neutral"
        out.append(("T-bills", f"Net T-bill financing Rs {inr(tb)} cr vs Rs {inr(tbp)} cr in RE. " + ("More bills add to short-end supply." if s == "negative" else "Bills add little pressure." if s != "positive" else "Less bill supply helps money-market rates."), s))
    ss, ssp = last("small_savings_net"), last("small_savings_net", -2)
    if ss and ssp:
        out.append(("Small savings", f"Net inflow Rs {ss/1e5:.2f} lakh cr vs Rs {ssp/1e5:.2f} lakh cr in RE. " + ("Less non-market financing pushes more onto G-secs." if ss < ssp * 0.95 else "Non-market financing holds up."), "negative" if ss < ssp * 0.95 else "neutral"))
    rd, ex = it.get("revenue_deficit", {}), it.get("capital_expenditure", {})
    if rd.get("be_next") and fd.get("be_next") and rd.get("re") and fd.get("re"):
        a, b = rd["be_next"] / fd["be_next"] * 100, rd["re"] / fd["re"] * 100
        s = "positive" if a < b - 2 else "negative" if a > b + 2 else "neutral"
        out.append(("Quality of the deficit", f"{a:.0f}% of the fiscal deficit funds revenue spending (RE: {b:.0f}%). Capex is {ex.get('be_next', 0) / fd['be_next'] * 100:.0f}% of the deficit.", s))
    ip, rr = it.get("interest_payments", {}), it.get("revenue_receipts", {})
    if all(ip.get(k) and rr.get(k) for k in ("be_next", "re")):
        a, b = ip["be_next"] / rr["be_next"] * 100, ip["re"] / rr["re"] * 100
        out.append(("Interest burden", f"Interest takes {a:.1f}% of revenue receipts (RE: {b:.1f}%).", "negative" if a > b + 0.3 else "positive" if a < b - 0.3 else "neutral"))
    if rev:
        st = [x for x in rev["rows"] if x["verdict"] == "Stretch" and x["key"] in KEYS + ["net_tax_revenue"]]
        out.append(("Revenue assumptions", ("Stretch assumptions in " + ", ".join(x["label"].lower() for x in st) + " raise the risk of a shortfall and extra borrowing.") if st else "No tax head looks stretched, so slippage risk is limited.", "negative" if st else "positive"))
    out = [t if len(t) == 4 else (*t, "last year") for t in out]
    sign = {"positive": 1, "negative": -1}
    if surprise:
        score = sum(sign.get(t[2], 0) for t in surprise)
        label = "Supportive" if score >= 1 else "Cautious" if score <= -1 else "Neutral"
    else:
        score = sum(sign.get(t[2], 0) for t in out)
        label = "Unscored"
    return out, label, score


def weekly_supply(detail):
    _, _, r = trend_rows(detail)
    gb = (r.get("gross_market_borrowings") or [None])[-1]
    return None if not gb else gb / 52


# ---------- revenue realism ----------
def revenue(year, detail, details):
    """Per head: growth assumptions, history and a realism verdict. details: {year: detail}."""
    ab = detail.get("abstract") or {}
    ng, ngp = ngdp(year)
    if not ab or not ng:
        return None
    rows = []
    for k in KEYS + ["gross_tax_revenue", "net_tax_revenue", "dividends_profits", "interest_receipts", "non_tax_revenue", "disinvestment_misc_capital"]:
        v = ab.get(k)
        if not v or len(v) < 4 or not v[2]:
            continue
        a, be, re_, nx = v
        g_be, g_re = _g(nx, re_), _g(re_, a)
        bu = g_be / ng if g_be is not None and ng else None
        # history: actual vs BE hit ratio and actual growth
        hits, grow = [], []
        ys = sorted(y for y in details if details[y].get("abstract", {}).get(k))
        for y in ys:
            nxt = details.get(y + 1, {}).get("abstract", {}).get(k)
            cur = details[y]["abstract"][k]
            if nxt and cur[1] and nxt[0]:
                hits.append(nxt[0] / cur[1])
            if cur[0] and details[y]["abstract"][k][0] and details.get(y - 1, {}).get("abstract", {}).get(k) and details[y - 1]["abstract"][k][0]:
                grow.append(cur[0] / details[y - 1]["abstract"][k][0] - 1)
        hit = median(hits[-5:]) if hits else None
        hit_n = len(hits[-5:])
        hg = median(grow[-5:]) if grow else None
        hg_n = len(grow[-5:])
        if k == "disinvestment_misc_capital":
            verdict = "Stretch" if nx > re_ * 1.5 or (hit is not None and hit < 0.8 and nx > re_) else "Realistic"
        elif g_be is None:
            verdict = "n/a"
        else:
            hi = max(ng * 1.15, (hg + 0.03) if hg is not None else 0)
            lo = min(ng * 0.75, (hg - 0.03) if hg is not None else 1)
            verdict = "Stretch" if g_be > hi else "Conservative" if g_be < lo else "Realistic"
            if verdict == "Realistic" and hit is not None and hit < 0.96 and bu and bu > 1.0:
                verdict = "Stretch"
        why = f"Budgeted growth of {g_be * 100:.1f}% compares with nominal GDP growth of {ng * 100:.1f}%" + (f" (buoyancy {bu:.2f})." if bu is not None else ".")
        if hg is not None and hit is not None:
            why += (f" Over the last {hg_n} years collections grew a median {hg * 100:.1f}% a year and came in at {hit * 100:.0f}% of the Budget Estimate"
                    f" (median of {hit_n} years).")
        elif hg is not None:
            why += f" Collections grew a median {hg * 100:.1f}% a year over the last {hg_n} years."
        rows.append({"key": k, "label": HEADS[k], "vals": v, "g_be": g_be, "g_re": g_re, "bu": bu, "hit": hit, "hit_n": hit_n, "hist_g": hg, "verdict": verdict, "why": why})
    return {"rows": rows, "ngdp": ng, "ngdp_prev": ngp}


def tax_gdp(parsed):
    g = parsed["items"].get("gdp", {})
    t = parsed["items"].get("tax_revenue_net", {})
    return {c: t[c] / g[c] * 100 for c in ("re", "be_next") if t.get(c) and g.get(c)}


# ---------- banks ----------
def mtm_table(cfg):
    """Illustrative MTM loss (% of AFS+HFT book) = duration x shock."""
    return [[f"{d:g} yrs"] + [f"{d * s / 100:.2f}%" for s in cfg["shocks_bps"]] for d in cfg["durations"]]
