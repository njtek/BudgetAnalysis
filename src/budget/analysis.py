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
        out.append(("Deficit composition", f"{a:.0f}% of the fiscal deficit funds revenue spending (RE: {b:.0f}%). Capex is {ex.get('be_next', 0) / fd['be_next'] * 100:.0f}% of the deficit.", s))
    ip, rr = it.get("interest_payments", {}), it.get("revenue_receipts", {})
    if all(ip.get(k) and rr.get(k) for k in ("be_next", "re")):
        a, b = ip["be_next"] / rr["be_next"] * 100, ip["re"] / rr["re"] * 100
        out.append(("Interest burden", f"Interest takes {a:.1f}% of revenue receipts (RE: {b:.1f}%).", "negative" if a > b + 0.3 else "positive" if a < b - 0.3 else "neutral"))
    if rev:
        st = [x for x in rev["rows"] if x["verdict"] == "Ambitious" and x["key"] in KEYS + ["net_tax_revenue"]]
        out.append(("Revenue assumptions", ("Ambitious assumptions in " + ", ".join(x["label"][:1].lower() + x["label"][1:] if x["label"][1:2].islower() else x["label"] for x in st) + " raise the risk of a shortfall and extra borrowing.") if st else "No tax head appears ambitious, so the risk of slippage is limited.", "negative" if st else "positive"))
    out = [t if len(t) == 4 else (*t, "last year") for t in out]
    sign = {"positive": 1, "negative": -1}
    if surprise:
        score = sum(sign.get(t[2], 0) for t in surprise)
        label = "Supportive" if score >= 1 else "Cautious" if score <= -1 else "Neutral"
    else:
        score = sum(sign.get(t[2], 0) for t in out)
        label = "Unscored"
    return out, label, score


def new_supply(detail) -> list:
    """G-secs sold for cash each year, Rs crore. Gross borrowing also counts switches, which swap one bond for another
    and bring no new paper to the market. Documents that do not show the split give the gross figure."""
    r = trend_rows(detail or {})[2]
    gross = r.get("gross_market_borrowings") or []
    at = lambda k, i: (r.get(k) or [None] * len(gross))[i]
    return [at("fresh_borrowings", i) or (g - (at("switching", i) or 0) if g else None) for i, g in enumerate(gross)]


def weekly_supply(detail, prev_detail=None):
    """Average new G-sec supply a week, Rs crore, without switches: {cur, prev_be, prev, prev_kind}.
    prev is last year's latest figure (RE, or Actual once published); prev_be is what last year's Budget had planned."""
    kinds, new = trend_rows(detail)[1], new_supply(detail)
    if not new or not new[-1]:
        return None
    old = (new_supply(prev_detail) or [None])[-1]
    prev = new[-2] if len(new) > 1 else None
    return {"cur": new[-1] / 52, "prev_be": old / 52 if old else None, "prev": prev / 52 if prev else None,
            "prev_kind": (kinds or ["RE"] * len(new))[-2] if len(new) > 1 else ""}


def deficit_drivers(parsed):
    """What moves the deficit between RE and BE, in pp of GDP; negative narrows it. [(label, pp)] adding up to the change."""
    it = parsed["items"]
    g = it.get("gdp") or {}
    sh = lambda k, c: it[k][c] / g[c] * 100
    need = ("tax_revenue_net", "revenue_receipts", "total_expenditure", "capital_expenditure", "interest_payments", "fiscal_deficit")
    if not all(g.get(c) and it.get(k, {}).get(c) is not None for k in need for c in ("re", "be_next")):
        return []
    d = {k: sh(k, "be_next") - sh(k, "re") for k in need}
    rows = [("Net tax revenue", -d["tax_revenue_net"]), ("Non-tax revenue", -(d["revenue_receipts"] - d["tax_revenue_net"])),
            ("Interest payments", d["interest_payments"]), ("Capital expenditure", d["capital_expenditure"]),
            ("Other revenue spending", d["total_expenditure"] - d["capital_expenditure"] - d["interest_payments"])]
    rows.append(("Asset sales and loan recoveries", d["fiscal_deficit"] - sum(v for _, v in rows)))
    return rows


# ---------- announcements behind the tax numbers ----------
_UP = r"\b(?:rais\w*|increas\w*|hik\w*|levy|impos\w*|additional)\b"
_CUT = r"\b(?:reduc\w*|lower\w*|cut|exempt\w*|nil|remov\w*|waiv\w*|abolish\w*|no income tax|increas\w*|enhanc\w*|rais\w*)\b"
# head, what the paragraph must mention, what it must do, effect on collections (+1 up, -1 down, 0 timing or certainty), how to describe it
MEASURES = [
    ("income_tax", r"\bSTT\b|securities transaction tax", _UP, 1, "higher securities transaction tax"),
    ("income_tax", r"\bSTT\b|securities transaction tax", r"\b(?:reduc\w*|lower\w*|abolish\w*)\b", -1, "lower securities transaction tax"),
    ("income_tax", r"\bslabs?\b|\brebate\b|standard deduction|no income tax (?:payable|up ?to)", _CUT, -1, "personal income tax relief"),
    ("income_tax", r"\bTCS\b|tax collect\w* at source", r"\b(?:reduc\w*|remov\w*|rationali[sz]\w*)\b", 0, "lower TCS rates, which shift timing more than the final tax"),
    ("income_tax", r"foreign asset disclosure|voluntary disclosure|undisclosed (?:income|asset)", r"scheme|window", 1, "a one-time disclosure window"),
    ("income_tax", r"long[- ]term capital gains|short[- ]term (?:capital )?gains", _UP, 1, "higher capital gains tax"),
    ("corporation_tax", r"\bMAT\b|Minimum Alternate Tax", r"rate[^.]{0,60}(?:reduc|lower)|(?:reduc|lower)\w*[^.]{0,60}rate", -1, "a lower MAT rate"),
    ("corporation_tax", r"buy-?back", r"additional", 1, "an extra buyback tax on promoters"),
    ("corporation_tax", r"tax holiday|exemption from income tax", r"compan|non-resident", -1, "tax holidays for foreign investors"),
    ("corporation_tax", r"corporate tax rate|corporation tax rate|rate of corporate tax|tax rate (?:on|for) (?:foreign |domestic )?compan", r"\b(?:reduc\w*|lower\w*)\b", -1, "a lower company tax rate"),
    ("corporation_tax", r"surcharge[^.]{0,80}compan|compan[^.]{0,80}surcharge", _UP, 1, "a higher surcharge on companies"),
    ("customs", r"customs", r"remov\w*[^.]{0,40}exemption|withdraw\w*|" + _UP + r"[^.]{0,40}(?:duty|BCD|rate)", 1, "removal of exemptions or higher duty on some goods"),
    ("customs", r"customs duty|tariff rate|\bBCD\b", r"exempt basic|reduc\w* the (?:tariff|rate|BCD|basic)|exemption (?:given|on|to)|fully exempt", -1, "duty exemptions and cuts"),
    ("union_excise", r"excise", _UP + r"[^.]{0,60}(?:excise|duty|NCCD)", 1, "higher excise duty"),
    ("union_excise", r"excise", r"\b(?:exclu\w*|reduc\w*|exempt\w*)\b[^.]{0,120}excise|excise[^.]{0,60}\b(?:reduc\w*|exempt\w*)", -1, "excise relief"),
    ("gst", r"\bGST\b", r"rate rationali[sz]ation|(?:reduc|lower|cut)\w*[^.]{0,40}rates?", -1, "lower GST rates"),
    ("disinvestment_misc_capital", r"disinvest\w*|strategic sale|offer for sale|asset moneti[sz]ation|stake sale", r"propos\w*|will|shall|accelerat\w*", 1, "asset monetisation plans"),
]


def tax_drivers(speech, detail=None):
    """{head: [{effect, what, para}]}: announcements in the Speech, and levies that start or end in the tables."""
    from .highlights import split_paras
    import re
    out = {}
    paras = split_paras(speech or "")
    start = next((i for i, (_, p) in enumerate(paras) if re.search(r"direct tax", p, re.I) and i >= 0.35 * len(paras)), 0)
    for head, about, does, effect, what in MEASURES:
        for i, (no, p) in enumerate(paras):
            if (i >= start or head == "disinvestment_misc_capital") and re.search(about, p, re.I) and re.search(does, p, re.I) and re.search(r"propos|will be|shall", p, re.I):
                out.setdefault(head, []).append({"effect": effect, "what": what, "para": no})
                break
    lines = (detail or {}).get("taxlines") or []
    comp = [x for x in lines if "compensation" in x["label"].lower()]
    if comp and comp[0]["re"] and not comp[0]["be_next"]:
        out.setdefault("gst", []).append({"effect": -1, "what": "the end of the GST compensation cess", "para": None, "ends": comp[0]["re"]})
        out.setdefault("union_excise", []).append({"effect": 2, "what": "excise duty taking over from the GST compensation cess on tobacco", "para": None})
    return out


def judge(x, found, ng, prev_found=()):
    """Final call for a head: the arithmetic verdict weighed against announcements. Returns (view, sentence)."""
    ups, downs = [f["what"] for f in found if f["effect"] > 0], [f["what"] for f in found if f["effect"] < 0]
    timing = [f["what"] for f in found if f["effect"] == 0]
    say = lambda xs: xs[0] if len(xs) == 1 else ", ".join(xs[:-1]) + " and " + xs[-1]
    v = x["verdict"]
    ends = next((f["ends"] for f in found if f.get("ends")), None)
    if ends and x["vals"][2] > ends:
        like = x["vals"][3] / (x["vals"][2] - ends) - 1
        x["like"] = like
        view = "Conservative" if like < ng * 0.75 else "Realistic" if like <= ng * 1.15 else "Ambitious"
        return view, (f"The decline reflects a change in coverage, as compensation cess of Rs {inr(ends)} crore is no longer included. Like for like, GST grows {like * 100:.1f}%, "
                      + ("below nominal GDP growth, so the target is conservative." if view == "Conservative" else "in line with the economy." if view == "Realistic" else "faster than the economy."))
    if v == "Ambitious":
        if sum(f["effect"] for f in found) > 0:
            return "Ambitious, part explained", (f"The announcements justify part of the step-up: {say(ups)}." + (f" Against that stands {say(downs)}." if downs else "")
                                               + " The rest needs better compliance or faster growth.")
        if ups:
            return "Ambitious", f"The announcements pull both ways, with {say(ups)} on one side and {say(downs)} on the other, and do not fully account for growth this far above the historical trend."
        if downs:
            return "Ambitious", f"The announcements add to the challenge: they include {say(downs)}. The target therefore relies on growth and compliance."
        return "Ambitious", "No announcement in the Budget explains the step-up, so it rests on growth and compliance."
    if v == "Conservative":
        if downs:
            return "Conservative, explained", f"The low figure reflects policy: {say(downs)}. The headroom is therefore smaller than the headline figure suggests."
        return v, ("No announcement explains the low figure, which suggests some headroom" + (f", helped by {say(ups)}." if ups else "."))
    tail = []
    if ups:
        tail.append(f"a gain from {say(ups)}")
    if downs:
        tail.append(f"a loss from {say(downs)}")
    if timing and not tail:
        tail.append(say(timing))
    return v, (f"The announcements bring {' and '.join(tail)}; neither is large enough to change the call." if len(tail) == 2 else
               f"The announcements bring {tail[0]}, which does not change the call." if tail else "No announcement changes the picture, and target and trend are in line.")


# ---------- revenue realism ----------
def revenue(year, detail, details, speech=None):
    """Per head: growth assumptions, history and a realism verdict, then the same call after weighing the announcements
    (`view`, `because`). details: {year: detail}."""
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
            verdict = "Ambitious" if nx > re_ * 1.5 or (hit is not None and hit < 0.8 and nx > re_) else "Realistic"
        elif g_be is None:
            verdict = "n/a"
        else:
            hi = max(ng * 1.15, (hg + 0.03) if hg is not None else 0)
            lo = min(ng * 0.75, (hg - 0.03) if hg is not None else 1)
            verdict = "Ambitious" if g_be > hi else "Conservative" if g_be < lo else "Realistic"
            if verdict == "Realistic" and hit is not None and hit < 0.96 and bu and bu > 1.0:
                verdict = "Ambitious"
        why = f"Budgeted growth of {g_be * 100:.1f}% compares with nominal GDP growth of {ng * 100:.1f}%" + (f" (buoyancy {bu:.2f})." if bu is not None else ".")
        if hg is not None and hit is not None:
            why += (f" Over the last {hg_n} years collections grew a median {hg * 100:.1f}% a year and came in at {hit * 100:.0f}% of the Budget Estimate"
                    f" (median of {hit_n} years).")
        elif hg is not None:
            why += f" Collections grew a median {hg * 100:.1f}% a year over the last {hg_n} years."
        rows.append({"key": k, "label": HEADS[k], "vals": v, "g_be": g_be, "g_re": g_re, "bu": bu, "hit": hit, "hit_n": hit_n, "hist_g": hg, "verdict": verdict, "why": why})
    found = tax_drivers(speech, detail)
    for x in rows:
        if x["key"] in KEYS or (x["key"] == "disinvestment_misc_capital" and speech):
            x["found"] = found.get(x["key"], [])
            x["view"], x["because"] = judge(x, x["found"], ng) if speech or x["found"] else (x["verdict"], "")
        else:
            x["found"], x["view"], x["because"] = [], x["verdict"], ""
    return {"rows": rows, "ngdp": ng, "ngdp_prev": ngp}


def tax_gdp(parsed):
    g = parsed["items"].get("gdp", {})
    t = parsed["items"].get("tax_revenue_net", {})
    return {c: t[c] / g[c] * 100 for c in ("re", "be_next") if t.get(c) and g.get(c)}


# ---------- banks ----------
def mtm_table(cfg):
    """Illustrative MTM loss (% of AFS+HFT book) = duration x shock."""
    return [[f"{d:g} yrs"] + [f"{d * s / 100:.2f}%" for s in cfg["shocks_bps"]] for d in cfg["durations"]]
