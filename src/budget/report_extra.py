"""Report sections from extra Receipt Budget tables: cesses and surcharges, GST compensation cess,
transfers to states, debt maturity (Annex 14), unrealised taxes, arrears and tax expenditure."""
from . import charts, receipts_extra as RX
from .analyst import inr
from .metrics import fy
from . import norm as NC
from .report_market import _img, bullet, headline, join_and, note, para, tbl


def _lc(v):
    return f"Rs {v / 1e5:,.2f} lakh crore"


def _cr(v):
    return f"Rs {inr(v)} crore"


def _n(v):
    return "-" if not v else NC.num(v)


def _g(cur, base):
    return "n/a" if not base or cur is None else f"{NC.signed((cur / base - 1) * 100, 0)}%"


def _kind(x):
    lab = x["label"].lower()
    if "compensation" in lab:
        return "GST compensation cess"
    return "Surcharge" if "surcharge" in lab else "Cess"


def cesses(doc, year, detail):
    rows = [x for x in detail.get("taxlines") or [] if any(x[k] for k in ("actual", "be", "re", "be_next"))]
    if not rows:
        return
    C, P, A = fy(year), fy(year - 1), fy(year - 2)
    sub = lambda k: sum(x["re"] if k == "re" else x["be_next"] for x in rows if _kind(x) == k)
    gross = ((detail.get("annex2") or {}).get("rows") or {}).get("gross_tax_revenue")
    doc.add_heading("Cesses, Surcharges and Special Levies", 1)
    comp = [x for x in rows if _kind(x) == "GST compensation cess"]
    new = [x for x in rows if not x["actual"] and not x["be"] and (x["re"] or x["be_next"]) and _kind(x) != "GST compensation cess"]
    tot_re, tot_be = sum(x["re"] for x in rows), sum(x["be_next"] for x in rows)
    msg = f"Cesses and surcharges are budgeted at {_lc(tot_be)} in {C}, {_g(tot_be, tot_re).lstrip('+')} against RE-{P}"
    if comp and comp[0]["re"] and not comp[0]["be_next"]:
        msg = f"GST compensation cess drops out of the {C} estimates; other cesses and surcharges total {_lc(tot_be)}"
    headline(doc, msg)
    g4 = NC.gdp_cols(year)
    if g4:
        para(doc, f"As a share of GDP, cesses and surcharges are {tot_be / g4[3] * 100:.2f}% in {C} against {tot_re / g4[2] * 100:.2f}% in RE-{P}.")
    if gross and len(gross) >= 2 and gross[-1]:
        para(doc, f"Surcharges and cesses make up {tot_be / gross[-1] * 100:.1f}% of budgeted gross tax revenue in {C} ({tot_re / gross[-2] * 100:.1f}% in RE-{P}). "
                  "These collections sit outside the divisible pool for States, so a higher share raises the Centre's net tax revenue relative to gross tax revenue.")
    if comp:
        c = comp[0]
        txt = f"GST compensation cess collected {_cr(c['actual'])} in Actual-{A}, was budgeted at {_cr(c['be'])} for {P} and is revised to {_cr(c['re'])}"
        txt += f", and is **set at nil for {C}**." if not c["be_next"] else f"; BE-{C} is {_cr(c['be_next'])}."
        tr = (detail.get("trends") or {})
        b2b = (tr.get("rows") or {}).get("gst_comp_borrowing")
        if b2b and any(b2b):
            yrs = [fy(y) for y, v in zip(tr["years"], b2b) if v]
            txt += f" The Centre borrowed {_lc(sum(b2b))} in {join_and(yrs)} to lend to States against the cess shortfall; the loans are repaid from the compensation fund, so they net out of the receipt estimates."
        para(doc, txt)
    for x in new:
        para(doc, f"A new levy, {x['label']}, enters the estimates: {_cr(x['re'])} in RE-{P} and {_cr(x['be_next'])} in BE-{C}.")
    live = sorted((x for x in rows if x["re"] or x["be_next"]), key=lambda x: -max(x["be_next"], x["re"]))
    out = [[x["label"], x["head"], _n(x["actual"]), _n(x["re"]), _n(x["be_next"]), _g(x["be_next"], x["re"])] for x in live]
    out.append(["Total", "", _n(sum(x["actual"] for x in rows)), _n(tot_re), _n(tot_be), _g(tot_be, tot_re)])
    tbl(doc, ["Rs crore", "Head", f"Actual-{A}", f"RE-{P}", f"BE-{C}", f"Growth, BE-{C} over RE-{P}"], out,
        widths=[190, 38, 62, 62, 62, 90], bold_rows=(len(out) - 1,), title="Cesses and surcharges by line",
        src="Source: Union Budget documents; Receipt Budget, Tax Revenue summary. Heads are accounting major heads.")


def states(doc, year, detail):
    st = (detail.get("states") or {}).get("be")
    if not st or not st.get("states"):
        return
    C, P = fy(year), fy(year - 1)
    re_ = {s["state"]: s for s in ((detail.get("states") or {}).get("re") or {}).get("states", [])}
    tot, tre = st["total"], ((detail.get("states") or {}).get("re") or {}).get("total")
    doc.add_heading("Transfers to States: Tax Devolution", 1)
    a2 = (detail.get("annex2") or {}).get("rows") or {}
    sh = a2.get("states_share")
    gt = a2.get("gross_tax_revenue")
    head = f"States are set to receive {_lc(tot['gross'])} of net tax proceeds in {C}"
    if tre:
        head += f", {_g(tot['gross'], tre['gross']).lstrip('+')} above the RE-{P} devolution"
    g4 = NC.gdp_cols(year)
    if tre and g4:
        head += f" ({tot['gross'] / g4[3] * 100:.2f}% of GDP against {tre['gross'] / g4[2] * 100:.2f}% in RE-{P})"
    headline(doc, head)
    if sh and gt:
        para(doc, f"States' share works out to {sh[-1] / gt[-1] * 100:.1f}% of gross tax revenue in BE-{C} against {sh[-2] / gt[-2] * 100:.1f}% in RE-{P}. "
                  "The split by tax shows where devolution is most exposed to a collection shortfall:")
    mix = [("Corporation tax", tot["corporation_tax"]), ("Income tax", tot["income_tax"]), ("CGST", tot["cgst"]),
           ("Customs", tot["customs"]), ("Union excise", tot["excise"]), ("Other", tot["other"])]
    para(doc, " ".join(f"{k} {v / tot['gross'] * 100:.0f}%," for k, v in mix[:-1]).rstrip(",") + f" and other taxes {mix[-1][1] / tot['gross'] * 100:.1f}% of the pool.")
    top = sorted(st["states"], key=lambda s: -s["gross"])[:8]
    top5 = sum(s["share"] for s in top[:5])
    para(doc, f"The five largest recipients, {join_and(s['state'] for s in top[:5])}, take {top5:.1f}% of the pool.")
    out = []
    for s in top:
        r = re_.get(s["state"])
        out.append([s["state"], f"{s['share']:.3f}", _n(r["gross"]) if r else "n/a", _n(s["gross"]), _g(s["gross"], r["gross"]) if r else "n/a"])
    out.append(["Total, all States", "100.000", _n(tre["gross"]) if tre else "n/a", _n(tot["gross"]), _g(tot["gross"], tre["gross"]) if tre else "n/a"])
    _img(doc, charts.hbar([(s["state"], s["gross"]) for s in top], f"Largest recipients of tax devolution, BE-{C} (Rs lakh crore)"))
    tbl(doc, ["Rs crore", "Share, %", f"RE-{P}", f"BE-{C}", "Growth"], out, widths=[170, 60, 85, 85, 70], bold_rows=(len(out) - 1,),
        title="Tax devolution to the eight largest States", src="Source: Union Budget documents; Receipt Budget, Annexes 4 and 4A. Pool and RE figures before prior-year adjustments.")


def maturity(doc, year, detail):
    rd = detail.get("redemptions") or {}
    rows = rd.get("rows") or []
    if not rows:
        return
    C = fy(year)
    t = rd.get("totals") or {}
    mon = RX.schedule_by_month(rows)
    total = sum(r["amount"] for r in rows)
    spl = sum(r["amount"] for r in rows if r["special"])
    biggest = max(mon, key=lambda m: m[1])
    h1 = sum(v for m, v in mon if m[:3] in ("Apr", "May", "Jun", "Jul", "Aug", "Sep"))
    gb = ((detail.get("trends") or {}).get("rows") or {}).get("gross_market_borrowings")
    doc.add_heading("Debt Maturity Profile", 1)
    headline(doc, f"Scheduled redemptions of {_lc(total)} fall due in {C}, with {h1 / total * 100:.0f}% in the first half")
    txt = (f"Dated securities of {_lc(t.get('market_loans', total - spl))} mature in {C}"
           + (f", plus a provision of {_lc(t['switching_buyback'])} for switching and buy-backs" if t.get("switching_buyback") else "")
           + (f" and {_lc(spl)} of special bonds issued to the Food Corporation of India" if spl else "") + ".")
    if gb and gb[-1]:
        txt += f" Gross market borrowing is budgeted at {_lc(gb[-1])}, so **repayments absorb {(t.get('total_market') or total) / gb[-1] * 100:.0f}% of it** and net borrowing is the balance."
    txt += f" The heaviest month is {biggest[0]}, at {_lc(biggest[1])}; the market has to absorb the matching supply and reinvestment flows around those dates."
    para(doc, txt)
    _img(doc, charts.grouped([m for m, _ in mon], {"Redemptions": [v for _, v in mon]}, f"Scheduled redemptions by month, {C} (Rs lakh crore)", fmt="0.00"))
    out = [[r["security"], r["date"], _n(r["amount"])] for r in sorted(rows, key=lambda r: __import__("datetime").datetime.strptime(r["date"], "%d-%b-%Y"))]
    out.append(["Total scheduled repayments", "", _n(total)])
    tbl(doc, ["Security", "Maturity", "Rs crore"], out, widths=[260, 100, 100], bold_rows=(len(out) - 1,), title="Securities due for discharge",
        src="Source: Union Budget documents; Receipt Budget, Annexure 14. Excludes the switching and buy-back provision.")


def arrears(doc, year, detail):
    un, ar, inc, ns = (detail.get(k) or {} for k in ("unrealised", "arrears", "incentives", "nssf"))
    if not (un or ar or inc):
        return
    A, P = fy(year - 2), fy(year - 1)
    doc.add_heading("Tax Quality: Arrears, Tax Expenditure and Small Savings", 1)
    gross = ((detail.get("annex2") or {}).get("rows") or {}).get("gross_tax_revenue")
    if un:
        t = f"Taxes raised but not realised stand at {_lc(un['total'])}, of which {un['disputed'] / un['total'] * 100:.0f}% is under dispute."
        if gross:
            t += f" That is {un['total'] / gross[-3] * 100:.0f}% of Actual-{A} gross tax revenue."
        para(doc, t + " Recovery is slow because of litigation, protective demands and uncollectable assessments, so the stock does not translate into near-term receipts.")
    if ar:
        para(doc, f"Non-tax revenue arrears total {_lc(ar['total'])}, {ar['over5'] / ar['total'] * 100:.0f}% of it older than five years.")
    if inc:
        out = []
        for k, lab in (("corporate_net", "Corporate tax incentives, net of MAT"), ("firms", "Firms, AOPs and BOIs"), ("individuals", "Individuals and HUF"),
                       ("customs_conditional_net", "Customs: conditional exemptions, net"), ("customs_fta", "Customs: FTA and preferential rates"),
                       ("customs_export_schemes", "Customs: export-linked duty neutralisation")):
            if k in inc:
                out.append([lab, _n(inc[k][1]), _n(inc[k][0]), _g(inc[k][1], inc[k][0])])
        if out:
            tbl(doc, ["Rs crore", "Latest year", "Earlier year", "Change"], out, widths=[240, 80, 80, 70], title="Revenue impact of tax incentives",
                src="Source: Union Budget documents; Receipt Budget, Annexure 7. Direct taxes are for the last two assessed years; customs for actual and estimated years. Items overlap and are not additive.")
    if ns.get("net_collection"):
        n = ns["net_collection"]
        para(doc, f"National Small Savings Fund net collections are {_lc(n['re'])} in RE-{P} and {_lc(n['be_next'])} in BE-{fy(year)}; "
                  "the fund lends to the Centre and States, so it is a financing source alongside market borrowing.")


def all_sections(doc, year, detail):
    cesses(doc, year, detail)
    states(doc, year, detail)
    arrears(doc, year, detail)


def revisions(doc, year, detail):
    """Major variations between BE-RE and RE-BE (Statements 2A, 2B) and transfers to States (Statement 18)."""
    v1, v2, tr, ebr = (detail.get(k) for k in ("variation_be_re", "variation_re_be", "transfers", "ebr"))
    if not (v1 or v2 or tr):
        return
    C, P = fy(year), fy(year - 1)
    doc.add_heading("Expenditure Revisions and Transfers to States", 1)
    for v, title, a, b in ((v1, "Largest revisions, BE-{P} to RE-{P}", f"BE-{P}", f"RE-{P}"), (v2, "Largest changes, RE-{P} to BE-{C}", f"RE-{P}", f"BE-{C}")):
        if not v or not v["rows"]:
            continue
        rows = sorted(v["rows"], key=lambda r: -abs(r["change"]))
        rows = [r for r in rows if not r["label"].startswith("Other Expenditure")][:6]
        t = v["total"] or {}
        up = [r for r in rows if r["change"] > 0][:3]
        dn = [r for r in rows if r["change"] < 0][:2]
        if t:
            txt = f"Total expenditure moves from {_lc(t['from'])} to {_lc(t['to'])} ({'up' if t['change'] > 0 else 'down'} Rs {inr(abs(t['change']))} crore). "
            if up:
                txt += f"The biggest additions are {join_and(r['label'].lower() if r['label'][:2].islower() else r['label'] for r in up)}."
            if dn:
                txt += f" The largest cuts are {join_and(r['label'] for r in dn)}."
            para(doc, txt)
        out = [[r["label"], _n(r["from"]), _n(r["to"]), _n(r["change"])] for r in rows]
        if t:
            out.append(["Total expenditure", _n(t["from"]), _n(t["to"]), _n(t["change"])])
        tbl(doc, ["Rs crore", a, b, "Change"], out, widths=[240, 80, 80, 80], bold_rows=(len(out) - 1,) if t else (), title=title.format(P=P, C=C),
            src="Source: Union Budget documents; Expenditure Profile, Statements 2A and 2B.")
    if tr and tr.get("total"):
        T_ = tr["total"]
        headline(doc, f"Transfers to States and UTs other than tax devolution are budgeted at {_lc(T_['be_next'])} in {C}, {_g(T_['be_next'], T_['re']).replace('+', 'up ').replace('-', 'down ')} on RE-{P}" + (f" ({T_['be_next'] / g4[3] * 100:.2f}% of GDP against {T_['re'] / g4[2] * 100:.2f}%)" if (g4 := NC.gdp_cols(year)) else ""))
        lines = [("Important items (disaster funds, externally aided, capital loans)", "important"), ("Finance Commission grants", "finance_commission"),
                 ("Centrally sponsored schemes (revenue)", "css"), ("Other transfers to States", "other_states"), ("Delhi, Puducherry and Jammu & Kashmir", "uts"),
                 ("Special assistance loans for capital investment", "special_assistance_loan")]
        out = [[lab, _n(tr[k]["actual"]), _n(tr[k]["re"]), _n(tr[k]["be_next"]), _g(tr[k]["be_next"], tr[k]["re"])] for lab, k in lines if k in tr]
        out.append(["Total", _n(T_["actual"]), _n(T_["re"]), _n(T_["be_next"]), _g(T_["be_next"], T_["re"])])
        if g4:
            out.append(["   as % of GDP", f"{T_['actual'] / g4[0] * 100:.2f}%" if g4[0] else "", f"{T_['re'] / g4[2] * 100:.2f}%", f"{T_['be_next'] / g4[3] * 100:.2f}%",
                        f"{NC.signed((T_['be_next'] / g4[3] - T_['re'] / g4[2]) * 100)} pp"])
        sa = tr.get("special_assistance_loan")
        if sa and sa["re"]:
            para(doc, f"Special capital-investment loans to States rise to {_lc(sa['be_next'])} from {_lc(sa['re'])}, which supports State capex but adds to the Centre's lending and to States' debt.")
        tbl(doc, ["Rs crore", f"Actual-{fy(year - 2)}", f"RE-{P}", f"BE-{C}", f"Growth, BE-{C} over RE-{P}"], out, widths=[210, 62, 62, 62, 90], bold_rows=(len(out) - 1,),
            title="Transfers to States and UTs, excluding tax devolution", src="Source: Union Budget documents; Expenditure Profile, Statement 18. Lines overlap with the groups above them.")
    if ebr and ebr.get("outstanding"):
        o = ebr["outstanding"]
        para(doc, f"Extra-budgetary resources through government fully serviced bonds stand at {_lc(o['re'])} at the end of RE-{P}; repayments of {_cr(ebr.get('repayments_be_next', 0))} begin in {C}, "
                  f"taking the outstanding to {_lc(o['be_next'])}. These count as Central Government debt under the FRBM Act.")
