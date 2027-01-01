"""Report section: what MoSPI's 2022-23 base GDP series (and its back series) changes in the Budget ratios."""
from . import charts, nas
from . import norm as NC
from .detail import budget_gdp_table, gdp_table
from .metrics import fy

# (label, item key) for the ratio comparison; debt comes from the Budget's own chart
ITEMS = [("Fiscal deficit", "fiscal_deficit"), ("Revenue deficit", "revenue_deficit"), ("Primary deficit", "primary_deficit"),
         ("Net tax revenue", "tax_revenue_net"), ("Total expenditure", "total_expenditure"),
         ("Capital expenditure", "capital_expenditure"), ("Interest payments", "interest_payments")]
SHOW = ("Agriculture", "Manufacturing", "Construction", "Trade, hotels, transport and communication",
        "Finance, real estate and professional services", "Public administration and other services")


def _g(a, b):
    return None if not a or not b else a / b - 1


def levels(year: int) -> list:
    """[(fy, Budget GDP, new-series GDP, % difference, growth as budgeted, new growth, is_mospi)] for the report years."""
    b, n, m = budget_gdp_table(), gdp_table("new"), nas.nominal()
    ys = [y for y in sorted(b) if y <= year and y in n]
    return [(y, b[y], n[y], (n[y] / b[y] - 1) * 100, _g(b.get(y), b.get(y - 1)), _g(n.get(y), n.get(y - 1)), y in m) for y in ys]


def ratios(year: int, parsed: dict, detail: dict | None = None) -> list:
    """[(label, % of GDP as the Budget states it, % on the new series, change in pp)] for BE of `year`."""
    b, n = budget_gdp_table().get(year), gdp_table("new").get(year)
    if not b or not n:
        return []
    out = []
    for lab, k in ITEMS:
        v = parsed["items"].get(k, {}).get("be_next")
        if v is not None:
            out.append((lab, v / b * 100, v / n * 100, v / n * 100 - v / b * 100))
    dt = next((d for d in (detail or {}).get("debt_trend") or [] if d.get("fy") == year and d.get("frbm")), None)
    if dt:
        x = dt["frbm"] * b / n
        out.append(("Central government debt (FRBM)", dt["frbm"], x, x - dt["frbm"]))
    return out


def shares(years: list) -> dict:
    s = nas.sector_shares()
    return {y: s[y] for y in years if y in s}


def section(doc, year: int, parsed: dict, detail: dict | None = None):
    from .report import add_image
    from .report_market import bullet, headline, note, para, tbl
    lv = levels(year)
    if not lv or not nas.nominal():
        return
    C = fy(year)
    doc.add_heading("New GDP Series (Base 2022-23)", 1)
    rs = ratios(year, parsed, detail)
    fd = next((r for r in rs if r[1] is not None and r[0] == "Fiscal deficit"), None)
    last = max(nas.nominal())
    gap = next(x for x in lv if x[0] == last) if any(x[0] == last for x in lv) else lv[-1]
    low = [x for x in lv if x[6]]
    lo, hi = min(low, key=lambda x: x[3]), max(low, key=lambda x: x[3])
    headline(doc, f"MoSPI's 2022-23 base puts nominal GDP {abs(gap[3]):.1f}% {'below' if gap[3] < 0 else 'above'} the Budget's figure for {fy(last)}, "
                  + (f"so the {C} fiscal deficit reads {fd[2]:.2f}% of GDP against {fd[1]:.2f}% as budgeted" if fd else "so every % of GDP ratio moves"))
    para(doc, f"MoSPI released the new series on 27 Feb 2026, updated it on 31 Aug 2026 and published the back series to 1950-51 on 31 Dec 2026. "
              f"Across the years in this report the new level is {abs(hi[3]):.1f}% to {abs(lo[3]):.1f}% {'lower' if lo[3] < 0 else 'different'} "
              f"({fy(lo[0])} moves most). A smaller economy raises every ratio to GDP by the same proportion. "
              f"Ratios in this report use the new series; for {', '.join(fy(y) for y, *_ , m in lv if not m) or 'no year'} MoSPI has no estimate yet, "
              "so the Budget's own nominal growth is applied to MoSPI's latest level.")
    rows = [[fy(y) + ("" if m else " (Budget growth)"), NC.num(round(bv)), NC.num(round(nv)), f"{d:+.1f}%",
             "n/a" if gb is None else f"{gb * 100:.1f}%", "n/a" if gn is None else f"{gn * 100:.1f}%"] for y, bv, nv, d, gb, gn, m in lv]
    tbl(doc, ["Year", "GDP in Budget (Rs crore)", "GDP, 2022-23 base", "Difference", "Growth, Budget figures", "Growth, new"], rows,
        widths=[100, 95, 95, 70, 70, 70], title="Nominal GDP: Budget figures against the new series",
        src="Source: Budget at a Glance footnotes (2011-12 base; each year's newest Budget figure, so growth mixes estimate vintages); MoSPI National Accounts, base 2022-23, back series and current series.")
    ch = charts.pct_lines([fy(x[0]) for x in lv], {"As in the Budgets (2011-12 base)": [None if x[4] is None else x[4] * 100 for x in lv],
                                                  "New series (2022-23 base)": [None if x[5] is None else x[5] * 100 for x in lv]},
                          "Nominal GDP growth, Budget figures and new series (%)", ylabel="% y/y")
    if ch:
        ch.note = "Source: Budget at a Glance footnotes; MoSPI National Accounts, base 2022-23."
        add_image(doc, ch)
    if rs:
        tbl(doc, ["Item", f"BE-{C}, % of GDP as budgeted", "On the new series", "Change"],
            [[lab, f"{a:.2f}%", f"{b_:.2f}%", NC.bp(d)] for lab, a, b_, d in rs], widths=[180, 110, 110, 80],
            title=f"{C} Budget ratios on the two GDP series",
            src=f"Source: Union Budget documents; MoSPI; staff calculations. The Budget assumes nominal GDP of Rs {NC.num(round(budget_gdp_table()[year]))} crore for {C}; "
                f"on the new base the same growth gives Rs {NC.num(round(gdp_table('new')[year]))} crore. Debt is rescaled from the Budget's chart.")
    nom = [x for x in lv if x[4] is not None and x[5] is not None and x[6]]
    if nom:
        k = [x for x in nom if x[0] >= 2015]
        up = [fy(x[0]) for x in k if x[5] - x[4] > 0.01]
        dn = [fy(x[0]) for x in k if x[4] - x[5] > 0.01]
        if up or dn:
            bullet(doc, "Nominal growth is revised " + "; ".join(p for p in (f"up by more than 1 pp in {', '.join(up)}" if up else "",
                                                                             f"down by more than 1 pp in {', '.join(dn)}" if dn else "") if p)
                   + ". Tax buoyancy for those years changes by the same proportion.", lead="Buoyancy.")
    sh = shares([y for y in (2011, 2014, 2019, 2021, 2022, last) if y <= last])
    if sh:
        ys = sorted(sh)
        tbl(doc, ["Sector, % of GVA"] + [fy(y) for y in ys], [[s] + [f"{sh[y].get(s, 0):.1f}" for y in ys] for s in SHOW],
            widths=[170] + [60] * len(ys), title="Sector shares of gross value added, new series (current prices)",
            src="Source: MoSPI National Accounts, base 2022-23 (back series to 2021-22). Trade includes hotels, transport, storage and communication.")
    ov = nas.old_vs_new().get("rows", {})
    if ov.get("Total"):
        ys = sorted(ov["Total"])
        share = lambda s, y, i: ov[s][y][i] / ov["Total"][y][i] * 100
        rows = [[s] + [f"{share(s, y, 0):.1f} / {share(s, y, 1):.1f}" for y in ys] for s in SHOW if s in ov]
        tbl(doc, ["Sector, % of GVA (old / new)"] + [fy(int(y)) for y in ys], rows, widths=[170] + [85] * len(ys),
            title="Sector shares, 2011-12 base against 2022-23 base", src="Source: MoSPI press note of 27 Feb 2026, Annexure-I (new series as first released).")
        y = ys[-1]
        m0, m1 = share("Manufacturing", y, 0), share("Manufacturing", y, 1)
        t0, t1 = share("Trade, hotels, transport and communication", y, 0), share("Trade, hotels, transport and communication", y, 1)
        a0, a1 = share("Agriculture", y, 0), share("Agriculture", y, 1)
        bullet(doc, f"Manufacturing is {m1:.1f}% of GVA in {fy(int(y))} on the new base against {m0:.1f}% on the old; agriculture rises to {a1:.1f}% from {a0:.1f}%, "
                    f"while trade, hotels, transport and communication falls to {t1:.1f}% from {t0:.1f}%. "
                    "**The economy is less service-heavy than the old series showed**, which matters for sector read-throughs to GST and corporate tax.", lead="Sectors.")
    note(doc, "The Budget's own % of GDP figures use its 2011-12 base GDP. This report restates them on MoSPI's 2022-23 base so that the Budget year and the history are comparable.")
