"""PowerPoint version of the report: one message per slide, native charts, the Word report's blue theme.

Every slide is built from the same parsed tables as the report and is left out when its data is missing,
so a new Budget needs no change here. AI commentary, when there is any, goes in the speaker notes."""
import json
import re

from pptx.util import Inches, Pt

from . import analysis as AN
from . import highlights_page as hp
from . import markets
from . import pptx_kit as K
from . import quality
from . import series as S
from . import speech_insights as SI
from .analyst import inr
from .brand import NAME
from .detail import gdp_table
from .highlights import split_paras
from .markets import names_for
from .metrics import fy
from .norm import short, signed
from .report_market import join_and, lcf

SRC = "Source: Union Budget documents; staff calculations."
KIND = {"Actual": "", "A": "", "RE": " RE", "BE": " BE"}

# theme -> ministries whose allocation funds it
FUNDED_BY = {
    "Infrastructure and transport": r"Railways|Road Transport|Ports, Shipping|Civil Aviation",
    "Manufacturing and technology": r"Electronics and Information|Heavy Industries|Promotion of Industry|Textiles|Science and Technology",
    "Small firms, jobs and skills": r"Micro, Small|Skill Development|Labour and Employment",
    "Farms and villages": r"Agriculture and Farmers|Agricultural Research|Rural Development|Fisheries|Animal Husbandry|Fertilisers",
    "Health and education": r"Health and Family|Health Research|School Education|Higher Education|Ayush",
    "Energy and climate": r"Ministry of Power|New and Renewable|Atomic Energy|Environment, Forests|Ministry of Coal",
    "Cities, housing and water": r"Housing and Urban|Drinking Water",
    "Women, youth and welfare": r"Women and Child|Social Justice|Tribal|Youth Affairs|Persons with Disabilities|Minority",
    "Defence and security": r"^Defence Services|Capital Outlay on Defence",
}


def _lc(v, d=2):
    return f"Rs {v / 1e5:,.{d}f} lakh crore"


def _g(a, b):
    return a / b - 1 if a is not None and b else None


def _p(x, d=1):
    return "n/a" if x is None else f"{signed(x * 100, d)}%"


def _verb(x, up="rises", down="falls"):
    return up if x >= 0 else down


def trusted(by_year, year):
    """Drop the earlier-year columns of any past Budget whose table was misread (its BE does not match the Budget before it)."""
    out = {}
    for y, p in by_year.items():
        if y != year and quality.continuity(p, by_year.get(y - 1)):
            p = {**p, "items": {k: {c: x for c, x in v.items() if c == "be_next"} for k, v in p["items"].items()}}
        out[y] = p
    return out


class Deck:
    def __init__(self, year, parsed, by_year, detail, details, speech, highlights, market_rows, sectors_, market, sections):
        self.y, self.parsed, self.by_year = year, parsed, trusted(by_year, year)
        self.detail, self.details = detail or {}, {**(details or {}), year: detail or {}}
        self.speech, self.hl, self.mrows, self.sectors = speech, highlights or {}, market_rows or [], sectors_ or []
        self.market, self.secs = market or {}, sections or {}
        self.C, self.P = fy(year), fy(year - 1)
        self.BE, self.RE, self.PBE, self.ACT = f"BE-{self.C}", f"RE-{self.P}", f"BE-{self.P}", f"Actual-{fy(year - 2)}"
        self.v = hp.values(parsed)
        self.gdp = parsed["items"].get("gdp", {})
        self.rev = AN.revenue(year, self.detail, self.details)
        self.ng = AN.ngdp(year)[0]
        self.paras = dict(split_paras(speech)) if speech else {}
        self.prs = K.new_deck(f"Union Budget {self.C}")

    # ---- data helpers
    def val(self, key, col="be_next"):
        return self.v.get(key, {}).get(col)

    def growth(self, key):
        return _g(self.val(key), self.val(key, "re"))

    def share(self, key, col="be_next"):
        """% of GDP, None when either figure is missing."""
        a, b = self.val(key, col), self.gdp.get(col)
        return a / b * 100 if a is not None and b else None

    def slide(self, tag, title, source=SRC, layout="title", notes=None):
        s = self.prs.slides.add_slide(self.prs.layouts[layout])
        ph = {p.placeholder_format.idx: p for p in s.placeholders}
        ph[0].text = title
        if K.lines(title, K.CW, 24) > 2:
            for r in ph[0].text_frame.paragraphs[0].runs:
                r.font.size = Pt(20)
        ph[K.TAG].text = tag.upper()
        ph[K.SOURCE].text = source
        text = self.secs.get(notes) if notes else None
        if text:
            s.notes_slide.notes_text_frame.text = str(text)
        return s, ph.get(K.BODY)

    # ---- slides
    def cover(self):
        s = self.prs.slides.add_slide(self.prs.layouts["cover"])
        ph = {p.placeholder_format.idx: p for p in s.placeholders}
        ph[0].text = f"Union Budget {self.C}"
        ph[1].text = "Fiscal arithmetic, borrowing programme, tax changes and what they mean for markets"
        ph[K.BRAND].text = NAME

    def summary(self):
        fd, prv, cx = self.share("fiscal_deficit"), self.share("fiscal_deficit", "re"), self.growth("capital_expenditure")
        head = f"Union Budget {self.C}: the main numbers"
        if None not in (fd, prv, cx):
            move = "eases to" if fd < prv - 0.02 else "rises to" if fd > prv + 0.02 else "holds at"
            head = f"The deficit {move} {fd:.1f}% of GDP while capital expenditure {_verb(cx, 'grows', 'shrinks')} {abs(cx) * 100:.1f}%"
        s, _ = self.slide("Summary", head, notes="executive_summary")
        tiles = [(k, n) for k, n in (("fiscal_deficit", "Fiscal deficit"), ("capital_expenditure", "Capital expenditure"),
                                     ("tax_revenue_net", "Net tax revenue"), ("total_expenditure", "Total expenditure")) if self.val(k)]
        gap = 0.25
        w = (K.CW - gap * (len(tiles) - 1)) / max(len(tiles), 1)
        for i, (k, n) in enumerate(tiles):
            b = K.box(s, K.M + i * (w + gap), K.TOP, w, 1.5, n, K.PALE)
            tf, sh, g = b.text_frame, self.share(k), self.growth(k)
            K.write(tf.paragraphs[0], n, 13, K.GREY)
            K.write(tf.add_paragraph(), [(f"{self.val(k) / 1e5:,.2f}", True)], 32, K.NAVY)
            K.write(tf.paragraphs[1], " Rs lakh crore", 13, K.NAVY)
            for x in (f"{sh:.1f}% of GDP" if sh else "", f"{_p(g)} over {self.RE}" if g is not None else ""):
                if x:
                    K.write(tf.add_paragraph(), x, 13, K.GREY)
            for p in tf.paragraphs:
                p.alignment = K.PP_ALIGN.LEFT
        y = 3.62
        for lead, text in self.takeaways():
            n = K.lines(text, K.CW - 2.6, 15)
            h = n * 0.25 + 0.12
            if y + h > K.BOTTOM:
                break
            K.write(K.box(s, K.M, y, 2.3, h, lead).text_frame.paragraphs[0], lead, 15, K.NAVY, True)
            K.write(K.box(s, K.M + 2.6, y, K.CW - 2.6, h, lead + " text").text_frame.paragraphs[0], text, 15, K.INK)
            y += h + 0.06

    def takeaways(self):
        out = []
        fr, fb = self.share("fiscal_deficit", "re"), self.share("fiscal_deficit", "be")
        if fr and fb:
            kept = fr <= fb + 0.05
            out.append(("Fiscal discipline", f"{self.P} closes at {fr:.1f}% of GDP against a target of {fb:.1f}%. " +
                        ("Meeting the target is to the Government's credit." if kept else "The target was missed, so this year's number needs watching.")))
        b = self.borrow()
        if b and b["net"][0] and b["net"][1]:
            g = b["net"][0] / b["net"][1] - 1
            out.append(("Bond supply", f"Net market borrowing {_verb(g)} {abs(g) * 100:.0f}% to {_lc(b['net'][0])}, " + ("which weighs on bond prices." if g > 0.05 else "a manageable load for the bond market.")))
        nt = self.growth("tax_revenue_net")
        if nt is not None and self.ng:
            out.append(("Revenue", f"Net tax revenue is budgeted to grow {nt * 100:.1f}% against nominal GDP growth of {self.ng * 100:.1f}%, " +
                        ("a cautious assumption overall." if nt < self.ng - 0.01 else "in line with the economy." if nt < self.ng + 0.01 else "which leaves little room for a slowdown.")))
        ec, cr = self.growth("effective_capex"), self.growth("capital_expenditure")
        if ec is not None and cr is not None:
            out.append(("Public investment", f"Effective capital expenditure, which includes grants to States for assets, {_verb(ec)} {abs(ec) * 100:.0f}% to {_lc(self.val('effective_capex'))}."))
        ip, rr = self.val("interest_payments"), self.val("revenue_receipts")
        if ip and rr:
            was = _g(self.val("interest_payments", "re"), self.val("revenue_receipts", "re"))
            out.append(("Interest burden", f"Interest takes {ip / rr * 100:.0f}% of revenue receipts" + (f", against {(was + 1) * 100:.0f}% in {self.P}." if was is not None else ".")))
        return out

    def arithmetic(self):
        te, g = self.val("total_expenditure"), self.growth("total_expenditure")
        if not te or g is None:
            return
        pace = "" if not self.ng else f", {'slower' if g < self.ng else 'faster'} than nominal GDP at {self.ng * 100:.1f}%"
        doubt = quality.continuity(self.parsed, self.by_year.get(self.y - 1))
        s, _ = self.slide("Budget arithmetic", f"Spending {_verb(g, 'grows', 'shrinks')} {abs(g) * 100:.1f}% to {_lc(te)}{pace}",
                          f"Source: Union Budget, Budget at a Glance. BE = budget estimate; RE = revised estimate. Growth is {self.BE} over {self.RE}." +
                          (" Caution: the stored columns for earlier years may be misread; check them against the PDF." if doubt else ""), notes="fiscal_math")
        names = [("Revenue receipts", "revenue_receipts"), ("  Net tax revenue", "tax_revenue_net"), ("  Non-tax revenue", "non_tax_revenue"),
                 ("Capital receipts", "capital_receipts"), ("  of which borrowings", "borrowings_other_liabilities"), ("Total expenditure", "total_expenditure"),
                 ("  Revenue expenditure", "revenue_expenditure"), ("  of which interest", "interest_payments"), ("  Capital expenditure", "capital_expenditure"),
                 ("Fiscal deficit", "fiscal_deficit"), ("Revenue deficit", "revenue_deficit"), ("Primary deficit", "primary_deficit")]
        rows, strong = [], []
        for n, k in names:
            if self.val(k) is None:
                continue
            if k in ("revenue_receipts", "capital_receipts", "total_expenditure", "fiscal_deficit"):
                strong.append(len(rows))
            num = lambda c: "n/a" if self.val(k, c) is None else f"{self.val(k, c) / 1e5:,.2f}"
            sh = self.share(k)
            rows.append([n.replace("  ", "\u2003"), num("be_next"), num("re"), num("be"), num("actual"), _p(self.growth(k)), "n/a" if sh is None else f"{sh:.1f}%"])
        K.table(s, K.M, K.TOP, [3.733, 1.4, 1.4, 1.4, 1.5, 1.3, 1.4], ["Rs lakh crore", self.BE, self.RE, self.PBE, self.ACT, "Growth", "% of GDP"],
                rows, "Budget arithmetic", strong=strong)

    def deficit(self):
        r = {k: S.ratio(self.by_year, k, "gdp") for k in ("fiscal_deficit", "revenue_deficit", "primary_deficit")}
        f = r["fiscal_deficit"]
        if self.y not in f or len(f) < 3:
            return
        ys = sorted(f)[-12:]
        pk = max(ys, key=lambda y: f[y][0])
        cur, prv, top = (f[y][0] * 100 if y in f else None for y in (self.y, self.y - 1, pk))
        cut = prv - cur if prv is not None else None
        head = f"The fiscal deficit has come down from {top:.1f}% of GDP in {fy(pk)} to {cur:.1f}%" if pk < self.y - 1 else f"The fiscal deficit is set at {cur:.1f}% of GDP"
        if cut is not None and pk < self.y - 2:
            avg = (top - prv) / (self.y - 1 - pk)
            head += ", but the pace of the cut is slowing" if cut < avg * 0.6 else ", and the pace holds"
        s, body = self.slide("Fiscal position", head, layout="chart", notes="fiscal_math")
        pts = lambda k: [r[k][y][0] * 100 if y in r[k] else None for y in ys]
        ser = [(n, pts(k), c) for n, k, c in (("Fiscal deficit", "fiscal_deficit", K.NAVY), ("Revenue deficit", "revenue_deficit", K.ORANGE), ("Primary deficit", "primary_deficit", K.STEEL)) if any(v is not None for v in pts(k))]
        K.chart(s, "line", [fy(y) + KIND.get(f[y][1], "") for y in ys], ser, K.M, K.TOP, 7.5, K.BOTTOM - K.TOP, "Deficits", title="Deficits, % of GDP")
        out = []
        if cut is not None:
            out.append([(f"This year's step is {abs(cut):.2f} percentage points. ", True), ((f"The average since {fy(pk)} was {(top - prv) / (self.y - 1 - pk):.1f} points a year." if pk < self.y - 2 else ""), None)])
        rd, fd, cx = self.val("revenue_deficit"), self.val("fiscal_deficit"), self.val("capital_expenditure")
        if rd is not None and fd and cx:
            out.append([(f"{rd / fd * 100:.0f}% of borrowing pays for day-to-day spending. ", True), (f"Capital expenditure equals {cx / fd * 100:.0f}% of the deficit.", None)])
        ip, g = self.growth("interest_payments"), self.ng
        if ip is not None and g:
            out.append([(f"Interest payments grow {ip * 100:.1f}%, ", True), ((f"faster than nominal GDP at {g * 100:.1f}%, so they take a rising share of the Budget." if ip > g else f"slower than nominal GDP at {g * 100:.1f}%, which eases the burden."), None)])
        tx, gd = self.val("tax_revenue_net"), self.gdp.get("be_next")
        if tx and gd:
            out.append([("Cushion is thin. ", True), (f"A 1% shortfall in net tax revenue adds about Rs {inr(round(tx * 0.01, -2))} crore, or {tx / gd:.2f}% of GDP, to the deficit.", None)])
        K.bullets(body, out)

    def borrow(self):
        """Gross, net, repayments: [this BE, last RE, last BE, actual two years back]; the third needs last year's detail."""
        yrs, kinds, r = AN.trend_rows(self.detail)
        if len(yrs) < 3 or yrs[-1] != self.y or "gross_market_borrowings" not in r:
            return None
        py, _, pr = AN.trend_rows(self.details.get(self.y - 1) or {})
        out = {"years": yrs, "kinds": kinds or [""] * len(yrs), "rows": r}
        for n, k in (("gross", "gross_market_borrowings"), ("net", "net_market_borrowings"), ("repay", "repayments")):
            x = r.get(k) or [None] * len(yrs)
            out[n] = [x[-1], x[-2], pr[k][-1] if pr.get(k) and py and py[-1] == self.y - 1 else None, x[-3]]
        return out

    def borrowing(self):
        b = self.borrow()
        if not b or not b["gross"][0] or not b["gross"][1]:
            return
        g, n = b["gross"], b["net"]
        gg = g[0] / g[1] - 1
        s, body = self.slide("Borrowing", f"Gross borrowing {_verb(gg)} {abs(gg) * 100:.0f}% to {_lc(g[0])}" + (f", and net borrowing {_verb(n[0] / n[1] - 1)} {abs(n[0] / n[1] - 1) * 100:.0f}%" if n[0] and n[1] else ""),
                             "Source: Union Budget documents; Receipt Budget, Annex 1. Weekly supply is gross borrowing spread over 52 weeks.", "chart", "borrowing")
        k = 8
        cats = [fy(y) + KIND.get(kd, "") for y, kd in zip(b["years"], b["kinds"])][-k:]
        lakh = lambda key: [v / 1e5 for v in b["rows"][key][-k:]]
        K.chart(s, "bar", cats, [("Gross", lakh("gross_market_borrowings"), K.NAVY)] + ([("Net", lakh("net_market_borrowings"), K.LIGHT)] if n[0] else []),
                K.M, K.TOP, 7.5, K.BOTTOM - K.TOP, "Market borrowing", title="Market borrowing, Rs lakh crore")
        wk = [None if v is None else v / 52 for v in g]
        rows = [[lab, f"{v / 1e5:,.2f}", inr(round(w, -2))] for lab, v, w in zip((self.BE, self.RE, self.PBE, self.ACT), g, wk) if v]
        t = K.table(s, 8.55, K.TOP, [1.4, 1.25, 1.533], ["Gross supply", "Rs lakh cr", "Rs cr a week"], rows, "Weekly supply", strong=(0,))
        base, lab = (g[2], self.PBE) if g[2] else (g[1], self.RE)
        d = g[0] / base - 1
        out = [[(f"Weekly supply runs {abs(d) * 100:.0f}% {'above' if d >= 0 else 'below'} last year's {'budgeted' if g[2] else 'revised'} pace, ", True), (f"at about Rs {inr(round(wk[0], -2))} crore against Rs {inr(round(base / 52, -2))} crore in {lab}.", None)]]
        if b["repay"][0] and b["repay"][1]:
            a, z = b["repay"][0] / g[0] * 100, b["repay"][1] / g[1] * 100
            out.append([(f"Repayments are {a:.0f}% of gross borrowing, ", True), (f"{'up from' if a > z + 0.5 else 'down from' if a < z - 0.5 else 'the same as'} {z:.0f}%. That money returns to holders and can be reinvested.", None)])
        top = K.TOP + t.height / 914400 + 0.3
        body.left, body.top, body.width, body.height = Inches(8.55), Inches(top), Inches(K.W - K.M - 8.55), Inches(K.BOTTOM - top)
        K.bullets(body, out, K.BOTTOM - top)

    def bond_market(self):
        items, label, _ = AN.scorecard(self.y, self.parsed, self.detail, self.rev, None, AN.expectations(self.market))
        if len(items) < 3:
            return
        neg = [lcf(a) for a, _, c, _ in items if c == "negative"]
        pos = [lcf(a) for a, _, c, _ in items if c == "positive"]
        if label != "Unscored":
            head = {"Supportive": "Against consensus, the Budget is mildly positive for government bonds", "Cautious": "Against consensus, the Budget is mildly negative for government bonds",
                    "Neutral": "The Budget lands close to what the bond market expected"}[label]
        else:
            head = "Heavier supply is the main concern for government bonds" if len(neg) > len(pos) else "The borrowing plan reads well for government bonds" if len(pos) > len(neg) else "The borrowing plan is balanced for government bonds"
        s, _ = self.slide("Bond market", head, SRC + " Positive = supportive for government bonds. " + ("" if label != "Unscored" else "Signals compare with last year, not with market expectations."), notes="market_view")
        items = sorted(items, key=lambda t: {"negative": 0, "positive": 1}.get(t[2], 2))
        K.table(s, K.M, K.TOP, [2.9, 7.833, 1.4], ["Factor", "What the Budget shows", "Signal"], [[a, t.replace("gst (", "GST ("), c.capitalize()] for a, t, c, _ in items], "Bond market read", left=(0, 1), signal=2)

    def receipts(self):
        tax = [x for x in (self.rev or {}).get("rows", []) if x["key"] in AN.KEYS and x["vals"][3]]
        gross = next((x for x in (self.rev or {}).get("rows", []) if x["key"] == "gross_tax_revenue"), None)
        if len(tax) < 3 or not gross:
            return
        tax.sort(key=lambda x: -x["vals"][3])
        tot = gross["vals"][3]
        sh = sum(x["vals"][3] for x in tax[:2]) / tot
        s, body = self.slide("Receipts", f"{tax[0]['label']} and {lcf(tax[1]['label'])} bring in {sh * 100:.0f}% of gross tax revenue", layout="chart", notes="receipts")
        K.chart(s, "barh", [x["label"] for x in tax], [(self.BE, [x["vals"][3] / 1e5 for x in tax], K.NAVY), (self.RE, [x["vals"][2] / 1e5 for x in tax], K.LIGHT)],
                K.M, K.TOP, 7.5, K.BOTTOM - K.TOP, "Tax by source", "0.00", title="Gross tax revenue by source, Rs lakh crore")
        out = [[(f"Gross tax revenue {_verb(gross['g_be'])} {abs(gross['g_be']) * 100:.1f}% ", True), (f"to {_lc(tot)}.", None)]]
        ab = self.detail.get("abstract", {}).get("states_share")
        if ab and ab[3]:
            out.append([(f"States receive {ab[3] / tot * 100:.0f}% of it, ", True), (f"{_lc(ab[3])}, as their share of central taxes.", None)])
        dv, nt = self.val("disinvestment"), next((x for x in self.rev["rows"] if x["key"] == "dividends_profits"), None)
        if nt and self.val("non_tax_revenue"):
            out.append([(f"Dividends supply {nt['vals'][3] / self.val('non_tax_revenue') * 100:.0f}% of non-tax revenue. ", True), (f"At {_lc(nt['vals'][3])}, paid by the RBI, banks and public sector companies, they matter to the arithmetic.", None)])
        if dv and self.val("disinvestment", "re"):
            m = dv / self.val("disinvestment", "re")
            out.append([(f"Disinvestment and other capital receipts are set at Rs {inr(dv)} crore, ", True), (f"{m:.1f} times last year's revised figure." if m > 1.3 else f"against Rs {inr(self.val('disinvestment', 're'))} crore last year.", None)])
        K.bullets(body, out)

    def tax_growth(self):
        rows = [x for x in (self.rev or {}).get("rows", []) if x["key"] in AN.KEYS + ["net_tax_revenue"] and x["g_be"] is not None]
        if len(rows) < 3:
            return
        ng = self.rev["ngdp"]
        st = [lcf(x["label"]) for x in rows if x["verdict"] == "Stretch" and x["key"] in AN.KEYS]
        head = f"Targets for {join_and(st)} look stretched against the record" if st else "Tax targets sit close to trend and nominal GDP growth"
        s, _ = self.slide("Receipts", head, SRC + " Achieved = revised estimate as % of budget estimate. Assessment compares the target with nominal GDP and past collections.", notes="receipts")
        rows.sort(key=lambda x: -x["g_be"])
        K.chart(s, "barh", [x["label"].replace(" (Centre)", "") for x in rows] + ["Nominal GDP"], [("Budgeted growth", [x["g_be"] * 100 for x in rows] + [ng * 100], K.NAVY)], K.M, K.TOP, 5.9, K.BOTTOM - K.TOP,
                "Budgeted growth", '0.0"%"', points=[K.ORANGE if x["verdict"] == "Stretch" else K.NAVY for x in rows] + [K.STEEL], title=f"Budgeted growth, {self.BE} over {self.RE}")
        cell = lambda x: f"{x['vals'][2] / x['vals'][1] * 100:.0f}%" if x["vals"][1] and x["vals"][2] else "n/a"
        t = K.table(s, 6.9, K.TOP, [2.133, 1.2, 1.2, 1.3], ["Tax", f"{self.BE}", f"{self.P} achieved", "Assessment"],
                [[x["label"].replace(" (Centre)", ""), f"{x['vals'][3] / 1e5:,.2f}", cell(x), x["verdict"]] for x in rows], "Tax assessment", signal=3)
        weak = [x for x in rows if x["key"] in AN.KEYS and x["vals"][1] and x["vals"][2] / x["vals"][1] < 0.97]
        if weak:
            w = min(weak, key=lambda x: x["vals"][2] / x["vals"][1])
            b = K.box(s, 6.9, K.TOP + t.height / 914400 + 0.35, K.W - K.M - 6.9, 1.05, "Reading", K.PALE)
            K.write(b.text_frame.paragraphs[0], f"In {self.P}, {lcf(w['label'])} fell furthest short of plan, by Rs {inr(w['vals'][1] - w['vals'][2])} crore. Monthly collections will show early whether this year's targets hold.", 14, K.INK)
            b.text_frame.paragraphs[0].alignment = K.PP_ALIGN.LEFT

    def spending(self):
        d, te = self.detail.get("summary") or {}, self.detail.get("summary", {}).get("total_through_budget")
        need = ("central_sector_schemes", "centrally_sponsored_schemes", "establishment", "other_central_expenditure", "finance_commission_transfers", "other_transfers")
        if not te or not all(k in d for k in need) or not self.val("interest_payments"):
            return
        col = lambda k, c: d[k].get(c) or 0
        parts = {n: [col(k, c) for c in ("be_next", "re")] for n, k in (("Central schemes and projects", "central_sector_schemes"), ("Centrally sponsored schemes", "centrally_sponsored_schemes"),
                                                                       ("Salaries, pensions, establishment", "establishment"), ("Finance Commission grants", "finance_commission_transfers"), ("Other transfers to States", "other_transfers"))}
        ip = [self.val("interest_payments", c) for c in ("be_next", "re")]
        parts["Interest payments"] = ip
        parts["Other central spending"] = [col("other_central_expenditure", c) - i for c, i in zip(("be_next", "re"), ip)]
        order = sorted(parts, key=lambda n: -parts[n][0])
        tot = [te["be_next"], te["re"]]
        up = max(order, key=lambda n: parts[n][0] - parts[n][1])
        s, body = self.slide("Expenditure", f"Interest takes {ip[0] / tot[0] * 100:.0f} paise of every rupee spent" + (" and rises the most" if up == "Interest payments" else f"; {lcf(up)} {'get' if up.endswith('s') else 'gets'} the largest increase"), SRC.replace("documents", "documents; Expenditure Profile, Statement 1"), "chart", "spending")
        K.chart(s, "barh", order, [(self.BE, [parts[n][0] / tot[0] * 100 for n in order], K.NAVY), (self.RE, [parts[n][1] / tot[1] * 100 for n in order], K.LIGHT)], K.M, K.TOP, 7.5, K.BOTTOM - K.TOP, "Where the money goes", title="Share of total expenditure, %")
        out = [[(f"{up}: ", True), (f"up by {_lc(parts[up][0] - parts[up][1])} to {_lc(parts[up][0])}.", None)]]
        sub = (self.detail.get("subsidies") or {}).get("total") or {}
        if sub.get("be_next") and sub.get("re"):
            g = sub["be_next"] / sub["re"] - 1
            out.append([(f"Subsidies {_verb(g, 'rise', 'fall')} {abs(g) * 100:.1f}% ", True), (f"to {_lc(sub['be_next'])}, or {sub['be_next'] / tot[0] * 100:.1f}% of spending.", None)])
        css = d["centrally_sponsored_schemes"]
        if css.get("be") and css.get("re") and css["re"] < css["be"] * 0.9:
            out.append([("Delivery on sponsored schemes needs to improve. ", True), (f"In {self.P} they used {css['re'] / css['be'] * 100:.0f}% of the budgeted amount.", None)])
        rv = self.growth("revenue_expenditure")
        if rv is not None:
            out.append([(f"Revenue expenditure {_verb(rv, 'grows', 'shrinks')} {abs(rv) * 100:.1f}%, ", True), (f"against {_p(self.growth('capital_expenditure')).lstrip('+')} for capital expenditure.", None)])
        K.bullets(body, out)

    def capex(self):
        r = S.ratio(self.by_year, "capital_expenditure", "gdp")
        if self.y not in r or len(r) < 3 or self.val("capital_expenditure") is None:
            return
        ys, cur = sorted(r)[-10:], r[self.y][0] * 100
        lo = min(ys, key=lambda y: r[y][0])
        s, body = self.slide("Expenditure", f"Capital expenditure is {cur:.1f}% of GDP" + (f", up from {r[lo][0] * 100:.1f}% in {fy(lo)}" if lo < self.y - 1 else ""), layout="chart", notes="spending")
        K.chart(s, "bar", [fy(y) + KIND.get(r[y][1], "") for y in ys], [("Capital expenditure", [r[y][0] * 100 for y in ys], K.NAVY)], K.M, K.TOP, 7.5, K.BOTTOM - K.TOP, "Capital expenditure", "0.0",
                points=[K.LIGHT if y < self.y else K.NAVY for y in ys], title="Capital expenditure, % of GDP")
        g, re_, be = self.growth("capital_expenditure"), self.val("capital_expenditure", "re"), self.val("capital_expenditure", "be")
        out = [[(f"{_lc(self.val('capital_expenditure'))} is budgeted, ", True), (f"{abs(g) * 100:.1f}% {'more' if g >= 0 else 'less'} than {self.RE}." + (" Growing public investment ahead of the economy is a welcome choice." if self.ng and g > self.ng else ""), None)]] if g is not None else []
        if re_ and be:
            out.append([(f"{self.P} is revised {'down' if re_ < be else 'up'} by Rs {inr(abs(be - re_))} crore, ", True), ("so pace of spending through the year matters as much as the allocation." if re_ < be else "a sign that projects are absorbing the money.", None)])
        ec = self.val("effective_capex")
        if ec:
            out.append([(f"Including grants for assets, the figure is {_lc(ec)}, ", True), (f"or {self.share('effective_capex'):.1f}% of GDP." if self.share("effective_capex") else "", None)])
        fd = self.val("fiscal_deficit")
        if fd:
            out.append([(f"It equals {self.val('capital_expenditure') / fd * 100:.0f}% of the fiscal deficit, ", True), (f"against {re_ / self.val('fiscal_deficit', 're') * 100:.0f}% in {self.RE}." if re_ and self.val("fiscal_deficit", "re") else "", None)])
        K.bullets(body, out)

    def ministries(self):
        skip = re.compile(r"^(Interest Payments|Transfers to States|Repayment|Pensions|Defence Pensions)", re.I)
        clean = lambda n: re.sub(r"^(Ministry|Department) of (the )?", "", short(n, 60))
        ms = sorted((m for m in self.detail.get("ministries") or [] if m.get("be_next") and not skip.match(m["name"])), key=lambda m: -m["be_next"])[:10]
        if len(ms) < 6:
            return
        gs = [(clean(m["name"]), _g(m["be_next"], m.get("re"))) for m in ms]
        up = max((x for x in gs if x[1] is not None), key=lambda x: x[1])
        s, _ = self.slide("Expenditure", f"Among the ten largest budgets, {up[0]} grows fastest at {up[1] * 100:.0f}%",
                          "Source: Union Budget documents; Expenditure Profile, Statement 3. Excludes interest, pensions and transfers to States.")
        K.chart(s, "barh", [n for n, _ in gs], [(self.BE, [m["be_next"] / 1e5 for m in ms], K.BLUE)], K.M, K.TOP, 6.4, K.BOTTOM - K.TOP, "Largest budgets", "0.00", title=f"{self.BE}, Rs lakh crore")
        K.table(s, 7.3, K.TOP, [2.833, 0.9, 0.9, 0.8], ["Rs lakh crore", self.BE, self.RE, "Growth"], [[n, f"{m['be_next'] / 1e5:.2f}", f"{(m.get('re') or 0) / 1e5:.2f}", _p(g, 0)] for m, (n, g) in zip(ms, gs)], "Ministry growth", size=12)

    def schemes(self):
        skip = re.compile(r"suspense|transfer to|reserve|deduct|other equipment|rolling stock|aircraft|road works|naval|construction works|lump ?sum|leased assets|track renewals|gauge|new lines|stores|heavy and medium", re.I)
        pool = {}
        for m in (self.detail.get("css") or []) + (self.detail.get("cs_schemes") or []):
            if m.get("be_next") is not None and m.get("re") is not None and not skip.search(m["name"]) and max(m["be_next"], m["re"]) >= 1000:
                pool[short(m["name"], 90)] = m
        d = sorted(pool.items(), key=lambda t: t[1]["be_next"] - t[1]["re"])
        ups, dns = [x for x in d[::-1][:6] if x[1]["be_next"] > x[1]["re"]], [x for x in d[:6] if x[1]["be_next"] < x[1]["re"]]
        old = [x for x in ups if x[1]["re"]]  # a line with no spending last year often replaces an older scheme
        if len(ups) < 3 or not old:
            return
        diff = lambda b: ("+" if b["be_next"] > b["re"] else "") + inr(b["be_next"] - b["re"])
        name, m = re.sub(r"\s*[(/].*", "", old[0][0]), old[0][1]
        s, _ = self.slide("Schemes", f"{name} gets the largest increase, Rs {inr(m['be_next'] - m['re'])} crore" if len(name) <= 45 else f"The largest increase in an existing scheme is Rs {inr(m['be_next'] - m['re'])} crore",
                          f"Source: Union Budget documents; Expenditure Profile, Statements 4A and 4B. Rs crore; change is {self.BE} less {self.RE}. New = no spending in {self.P}; it may replace an older scheme.")
        wd, half = [3.0, 0.95, 0.95, 0.95], (K.CW - 0.433) / 2
        for x, head, rows in ((K.M, "Largest increases", ups), (K.M + half + 0.433, "Largest cuts", dns)):
            if rows:
                K.write(K.box(s, x, K.TOP, half, 0.3, head).text_frame.paragraphs[0], head, 14, K.NAVY, True)
                K.table(s, x, K.TOP + 0.38, wd, ["Scheme", self.BE, self.RE, "Change"], [[a, inr(b["be_next"]), inr(b["re"]) if b["re"] else "New", diff(b)] for a, b in rows], head, size=12)

    def priorities(self):
        tg, rows = self.growth("total_expenditure"), []
        for theme, names in FUNDED_BY.items():
            ms = [m for m in self.detail.get("ministries") or [] if re.search(names, m["name"]) and m.get("be_next") and m.get("re")]
            if ms:
                be = sum(m["be_next"] for m in ms)
                rows.append({"theme": theme, "be": be, "growth": be / sum(m["re"] for m in ms) - 1})
        rows.sort(key=lambda r: -r["growth"])
        if len(rows) < 4 or tg is None:
            return
        fast, slow = [r for r in rows if r["growth"] > tg], [r for r in rows if r["growth"] <= tg]
        s, _ = self.slide("Priorities", f"Allocations rise fastest for {lcf(rows[0]['theme'])}; {lcf(rows[-1]['theme'])} {'take a cut' if rows[-1]['growth'] < -0.005 else 'see almost no change' if rows[-1]['growth'] < 0.01 else 'gain least'}",
                          "Source: Union Budget documents; Expenditure Profile, Statement 3; staff analysis. Allocation = main ministries for each theme. A large rise can reflect low spending last year.")
        K.chart(s, "barh", [r["theme"] for r in rows] + ["Total expenditure"], [("Growth", [r["growth"] * 100 for r in rows] + [tg * 100], K.NAVY)], K.M, K.TOP, 6.6, K.BOTTOM - K.TOP, "Growth by theme", '0"%"',
                points=[K.NAVY if r in fast else K.ORANGE for r in rows] + [K.STEEL], title=f"Change in allocation, {self.BE} over {self.RE}")
        K.table(s, 7.6, K.TOP, [2.733, 1.2, 1.2], ["Rs crore", self.BE, "Added"], [[r["theme"], inr(r["be"]), inr(r["be"] - r["be"] / (1 + r["growth"]))] for r in rows], "Allocation by theme", size=12)

    def outlays(self):
        asks = SI.money(self.speech)[:6] if self.speech else []
        if len(asks) < 3:
            return
        s, _ = self.slide("Announcements", f"New money: {asks[0]['name']} leads the named outlays with Rs {inr(asks[0]['crore'])} crore", "Source: Union Budget Speech. Several outlays run over more than one year.", notes="schemes")
        gap, cols = 0.3, 3
        w, n = (K.CW - gap * (cols - 1)) / cols, (len(asks) + cols - 1) // cols
        h = (K.BOTTOM - K.TOP - gap * (n - 1)) / n if n > 1 else 2.6
        for i, a in enumerate(asks):
            b = K.box(s, K.M + i % cols * (w + gap), K.TOP + i // cols * (h + gap), w, h, a["name"], K.PALE)
            tf = b.text_frame
            K.write(tf.paragraphs[0], [(f"Rs {inr(a['crore'])} crore", True)], 22, K.NAVY)
            K.write(tf.add_paragraph(), a["name"], 15, K.ORANGE, True)
            tall = 0.3 + 0.37 + K.lines(a["name"], w - 0.4, 15) * 0.25 + K.lines(a["text"], w - 0.4, 14) * 0.235
            p = K.write(tf.add_paragraph(), a["text"], 14 if tall <= h - 0.1 else 12, K.INK)
            p.space_before = Pt(4)
            for q in tf.paragraphs:
                q.alignment = K.PP_ALIGN.LEFT

    def action(self, para, limit=170):
        """The proposal in a Speech paragraph as a short instruction: 'Reduce TCS on ... to 2%'. None if no short, whole sentence exists."""
        for sent in re.split(r"(?<=[.;])\s+(?=[A-Z(])", re.sub(r"\s+", " ", self.paras.get(para, ""))):
            m = re.search(r"\b(?:I|We|we)\s+(?:also\s+|further\s+|therefore\s+)?propose\s+(?:to\s+|that\s+|(?=an?\s|the\s))(.+)$", sent)
            t = m[1] if m else sent if re.search(r"\b(?:is|are) (?:both )?(?:being |also )?proposed to be|\bwill (?:now )?be (?:exempt|reduced|raised|extended|rationali[sz]ed|at the rate)", sent) else None
            if not t or not 25 < len(t) <= limit or t.endswith((":", ";")) or re.search(r"\bfollowing\b|\([a-z]\)", t):
                continue
            if m and re.match(r"an?\s|the\s", t):
                t = "Introduce " + t
            t = re.sub(r"\s*per\s?cent\b", "%", t).rstrip(". ")
            t = re.sub(r"\b(\w{3,}) s\b", r"\1's", re.sub(r"\bour\b", "the", re.sub(r"\bwe\b", "the Government", t)))
            t = re.sub(r"(?<![\d,.])(?<!Rs )(\d[\d,.]* (?:lakh )?crore)", r"Rs \1", t)
            return t[:1].upper() + t[1:]
        return None

    def tax_changes(self):
        cols = [(n, [t for t in dict.fromkeys(self.action(i["para"]) for i in self.hl.get(k) or []) if t]) for k, n in (("direct_tax", "Direct taxes"), ("indirect_tax", "Customs, GST and excise"))]
        cols = [(n, sorted(x, key=lambda t: "%" not in t)[:6]) for n, x in cols if x]  # rate changes first
        if sum(len(x) for _, x in cols) < 3:
            return
        s, _ = self.slide("Tax proposals", "Tax proposals aim at simpler compliance and lower friction" if sum(bool(re.match(r"Reduce|Exempt|Extend|Allow|Simplif|Enhance|Increase the limit", t)) for _, x in cols for t in x) >= 3 else "Main tax proposals in the Speech",
                          "Source: Union Budget Speech. Wording shortened; check against the Finance Bill.", notes="income_tax")
        gap = 0.4
        w = (K.CW - gap * (len(cols) - 1)) / len(cols)
        for i, (n, items) in enumerate(cols):
            b = K.box(s, K.M + i * (w + gap), K.TOP, w, K.BOTTOM - K.TOP, n, K.PALE)
            tf, used = b.text_frame, 0.55
            K.write(tf.paragraphs[0], n, 18, K.NAVY, True)
            tf.paragraphs[0].alignment = K.PP_ALIGN.LEFT
            for t in items:
                used += K.lines(t, w - 0.4, 15) * 0.25 + 0.14
                if used > K.BOTTOM - K.TOP - 0.25:
                    break
                p = K.write(tf.add_paragraph(), t, 15, K.INK)
                p.alignment, p.space_before = K.PP_ALIGN.LEFT, Pt(10)

    def market_impact(self):
        stray = re.compile(r"MAT credit|credit accumulation|bonded warehouse|cooperative society", re.I)  # tax credits and the like are not market proposals
        words = {t["theme"]: t["kw"] for t in json.loads(markets.CFG.read_text())["themes"]}
        rows, seen = [], set()
        for r in sorted(self.mrows, key=lambda r: (r["signal"] == "Watch", -r["score"])):
            t = self.action(r["para"], 190)
            if r["signal"] == "Watch" or not t or r["theme"] in seen or stray.search(self.paras.get(r["para"], "")):
                continue
            if not any(markets._kw(k).search(t) for k in words.get(r["theme"], [])):  # the paragraph fits the theme, this proposal does not
                continue
            if r["signal"] == "Positive" and re.search(r"\btax\b|\bSTT\b|\bduty\b", t, re.I) and re.search(r"\b(raised?|increased?|hiked?)\b(?! the (?:limit|threshold|exemption))", t, re.I):
                continue  # a higher levy is not good news
            seen.add(r["theme"])
            up, dn = names_for(r)
            rows.append([t, r["signal"], r["why"], ", ".join((up if r["signal"] == "Positive" else dn).split(", ")[:3])])
        if len(rows) < 2:
            return
        neg = next((r for r in rows if r[1] == "Negative"), None)
        s, _ = self.slide("Market impact", "Most market proposals ease costs for investors" + (", with one clear exception" if sum(r[1] == "Negative" for r in rows) == 1 else "") if sum(r[1] == "Positive" for r in rows) > len(rows) / 2 else "Market proposals raise costs for investors on balance",
                          "Source: Union Budget Speech; staff analysis. Companies are indicative Nifty 200 names, not recommendations.", notes="market_view")
        K.table(s, K.M, K.TOP, [4.9, 1.15, 3.283, 2.8], ["Proposal", "Impact", "Why", "Companies affected"], rows, "Market proposals", size=14, left=(0, 2, 3), signal=1)

    def sector_view(self):
        rows = [x for x in self.sectors if x["signal"] in ("Positive", "Negative")]
        rows.sort(key=lambda x: (-abs(x["net"]), -x["mentions"]))
        neg = [x for x in rows if x["net"] < 0]
        rows = [x for x in rows if x["net"] > 0][:9 - min(len(neg), 3)] + neg[:3]
        if len(rows) < 3:
            return
        ups = [lcf(x["sector"]) for x in rows if x["net"] > 0][:2]
        head = (f"{ups[0]} draws the most supportive wording" + (f", followed by {ups[1]}" if ups[1:] else "") if ups else "Few sectors gain from the proposals")
        s, _ = self.slide("Sector impact", head[:1].upper() + head[1:], "Source: Union Budget Speech; staff analysis. Counts Speech paragraphs with supportive (outlay, incentive, duty cut) or adverse (levy, duty rise) wording. Companies are indicative.", notes="sector_impact")
        K.table(s, K.M, K.TOP, [3.4, 1.3, 1.2, 1.2, 5.033], ["Sector", "Impact", "Supportive", "Adverse", "Companies to follow"], [[x["sector"], x["signal"], x["pos"], x["neg"], ", ".join(x["core"][:4])] for x in rows], "Sector read", left=(0, 4), signal=1)

    def reaction(self):
        rows = [[k.split(": ")[-1], f"{v:,}" if isinstance(v, (int, float)) else str(v)] for k, v in self.market.items() if not k.startswith("Expected") and v not in (None, "")]
        if not rows:
            return
        s, _ = self.slide("Market impact", "Where markets stood around the Budget", "Source: figures entered when the report was generated.", notes="market_view")
        K.table(s, K.M, K.TOP, [5, 2.5], ["Measure", "Level or change"], rows, "Market levels", size=14)

    def watch(self):
        cards = []
        b = self.borrow()
        if b and b["gross"][0]:
            cards.append(("Borrowing calendar", f"About Rs {inr(round(b['gross'][0] / 52, -2))} crore of government bonds a week. The share of long-dated paper will shape long-term yields."))
        st = [lcf(x["label"]) for x in (self.rev or {}).get("rows", []) if x["verdict"] == "Stretch" and x["key"] in AN.KEYS]
        if st:
            cards.append(("Monthly tax collections", f"The targets for {join_and(st)} need collections to beat their recent record."))
        cx, cb = self.val("capital_expenditure", "re"), self.val("capital_expenditure", "be")
        if cx and cb:
            cards.append(("Pace of capital spending", f"{self.P} spending came in at {cx / cb * 100:.0f}% of budget on revised estimates. Early project awards would support growth."))
        dv, dr = self.val("disinvestment"), self.val("disinvestment", "re")
        if dv and dr and dv > dr * 1.3:
            cards.append(("Asset sales", f"The target of Rs {inr(dv)} crore is {dv / dr:.1f} times last year's figure. A shortfall would mean more borrowing or less spending."))
        tx, gd, fd = self.val("tax_revenue_net"), self.gdp.get("be_next"), self.val("fiscal_deficit")
        if tx and gd and fd:
            cards.append(("Room for error", f"A 3% miss on net tax revenue, with no spending cut, would take the deficit to {(fd + 0.03 * tx) / gd * 100:.1f}% of GDP."))
        if self.ng:
            cards.append(("Nominal growth", f"The Budget assumes {self.ng * 100:.1f}%. Lower inflation or output would raise the deficit ratio and lower tax receipts."))
        if len(cards) < 3:
            return
        s, _ = self.slide("Outlook", f"{['Three', 'Four', 'Five', 'Six'][min(len(cards), 6) - 3]} things will decide whether the {self.C} numbers hold", notes="what_to_watch")
        gap = 0.3
        w, h = (K.CW - 2 * gap) / 3, (K.BOTTOM - K.TOP - gap) / 2
        for i, (t, x) in enumerate(cards[:6]):
            b_ = K.box(s, K.M + i % 3 * (w + gap), K.TOP + i // 3 * (h + gap), w, h, t, K.PALE)
            tf = b_.text_frame
            K.write(tf.paragraphs[0], str(i + 1), 28, K.ORANGE, True)
            K.write(tf.add_paragraph(), t, 18, K.NAVY, True)
            K.write(tf.add_paragraph(), x, 15, K.INK).space_before = Pt(4)
            for q in tf.paragraphs:
                q.alignment = K.PP_ALIGN.LEFT

    def history(self):
        keys = [("Fiscal deficit", "fiscal_deficit"), ("Revenue deficit", "revenue_deficit"), ("Primary deficit", "primary_deficit"), ("Revenue receipts", "revenue_receipts"), ("Net tax revenue", "tax_revenue_net"),
                ("Total expenditure", "total_expenditure"), ("Revenue expenditure", "revenue_expenditure"), ("Capital expenditure", "capital_expenditure"), ("Interest payments", "interest_payments")]
        ser = {n: S.ratio(self.by_year, k, "gdp") for n, k in keys}
        ys = sorted({y for x in ser.values() for y in x}, reverse=True)[:8]
        if len(ys) < 3:
            return
        kind = {y: next((KIND.get(x[y][1], "") for x in ser.values() if y in x), "") for y in ys}
        s, _ = self.slide("Appendix", f"{['Three', 'Four', 'Five', 'Six', 'Seven', 'Eight'][len(ys) - 3]} years of Budget ratios, latest first", SRC + " No suffix = actual; RE = revised estimate; BE = budget estimate.")
        w = (K.CW - 2.933) / len(ys)
        K.table(s, K.M, K.TOP, [2.933] + [w] * len(ys), ["% of GDP"] + [fy(y) + kind[y] for y in ys], [[n] + [f"{x[y][0] * 100:.1f}" if y in x else "n/a" for y in ys] for n, x in ser.items() if x], "Budget ratios", focus=1)

    def closing(self):
        s = self.prs.slides.add_slide(self.prs.layouts["closing"])
        ph = {p.placeholder_format.idx: p for p in s.placeholders}
        ph[0].text = "Sources and disclaimer"
        text = [f"Figures come from the Union Budget {self.C} documents published at indiabudget.gov.in: Budget at a Glance, Receipt Budget, Expenditure Profile and Budget Speech, where available.",
                "BE is the budget estimate, RE the revised estimate. One lakh crore is one trillion rupees. Growth rates compare this year's budget estimate with last year's revised estimate unless stated.",
                "This presentation is for information only and is not investment advice. Company names are indicative examples drawn from rule-based sector mapping, not recommendations."]
        if not self.speech:
            text.insert(1, "The Budget Speech was not loaded, so announcements, tax proposals and sector impact are not covered.")
        tf = ph[1].text_frame
        for i, t in enumerate(text):
            p = tf.paragraphs[0] if not i else tf.add_paragraph()
            p.space_after = Pt(12)
            K.write(p, t)


ORDER = ("cover", "summary", "arithmetic", "deficit", "receipts", "tax_growth", "spending", "capex", "ministries", "schemes", "priorities", "borrowing", "bond_market",
         "outlays", "tax_changes", "market_impact", "sector_view", "reaction", "watch", "history", "closing")


def build(year, parsed, by_year=None, detail=None, details=None, speech=None, highlights=None, market_rows=None, sectors_=None, market=None, sections=None):
    """The deck as a python-pptx Presentation. Takes the same inputs as report.build."""
    d = Deck(year, parsed, by_year or {year: parsed}, detail, details, speech, highlights, market_rows, sectors_, market, sections)
    for name in ORDER:
        getattr(d, name)()
    d.prs.core_properties.title = f"Union Budget {d.C}: macro and fiscal analysis"
    d.prs.core_properties.author = ""
    return d.prs


to_bytes = K.to_bytes
