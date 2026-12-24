"""PowerPoint version of the report: dense, card-based slides with native charts in the Word report's blue theme.

Every slide is built from the same parsed tables as the report and is left out when its data is missing,
so a new Budget needs no change here. AI commentary, when there is any, goes in the speaker notes."""
import json
import re

from pptx.util import Pt

from .norm import bp, bps
from . import analysis as AN
from . import highlights_page as hp
from . import live_market as LM
from . import deficit as DF
from . import major as MI
from . import pptx_kit as K
from . import quality
from . import series as S
from . import speech_insights as SI
from .analyst import inr
from .excel_detail import clean_schemes
from .highlights import debt_gdp, split_paras
from .metrics import fy
from .norm import short, signed
from .receipts_extra import schedule_by_month
from .report_market import join_and, lcf
from .sectors import CFG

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


def _cut(name, n=45):
    """A scheme name without its bracketed part, cut to n characters."""
    return re.sub(r"\s*(?:\.\.\.|…)$", "", short(re.sub(r"\s*[(/].*", "", name), n))


def _verb(x, up="rises", down="falls"):
    return up if x >= 0 else down


# accounting and equipment lines in the scheme statements that are not schemes
LINES = re.compile(r"suspense|transfer to|reserve|deduct|other equipment|rolling stock|aircraft|road works|naval|construction works|lump ?sum|leased assets|track renewals|gauge|new lines|stores|heavy and medium|less: amount|dockyard|doubling|customer amenities", re.I)


class Deck:
    def __init__(self, year, parsed, by_year, detail, details, speech, highlights, market_rows, sectors_, market, sections, speeches, live):
        self.y, self.parsed, self.by_year = year, parsed, quality.trusted(by_year, year)
        self.detail, self.details = detail or {}, {**(details or {}), year: detail or {}}
        self.speech, self.hl, self.mrows, self.sectors = speech, highlights or {}, market_rows or [], sectors_ or []
        self.speeches, self.live = speeches or {}, live or {}
        self.market, self.secs = market or {}, sections or {}
        self.C, self.P = fy(year), fy(year - 1)
        self.BE, self.RE, self.PBE, self.ACT = f"BE-{self.C}", f"RE-{self.P}", f"BE-{self.P}", f"Actual-{fy(year - 2)}"
        self.v = hp.values(parsed)
        self.gdp = parsed["items"].get("gdp", {})
        self.rev = AN.revenue(year, self.detail, self.details, speech)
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

    def ratio(self, a, b, col="be_next"):
        x, y = self.val(a, col), self.val(b, col)
        return x / y * 100 if x is not None and y else None

    def heads(self, keys):
        return [x for x in (self.rev or {}).get("rows", []) if x["key"] in keys and x["vals"][3]]

    def slide(self, tag, title, source=SRC, notes=None):
        s = K.add_slide(self.prs, "title")
        ph = {p.placeholder_format.idx: p for p in s.placeholders}
        ph[0].text = title
        if K.lines(title, K.CW, 22) > 2:
            for r in ph[0].text_frame.paragraphs[0].runs:
                r.font.size = Pt(18)
        ph[K.TAG].text = tag.upper()
        ph[K.SOURCE].text = source
        text = self.secs.get(notes) if notes else None
        if text:
            s.notes_slide.notes_text_frame.text = str(text).replace("**", "")
        return s

    def borrow(self):
        """Borrowing lines as [this BE, last RE, last BE, actual two years back]; the third needs last year's detail."""
        yrs, kinds, r = AN.trend_rows(self.detail)
        if len(yrs) < 3 or yrs[-1] != self.y or "gross_market_borrowings" not in r:
            return None
        py, _, pr = AN.trend_rows(self.details.get(self.y - 1) or {})
        out = {"years": yrs, "kinds": kinds or [""] * len(yrs), "rows": r}
        for n, k in (("gross", "gross_market_borrowings"), ("net", "net_market_borrowings"), ("repay", "repayments")):
            x = r.get(k) or [None] * len(yrs)
            out[n] = [x[-1], x[-2], pr[k][-1] if pr.get(k) and py and py[-1] == self.y - 1 else None, x[-3]]
        return out

    def shortfall(self):
        """Receipts missing if the heads marked Ambitious grow only at their recent median pace: (Rs crore, labels)."""
        xs = [x for x in self.heads(AN.KEYS + ["dividends_profits", "disinvestment_misc_capital"]) if x["verdict"] == "Ambitious"]
        gap = sum(max(x["vals"][3] - x["vals"][2] * (1 + (x["hist_g"] if x["hist_g"] is not None else self.ng)), 0) for x in xs)
        return gap, [lcf(x["label"].split(" / ")[0]) for x in xs]

    def first_time(self, n=8):
        rows = [x for x in SI.first_time(self.detail, 999)[0] if not LINES.search(x["name"])]
        return rows[:n], sum(x["be_next"] for x in rows)

    # ---- slides
    def cover(self):
        s = K.add_slide(self.prs, "cover")
        ph = {p.placeholder_format.idx: p for p in s.placeholders}
        ph[0].text = f"Union Budget {self.C}"
        ph[1].text = "Fiscal arithmetic, borrowing programme, tax changes and what they mean for markets"

    def summary(self):
        fd, prv, cx = self.share("fiscal_deficit"), self.share("fiscal_deficit", "re"), self.growth("capital_expenditure")
        head = f"Union Budget {self.C}: the main numbers"
        if None not in (fd, prv, cx):
            move = "eases to" if fd < prv - 0.02 else "rises to" if fd > prv + 0.02 else "holds at"
            head = f"The deficit {move} {fd:.1f}% of GDP while capital expenditure {_verb(cx, 'grows', 'shrinks')} {abs(cx) * 100:.1f}%"
        s = self.slide("Summary", head, notes="executive_summary")
        b = self.borrow()
        sub = lambda k: [x for x in (f"{self.share(k):.1f}% of GDP" if self.share(k) else "", f"{_p(self.growth(k))} over {self.RE}" if self.growth(k) is not None else "") if x]
        tiles = [(i, n, f"{self.val(k) / 1e5:,.2f}", sub(k)) for i, k, n in (("scale", "fiscal_deficit", "Fiscal deficit"), ("hard-hat", "capital_expenditure", "Capital expenditure"), ("receipt", "tax_revenue_net", "Net tax revenue"),
                                                                            ("wallet", "total_expenditure", "Total expenditure")) if self.val(k)]
        if b and b["net"][0]:
            g = _g(b["net"][0], b["net"][1])
            tiles.append(("landmark", "Net borrowing", f"{b['net'][0] / 1e5:,.2f}", [f"{b['net'][0] / self.gdp['be_next'] * 100:.1f}% of GDP" if self.gdp.get("be_next") else "", f"{_p(g)} over {self.RE}" if g is not None else ""]))
        debt = debt_gdp(self.speech).get("debt_gdp_pct") if self.speech else None
        if debt:
            tiles.append(("layers", "Central debt", f"{debt:.1f}%", ["of GDP", "stated in the Speech"]))
        elif self.val("interest_payments"):
            tiles.append(("percent", "Interest payments", f"{self.val('interest_payments') / 1e5:,.2f}", sub("interest_payments")))
        gap = 0.14
        w = (K.CW - gap * (len(tiles) - 1)) / max(len(tiles), 1)
        for i, (ic, n, v, subs) in enumerate(tiles):
            x = K.M + i * (w + gap)
            K.box(s, x, K.TOP, w, 1.18, n + " panel", K.PALE)
            K.icon(s, ic, x + 0.1, K.TOP + 0.1, 0.34)
            tf = K.box(s, x + 0.52, K.TOP + 0.12, w - 0.56, 1.0, n).text_frame
            K.write(tf.paragraphs[0], n, 11.5, K.GREY)
            K.write(tf.add_paragraph(), v, 22, K.NAVY, True)
            if "%" not in v:
                K.write(tf.paragraphs[1], " lakh cr", 10.5, K.NAVY)
            for t in subs:
                K.write(tf.add_paragraph(), t, 10.5, K.GREY)
        K.cards(s, K.M, K.TOP + 1.32, K.CW, 3.18, self.takeaways()[:6], 3)
        K.strip(s, self.verdict(), "Our read")

    def verdict(self):
        fd, prv, cx, ng = self.share("fiscal_deficit"), self.share("fiscal_deficit", "re"), self.growth("capital_expenditure"), self.ng
        out = []
        if None not in (fd, prv, cx):
            keep = ng is not None and cx >= ng - 0.005
            out.append(("The Budget reduces the deficit while capital expenditure keeps pace with nominal GDP." if keep else "The Budget reduces the deficit, with capital expenditure growing more slowly than nominal GDP.") if fd <= prv + 0.005
                       else "The deficit widens" + (" alongside faster capital expenditure." if keep else " without a corresponding rise in capital expenditure."))
        gap, names = self.shortfall()
        b = self.borrow()
        risks = ([f"tax targets ({join_and(names[:2])})"] if names else []) + ([f"net bond supply of {_lc(b['net'][0])}"] if b and b["net"][0] and b["net"][1] and b["net"][0] > b["net"][1] * 1.05 else [])
        if risks:
            out.append(f"The main risks sit in {join_and(risks)}.")
        return " ".join(out) or "The figures below set out the plan; the underlying assumptions are assessed in the pages that follow."

    def takeaways(self):
        out = []
        fr, fb = self.share("fiscal_deficit", "re"), self.share("fiscal_deficit", "be")
        if fr and fb:
            out.append(("target", "Fiscal discipline", f"{self.P} is set to close at {fr:.1f}% of GDP against a target of {fb:.1f}%. " + ("The target was met." if fr <= fb + 0.05 else "The target was missed.") +
                        (f" This year's cut is only {fr - self.share('fiscal_deficit'):.2f} points {bps(fr - self.share('fiscal_deficit'), False)}, so most of the adjustment has already taken place." if 0 <= fr - (self.share("fiscal_deficit") or 0) < 0.2 else "")))
        nt = self.growth("tax_revenue_net")
        if nt is not None and self.ng:
            hot = [lcf(x["label"]) for x in self.heads(AN.KEYS) if x["view"].startswith("Ambitious")]
            out.append(("receipt", "Revenue", f"Net tax revenue is budgeted to grow {nt * 100:.1f}% against nominal GDP growth of {self.ng * 100:.1f}%, " +
                        ("a cautious total." if nt < self.ng - 0.01 else "in line with the economy." if nt < self.ng + 0.01 else "which leaves little room for a slowdown.") + (f" Within it, {join_and(hot)} remain{'s' if len(hot) == 1 else ''} above the historical trend." if hot else "")))
        b = self.borrow()
        if b and b["net"][0] and b["net"][1]:
            g = b["net"][0] / b["net"][1] - 1
            out.append(("landmark", "Bond supply", f"Net market borrowing {_verb(g)} {abs(g) * 100:.0f}% to {_lc(b['net'][0])}. " + ("With repayments also rising, " if g > 0.05 and (b["repay"][0] or 0) > (b["repay"][1] or 0) * 1.1 else "") + (("the" if (b["repay"][0] or 0) > (b["repay"][1] or 0) * 1.1 else "The") + " market has to absorb materially higher supply, which is negative for bond prices." if g > 0.05 else "Net supply appears manageable.")))
        ec, cr = self.growth("effective_capex"), self.growth("capital_expenditure")
        if ec is not None and cr is not None:
            out.append(("hard-hat", "Public investment", f"Effective capital expenditure, which adds grants to States for assets, {_verb(ec)} {abs(ec) * 100:.0f}% to {_lc(self.val('effective_capex'))}, or {self.share('effective_capex') or 0:.1f}% of GDP. " + ("States carry a growing part of the investment plan." if ec > cr + 0.02 else "The Centre keeps the lead role.")))
        a, z = self.ratio("interest_payments", "revenue_receipts"), self.ratio("interest_payments", "revenue_receipts", "re")
        if a:
            out.append(("percent", "Interest burden", f"Interest takes {a:.0f}% of revenue receipts" + (f", against {z:.0f}% in {self.P}. " if z else ". ") + ("A rising interest share limits room for other spending, which adds weight to debt reduction." if z and a > z + 0.3 else "The interest burden is stable to lower.")))
        n50 = (self.live.get("day") or {}).get("Nifty 50")
        if n50:
            wk = LM.since(self.live, "Nifty 50")
            out.append(("activity", "Market reaction", f"The Nifty 50 {_verb(n50[1], 'rose', 'fell')} {abs(n50[1]):.1f}% on Budget day" + (f" and stood {abs(wk):.1f}% {'above' if wk >= 0 else 'below'} its pre-Budget close about a week later" if wk is not None else "") + ". " +
                        ("The initial move reversed." if wk is not None and wk * n50[1] < 0 else "Moves also reflect global news.")))
        elif self.speech:
            f = self.funding()
            if f:
                out.append(("rocket", "New commitments", f))
        return out

    def funding(self):
        hit = [a for a in SI.funded(self.speech, self.detail) if a["be"] is not None] if self.speech else []
        tot = sum(a["crore"] for a in hit)
        return f"Rs {inr(sum(a['be'] for a in hit))} crore is provided in {self.C} for the {len(hit)} named outlays that can be traced, or {sum(a['be'] for a in hit) / tot * 100:.0f}% of the Rs {inr(tot)} crore announced." if tot else ""

    def arithmetic(self):
        te, g = self.val("total_expenditure"), self.growth("total_expenditure")
        if not te or g is None:
            return
        pace = "" if not self.ng else f", {'slower' if g < self.ng else 'faster'} than nominal GDP at {self.ng * 100:.1f}%"
        doubt = quality.continuity(self.parsed, self.by_year.get(self.y - 1))
        s = self.slide("Budget arithmetic", f"Spending {_verb(g, 'grows', 'shrinks')} {abs(g) * 100:.1f}% to {_lc(te)}{pace}",
                       f"Source: Union Budget, Budget at a Glance. BE = budget estimate; RE = revised estimate. Growth is {self.BE} over {self.RE}." +
                       (" Caution: the stored columns for earlier years may be misread; check them against the PDF." if doubt else ""), notes="fiscal_math")
        names = [("Revenue receipts", "revenue_receipts"), ("  Net tax revenue", "tax_revenue_net"), ("  Non-tax revenue", "non_tax_revenue"),
                 ("Capital receipts", "capital_receipts"), ("  of which borrowings", "borrowings_other_liabilities"), ("  of which disinvestment, other", "disinvestment"), ("Total expenditure", "total_expenditure"),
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
        K.table(s, K.M, K.TOP, [2.5, 0.92, 0.92, 0.92, 1.02, 0.9, 0.92], ["Rs lakh crore", self.BE, self.RE, self.PBE, self.ACT, "Growth", "% of GDP"], rows, "Budget arithmetic", size=12, strong=strong, height=4.5)
        out, d = [], lambda k: (self.val(k, "re") or 0) - (self.val(k, "be") or 0)
        if self.val("tax_revenue_net", "be") and self.val("total_expenditure", "be"):
            tx, nt, ex = d("tax_revenue_net"), d("non_tax_revenue"), d("total_expenditure")
            out.append(("refresh-cw", f"How {self.P} turned out", f"Net tax revenue came in Rs {inr(abs(tx))} crore {'below' if tx < 0 else 'above'} plan. Non-tax revenue {_verb(nt, 'gained', 'lost')} Rs {inr(abs(nt))} crore and spending was {'cut' if ex < 0 else 'raised'} by Rs {inr(abs(ex))} crore. " +
                        ("The deficit target was met by trimming expenditure, not by revenue." if tx < 0 and ex < 0 and d("fiscal_deficit") <= 0 else "")))
        inc = te - self.val("total_expenditure", "re")
        parts = [(n, self.val(k) - self.val(k, "re")) for n, k in (("interest", "interest_payments"), ("capital expenditure", "capital_expenditure")) if self.val(k) and self.val(k, "re")]
        if inc > 0 and len(parts) == 2:
            out.append(("trending-up", "Where the extra money goes", f"Spending rises by {_lc(inc)}. Interest takes {parts[0][1] / inc * 100:.0f}% of the increase and capital expenditure {parts[1][1] / inc * 100:.0f}%, leaving {100 - (parts[0][1] + parts[1][1]) / inc * 100:.0f}% for everything else."))
        br = self.ratio("borrowings_other_liabilities", "total_expenditure")
        if br:
            out.append(("hand-coins", "Who pays", f"Of every rupee spent, {br:.0f} paise is borrowed, {self.ratio('tax_revenue_net', 'total_expenditure') or 0:.0f} paise comes from taxes and {self.ratio('non_tax_revenue', 'total_expenditure') or 0:.0f} paise from dividends, fees and other non-tax revenue."))
        K.cards(s, 8.78, K.TOP, K.W - K.M - 8.78, 4.5, out, 1)
        r_ = self.growth("revenue_receipts")
        K.strip(s, (f"Revenue receipts grow {r_ * 100:.1f}%, " + ("slower than spending, so borrowing fills the gap. " if r_ < g else "faster than spending, which supports consolidation. ") if r_ is not None else "") +
                ("Spending growth below nominal GDP lowers expenditure as a share of the economy and supports the debt path." if self.ng and g < self.ng else "Spending growth above nominal GDP depends on stronger revenue."))

    def deficit(self):
        r = {k: S.ratio(self.by_year, k, "gdp") for k in ("fiscal_deficit", "revenue_deficit", "primary_deficit")}
        f = r["fiscal_deficit"]
        if self.y not in f or len(f) < 3:
            return
        ys = sorted(f)[-12:]
        pk = max(ys, key=lambda y: f[y][0])
        cur, prv, top = (f[y][0] * 100 if y in f else None for y in (self.y, self.y - 1, pk))
        cut = prv - cur if prv is not None else None
        avg = (top - prv) / (self.y - 1 - pk) if prv is not None and pk < self.y - 2 else None
        head = f"The fiscal deficit has fallen from {top:.1f}% of GDP in {fy(pk)} to {cur:.1f}%" if pk < self.y - 1 else f"The fiscal deficit is set at {cur:.1f}% of GDP"
        if cut is not None and avg:
            head += ", but the cuts are slowing" if cut < avg * 0.6 else ", and the pace holds"
        s = self.slide("Fiscal position", head, notes="fiscal_math")
        pts = lambda k: [r[k][y][0] * 100 if y in r[k] else None for y in ys]
        ser = [(n, pts(k), c) for n, k, c in (("Fiscal deficit", "fiscal_deficit", K.NAVY), ("Revenue deficit", "revenue_deficit", K.ORANGE), ("Primary deficit", "primary_deficit", K.STEEL)) if any(v is not None for v in pts(k))]
        drv = AN.deficit_drivers(self.parsed)
        lw = 6.7 if drv else K.CW
        K.chart(s, "line", [fy(y) + KIND.get(f[y][1], "") for y in ys], ser, K.M, K.TOP, lw, 2.95, "Deficits", title="Deficits, % of GDP", size=10)
        if drv:
            K.chart(s, "barh", [n for n, _ in drv] + ["Fiscal deficit"], [("Change", [round(v, 3) for _, v in drv] + [round(sum(v for _, v in drv), 3)], K.NAVY)], 7.4, K.TOP, K.W - K.M - 7.4, 2.95, "Deficit drivers", '+0.00;-0.00',
                    points=[K.ORANGE if v > 0 else K.BLUE for _, v in drv] + [K.NAVY], title=f"Change in the deficit, {self.RE} to {self.BE}, points of GDP", size=10)
        out = []
        if cut is not None:
            out.append(("trending-down" if cut >= 0 else "trending-up", "Pace of consolidation", f"This year's {'cut' if cut >= 0 else 'rise'} is {abs(cut):.2f} points {bps(cut, False)}" + (f", against an average of {avg:.1f} points {bps(avg, False)} a year since {fy(pk)}. The policy focus is shifting from the yearly deficit to the debt ratio." if avg and cut < avg * 0.6 else ".")))
        a, z, cx = self.ratio("revenue_deficit", "fiscal_deficit"), self.ratio("revenue_deficit", "fiscal_deficit", "re"), self.ratio("capital_expenditure", "fiscal_deficit")
        if a and cx:
            out.append(("scale", "Deficit composition", f"{a:.0f}% of borrowing pays for day-to-day spending" + (f" ({z:.0f}% in {self.P})" if z else "") + f". Capital expenditure equals {cx:.0f}% of the deficit" + (", so most borrowing builds assets." if cx > 60 else ".")))
        ip = self.growth("interest_payments")
        if ip is not None and self.ng:
            pdv = self.share("primary_deficit")
            out.append(("percent", "Interest and the primary deficit", f"Interest grows {ip * 100:.1f}% against {self.ng * 100:.1f}% for nominal GDP." + (f" Without interest the deficit is just {pdv:.1f}% of GDP, so past debt, not new policy, drives borrowing." if pdv is not None and pdv < 1.5 else "")))
        if drv:
            wide, tight = max(drv, key=lambda t: t[1]), min(drv, key=lambda t: t[1])
            out.append(("layers", "Main drivers", f"{tight[0]} narrows the deficit by {abs(tight[1]):.2f} points {bps(tight[1], False)}, while {lcf(wide[0])} widens it by {wide[1]:.2f} {bps(wide[1], False)}. " + ("The adjustment comes from holding back routine spending." if tight[0].startswith("Other revenue") else "")))
        K.cards(s, K.M, K.TOP + 3.08, K.CW, 1.42, out, 4)
        tx, gd, fd = self.val("tax_revenue_net"), self.gdp.get("be_next"), self.val("fiscal_deficit")
        K.strip(s, f"{'Headroom is limited' if prv - cur < 2 * tx / gd else 'There is some headroom'}: a 1% shortfall in net tax revenue adds Rs {inr(round(tx * 0.01, -2))} crore, or {tx / gd:.2f} points {bps(tx / gd, False)}. It would take a {max((prv - cur) / (tx / gd), 0):.1f}% miss to offset this year's consolidation." if tx and gd and cut and cut > 0 else
                "The path depends on revenue: any shortfall adds directly to the deficit unless spending is cut.")

    def financing(self):
        """How the fiscal deficit is funded."""
        rows = DF.rows(self.detail)
        if not rows:
            return
        total = self.detail["financing"]["total"]
        s = self.slide("Deficit financing", DF.headline(self.detail), "Source: Union Budget, Budget at a Glance, Sources of Financing Fiscal Deficit.")
        short = {"market": "Market borrowing", "tbill": "T-bills", "small_savings": "Small savings", "spf": "Provident funds", "other": "Other receipts", "external": "External debt", "cash": "Cash draw-down"}
        num = lambda v: inr(v) if v >= 0 else f"({inr(-v)})"
        body = [[short[k], num(r["be_next"]), num(r["re"]), num(r["be"]), f"{r['be_next'] / total['be_next'] * 100:.1f}%"] for k, r in rows.items()]
        body.append(["Fiscal deficit", num(total["be_next"]), num(total["re"]), num(total["be"]), "100%"])
        K.table(s, K.M, K.TOP, [2.0, 1.15, 1.15, 1.15, 0.85], ["Rs crore", self.BE, self.RE, self.PBE, "Share"], body, "Deficit financing", size=10.5, strong=[len(body) - 1], height=2.95)
        K.chart(s, "barh", [short[k] for k in rows], [(self.BE, [r["be_next"] / total["be_next"] * 100 for r in rows.values()], K.NAVY), (self.RE, [r["re"] / total["re"] * 100 for r in rows.values()], K.LIGHT)],
                K.M + 6.5, K.TOP, K.W - 2 * K.M - 6.5, 2.95, "Share of the deficit", "0", title="Share of the deficit, %", size=10)
        pts = [(i, h, t.replace("**", "")) for i, h, t in DF.points(self.detail, self.y, self.C, self.P)]
        K.cards(s, K.M, K.TOP + 3.08, K.CW, 1.42, pts, max(len(pts), 1))
        cash = rows.get("cash", {}).get("be_next") or 0
        K.strip(s, f"The bond market is not asked to fund the whole deficit: {100 - (rows['market']['be_next'] + rows.get('tbill', {}).get('be_next', 0)) / total['be_next'] * 100:.0f}% comes from other sources" + (", including the cash balance." if cash > 0 else "."))

    def debt(self):
        trend = [x for x in DF.debt(self.detail, self.details) if x["fy"] <= self.y]
        pts = DF.debt_points(trend, self.y)
        if not pts:
            return
        cur, prv = trend[-1], trend[-2]
        s = self.slide("Government debt", f"Debt {'falls' if cur['frbm'] < prv['frbm'] else 'rises' if cur['frbm'] > prv['frbm'] else 'holds'} to {cur['frbm']:.1f}% of GDP", "Source: Union Budget, Budget at a Glance, Trends in Debt. FRBM Act definition unless stated.")
        K.chart(s, "line", [fy(x["fy"]) + (f" {x['kind']}" if x["kind"] != "Actual" else "") for x in trend], [("FRBM Act definition", [x["frbm"] for x in trend], K.NAVY), ("Statement of Liabilities", [x["liabilities"] for x in trend], K.ORANGE)],
                K.M, K.TOP, 8.0, 2.95, "Debt to GDP", "0.0", labels=False, title="Central government debt, % of GDP", size=10, vmin=40)
        K.table(s, K.M + 8.2, K.TOP, [1.4, 1.35, 1.35], ["% of GDP", "FRBM", "Liabilities"],
                [[fy(x["fy"]) + (f" {x['kind']}" if x["kind"] != "Actual" else ""), f"{x['frbm']:.1f}", f"{x['liabilities']:.1f}"] for x in trend[::-1]], "Debt to GDP table", size=10, height=2.98)
        K.cards(s, K.M, K.TOP + 3.08, K.CW, 1.42, [(i, h, t.replace("**", "")) for i, h, t in pts], len(pts))
        K.strip(s, "Debt to GDP complements the annual deficit as a fiscal indicator: it falls when nominal GDP grows faster than the government borrows.")

    def receipts(self):
        tax = self.heads(AN.KEYS)
        gross = next(iter(self.heads(["gross_tax_revenue"])), None)
        if len(tax) < 3 or not gross:
            return
        tax.sort(key=lambda x: -x["vals"][3])
        tot, was = gross["vals"][3], gross["vals"][2]
        sh = sum(x["vals"][3] for x in tax[:2]) / tot
        s = self.slide("Receipts", f"{tax[0]['label']} and {lcf(tax[1]['label'])} bring in {sh * 100:.0f}% of gross tax revenue", notes="receipts")
        K.chart(s, "barh", [x["label"] for x in tax], [(self.BE, [x["vals"][3] / 1e5 for x in tax], K.NAVY), (self.RE, [x["vals"][2] / 1e5 for x in tax], K.LIGHT)],
                K.M, K.TOP, 5.9, 2.95, "Tax by source", "0.00", title="Gross tax revenue by source, Rs lakh crore", size=10)
        rows = [[n, f"{self.val(k) / 1e5:,.2f}", f"{(self.val(k, 're') or 0) / 1e5:,.2f}", _p(self.growth(k)), f"{self.share(k) or 0:.2f}%"] for n, k in (("Net tax revenue", "tax_revenue_net"), ("Non-tax revenue", "non_tax_revenue")) if self.val(k)]
        extra = [[x["label"].split(" / ")[0].replace(" (incl. RBI)", ", incl. RBI"), f"{x['vals'][3] / 1e5:,.2f}", f"{x['vals'][2] / 1e5:,.2f}", _p(x["g_be"]), f"{x['vals'][3] / self.gdp['be_next'] * 100:.2f}%" if self.gdp.get("be_next") else "n/a"] for x in self.heads(["dividends_profits", "interest_receipts", "disinvestment_misc_capital"])]
        rows = rows[:2] + [["\u2003" + e[0], *e[1:]] if not e[0].startswith("Disinv") else e for e in extra]
        for n, k in (("Recovery of loans", "recovery_of_loans"), ("Borrowings", "borrowings_other_liabilities"), ("Total receipts", "total_receipts")):
            if self.val(k):
                rows.append([n, f"{self.val(k) / 1e5:,.2f}", f"{(self.val(k, 're') or 0) / 1e5:,.2f}", _p(self.growth(k)), f"{self.share(k) or 0:.2f}%"])
        K.heading(s, 6.6, K.TOP, 6.2, "Receipts by source")
        K.table(s, 6.6, K.TOP + 0.28, [2.633, 0.9, 0.9, 0.9, 0.9], ["Rs lakh crore", self.BE, self.RE, "Growth", "% of GDP"], rows, "Receipts summary", strong=[i for i, r in enumerate(rows) if r[0] == "Total receipts"], height=2.7)
        out = [("receipt", "Gross taxes", f"Gross tax revenue {_verb(gross['g_be'])} {abs(gross['g_be']) * 100:.1f}% to {_lc(tot)}. " + (f"Direct taxes supply {sum(x['vals'][3] for x in tax if x['key'] in ('income_tax', 'corporation_tax')) / tot * 100:.0f}% of it, which ties receipts to incomes and profits." if len(tax) > 3 else ""))]
        ab = self.detail.get("abstract", {}).get("states_share")
        if ab and ab[3] and ab[2]:
            out.append(("map-pin", "States' share", f"States receive {_lc(ab[3])}, or {ab[3] / tot * 100:.1f}% of gross taxes ({ab[2] / was * 100:.1f}% in {self.RE}). Cesses and surcharges are not shared with them."))
        dv = next(iter(self.heads(["dividends_profits"])), None)
        if dv and self.val("non_tax_revenue"):
            out.append(("piggy-bank", "Reliance on dividends", f"Dividends supply {dv['vals'][3] / self.val('non_tax_revenue') * 100:.0f}% of non-tax revenue, or {_lc(dv['vals'][3])}. They depend on RBI and public sector bank profits, which are outside direct Budget control."))
        a, z = self.val("disinvestment"), self.val("disinvestment", "re")
        if a and z:
            out.append(("handshake", "Asset sales", f"Disinvestment is set at Rs {inr(a)} crore, " + (f"{a / z:.1f} times last year's revised figure of Rs {inr(z)} crore. Delivery depends on the pipeline of asset sales." if a > z * 1.3 else f"against Rs {inr(z)} crore last year.")))
        K.cards(s, K.M, K.TOP + 3.08, K.CW, 1.42, out, 4)
        tg = AN.tax_gdp(self.parsed)
        K.strip(s, (f"Net tax revenue " + (f"holds at {tg['be_next']:.1f}% of GDP. " if abs(tg["be_next"] - tg["re"]) < 0.06 else f"{_verb(tg['be_next'] - tg['re'])} to {tg['be_next']:.1f}% of GDP from {tg['re']:.1f}%. ") + ("The plan does not assume a higher tax ratio, which lowers risk to the aggregate estimate." if tg["be_next"] <= tg["re"] + 0.06 else "The plan assumes taxes grow faster than the economy, so monthly collections will be important.")) if len(tg) == 2 else
                "The composition of receipts matters as much as the total: taxes on income move with the cycle.")

    def tax_growth(self):
        rows = self.heads(AN.KEYS + ["disinvestment_misc_capital"])
        rows = [x for x in rows if x["g_be"] is not None]
        if len(rows) < 3:
            return
        ng, tx = self.rev["ngdp"], [x for x in rows if x["key"] in AN.KEYS]
        st = [lcf(x["label"]) for x in tx if x["view"].startswith("Ambitious")]
        s = self.slide("Tax revenue", f"Targets for {join_and(st)} appear ambitious, even with new measures" if st and self.speech else f"Targets for {join_and(st)} appear ambitious against the historical trend" if st else "Tax targets sit close to trend and nominal GDP growth",
                       SRC + f" Buoyancy = growth / nominal GDP growth ({ng * 100:.1f}%). Record = actual as % of BE, median of up to five years.", notes="receipts")
        order = {"Ambitious": 0, "Realistic": 1, "Conservative": 2}
        rows.sort(key=lambda x: (order.get(x["view"].split(",")[0], 3), -x["g_be"]))
        cell = lambda x: f"{x['vals'][2] / x['vals'][1] * 100:.0f}%" if x["vals"][1] and x["vals"][2] else "n/a"
        trim = (("The announcements justify part of the step-up: ", "Partly explained by "), (" The rest needs better compliance or faster growth.", ""), ("The announcements bring ", "The Speech brings "), ("; neither is large enough to change the call", ""))

        def why(x):
            t_ = x.get("because") or x["why"]
            for a, b in trim:
                t_ = t_.replace(a, b)
            return K.fit(t_, 4.8, 0.42, (11,))[0]
        t = K.table(s, K.M, K.TOP, [1.65, 0.78, 0.8, 0.85, 1.0, 0.7, 1.75, 4.803], ["Head (Rs lakh crore)", self.BE, "Growth", "Buoyancy", f"{self.P} RE/BE", "Record", "Our view", "Why"],
                    [[x["label"].split(" / ")[0], f"{x['vals'][3] / 1e5:,.2f}", _p(x["g_be"]), "n/a" if x["bu"] is None or x["key"] not in AN.KEYS else f"{x['bu']:.1f}x", cell(x), f"{x['hit'] * 100:.0f}%" if x["hit"] else "n/a", x["view"], why(x)] for x in rows],
                    "Tax assessment", size=11, left=(0, 7), signal=6, height=3.3)
        y = K.TOP + t.height / 914400 + 0.14
        out, (gap, names), gd, fd = [], self.shortfall(), self.gdp.get("be_next"), self.val("fiscal_deficit")
        if gap and gd and fd:
            out.append(("triangle-alert", "If the record repeats", f"At their recent median pace, {join_and(names)} would fall short by about Rs {inr(round(gap, -2))} crore. The deficit would then be {(fd + gap) / gd * 100:.1f}% of GDP."))
        weak = [x for x in tx if x["vals"][1] and x["vals"][2] / x["vals"][1] < 0.97]
        if weak:
            w = min(weak, key=lambda x: x["vals"][2] / x["vals"][1])
            out.append(("trending-down", f"Largest miss in {self.P}", f"{w['label']} fell furthest short of plan, by Rs {inr(w['vals'][1] - w['vals'][2])} crore. A lower base makes this year's growth rate look higher than the task really is."))
        safe = [x["label"].replace(" (incl. RBI)", "") for x in self.heads(AN.KEYS + ["dividends_profits"]) if x["view"].startswith("Conservative")]
        if safe:
            out.append(("circle-check", "Potential upside", f"{join_and([safe[0]] + [lcf(a) for a in safe[1:3]])} {'is' if len(safe) == 1 else 'are'} set conservatively. Any excess could offset part of a shortfall elsewhere."))
        K.cards(s, K.M, y, K.CW, K.BOTTOM - 0.74 - y, out, 3)
        K.strip(s, "Watch monthly collections from June: advance tax shows first whether income and corporation tax are on track, well before the revised estimates.", "What to track")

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
        dn = min(order, key=lambda n: parts[n][0] - parts[n][1])
        s = self.slide("Expenditure", f"Interest takes {ip[0] / tot[0] * 100:.0f} paise of every rupee spent" + (" and rises the most" if up == "Interest payments" else f"; {lcf(up)} {'get' if up.endswith('s') else 'gets'} the largest increase"),
                       SRC.replace("documents", "documents; Expenditure Profile, Statements 1 and 7"), "spending")
        K.chart(s, "barh", order, [(self.BE, [parts[n][0] / tot[0] * 100 for n in order], K.NAVY), (self.RE, [parts[n][1] / tot[1] * 100 for n in order], K.LIGHT)], K.M, K.TOP, 6.4, 3.05, "Where the money goes", title="Share of total expenditure, %", size=10)
        K.heading(s, 7.1, K.TOP, 5.7, "Change in rupees, and the subsidy bill")
        rows = [[n, f"{parts[n][0] / 1e5:,.2f}", f"{(parts[n][0] - parts[n][1]) / 1e5:+,.2f}", _p(_g(*parts[n]))] for n in order[:5]]
        sub = self.detail.get("subsidies") or {}
        subs = [(n, sub["majors"][n]) for n in ("Food", "Fertiliser") if n in (sub.get("majors") or {})] + ([("All subsidies", sub["total"])] if sub.get("total") else [])
        strong = [len(rows) + i for i, (n, _) in enumerate(subs) if n == "All subsidies"]
        rows += [[n if n == "All subsidies" else n + " subsidy", f"{(x.get('be_next') or 0) / 1e5:,.2f}", f"{((x.get('be_next') or 0) - (x.get('re') or 0)) / 1e5:+,.2f}", _p(_g(x.get("be_next"), x.get("re")))] for n, x in subs]
        K.table(s, 7.1, K.TOP + 0.28, [3.033, 0.9, 0.9, 0.9], ["Rs lakh crore", self.BE, "Change", "Growth"], rows, "Spending change", size=11, strong=strong, height=2.8)
        out = [("trending-up", "Largest increase", f"{up}: up by {_lc(parts[up][0] - parts[up][1])} to {_lc(parts[up][0])}, or {(parts[up][0] - parts[up][1]) / max(tot[0] - tot[1], 1) * 100:.0f}% of all extra spending.")]
        if parts[dn][0] < parts[dn][1]:
            out.append(("trending-down", "Largest cut", f"{dn}: down by {_lc(parts[dn][1] - parts[dn][0])} to {_lc(parts[dn][0])}."))
        x = sub.get("total") or {}
        if x.get("be_next") and x.get("re"):
            g = x["be_next"] / x["re"] - 1
            over = x["re"] / x["be"] - 1 if x.get("be") else None
            out.append(("wheat", "Subsidies", f"The bill {_verb(g)} {abs(g) * 100:.1f}% to {x['be_next'] / tot[0] * 100:.1f}% of spending." + (f" Last year it overran its budget by {over * 100:.0f}%, so the lower figure needs softer food and fertiliser costs." if over and over > 0.03 and g < 0 else "")))
        css = d["centrally_sponsored_schemes"]
        if css.get("be") and css.get("re"):
            u = css["re"] / css["be"]
            out.append(("gauge", "Delivery on schemes", f"Centrally sponsored schemes used {u * 100:.0f}% of their {self.P} budget. " + (f"This year's {(css.get('be_next') or 0) / css['re'] * 100 - 100:.0f}% rise therefore largely restores the earlier allocation." if u < 0.9 and (css.get("be_next") or 0) > css["re"] else "Utilisation has been broadly in line with the Budget.")))
        K.cards(s, K.M, K.TOP + 3.18, K.CW, 1.32, out, 4)
        fixed = (ip[0] + col("establishment", "be_next") + (x.get("be_next") or 0)) / tot[0] * 100
        K.strip(s, f"Interest, establishment costs and subsidies pre-commit about {fixed:.0f}% of the Budget. That is why the room for new policy is small and why scheme delivery matters more than headline allocations.")

    def major_rows(self):
        return MI.view(self.detail, self.gdp)

    def major_points(self, rows):
        m = self.detail["major_items"]
        return [(i, h, t.replace("**", "")) for i, h, t in MI.points(rows, m["total"], self.gdp, self.P, self.ng, m.get("notes") or [])]

    def major_items(self):
        """The full Expenditure of Major Items table, in two halves."""
        rows = self.major_rows()
        if not rows:
            return
        m = self.detail["major_items"]["total"]
        big = sorted((r for r in rows if r["key"] not in ("others", "reserve")), key=lambda r: -r["be_next"])[:3]
        s = self.slide("Expenditure of major items", f"{big[0]['name']}, {lcf(big[1]['name'])} and {lcf(big[2]['name'])} take {sum(r['be_next'] for r in big) / m['be_next'] * 100:.0f}% of all spending",
                       f"Source: Union Budget, Budget at a Glance, Expenditure of Major Items. Growth and change in share of GDP, in basis points (bps), are {self.BE} over {self.RE}.", "spending")
        num = lambda v: "n/a" if v is None else inr(v) if v >= 0 else f"({inr(-v)})"
        line = lambda n, r, gr, sh, pp: [n, num(r["be_next"]), num(r["re"]), num(r["be"]), _p(gr), "n/a" if sh is None else f"{sh:.2f}%", "n/a" if pp is None else signed(pp * 100, 0)]
        body = [line(r["name"], r, r["growth"], r["share"], r["pp"]) for r in rows]
        sh = [m[c] / self.gdp[c] * 100 if self.gdp.get(c) else None for c in ("be_next", "re")]
        body.append(line("Grand Total", m, _g(m["be_next"], m["re"]), sh[0], sh[0] - sh[1] if None not in sh else None))
        for r in body:  # short names: every line of the table has to fit
            r[0] = r[0].replace(" and industry", ", industry").replace("Scientific departments", "Scientific depts").replace("Net transfers to or from reserve funds", "Reserve funds, net")
        half, cut = (K.CW - 0.2) / 2, -(-len(body) // 2)
        wd = [half - 4.64, 0.86, 0.86, 0.86, 0.7, 0.7, 0.66]
        for x, part, name in ((K.M, body[:cut], "Major items, first half"), (K.M + half + 0.2, body[cut:], "Major items, second half")):
            K.table(s, x, K.TOP, wd, ["Rs crore", self.BE, self.RE, self.PBE, "Growth", "% GDP", "bps"], part, name, size=10.5, strong=[i for i, r in enumerate(part) if r[0] == "Grand Total"], height=4.5)
        pts = [p for p in self.major_points(rows) if p[0] in ("layers", "triangle-alert")]
        if cut <= 12:
            K.cards(s, K.M, K.TOP + 3.62, K.CW, 0.92, pts, 2)
        named = [r for r in rows if r["key"] not in ("others", "reserve")]
        n = sum((r["growth"] or 0) > 0 for r in named)
        sub = [sum(r[c] for r in rows if r["key"] in MI.SUBSIDY) for c in ("be_next", "re")]
        K.strip(s, f"{n} of {len(named)} named items rise in rupees." + (f" Food, fertiliser and petroleum subsidies together {_verb(sub[0] - sub[1], 'rise', 'fall')} {abs(sub[0] / sub[1] - 1) * 100:.1f}% to {_lc(sub[0])}" + (f", or {sub[0] / self.gdp['be_next'] * 100:.2f}% of GDP." if self.gdp.get("be_next") else ".") if sub[1] else ""))

    def major_gdp(self):
        rows = [r for r in self.major_rows() if r["share"] is not None and r["key"] != "reserve"]
        up, down = MI.movers(rows, 6)
        if len(rows) < 10 or not up or not down:
            return
        s = self.slide("Major items, % of GDP", MI.headline(rows), "Source: Union Budget, Budget at a Glance, Expenditure of Major Items; staff calculations on nominal GDP.")
        top = sorted(rows, key=lambda r: -r["share"])[:8]
        K.chart(s, "barh", [r["name"] for r in top], [(self.BE, [r["share"] for r in top], K.NAVY), (self.RE, [r["share_re"] for r in top], K.LIGHT)], K.M, K.TOP, 6.3, 3.0, "Share of GDP", "0.00", title="Eight largest items, % of GDP", size=10)
        mv = up + down[::-1]
        K.chart(s, "barh", [r["name"] for r in mv], [("Change", [round(r["pp"], 3) for r in mv], K.NAVY)], 7.0, K.TOP, K.W - K.M - 7.0, 3.0, "Change in share of GDP", '+0.00;-0.00;0.00',
                points=[K.BLUE if r["pp"] > 0 else K.ORANGE for r in mv], title=f"Change in share of GDP, {self.BE} over {self.RE}, points", size=10)
        pts = self.major_points(rows)
        K.cards(s, K.M, K.TOP + 3.1, K.CW, 1.4, [p for p in pts if p[0] not in ("layers", "triangle-alert")], 3)
        named = [r for r in rows if r["key"] != "others"]
        gain = sum(r["pp"] >= 0.005 for r in named)
        K.strip(s, f"Only {gain} of {len(named)} named items gain a share of the economy, although {sum((r['growth'] or 0) > 0 for r in named)} rise in rupees. Share of GDP gives a clearer comparison than the rupee increase.")

    def capex(self):
        r = S.ratio(self.by_year, "capital_expenditure", "gdp")
        if self.y not in r or len(r) < 3 or self.val("capital_expenditure") is None:
            return
        ys, cur = sorted(r)[-10:], r[self.y][0] * 100
        lo = min(ys, key=lambda y: r[y][0])
        s = self.slide("Public investment", f"Capital expenditure is {cur:.1f}% of GDP" + (f", {'twice' if 1.95 <= cur / (r[lo][0] * 100) < 2.05 else f'about {cur / (r[lo][0] * 100):.1f} times'} its share in {fy(lo)}" if lo < self.y - 1 and cur / (r[lo][0] * 100) > 1.3 else ""), SRC.replace("documents", "documents; Expenditure Profile"), "spending")
        K.chart(s, "bar", [fy(y) + KIND.get(r[y][1], "") for y in ys], [("Capital expenditure", [r[y][0] * 100 for y in ys], K.NAVY)], K.M, K.TOP, 6.3, 2.95, "Capital expenditure", "0.0",
                points=[K.LIGHT if y < self.y else K.NAVY for y in ys], title="Capital expenditure, % of GDP", size=10)
        pick, ms = [("Road Transport", "Roads and highways"), ("Ministry of Railways", "Railways"), ("Capital Outlay on Defence", "Defence equipment"), ("Housing and Urban", "Housing and urban"), ("Drinking Water", "Drinking water"),
                    ("Department of Telecom", "Telecom"), ("Atomic Energy", "Atomic energy")], self.detail.get("ministries") or []
        rows = []
        for k, n in pick:
            m = next((m for m in ms if k in m["name"] and m.get("be_next") and m.get("re")), None)
            if m:
                rows.append((n, m["be_next"], m["re"]))
        loan = (self.detail.get("transfers") or {}).get("special_assistance_loan") or {}
        if loan.get("be_next") and loan.get("re"):
            rows.append(("Interest-free loans to States", loan["be_next"], loan["re"]))
        rows.sort(key=lambda t: -t[1])
        if rows:
            K.heading(s, 7.0, K.TOP, 5.8, "Total budgets of the main investment heads, Rs crore")
            K.table(s, 7.0, K.TOP + 0.28, [2.733, 1.05, 1.05, 1.0], ["Head", self.BE, self.RE, "Growth"], [[n, inr(a), inr(b), _p(a / b - 1)] for n, a, b in rows], "Investment heads", height=2.7)
        g, re_, be, out = self.growth("capital_expenditure"), self.val("capital_expenditure", "re"), self.val("capital_expenditure", "be"), []
        if g is not None:
            out.append(("hard-hat", "The plan", f"{_lc(self.val('capital_expenditure'))}, {abs(g) * 100:.1f}% {'more' if g >= 0 else 'less'} than {self.RE}." + (" Public investment is growing faster than the economy." if self.ng and g > self.ng else "")))
        if re_ and be:
            out.append(("gauge", "Last year's delivery", f"{self.P} is revised {'down' if re_ < be else 'up'} by Rs {inr(abs(be - re_))} crore, to {re_ / be * 100:.0f}% of budget. " + ("Measured against last year's budget, growth is " + f"{(self.val('capital_expenditure') / be - 1) * 100:.1f}%." if re_ < be else "Projects are absorbing the money.")))
        ec, gr = self.val("effective_capex"), self.val("grants_capital_assets")
        if ec and gr:
            g2 = self.growth("grants_capital_assets")
            out.append(("building-2", "Including grants", f"Effective capital expenditure is {_lc(ec)}, or {self.share('effective_capex') or 0:.1f}% of GDP." + (f" Grants to States for assets {_verb(g2)} {abs(g2) * 100:.0f}%, so results depend on how fast States spend." if g2 is not None else "")))
        a, z = self.ratio("capital_expenditure", "total_expenditure"), self.ratio("capital_expenditure", "total_expenditure", "re")
        if a and z:
            out.append(("chart-pie", "Share of spending", f"Capital expenditure is {a:.1f}% of total expenditure, against {z:.1f}% in {self.RE}. " + ("The capital share has risen." if a > z + 0.2 else "The mix is stable.")))
        K.cards(s, K.M, K.TOP + 3.08, K.CW, 1.42, out, 4)
        K.strip(s, ("Capital expenditure is now growing broadly in line with the economy. " if len(ys) > 3 and abs(cur - r[ys[-3]][0] * 100) < 0.2 else "Public investment is still rising as a share of GDP. ") + "Further growth in investment depends increasingly on the private sector and States.")

    def ministries(self):
        skip = re.compile(r"^(Interest Payments|Transfers to States|Repayment|Pensions|Defence Pensions)", re.I)
        clean = lambda n: re.sub(r"^(Ministry|Department) of (the )?(?!Revenue)", "", short(n, 60))
        every = [m for m in self.detail.get("ministries") or [] if m.get("be_next") and m.get("re") and not skip.match(m["name"])]
        ms = sorted(every, key=lambda m: -m["be_next"])[:10]
        if len(ms) < 6:
            return
        gs = [(clean(m["name"]), _g(m["be_next"], m["re"])) for m in ms]
        up = max(gs, key=lambda x: x[1])
        s = self.slide("Ministries", f"Among the ten largest budgets, {up[0]} grows fastest at {up[1] * 100:.0f}%", "Source: Union Budget documents; Expenditure Profile, Statement 3. Excludes interest, pensions and transfers to States.")
        K.chart(s, "barh", [n for n, _ in gs], [(self.BE, [m["be_next"] / 1e5 for m in ms], K.NAVY)], K.M, K.TOP, 6.0, 3.3, "Largest budgets", "0.00", title=f"Ten largest budgets, {self.BE}, Rs lakh crore", size=10, points=[K.ORANGE if n == up[0] else K.NAVY for n, _ in gs])
        K.table(s, 6.7, K.TOP, [2.733, 0.85, 0.85, 0.85, 0.85], ["Rs lakh crore", self.BE, self.RE, self.PBE, "Growth"], [[n, f"{m['be_next'] / 1e5:.2f}", f"{m['re'] / 1e5:.2f}", f"{(m.get('be') or 0) / 1e5:.2f}", _p(g, 0)] for m, (n, g) in zip(ms, gs)], "Ministry growth", size=10.5, height=3.35)
        big = [m for m in every if m["re"] >= 5000]
        diff, pc = lambda m: m["be_next"] - m["re"], lambda m: m["be_next"] / m["re"] - 1
        out = []
        if len(big) > 6:
            a, b, c = max(big, key=diff), max((m for m in big if m is not max(big, key=diff)), key=pc), min(big, key=diff)
            out = [("trending-up", "Largest rise in rupees", f"{clean(a['name'])}: up Rs {inr(diff(a))} crore to Rs {inr(a['be_next'])} crore."),
                   ("rocket", "Fastest growth", f"{clean(b['name'])}: {_p(pc(b), 0)} over {self.RE}, to Rs {inr(b['be_next'])} crore." + (f" {self.P} spending was only {b['re'] / b['be'] * 100:.0f}% of budget, so part of this is catch-up." if b.get("be") and b["re"] < b["be"] * 0.8 else "")),
                   ("trending-down", "Largest cut", f"{clean(c['name'])}: down Rs {inr(-diff(c))} crore to Rs {inr(c['be_next'])} crore.") if diff(c) < 0 else None]
            slow = [m for m in big if m.get("be") and m["re"] < m["be"] * 0.75]
            if slow:
                slow.sort(key=lambda m: m["re"] / m["be"])
                out.append(("clock", f"Under-spenders in {self.P}", f"{join_and(clean(m['name']) for m in slow[:2])} used less than three-quarters of their budget. Their new allocations carry execution risk."))
        K.cards(s, K.M, K.TOP + 3.44, K.CW, 1.06, out, 4)
        te = self.val("total_expenditure")
        K.strip(s, f"The ten largest budgets take {sum(m['be_next'] for m in ms) / te * 100:.0f}% of total expenditure. Defence, transport, food and rural programmes set the direction; the rest changes the Budget only at the margin." if te else "The ten largest budgets set the direction of spending.")

    def schemes(self):
        pool = {}
        for m in clean_schemes(self.detail.get("css")) + clean_schemes(self.detail.get("cs_schemes")):
            if m.get("be_next") is not None and m.get("re") is not None and not LINES.search(m["name"]) and max(m["be_next"], m["re"]) >= 1000:
                pool[short(m["name"], 100)] = m
        d = sorted(pool.items(), key=lambda t: t[1]["be_next"] - t[1]["re"])
        ups, dns = [x for x in d[::-1][:7] if x[1]["be_next"] > x[1]["re"]], [x for x in d[:7] if x[1]["be_next"] < x[1]["re"]]
        old = [x for x in ups if x[1]["re"]]  # a line with no spending last year often replaces an older scheme
        if len(ups) < 3 or not old:
            return
        diff = lambda b: ("+" if b["be_next"] > b["re"] else "") + inr(b["be_next"] - b["re"])
        cut = lambda n: re.sub(r"\s*[(/].*", "", n)
        name, m = cut(old[0][0]), old[0][1]
        s = self.slide("Schemes", f"{name} gets the largest increase, Rs {inr(m['be_next'] - m['re'])} crore" if len(name) <= 45 else f"The largest increase in an existing scheme is Rs {inr(m['be_next'] - m['re'])} crore",
                       f"Source: Union Budget documents; Expenditure Profile, Statements 4A and 4B. Rs crore; change is {self.BE} less {self.RE}. New = no spending in {self.P}; it may replace an older scheme.")
        half = (K.CW - 0.3) / 2
        wd = [half - 2.7, 0.9, 0.9, 0.9]
        for x, head, rows in ((K.M, "Largest increases, Rs crore", ups), (K.M + half + 0.3, "Largest cuts, Rs crore", dns)):
            if rows:
                K.heading(s, x, K.TOP, half, head)
                K.table(s, x, K.TOP + 0.28, wd, ["Scheme", self.BE, self.RE, "Change"], [[a, inr(b["be_next"]), inr(b["re"]) if b["re"] else "New", diff(b)] for a, b in rows], head, size=11, height=2.8)
        out = []
        if m.get("be") and m["re"] < m["be"] * 0.8:
            out.append(("refresh-cw", "Recovery from a low base", f"{name} used {m['re'] / m['be'] * 100:.0f}% of its {self.P} budget. This year's figure is {'back near' if m['be_next'] < m['be'] * 1.1 else 'above'} the earlier plan of Rs {inr(m['be'])} crore."))
        fresh, total = self.first_time()
        if fresh:
            out.append(("rocket", "New or renamed lines", f"Schemes with no money in the last two years receive Rs {inr(total)} crore. {_cut(fresh[0]['name'], 60)} takes {fresh[0]['be_next'] / total * 100:.0f}% of it."))
        slow = [(n, x) for n, x in pool.items() if x.get("be") and x["be"] >= 5000 and x["re"] < x["be"] * 0.5]
        if slow:
            slow.sort(key=lambda t: t[1]["re"] / t[1]["be"])
            out.append(("clock", f"Weak spending in {self.P}", f"{join_and(_cut(n) for n, _ in slow[:2])} spent less than half of what was budgeted."))
        if dns:
            out.append(("trending-down", "Largest reductions", f"The {len(dns)} largest cuts release Rs {inr(sum(b['re'] - b['be_next'] for _, b in dns))} crore, led by {_cut(dns[0][0])}."))
        K.cards(s, K.M, K.TOP + 3.16, K.CW, 1.34, out, 4)
        K.strip(s, "Much of the change is a reset after weak spending or a move from an old scheme to a new one. Compare with last year's budget as well as the revised estimate before calling it a new priority.")

    def priorities(self):
        tg, rows = self.growth("total_expenditure"), []
        for theme, names in FUNDED_BY.items():
            ms = [m for m in self.detail.get("ministries") or [] if re.search(names, m["name"]) and m.get("be_next") and m.get("re")]
            if ms:
                be, re_, pb = (sum(m.get(c) or 0 for m in ms) for c in ("be_next", "re", "be"))
                rows.append({"theme": theme, "be": be, "re": re_, "pbe": pb, "growth": be / re_ - 1})
        rows.sort(key=lambda r: -r["growth"])
        if len(rows) < 4 or tg is None:
            return
        fast = [r for r in rows if r["growth"] > tg]
        s = self.slide("Priorities", f"Allocations rise fastest for {lcf(rows[0]['theme'])}; {lcf(rows[-1]['theme'])} {'take a cut' if rows[-1]['growth'] < -0.005 else 'see almost no change' if rows[-1]['growth'] < 0.01 else 'gain least'}",
                       "Source: Union Budget documents; Expenditure Profile, Statement 3; staff analysis. Allocation = main ministries for each theme.")
        K.chart(s, "barh", [r["theme"] for r in rows] + ["Total expenditure"], [("Growth", [r["growth"] * 100 for r in rows] + [tg * 100], K.NAVY)], K.M, K.TOP, 5.6, 3.05, "Growth by theme", '0"%"',
                points=[K.NAVY if r in fast else K.ORANGE for r in rows] + [K.STEEL], title=f"Change in allocation, {self.BE} over {self.RE}", size=10)
        K.table(s, 6.3, K.TOP, [2.333, 0.95, 0.9, 1.15, 1.2], ["Rs crore", self.BE, "Added", f"Over {self.PBE}", f"{self.P} RE/BE"],
                [[r["theme"], inr(r["be"]), inr(r["be"] - r["re"]), _p(_g(r["be"], r["pbe"]), 0), f"{r['re'] / r['pbe'] * 100:.0f}%" if r["pbe"] else "n/a"] for r in rows], "Allocation by theme", size=11, height=3.1)
        real = max((r for r in rows if r["pbe"]), key=lambda r: r["be"] / r["pbe"], default=None)
        add = max(rows, key=lambda r: r["be"] - r["re"])
        catch = [r for r in rows if r["pbe"] and r["re"] < r["pbe"] * 0.75]
        low = rows[-1]
        out = [("rocket", "Real expansion", f"Measured against last year's budget, {lcf(real['theme'])} {'gains' if real['be'] > real['pbe'] else 'does'} best, at {_p(real['be'] / real['pbe'] - 1, 0)}.") if real else None,
               ("coins", "Most new money", f"{add['theme']} adds Rs {inr(add['be'] - add['re'])} crore, the largest rupee increase of any theme."),
               ("refresh-cw", "Catch-up after low spending", f"{' as well as '.join([catch[0]['theme']] + [lcf(r['theme']) for r in catch[1:2]])} spent under three-quarters of the {self.P} budget, so the high growth rate partly reflects a low base.") if catch else None,
               ("wheat" if low["theme"].startswith("Farms") else "trending-down", "Losing ground", f"The allocation for {lcf(low['theme'])} {_verb(low['growth'], 'grows', 'shrinks')} {abs(low['growth']) * 100:.1f}%, against {tg * 100:.1f}% for total spending" + (", so it probably falls after inflation." if low["growth"] < 0.03 else "."))]
        K.cards(s, K.M, K.TOP + 3.18, K.CW, 1.32, out, 4)
        K.strip(s, f"{len(fast)} of {len(rows)} themes grow faster than total spending. The tilt is towards {' as well as '.join(lcf(r['theme']) for r in fast[:2])}." + (" The emphasis is on jobs, industry and cities." if re.search("Small firms|Manufacturing|Cities", " ".join(r["theme"] for r in fast[:3])) else "") if fast else "No theme grows faster than total spending; interest takes the room.")

    ICON_FOR = [(r"electronic|semiconductor|data cent|digital|\bAI\b", "cpu"), (r"pharma|health|medic", "heart-pulse"), (r"carbon|green|climate|solar|bio-?gas", "leaf"), (r"container|\bport|maritime|\bship|shipping", "ship"), (r"SME|enterprise|entrepreneur|fund of funds|self-reliant", "store"),
                (r"city|cities|urban|municipal", "building-2"), (r"\brail|corridor", "train-front"), (r"farm|agri|crop|rural|coconut|fish", "wheat"), (r"skill|education|school", "graduation-cap"), (r"textile|manufactur|industr", "factory"), (r"nuclear|\bpower|energy", "zap"),
                (r"STT|futures|buyback|securities", "chart-line"), (r"overseas|foreign|non-resident|global", "globe"), (r"TCS|TDS", "percent"), (r"customs|import|duty|tariff", "package"), (r"penalt|appeal|return|dispute|assess", "gavel"), (r"defence|aircraft", "shield")]

    def pic(self, text, default="flag"):
        return next((i for rx, i in self.ICON_FOR if re.search(rx, text, re.I)), default)

    def outlays(self):
        asks = SI.funded(self.speech, self.detail)[:8] if self.speech else []
        if len(asks) < 3:
            return
        hit = [a for a in asks if a["be"] is not None]
        tot, prov = sum(a["crore"] for a in hit), sum(a["be"] for a in hit)
        s = self.slide("New commitments", f"{self.C} funds {prov / tot * 100:.0f}% of the new outlays that can be traced to a scheme" if tot else f"New money: {asks[0]['name']} leads the named outlays",
                       "Source: Union Budget Speech; Expenditure Profile, Statements 4A and 4B. Bar = share of the announced outlay provided this year.", notes="schemes")
        gap, n = 0.14, 1 if len(asks) <= 4 else 2
        cols = -(-len(asks) // n)
        h = (4.5 - gap * (n - 1)) / n
        for i, a in enumerate(asks):
            row = asks[:cols] if i < cols else asks[cols:]
            w = (K.CW - gap * (len(row) - 1)) / len(row)
            k = i % cols
            got = "" if a["be"] is None else f"Provided in {self.BE}: Rs {inr(a['be'])} crore. "
            text = got + re.sub(r" under this name; watch", "; watch", a["read"]) + ". " + a["text"]
            K.card(s, K.M + k * (w + gap), K.TOP + (i >= cols) * (h + gap), w, h, self.pic(a["name"] + " " + a["text"]), a["name"], text, f"Rs {inr(a['crore'])} crore" + (f" / {a['years']} yrs" if a["years"] else ""), share=(a["be"] or 0) / a["crore"])
        K.strip(s, (self.funding() + " " if hit else "") + ("First-year funding is limited, so the demand effect this year is small and delivery depends on later Budgets." if tot and prov / tot < 0.25 else "First-year funding supports an early start." if tot else "The Speech leans on policy change more than on new spending."))

    def delivery(self):
        if not self.speech:
            return
        kept = SI.follow_through(self.speeches.get(self.y - 1) or "", self.detail)
        fresh, total = self.first_time(7)
        far, d = SI.long_dated(self.speech, self.y), SI.delivery(self.speech)
        if len(kept) + len(fresh) < 3:
            return
        ran = [k for k in kept if k["used"] is not None]
        used = sum(k["re"] for k in ran) / sum(k["be"] for k in ran) if ran else None
        s = self.slide("Delivery", (f"Trackable {self.P} schemes used {used * 100:.0f}% of first-year money" + (", which suggests caution on new launches" if used < 0.6 else "")) if used is not None else f"New scheme lines receive Rs {inr(total)} crore this year",
                       "Source: Union Budget Speeches; Expenditure Profile, Statements 4A and 4B; staff analysis. Rs crore. Only schemes with their own line are shown.")
        half = (K.CW - 0.3) / 2
        if kept:
            K.heading(s, K.M, K.TOP, half, f"Status of the {self.P} announcements")
            K.table(s, K.M, K.TOP + 0.28, [1.75, 0.8, 0.75, 0.75, 0.75, half - 4.8], [f"{self.P} Speech", "Outlay", self.PBE, self.RE, self.BE, "Assessment"], [[k["name"], inr(k["crore"]), inr(k["be"]), inr(k["re"]), inr(k["be_next"]), k["read"]] for k in kept], "Follow through", size=11, left=(0, 5), height=2.6)
        if fresh:
            x = K.M + half + 0.3 if kept else K.M
            K.heading(s, x, K.TOP, half, f"Money for the first time in {self.C}")
            K.table(s, x, K.TOP + 0.28, [half - 1.9, 0.95, 0.95], ["Scheme (new or renamed)", self.BE, "Share"], [[short(f["name"], 100), inr(f["be_next"]), f"{f['be_next'] / total * 100:.0f}%"] for f in fresh], "First-time schemes", size=11, height=2.6)
        long_ = next((re.sub(r"^.*?\bthe Budget proposes to (\w)", lambda m: m[1].upper(), x["text"]) for x in far), None)
        long_ = long_ if long_ and len(long_) < 170 else None
        out = [("clock", "Certainty for investors", f"{len(far)} tax or duty measures have a stated life of five years or more, the longest until {far[0]['till'] or self.y + far[0]['years']}. Long-dated rules improve policy certainty.") if far else None,
               (self.pic(long_), "Longest commitment", long_) if long_ else None,
               ("users", "Implementation dependencies", f"About {d['shared'] / d['plans'] * 100:.0f}% of {d['plans']} spending and policy proposals name States, bidders or private partners. Outcomes depend on their participation.") if d["plans"] >= 10 else None,
               ("rocket", "New scheme money", f"Rs {inr(total)} crore goes to lines with no money in the last two years. {_cut(fresh[0]['name'], 60)} alone takes {fresh[0]['be_next'] / total * 100:.0f}%.") if fresh and not (long_ and d["panels"]) else None,
               ("gavel", "Pending decisions", f"{join_and(d['panels'][:2])} will report later, so details of those reforms are still awaited.") if d["panels"] else None]
        K.cards(s, K.M, K.TOP + 3.0, K.CW, 1.5, out, 4)
        K.strip(s, "Announcements move sentiment on the day. Earnings follow the money, and first-year money for new schemes has tended to be spent late." if used is not None and used < 0.6 else "Follow the scheme lines through the year: the revised estimates show which announcements turn into spending.")

    def states(self):
        st = self.detail.get("states") or {}
        be, re_ = st.get("be") or {}, st.get("re") or {}
        if not be.get("states") or not be.get("total"):
            return
        old = {x["state"]: x for x in re_.get("states") or []}
        top = sorted(be["states"], key=lambda x: -x["gross"])[:10]
        tot, was = be["total"]["gross"], (re_.get("total") or {}).get("gross")
        g = _g(tot, was)
        s = self.slide("States", f"States receive {_lc(tot)} as their share of central taxes" + (f", {abs(g) * 100:.1f}% {'more' if g >= 0 else 'less'} than last year" if g is not None else ""),
                       "Source: Union Budget documents; Receipt Budget, Annexes 4 and 4A; Expenditure Profile. Devolution before prior-year adjustments.")
        K.chart(s, "barh", [x["state"] for x in top], [(self.BE, [x["gross"] / 1e5 for x in top], K.NAVY)], K.M, K.TOP, 5.8, 3.1, "Devolution", "0.00", title=f"Ten largest recipients, {self.BE}, Rs lakh crore", size=10)
        t = self.detail.get("transfers") or {}
        rows = [[n, inr(t[k]["be_next"]), inr(t[k].get("re")), _p(_g(t[k]["be_next"], t[k].get("re")), 0)] for n, k in (("Centrally sponsored schemes", "css"), ("Interest-free capital loans", "special_assistance_loan"), ("Finance Commission grants", "finance_commission"),
                                                                                                                       ("\u2003of which rural local bodies", "rural_local_bodies"), ("\u2003of which urban local bodies", "urban_local_bodies"), ("Loans for external projects", "eap_loans"), ("Union Territories", "uts")) if (t.get(k) or {}).get("be_next")]
        if (t.get("total") or {}).get("be_next"):
            rows.append(["All transfers beyond tax share", inr(t["total"]["be_next"]), inr(t["total"].get("re")), _p(_g(t["total"]["be_next"], t["total"].get("re")), 0)])
            K.heading(s, 6.5, K.TOP, 6.3, "Grants and loans on top of the tax share, Rs crore")
            K.table(s, 6.5, K.TOP + 0.28, [3.133, 1.1, 1.1, 1.0], ["Transfer", self.BE, self.RE, "Growth"], rows, "Transfers", strong=(len(rows) - 1,), height=2.85)
        shift = [(x["state"], x["share"] - old[x["state"]]["share"]) for x in be["states"] if x["state"] in old]
        out = [("map-pin", "Concentration", f"{join_and(x['state'] for x in top[:3])} take {sum(x['share'] for x in top[:3]):.0f}% of the pool; the top ten take {sum(x['share'] for x in top):.0f}%.")]
        if shift and max(abs(v) for _, v in shift) > 0.01:
            a, z = max(shift, key=lambda t: t[1]), min(shift, key=lambda t: t[1])
            out.append(("scale", "New sharing formula", f"{a[0]} gains most in share, by {a[1]:.2f} points {bps(a[1], False)}, and {z[0]} loses most, by {-z[1]:.2f} {bps(z[1], False)}. State finances and bond spreads will adjust to this."))
        ln = t.get("special_assistance_loan") or {}
        if ln.get("be_next") and ln.get("re"):
            out.append(("hard-hat", "Loans for investment", f"Interest-free loans {_verb(ln['be_next'] - ln['re'], 'rise', 'fall')} to Rs {inr(ln['be_next'])} crore. " + ("The higher allocation supports State capital spending." if ln["be_next"] > ln["re"] else "")))
        cs = t.get("css") or {}
        if cs.get("be") and cs.get("re") and cs["re"] < cs["be"] * 0.9:
            out.append(("gauge", "Slow scheme transfers", f"States drew {cs['re'] / cs['be'] * 100:.0f}% of scheme money budgeted in {self.P}. Matching funds and paperwork remain the bottleneck."))
        K.cards(s, K.M, K.TOP + 3.23, K.CW, 1.27, out, 4)
        x = (t.get("total") or {}).get("be_next")
        K.strip(s, (f"Tax share, grants and loans together come to {_lc(tot + x)}. " if x else "") + "States now do much of the country's public investment, so their borrowing calendar matters to the bond market alongside the Centre's.")

    def borrowing(self):
        b = self.borrow()
        if not b or not b["gross"][0] or not b["gross"][1]:
            return
        g, n = b["gross"], b["net"]
        gg = g[0] / g[1] - 1
        s = self.slide("Borrowing", f"Gross borrowing {_verb(gg)} {abs(gg) * 100:.0f}% to {_lc(g[0])}" + (f", and net borrowing {_verb(n[0] / n[1] - 1)} {abs(n[0] / n[1] - 1) * 100:.0f}%" if n[0] and n[1] else ""),
                       "Source: Union Budget documents; Receipt Budget, Annexes 1 and 14. Gross borrowing and repayments exclude switches. Weekly supply is gross borrowing spread over 52 weeks.", notes="borrowing")
        k = 7
        cats = [fy(y) + KIND.get(kd, "") for y, kd in zip(b["years"], b["kinds"])][-k:]
        lakh = lambda key: [v / 1e5 for v in b["rows"][key][-k:]]
        K.chart(s, "bar", cats, [("Gross", lakh("gross_market_borrowings"), K.NAVY)] + ([("Net", lakh("net_market_borrowings"), K.LIGHT)] if n[0] else []), K.M, K.TOP, 6.0, 2.95, "Market borrowing", title="Market borrowing, Rs lakh crore", size=10)
        num = lambda xs, f_=lambda v: f"{v / 1e5:,.2f}": ["n/a" if v is None else f_(v) for v in xs]
        rows = [["Gross borrowing", *num(g)]] + ([["Repayments", *num(b["repay"])]] if b["repay"][0] else []) + ([["Net borrowing", *num(n)]] if n[0] else [])
        rows.append(["Supply a week, Rs crore", *num([None if v is None else v / 52 for v in g], lambda v: inr(round(v, -2)))])
        red = (self.detail.get("redemptions") or {}).get("rows") or []
        K.heading(s, 6.7, K.TOP, 6.1, "Borrowing programme")
        t = K.table(s, 6.7, K.TOP + 0.28, [2.333, 0.92, 0.92, 0.92, 1.04], ["Rs lakh crore", self.BE, self.RE, self.PBE, self.ACT], rows, "Borrowing table", strong=(0, len(rows) - 1), height=2.7)
        base, lab = (g[2], self.PBE) if g[2] else (g[1], self.RE)
        d = g[0] / base - 1
        out = [("calendar", "Weekly supply", f"About Rs {inr(round(g[0] / 52, -2))} crore a week, {abs(d) * 100:.0f}% {'above' if d >= 0 else 'below'} the pace in {lab}" + (f" and {abs(g[0] / g[1] - 1) * 100:.0f}% {'above' if g[0] >= g[1] else 'below'} the figure in {self.RE}." if g[2] and g[1] else "."))]
        if b["repay"][0] and b["repay"][1]:
            a, z = b["repay"][0] / g[0] * 100, b["repay"][1] / g[1] * 100
            out.append(("refresh-cw", "Rollover load", f"Repayments are {a:.0f}% of gross borrowing, {'up from' if a > z + 0.5 else 'down from' if a < z - 0.5 else 'the same as'} {z:.0f}%. That money returns to holders, so part of gross supply funds itself."))
        if red:
            mon = schedule_by_month(red)
            tot, hi = sum(v for _, v in mon), max(mon, key=lambda m: m[1])
            h1 = sum(v for m, v in mon if m[:3] in ("Apr", "May", "Jun", "Jul", "Aug", "Sep"))
            out.append(("clock", "When bonds mature", f"{h1 / tot * 100:.0f}% of scheduled redemptions fall in April to September. The heaviest month is {hi[0]}, at {_lc(hi[1])}, which should help demand at auctions then."))
        gd = self.gdp
        if n[0] and gd.get("be_next") and n[1] and gd.get("re"):
            a, z = n[0] / gd["be_next"] * 100, n[1] / gd["re"] * 100
            out.append(("scale", "Against the economy", f"Net borrowing is {a:.1f}% of GDP, against {z:.1f}% in {self.RE}. " + ("Supply grows faster than the pool of savings that buys it." if a > z + 0.05 else "Supply grows no faster than the economy.")))
        K.cards(s, K.M, K.TOP + 3.08, K.CW, 1.42, out, 4)
        K.strip(s, ("Heavier supply argues for a steeper yield curve unless the RBI buys bonds or foreign index money steps in. " if n[0] and n[1] and n[0] > n[1] * 1.05 else "Supply is contained, which leaves yields to follow inflation and the RBI. ") + "The share of 10-year and longer paper in the half-yearly calendar is the next signal.")

    def bond_market(self):
        items, label, _ = AN.scorecard(self.y, self.parsed, self.detail, self.rev, None, AN.expectations(self.market))
        if len(items) < 3:
            return
        neg, pos = [lcf(a) for a, _, c, _ in items if c == "negative"], [lcf(a) for a, _, c, _ in items if c == "positive"]
        if label != "Unscored":
            head = {"Supportive": "Against consensus, the Budget is mildly positive for government bonds", "Cautious": "Against consensus, the Budget is mildly negative for government bonds",
                    "Neutral": "The Budget lands close to what the bond market expected"}[label]
        else:
            head = "Heavier supply is the main concern for government bonds" if len(neg) > len(pos) else "The borrowing plan is supportive for government bonds" if len(pos) > len(neg) else "The borrowing plan is balanced for government bonds"
        s = self.slide("Bond market", head, SRC + " Positive = supportive for government bonds. " + ("" if label != "Unscored" else "Signals compare with last year, not with market expectations."), notes="market_view")
        items = sorted(items, key=lambda t: {"negative": 0, "positive": 1}.get(t[2], 2))
        fin = AN.financing(self.detail)
        tw = 7.2 if fin else K.CW
        t = K.table(s, K.M, K.TOP, [1.75, tw - 2.75, 1.0], ["Factor", "What the Budget shows", "Signal"], [[a, x, c.capitalize()] for a, x, c, _ in items], "Bond-market factors", size=11, left=(0, 1), signal=2, height=4.5)
        if fin:
            k = 6
            cats = [fy(y) + KIND.get(kd, "") for y, kd in zip(fin["years"], fin["kinds"] or [""] * 20)][-k:]
            names = {"Net G-sec (dated)": ("G-secs", K.NAVY), "Small savings (net)": ("Small savings", K.STEEL), "T-bills / short-term": ("T-bills", K.PEACH), "Other (cash balance, external, etc.)": ("Other", K.LIGHT)}
            K.chart(s, "stack", cats, [(names[n][0], [round(v, 1) for v in vs[-k:]], names[n][1]) for n, vs in fin["pct"].items() if any(abs(v) > 0.05 for v in vs)], 7.95, K.TOP, K.W - K.M - 7.95, 2.9, "Financing mix", "0", labels=False, title="How the deficit is financed, % of deficit", size=10)
            nm, ss, tb = (fin["pct"][n] for n in list(names)[:3])
            move = LM.bonds(self.live)
            out = [("chart-pie", "Funding mix", f"G-secs fund {nm[-1]:.0f}% of the deficit ({nm[-2]:.0f}% in {self.P})" + "".join(f", {n_} {v_[-1]:.0f}%" for n_, v_ in (("small savings", ss), ("T-bills", tb)) if abs(v_[-1]) > 0.5) + "." + (" T-bills return as a source, which adds to short-term supply." if tb[-1] > tb[-2] + 2 else ""))]
            if move:
                out.append(("activity", "Bond market response", f"The 10-year benchmark price {_verb(move[1], 'rose', 'fell')} {abs(move[1]):.2f}% on {move[0]:%-d %b}, its first session after the Budget. " + ("This is consistent with supply concerns." if move[1] < 0 and len(neg) > len(pos) else "")))
            y = K.TOP + 3.04
            K.cards(s, 7.95, y, K.W - K.M - 7.95, 1.46, out, 2)
        K.strip(s, (f"{len(neg)} of {len(items)} signals {'is' if len(neg) == 1 else 'are'} negative and {len(pos)} positive. ") + ("The pressure comes from the financing mix rather than the deficit path. The market is likely to look for support through RBI purchases." if len(neg) > len(pos) and self.growth("fiscal_deficit") is not None else "Lower supply pressure gives the RBI more room to focus on inflation and growth."))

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
            t = re.sub(r"^(?:First|Second|Third|Finally|Lastly|Further|In addition|Also),\s*", "", t)
            return t[:1].upper() + t[1:]
        return None

    def tax_changes(self):
        cols = [(n, [t for t in dict.fromkeys(self.action(i["para"], 200) for i in self.hl.get(k) or []) if t]) for k, n in (("direct_tax", "Direct taxes"), ("indirect_tax", "Customs, GST and excise"))]
        cols = [(n, sorted(x, key=lambda t: "%" not in t)[:6]) for n, x in cols if x]  # rate changes first
        every = [t for _, x in cols for t in x]
        up = lambda t: re.match(r"Raise|Increase the (?:tax|duty|rate)|Levy|Impose", t)
        if len(every) < 3:
            return
        ease = sum(bool(not up(t) and re.search(r"reduc|exempt|extend|allow|simplif|enhance|increase the limit|rationali|done away", t, re.I)) for t in every)
        s = self.slide("Tax proposals", "Tax proposals aim at simpler compliance and lower friction" if ease >= 3 else "Main tax proposals in the Speech", "Source: Union Budget Speech. Wording shortened; check against the Finance Bill.", notes="income_tax")
        gap = 0.3
        w = (K.CW - gap * (len(cols) - 1)) / len(cols)
        n = max(len(x) for _, x in cols)
        h = min((4.22 - 0.08 * (n - 1)) / n, 1.0)
        for i, (name, items) in enumerate(cols):
            x = K.M + i * (w + gap)
            K.heading(s, x, K.TOP, w, name)
            for j, t in enumerate(items):
                y = K.TOP + 0.28 + j * (h + 0.08)
                K.box(s, x, y, w, h, f"{name} {j + 1}", K.PALE)
                K.icon(s, self.pic(t, "receipt"), x + 0.12, y + (h - 0.4) / 2, 0.4, K.ORANGE if up(t) else K.NAVY)
                b = K.box(s, x + 0.66, y + 0.03, w - 0.8, h - 0.06, f"{name} {j + 1} text")
                b.text_frame.vertical_anchor = K.MSO_ANCHOR.MIDDLE
                tx, size = K.fit(t, w - 0.8, h - 0.06, (12.5, 12, 11, 10.5))
                K.write(b.text_frame.paragraphs[0], tx, size, K.INK)
        heads = {x["key"]: x for x in self.heads(AN.KEYS) if x["g_be"] is not None}
        for i, (name, items) in enumerate(cols):  # what the head itself is budgeted to do, where a short column leaves room
            free = K.TOP + 0.28 + len(items) * (h + 0.08)
            ks = ("income_tax", "corporation_tax") if name.startswith("Direct") else ("customs", "union_excise", "gst")
            say = [("receipt", x["label"], f"Budgeted to {_verb(x['g_be'], 'grow', 'fall')} {abs(x['g_be']) * 100:.1f}% to {_lc(x['vals'][3])}. " + (x.get("because") or x["why"])) for k, x in heads.items() if any(k.startswith(a) for a in ks)]
            if K.TOP + 4.5 - free > 1.2 and say:
                K.cards(s, K.M + i * (w + gap), free + 0.06, w, K.TOP + 4.5 - free - 0.06, say[:2], 2)
        raised = [t for t in every if up(t)]
        K.strip(s, f"{ease} of the {len(every)} proposals shown cut a rate, widen a relief or ease a procedure" + (f", while {len(raised)} raise{'s' if len(raised) == 1 else ''} a tax. " if raised else ". ") + "Fewer disputes and lower upfront deductions help cash flow for households and exporters, at little cost to revenue." if ease >= 3 else
                "Most changes adjust rules rather than rates, so the effect on revenue is small.")

    def market_impact(self):
        rows, seen = [], {}
        for r in sorted(self.mrows, key=lambda r: ({"Negative": 0, "Positive": 1}.get(r["signal"], 2), -r["score"])):
            t = self.action(r["para"], 190)
            if not t or ("TCS" in r["theme"] and not re.search(r"\bT[CD]S\b|collected at source|deduct", t)) or seen.get(r["theme"], 0) >= (1 if r["signal"] == "Watch" else 2) or r["para"] in seen or r["theme"].startswith("Government securities"):
                continue
            seen[r["theme"]], seen[r["para"]] = seen.get(r["theme"], 0) + 1, 1
            ix = LM.THEME.get(r["theme"])
            mv = LM.move(self.live, ix) if ix else None
            row = [t, r["signal"], r["why"], ", ".join(r["core"][:3])]
            rows.append(row + (["" if mv is None else f"{ix.replace('Nifty ', '')} {mv:+.1f}%"] if self.live.get("day") else []))
        if len(rows) < 2:
            return
        live = len(rows[0]) == 5
        P_, N_ = sum(r[1] == "Positive" for r in rows), sum(r[1] == "Negative" for r in rows)
        s = self.slide("Market impact", ("Most proposals with a clear direction help investors" + (", with one exception" if N_ == 1 else "")) if P_ > N_ else "Market proposals raise costs for investors on balance",
                       "Source: Union Budget Speech; staff analysis" + ("; NSE index closes. Budget-day moves reflect all news, not one proposal." if live else ".") + " Companies are indicative Nifty 200 names, not recommendations.", notes="market_view")
        w = [4.4, 0.9, 3.0, 2.4, 1.633] if live else [4.9, 0.95, 3.5, 2.983]
        t = K.table(s, K.M, K.TOP, w, ["Proposal", "Impact", "Why", "Companies affected"] + (["Index on Budget day"] if live else []), rows, "Market proposals", size=11, left=(0, 2, 3, 4), signal=1, height=3.35)
        y = K.TOP + t.height / 914400 + 0.14
        shown = len(t.table.rows) - 1
        out = [("trending-up", "Who gains", f"{join_and(dict.fromkeys(c for r in rows[:shown] if r[1] == 'Positive' for c in r[3].split(', ')[:1]))} are closest to the supportive proposals.") if P_ else None,
               ("trending-down", "Who loses", f"{join_and(dict.fromkeys(c for r in rows[:shown] if r[1] == 'Negative' for c in r[3].split(', ')[:3]))} face higher costs or lower volumes.") if N_ else None,
               ("eye", "Pending details", "Proposals marked Watch depend on final rules from the Finance Bill, SEBI or the RBI. They matter for the medium term, not for this year's earnings.") if any(r[1] == "Watch" for r in rows[:shown]) else None]
        if K.BOTTOM - 0.74 - y > 0.95:
            K.cards(s, K.M, y, K.CW, min(K.BOTTOM - 0.74 - y, 1.6), out, 3)
        K.strip(s, "Small changes in transaction costs matter most for exchanges and brokers, whose revenue moves with volumes. For everyone else the borrowing plan and growth outlook outweigh these proposals.")

    def reaction(self):
        day = self.live.get("day") or {}
        moves = [(n.replace("Nifty India ", "").replace("Nifty ", "") if n != "Nifty 50" else n, day[n][1], LM.since(self.live, n)) for n in LM.SHOW if n in day]
        if len(moves) < 4:
            rows = [[k.split(": ")[-1], f"{v:,}" if isinstance(v, (int, float)) else str(v)] for k, v in self.market.items() if not k.startswith("Expected") and v not in (None, "")]
            if rows:
                s = self.slide("Market reaction", "Where markets stood around the Budget", "Source: figures entered when the report was generated.", notes="market_view")
                K.table(s, K.M, K.TOP, [5, 2.5], ["Measure", "Level or change"], rows, "Market levels", size=13)
            return
        n50, wk = day["Nifty 50"][1] if "Nifty 50" in day else moves[0][1], LM.since(self.live, "Nifty 50")
        rest = sorted((m for m in moves if m[0] != "Nifty 50"), key=lambda m: m[1])
        lo, hi = rest[0], rest[-1]
        s = self.slide("Market reaction", f"The Nifty 50 {_verb(n50, 'rose', 'fell')} {abs(n50):.1f}% on Budget day" + (", then recovered within about a week" if wk is not None and n50 < 0 < wk else ", then gave it back" if wk is not None and n50 > 0 > wk else ""),
                       f"Source: NSE index closes for {self.live['date']:%-d %B %Y}" + (f" and {self.live['week_date']:%-d %B %Y}" if self.live.get("week_date") else "") + ("; ECB reference rate for the rupee" if self.live.get("inr") else "") + ". Moves also reflect global news.", notes="market_view")
        order = sorted(moves, key=lambda m: -m[1])
        two = all(m[2] is not None for m in order)
        tone = lambda j: [K.STEEL if m[0] == "Nifty 50" else K.ORANGE if m[j] < 0 else K.NAVY for m in order]
        w = 3.6 if two else 7.3
        for j, x, head in [(1, K.M, "Budget day, % change")] + ([(2, K.M + 3.7, "Pre-Budget close to a week later, %")] if two else []):
            K.chart(s, "barh", [m[0] for m in order], [("Change", [round(m[j], 2) for m in order], K.NAVY)], x, K.TOP, w, 4.5, head, "+0.0;-0.0", title=head, size=10, points=tone(j))
        told = lambda m: f"{m[0]} {_verb(m[1], 'rose', 'fell')} {abs(m[1]):.1f}%" + (f" and was {abs(m[2]):.1f}% {'above' if m[2] >= 0 else 'below'} its pre-Budget close a week later." if m[2] is not None else ".")
        out = [("trending-down", "Weakest on the day", told(lo)),
               ("trending-up", "Strongest on the day", told(hi))]
        bd, fx = LM.bonds(self.live), self.live.get("inr")
        if bd:
            out.append(("landmark", "Government bonds", f"The 10-year benchmark price {_verb(bd[1], 'rose', 'fell')} {abs(bd[1]):.2f}% on {bd[0]:%-d %b}, " + ("a calm response." if bd[1] > -0.1 else "in line with heavier supply.")))
        if fx:
            c = (fx[1] / fx[0] - 1) * 100
            out.append(("indian-rupee", "Rupee", f"Rs {fx[1]:.2f} a dollar, from {fx[0]:.2f} before the Budget: {'stronger' if c < 0 else 'weaker'} by {abs(c):.1f}%."))
        if two:
            back = [m for m in rest if m[1] < 0 < m[2]]
            out.append(("refresh-cw", "How much lasted", f"{len(back)} of {len(rest)} sector indices fell on the day and were above their pre-Budget level a week later."))
            w1 = max(rest, key=lambda m: m[2])
            out.append(("rocket", "Leader after a week", f"{w1[0]}, up {w1[2]:.1f}% on its pre-Budget close." if w1[2] > 0 else f"{w1[0]} held up best, at {w1[2]:+.1f}%."))
        K.cards(s, 7.95, K.TOP, K.W - K.M - 7.95, 4.5, out, 2)
        K.strip(s, "The reversal suggests the first-day move reflected positioning and the transaction tax change more than the earnings outlook." if wk is not None and wk * n50 < 0 and any(r["signal"] == "Negative" and "STT" in r["theme"] for r in self.mrows) else
                "One session is a noisy guide. Sector moves that last beyond a week are the ones that reflect the Budget.")

    def sector_view(self):
        rows = [x for x in self.sectors if x["signal"] in ("Positive", "Negative")]
        rows.sort(key=lambda x: (-abs(x["net"]), -x["mentions"]))
        neg = [x for x in rows if x["net"] < 0]
        rows = [x for x in rows if x["net"] > 0][:10 - min(len(neg), 3)] + neg[:3]
        if len(rows) < 3:
            return
        ups = [lcf(x["sector"]) for x in rows if x["net"] > 0][:2]
        head = f"{ups[0]} draws the most support" + (f", followed by {ups[1]}" if ups[1:] else "") if ups else "Few sectors gain from the proposals"
        live, used = bool(self.live.get("day")), set()
        s = self.slide("Sector impact analysis", head[:1].upper() + head[1:], "Source: Union Budget Speech; staff analysis" + ("; NSE index closes" if live else "") + ". Score = supportive less adverse Speech paragraphs. Companies are indicative, not recommendations.", notes="sector_impact")

        words = {k: v["kw"] for k, v in json.loads(CFG.read_text())["sectors"].items()}

        def proof(x):
            """The clearest proposal for a sector, not one already shown for another."""
            for t in x["top"]:
                a = self.action(t["para"], 210)
                if a and a not in used and any(k.lower() in a.lower() for k in words.get(x["sector"], [])):
                    used.add(a)
                    return a
            return None
        table = []
        proofs = [(x, proof(x)) for x in rows]
        if sum(bool(p) for _, p in proofs) >= 5:  # a row without a clear proposal says little
            proofs = [q for q in proofs if q[1]]
        for x, p in proofs:
            a, b = LM.move(self.live, x["index"]), LM.since(self.live, x["index"])
            table.append([x["sector"], x["signal"], f"{x['net']:+d}", p or "Several smaller measures in the Speech", ", ".join(x["core"][:3])] + ([f"{a:+.1f}%" if a is not None else "n/a", f"{b:+.1f}%" if b is not None else "n/a"] if live else []))
        w = [2.0, 0.85, 0.6, 4.55, 2.733, 0.8, 0.8] if live else [2.2, 0.95, 0.7, 5.0, 3.483]
        K.table(s, K.M, K.TOP, w, ["Sector", "Impact", "Score", "Main proposal", "Companies to follow"] + (["Day", "Week"] if live else []), table, "Sector read", size=10.5, left=(0, 3, 4), signal=1, height=4.52)
        K.strip(s, "Support is spread widely: many sectors receive a scheme or a duty change, but few allocations are large enough to affect earnings this year. The clearest link to earnings is where orders follow funded lines such as roads, railways and defence.")

    def watch(self):
        cards, b = [], self.borrow()
        gap_, names = self.shortfall()
        gd, fd, tx = self.gdp.get("be_next"), self.val("fiscal_deficit"), self.val("tax_revenue_net")
        if names:
            cards.append(("receipt", "Tax collections", f"The targets for {join_and(names[:3])} need collections to beat their recent record. Early signal: advance tax in June and September."))
        if b and b["gross"][0]:
            cards.append(("calendar", "Borrowing calendar", f"About Rs {inr(round(b['gross'][0] / 52, -2))} crore of new bonds a week. Early signal: the April to September calendar and its share of long bonds."))
        cx, cb = self.val("capital_expenditure", "re"), self.val("capital_expenditure", "be")
        if cx and cb:
            cards.append(("hard-hat", "Pace of capital spending", f"{self.P} reached {cx / cb * 100:.0f}% of budget on revised estimates. Early signal: monthly accounts and road and rail awards by September."))
        dv, dr = self.val("disinvestment"), self.val("disinvestment", "re")
        if dv and dr and dv > dr * 1.3:
            cards.append(("handshake", "Asset sales", f"The target of Rs {inr(dv)} crore is {dv / dr:.1f} times last year's figure. Early signal: offers for sale and stake sales launched by December."))
        sb = (self.detail.get("subsidies") or {}).get("total") or {}
        if sb.get("be_next") and sb.get("re") and sb["be_next"] < sb["re"]:
            cards.append(("wheat", "Subsidy overruns", f"The bill is budgeted Rs {inr(sb['re'] - sb['be_next'])} crore below last year's. Early signal: urea and gas prices, and the first supplementary demands."))
        if self.ng:
            cards.append(("activity", "Nominal growth", f"The Budget assumes {self.ng * 100:.1f}%. Early signal: quarterly GDP and the deflator, since low inflation cuts tax receipts too."))
        if len(cards) < 3:
            return
        cards = cards[:6]
        s = self.slide("Risks and triggers", f"{['Three', 'Four', 'Five', 'Six'][len(cards) - 3]} factors will determine delivery of the {self.C} estimates", SRC + " Scenarios assume no offsetting change in spending.", notes="what_to_watch")
        rows = []
        if tx and gd and fd:
            row = lambda n, f, g=gd: [n, inr(round(f - fd, -2)), f"{f / g * 100:.2f}%", bp(f / g * 100 - fd / gd * 100)]
            rows = [row("Net tax revenue 1% short", fd + tx * 0.01), row("Net tax revenue 3% short", fd + tx * 0.03)]
            if gap_:
                rows.append(row("Ambitious heads grow at their recent median", fd + gap_))
            if dv and dr:
                rows.append(row("Asset sales repeat last year's figure", fd + max(dv - dr, 0)))
            rows.append(row("Nominal GDP 1% lower, deficit in rupees unchanged", fd, gd * 0.99))
        K.cards(s, K.M, K.TOP, K.CW, 2.55 if rows else 4.5, cards, 3)
        if rows:
            y = K.TOP + 2.67
            K.heading(s, K.M, y, 8, f"Sensitivity of the {self.C} deficit")
            K.table(s, K.M, y + 0.28, [6.333, 2.2, 2.0, 1.8], ["Scenario", "Extra borrowing, Rs crore", "Deficit, % of GDP", "Change, bps"], rows, "Scenarios", size=11, height=1.58)
        K.strip(s, ("A tax shortfall alone would put the target at risk and require" if gap_ and gd and gap_ / gd > 0.005 else "No single factor puts the target at risk. Two or three together would require") + " a choice between slower capital spending and more borrowing, and past practice points to spending cuts first.")

    def history(self):
        keys = [("Fiscal deficit", "fiscal_deficit"), ("Revenue deficit", "revenue_deficit"), ("Primary deficit", "primary_deficit"), ("Revenue receipts", "revenue_receipts"), ("Net tax revenue", "tax_revenue_net"), ("Non-tax revenue", "non_tax_revenue"),
                ("Total expenditure", "total_expenditure"), ("Revenue expenditure", "revenue_expenditure"), ("Capital expenditure", "capital_expenditure"), ("Interest payments", "interest_payments")]
        ser = {n: S.ratio(self.by_year, k, "gdp") for n, k in keys}
        ys = sorted({y for x in ser.values() for y in x}, reverse=True)[:10]
        if len(ys) < 3:
            return
        ser.update({n: S.ratio(self.by_year, a, b) for n, a, b in (("Interest / revenue receipts, %", "interest_payments", "revenue_receipts"), ("Revenue deficit / fiscal deficit, %", "revenue_deficit", "fiscal_deficit"), ("Capital / total expenditure, %", "capital_expenditure", "total_expenditure"))})
        kind = {y: next((KIND.get(x[y][1], "") for x in ser.values() if y in x), "") for y in ys}
        s = self.slide("Appendix", f"{['Three', 'Four', 'Five', 'Six', 'Seven', 'Eight', 'Nine', 'Ten'][len(ys) - 3]} years of Budget ratios, latest first", SRC + " No suffix = actual; RE = revised estimate; BE = budget estimate; n/a = not in the stored data.")
        w = (K.CW - 2.933) / len(ys)
        rows = [[n] + [f"{x[y][0] * 100:.1f}" if y in x else "n/a" for y in ys] for n, x in ser.items() if x]
        K.table(s, K.M, K.TOP, [2.933] + [w] * len(ys), ["% of GDP unless stated"] + [fy(y) + kind[y] for y in ys], rows, "Budget ratios", size=12, focus=1, height=4.52)
        f, i, c = (ser[n] for n in ("Fiscal deficit", "Interest / revenue receipts, %", "Capital expenditure"))
        a = ys[0]
        z = min((y for y in ys if all(y in x for x in (f, i, c))), default=None)
        if z and z < a - 1 and all(a in x for x in (f, i, c)):
            d = lambda x: f"{x[z][0] * 100:.1f}% to {x[a][0] * 100:.1f}%"
            K.strip(s, f"Since {fy(z)} the deficit has moved from {d(f)} of GDP, capital expenditure from {d(c)}, and interest from {d(i)} of revenue receipts.", "Long view")

    def closing(self):
        s = K.add_slide(self.prs, "closing")
        ph = {p.placeholder_format.idx: p for p in s.placeholders}
        ph[0].text = "Sources and disclaimer"
        text = [f"Figures come from the Union Budget {self.C} documents published at indiabudget.gov.in: Budget at a Glance, Receipt Budget, Expenditure Profile and Budget Speech, where available.",
                "BE is the budget estimate, RE the revised estimate. One lakh crore is one trillion rupees. Growth rates compare this year's budget estimate with last year's revised estimate unless stated.",
                "This presentation is for information only and is not investment advice. Company names are indicative examples drawn from rule-based sector mapping, not recommendations."]
        if not self.speech:
            text.insert(1, "The Budget Speech was not loaded, so announcements, tax proposals and sector impact are not covered.")
        if self.live.get("day"):
            text.insert(1, "Market moves come from NSE's daily index file and the ECB reference rate. They reflect all news in the period, not only the Budget.")
        tf = ph[1].text_frame
        for i, t in enumerate(text):
            p = tf.paragraphs[0] if not i else tf.add_paragraph()
            p.space_after = Pt(12)
            K.write(p, t)


ORDER = ("cover", "summary", "arithmetic", "deficit", "financing", "debt", "receipts", "tax_growth", "spending", "major_items", "major_gdp", "capex", "ministries", "schemes", "priorities", "outlays", "delivery", "states",
         "borrowing", "bond_market", "tax_changes", "market_impact", "reaction", "sector_view", "watch", "history", "closing")


def build(year, parsed, by_year=None, detail=None, details=None, speech=None, highlights=None, market_rows=None, sectors_=None, market=None, sections=None, speeches=None, live=None):
    """The deck as a python-pptx Presentation. Takes the same inputs as report.build."""
    d = Deck(year, parsed, by_year or {year: parsed}, detail, details, speech, highlights, market_rows, sectors_, market, sections, speeches, live)
    for name in ORDER:
        getattr(d, name)()
    d.prs.core_properties.title = f"Union Budget {d.C}: macro and fiscal analysis"
    d.prs.core_properties.author = ""
    for slide in d.prs.slides:  # a missing figure shows as - in tables
        for shape in slide.shapes:
            if shape.has_table:
                for r in (r for c in shape.table.iter_cells() for p in c.text_frame.paragraphs for r in p.runs):
                    if r.text == "n/a":
                        r.text = "-"
    return d.prs


to_bytes = K.to_bytes
