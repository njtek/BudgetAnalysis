"""What the Budget Speech commits to: the outlays it names against the money provided this year, how last year's
promises fared, which commitments are long-dated and what delivery rests on. Rule-based, so it needs no API key."""
import re

from . import analyst
from .analyst import inr
from .highlights import split_paras
from .metrics import fy
from .norm import short

_AMT = r"(\d[\d,]*(?:\.\d+)?)\s*(lakh\s+)?crores?\b(?!\s+(?:households|people|persons|individuals|farmers|beneficiar))"
_COMMIT = re.compile(r"\b(outlay|allocat\w*|corpus|funds?|top[- ]up|incentive)\b", re.I)
_PLAN = re.compile(r"\b(propos\w*|will|shall|outlay|allocat\w*|being|introduce|enhanc\w*|increas\w*|set up)\b", re.I)
_AGGREGATE = re.compile(r"receipts|total expenditure|borrowings?|deficit|capital expenditure|capex|GDP|threshold|limit|penalt|undisclosed|turnover|requirement"
                        r"|additional production|Commission Grants|already has|commitments|Revised Estimate|supported by", re.I)
_CAP = r"(?:[A-Z][\w\-]*|\d\.\d)"
_NAMES = [re.compile(x) for x in (
    rf"\b(Scheme for {_CAP}(?:\s+(?:{_CAP}|and|of))*)",
    rf"\b({_CAP}(?:\s+(?:{_CAP}|and|of|for|on|&))*\s+(?:Fund|Scheme|Mission|Programme|Program|Yojana|Initiative|Regions?|Abhiyan|SHAKTI)(?:\s+(?:on|for)\s+{_CAP}(?:\s+(?:{_CAP}|and))*)?)\b",
    rf"\b({_CAP}(?:,?\s+(?:{_CAP}|and|of|for))+)\s*\([A-Z][A-Za-z]{{1,7}}\)")]
_NAMES.insert(0, re.compile(r"\b(Fund of Funds(?: \d\.\d)?)\b"))
_LEAD = re.compile(r"^(?:The|This|In|To|An?|Under|Our|We|I)\s+")


def _label(sent, para):
    """Name of the scheme a sentence is about: in the sentence itself, else the last one named before it in the paragraph."""
    before = para[:para.find(sent)]
    for src, pick in ((sent, 0), (before, -1)):
        for rx in _NAMES:
            hits = [re.sub(r"\s+(?:and|of|for|on)$", "", _LEAD.sub("", h)) for h in rx.findall(src)]
            hits = [h for h in hits if len(h.split()) > 1]
            if hits:
                return hits[pick]
    for m in re.finditer(r"((?:[A-Za-z\-]+\s+){2,6})\(([A-Z]{2,6})s?\)", before + sent):  # "city economic regions (CER)"
        ws = m[1].split()[-len(m[2]):]
        if "".join(w[0] for w in ws).upper() == m[2]:
            return " ".join(ws).capitalize() + f" ({m[2]})"
    short_forms = [x for x in re.findall(r"\b[A-Z]{3,}\b", before + sent) if x not in ("GST", "MSME", "GDP", "PSU", "CPSE")]
    return short_forms[0] if short_forms else ""


_YEARS = re.compile(r"over (?:the |a )?(?:next |period of )?(\d{1,2})[ -]years?|(\d{1,2})[ -]year period")


def _expand(name, text):
    """'CCUS' -> 'Carbon Capture Utilization and Storage (CCUS)' when the Speech spells it out somewhere."""
    if re.fullmatch(r"[A-Z]{3,6}", name):
        m = re.search(rf"((?:[A-Z][a-z]+,?\s+(?:and\s+|of\s+|for\s+)?){{2,6}})\({name}\)", text)
        if m:
            return f"{' '.join(m[1].split())} ({name})"
    return name


def money(text: str, n=10) -> list[dict]:
    """Outlays and funds the Speech names, largest first: {name, crore, text, para}. Fiscal totals and tax limits are left out."""
    best = {}
    for no, p in split_paras(text):
        for s in re.split(r"(?<=[.;])\s+(?=[A-Z(])", p):
            m = re.search(_AMT, s)
            if not m or not _COMMIT.search(s) or not _PLAN.search(s) or _AGGREGATE.search(s):
                continue
            up = re.search(r"from\b[^.]{0,30}?crores?[^.]{0,20}?\bto\s+(?:Rs\.?\s*|₹\s*)?" + _AMT, s)
            num, lakh = (up or m).groups()
            v = float(num.replace(",", ""))
            if lakh and v < 100:  # "1,18,101 lakh crore" is a slip for crore
                v *= 1e5
            name = _expand(_label(s, p), text)
            if v < 50 or not name:
                continue
            if not re.search(r"Rs|₹", s):
                s = re.sub(r"(?<![\d,.])(?=" + _AMT + ")", "Rs ", s)
            h = _YEARS.search(s)
            r = {"name": name, "crore": v, "years": int(h[1] or h[2]) if h else None, "text": analyst.third_person(re.sub(r"^\([a-z]\)\s*", "", s), 230), "para": no}
            if name not in best or v > best[name]["crore"]:
                best[name] = r
    return sorted(best.values(), key=lambda r: -r["crore"])[:n]


_GENERIC = set("""scheme schemes fund funds mission programme program yojana initiative national india indian for the of and on in to new central
development support promotion project projects""".split())


def _tokens(name):
    return [w[:7] for w in re.findall(r"[a-z]{3,}", re.sub(r"\([^)]*\)", "", name).lower()) if w not in _GENERIC]


def provision(name: str, detail: dict) -> dict | None:
    """The scheme line in the Expenditure Profile that funds an announcement: every distinctive word of its name must match."""
    want = _tokens(name)
    if name.startswith("Fund of Funds"):
        want = ["fund of funds"]
    if not want or (len(want) == 1 and len(want[0]) < 5):
        return None
    hits = []
    for x in (detail.get("css") or []) + (detail.get("cs_schemes") or []):
        low = x["name"].lower()
        tight = re.sub(r"[^a-z]", "", low)  # "Bio-pharma" is also "Biopharma"
        if all(w in low or (len(w) > 5 and w in tight) for w in want) and any(x.get(k) for k in ("be", "re", "be_next")):
            hits.append(x)
    if not hits:
        return None
    if name.startswith("Fund of Funds"):  # several vintages share the name
        return {k: sum(x.get(k) or 0 for x in hits) for k in ("actual", "be", "re", "be_next")} | {"name": name}
    return min(hits, key=lambda x: len(x["name"]))


def funded(text: str, detail: dict, n=10) -> list[dict]:
    """Outlays named in the Speech with this year's provision: adds `be` (Rs crore or None) and `read`."""
    out = []
    listed = bool(detail.get("css") or detail.get("cs_schemes"))
    for a in money(text, n):
        x = provision(a["name"], detail)
        be = x.get("be_next") if x else None
        if not listed:
            read = "Scheme list not available"
        elif be is None:
            read = "No scheme line found under this name; watch the supplementary demands"
        else:
            share = be / a["crore"]
            pace = be / (a["crore"] / a["years"]) if a["years"] else None
            read = (f"Well funded from the start: {share * 100:.0f}% in year one" if share >= 0.2 else
                    f"Slow start: {share * 100:.1f}% in year one" + (f", against {100 / a['years']:.0f}% for an even pace" if pace is not None and pace < 0.8 else ""))
        out.append({**a, "be": be, "read": read})
    return out


def follow_through(prev_text: str, detail: dict, n=8) -> list[dict]:
    """Last year's named outlays: what was budgeted, what the revised estimate shows and what is provided now."""
    out = []
    for a in money(prev_text, n):
        x = provision(a["name"], detail)
        if not x:
            continue
        be, re_, nx = x.get("be") or 0, x.get("re") or 0, x.get("be_next") or 0
        used = re_ / be if be else None
        read = "First money arrives a year later" if used is None else "On track" if used >= 0.9 else "Behind plan" if used >= 0.4 else "Barely started"
        if used is not None:
            read += "; provision raised" if nx > be * 1.05 else "; provision kept" if nx >= be * 0.95 else "; provision cut" if nx else "; no fresh provision"
        out.append({**a, "be": be, "re": re_, "be_next": nx, "used": used, "read": read})
    return out


def first_time(detail: dict, n=8, floor=100) -> tuple[list, float]:
    """Scheme lines with money this year and none in the two years before (new or renamed): (largest n, their total)."""
    from .excel_detail import clean_schemes
    rows = [x for x in clean_schemes(detail.get("css")) + clean_schemes(detail.get("cs_schemes"))
            if (x.get("be_next") or 0) >= floor and not any(x.get(k) for k in ("actual", "be", "re"))]
    rows.sort(key=lambda x: -x["be_next"])
    return rows[:n], sum(x["be_next"] for x in rows)


_TILL = re.compile(r"\b(?:till|until|up to)\s+(?:the year\s+)?(20\d\d)\b|(?:period of|for)\s+(\d{1,2})\s+years", re.I)
_RELIEF = re.compile(r"\b(exempt\w*|holiday|safe harbour|concession\w*|deduction)\b", re.I)


def long_dated(text: str, year: int, floor=5) -> list[dict]:
    """Tax and duty reliefs with a stated life of `floor` years or more, longest first: {years, text, para}."""
    out = []
    for no, p in split_paras(text):
        for s in re.split(r"(?<=[.;])\s+(?=[A-Z(])", p):
            m = _TILL.search(s)
            if not m or not _RELIEF.search(p):
                continue
            yrs = int(m[1]) - year if m[1] else int(m[2])
            if floor <= yrs <= 40:
                out.append({"years": yrs, "till": m[1], "text": analyst.third_person(s, 420), "para": no})
                break
    return sorted(out, key=lambda r: -r["years"])


_NEWPLAN = re.compile(r"\b(propos\w*|will (?:be )?(?:launch|introduc|establish|set|develop|support|creat)\w*|launch)\b", re.I)
_SHARED = re.compile(r"challenge (?:route|mode)|support(?:ing)? States|partner(?:ship)? with (?:the )?(?:State|private)|private sector|State Governments?", re.I)
_PANEL = re.compile(r"((?:High[- ](?:Level|Powered)\s+)?(?:[A-Z][\w\-]*\s+)*Committee(?:\s+on\s+[A-Z]\w+)?)")


def delivery(text: str) -> dict:
    """How the proposals in Part A are to be carried out: {plans, shared (need States, bids or private partners), panels}."""
    paras = split_paras(text)
    end = next((i for i, (_, p) in enumerate(paras) if re.search(r"proposals? (?:on|relating to|related to) direct tax|my proposals on direct", p, re.I)), len(paras))
    plans = [p for _, p in paras[:end] if len(p) > 80 and _NEWPLAN.search(p)]
    panels = []
    for p in plans:
        if re.search(r"\b(?:set(?:ting)? up|constitut\w*|form\w*)\b[^.]{0,40}Committee", p):
            panels += [m.strip() for m in _PANEL.findall(p)[-1:]]
    return {"plans": len(plans), "shared": sum(1 for p in plans if _SHARED.search(p)), "panels": list(dict.fromkeys(panels))}


# ------------------------------------------------------------------ report section
def section(doc, year, speeches: dict, detail=None, parsed=None):
    """speeches: {year: text}. Needs this year's; last year's adds the check on earlier promises."""
    from . import design
    from .nchart import Chart, insert
    from .report_market import bullet, headline, join_and, tbl
    text = (speeches or {}).get(year)
    if not text or len(split_paras(text)) < 5:
        return
    detail, it = detail or {}, (parsed or {}).get("items", {})
    C, P = fy(year), fy(year - 1)
    src = "Source: Union Budget Speech; Expenditure Profile, Statements 4A and 4B; staff analysis."
    asks, kept = funded(text, detail), follow_through((speeches or {}).get(year - 1) or "", detail)
    hit = [a for a in asks if a["be"] is not None]
    tot, prov = sum(a["crore"] for a in hit), sum(a["be"] for a in hit)
    doc.add_heading("Reading the Budget Speech", 1)
    cx, fd, g = it.get("capital_expenditure", {}), it.get("fiscal_deficit", {}), it.get("gdp", {})
    if hit:
        headline(doc, f"The ambition is multi-year; {C} funds {prov / tot * 100:.0f}% of the outlays that can be traced" if prov / tot < 0.5
                 else f"The new commitments are backed by money: {prov / tot * 100:.0f}% of the traceable outlay is in the {C} estimates")
    else:
        headline(doc, "The Speech leans on policy change more than on new spending")
    if all(cx.get(k) and fd.get(k) and g.get(k) for k in ("re", "be_next")):
        c1, c0 = cx["be_next"] / g["be_next"] * 100, cx["re"] / g["re"] * 100
        f1, f0 = fd["be_next"] / g["be_next"] * 100, fd["re"] / g["re"] * 100
        txt = f"Capital expenditure is {c1:.2f}% of GDP against {c0:.2f}% in RE-{P}, while the deficit moves to {f1:.1f}% from {f0:.1f}%."
        txt += (" **Raising investment while borrowing less** is a commendable combination." if c1 > c0 + 0.005 and f1 < f0 else
                " Investment holds its share of the economy while the deficit narrows, which is a creditable balance." if c1 >= c0 - 0.05 and f1 <= f0 else
                " Investment gives up some ground, so the growth push rests more on private and State spending.")
        bullet(doc, txt, lead="Priorities.")
    if hit:
        rest = len(asks) - len(hit)
        bullet(doc, f"The Speech names {len(asks)} outlays of Rs 50 crore or more. {'All' if not rest else len(hit)} can be traced to a scheme line: Rs {inr(tot)} crore announced, Rs {inr(prov)} crore provided in {C}."
               + (" **The demand impulse this year is therefore small**, and later Budgets decide how much of the plan is delivered." if prov / tot < 0.25 else " That gives the programmes a credible start."), lead="Funding.")
    if any(k["be"] for k in kept):
        used = sum(k["re"] for k in kept if k["be"]) / sum(k["be"] for k in kept)
        budgeted = [k for k in kept if k["used"] is not None]
        slow = [k for k in budgeted if k["used"] < 0.4]
        bullet(doc, f"Of the outlays named in the {P} Speech that carry a scheme line, {used * 100:.0f}% of the first-year budget is expected to be spent (RE over BE)."
               + (f" {join_and(k['name'] for k in slow[:3])} {'has' if len(slow[:3]) == 1 else 'have'} barely started, so **first-year provisions for new schemes deserve a discount**." if slow else " That is a good record and supports this year's plans."), lead="Track record.")
    far = long_dated(text, year)
    if far:
        n = len(far)
        bullet(doc, f"{'One tax or duty measure has' if n == 1 else f'{n} tax or duty measures have'} a stated life of five years or more. The longest: {far[0]['text']}"
               " Fixing the rules this far ahead is a welcome step, because it lets investors price long-lived projects.", lead="Certainty.")
    d = delivery(text)
    if d["plans"] >= 10:
        bullet(doc, f"About {round(d['shared'] / d['plans'] * 100)}% of the spending and scheme proposals depend on State participation, competitive bids or private partners. Results there hinge on response, not on central money alone."
               + (f" {join_and(d['panels'][:2])} will only report later, so those reforms are intentions for now." if d["panels"] else ""), lead="Delivery.")
    if asks:
        top = asks[:8]
        if hit:
            insert(doc, Chart("barh", [short(a["name"], 44) for a in top], [("Announced", [a["crore"] for a in top], "9DB7E4"), (f"Provided in BE-{C}", [a["be"] for a in top], "1F3888")],
                              "Announced outlay and first-year provision (Rs crore)", "#,##0", height=0.42 * len(top) + 0.55,
                              note=src + " No dark bar = no separate scheme line found. Outlays may run over several years."))
        tbl(doc, ["Announcement", "Outlay, Rs crore", "Over", f"BE-{C}, Rs crore", "Purpose", "Assessment"],
            [[a["name"], inr(a["crore"]), f"{a['years']} years" if a["years"] else "Open", "None listed" if a["be"] is None else inr(a["be"]), a["text"], a["read"]] for a in asks],
            widths=[96, 50, 40, 50, 160, 108], left_cols=(0, 4, 5), title="New commitments: what was promised and what is funded", src=src + " Fiscal totals and tax limits are left out.")
    fresh, total = first_time(detail)
    if len(fresh) >= 3:
        tbl(doc, ["Scheme", f"BE-{C}, Rs crore", "Share of first-time money"], [[short(x["name"], 80), inr(x["be_next"]), f"{x['be_next'] / total * 100:.0f}%"] for x in fresh],
            widths=[300, 90, 110], title=f"Schemes that receive money for the first time in {C}",
            src="Source: Expenditure Profile, Statements 4A and 4B. Lines with no figure in the two earlier years; some replace or rename older schemes.")
    if kept:
        tbl(doc, [f"Announced in the {P} Speech", "Outlay, Rs crore", f"BE-{P}", f"RE-{P}", f"BE-{C}", "Assessment"],
            [[k["name"], inr(k["crore"]), inr(k["be"]), inr(k["re"]), inr(k["be_next"]), k["read"]] for k in kept], widths=[140, 66, 56, 56, 56, 130], left_cols=(0, 5),
            title="Did last year's announcements get going?", src=src + " Only schemes with their own line are shown. Rs crore.")
