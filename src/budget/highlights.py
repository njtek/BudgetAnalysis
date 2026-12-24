"""Rule-based highlights from the Budget Speech (no API key needed).

Speech paragraphs are numbered ("98. Now I present ..."). Part A = announcements,
Part B = Direct then Indirect tax proposals.
"""
import re

PARA = re.compile(r"(?m)^(\d{1,3})\.\s+")
ACTION = re.compile(r"\b(I propose|propos(?:e|ed|al)|announce|launch|set up|setting up|establish|will be|shall|introduc|extend|enhance|increase|reduc|exempt|allocat|outlay|scheme|mission|programme|yojana|initiative|corridor|fund)\b", re.I)
MONEY = re.compile(r"(?:Rs\.?|₹)\s?[\d,.]+|\b[\d,.]+\s*(?:crore|lakh|billion|trillion|percent|per cent)\b", re.I)
DIRECT = re.compile(r"\b(income tax|TDS|TCS|slab|rebate|tax regime|capital gains|deduction|surcharge|assessee|taxpayer|advance tax|STT|MAT|return)\b", re.I)
INDIRECT = re.compile(r"\b(customs|basic customs duty|BCD|GST|excise|cess|tariff|duty)\b", re.I)
SKIP = re.compile(r"^(Hon|Speaker|Sir|Madam)", re.I)


# the heading of the next section, glued to the end of a paragraph by the PDF text: "... of solar glass. Nuclear Power"
NEXT_HEAD = re.compile(r"(?<=[A-Za-z\d)][.!?])(?<!Rs\.)(?<!No\.)\s+(?:\d{1,2}(?:st|nd|rd|th) )?[A-Z][A-Za-z ,&\-'()]{3,90}:?$")


def split_paras(text: str) -> list[tuple[int, str]]:
    """Numbered speech paragraphs; keep only the main chain 1,2,3.. (drops annexure/table numbers)."""
    text = re.sub(r"\(cid:\d+\)", " ", re.sub(r"(?m)^[ \t]*\d{1,3}[ \t]*$\n?", "", text))  # font codes and page-number lines
    text = re.sub(r"`\s*(?=\d)", "Rs ", text).replace("`", "")  # the PDF's rupee sign reads as a backtick
    idx = list(PARA.finditer(text))
    out, last = [], 0
    for i, m in enumerate(idx):
        n = int(m.group(1))
        end = idx[i + 1].start() if i + 1 < len(idx) else len(text)
        if last < n <= last + 3 or (n == 1 and not out):
            p = re.sub(r"\s+", " ", text[m.end():end]).strip()
            p = re.sub(r"\s*\bAnnexure (?:to|I|1|A)\b.*$", "", p) if len(p) > 120 else p  # the last paragraph runs into the annexures
            out.append((n, NEXT_HEAD.sub("", p) if len(p) > 120 else p))
            last = n
    return out


def _trim(s: str, n=330) -> str:
    return s if len(s) <= n else s[:n].rsplit(" ", 1)[0] + "..."


_DOES = re.compile(r"\b(propos\w*|will be|shall|outlay|allocat\w*|launch|introduc\w*|set up|exempt\w*|reduc\w*|increas\w* (?:it|the|in)|extend\w*|established)\b", re.I)
SENT = re.compile(r"(?<=[a-z\d)][.;!?])(?<!Rs\.)(?<!No\.)\s+(?=[A-Z(])")


def gist(p: str, n=330, about=None) -> str:
    """The part of a paragraph that says what will be done, without the background before it.
    about: regex a sentence should mention, when the paragraph covers several subjects."""
    s = SENT.split(p)
    act = [i for i, x in enumerate(s) if _DOES.search(x) and len(x) > 40]
    near = [i for i in act if about and about.search(s[i])]
    i = (near or act or [0])[0]
    out = s[i] if i == 0 or len(s[i]) > 90 else s[i - 1] + " " + s[i]  # a short sentence needs the one before it
    for x in s[i + 1:]:
        if len(out) + len(x) + 1 > n:
            break
        out += " " + x
    return _trim(out, n)


def extract(text: str, max_a=14, max_tax=8) -> dict:
    paras = split_paras(text)
    find = lambda rx: next((i for i, (_, p) in enumerate(paras) if re.search(rx, p, re.I)), None)
    d0 = find(r"proposals? (?:on|relating to|related to) direct tax|direct tax(?:es)? (?:proposals|reforms)|my proposals on direct")
    i0 = find(r"indirect tax(?:es)? (?:proposals|take up)|proposals? (?:on|related to|relating to) indirect|take up proposals related to indirect|Customs and Central Excise|rationali[sz]e(?:d)? Customs|Customs rate structure")
    a_end = d0 if d0 is not None else len(paras)
    a = [(n, p) for n, p in paras[:a_end] if len(p) > 80 and not SKIP.match(p)]
    top_a = sorted(sorted(a, key=lambda t: -(len(ACTION.findall(t[1])) + 2 * len(MONEY.findall(t[1]))))[:max_a])
    direct = paras[d0:i0] if d0 is not None else []
    indirect = paras[i0:] if i0 is not None else []
    d = [(n, p) for n, p in direct if len(p) > 60 and ACTION.search(p)]
    ind = [(n, p) for n, p in indirect if len(p) > 60 and ACTION.search(p)]
    rank = lambda xs: sorted(sorted(xs, key=lambda t: -(len(MONEY.findall(t[1])) + len(ACTION.findall(t[1]))))[:max_tax])
    fis = [(n, p) for n, p in paras if re.search(r"fiscal deficit|debt[- ]to[- ]GDP|market borrowing|gross borrowing|net borrowing|fiscal consolidation|capital expenditure", p, re.I) and MONEY.search(p)]
    fmt = lambda xs: [{"para": n, "text": gist(p)} for n, p in xs]
    return {"announcements": fmt(top_a), "direct_tax": fmt(rank(d)), "indirect_tax": fmt(rank(ind)), "fiscal": fmt(fis[:5])}


# ---- reader-focused extras ----
CAPMKT = re.compile(r"\b(STT|securities transaction tax|capital gains?|buy[- ]?back|mutual fund|F&O|futures|options|LTCG|STCG|derivative|portfolio investor|FPI|FDI|REIT|InvIT|bond|market making|LRS|TCS|TDS|startup|angel|dividend)\b", re.I)
PERSONAL = re.compile(r"\b(slab|rebate|new tax regime|old tax regime|standard deduction|income up to|taxable income|tax payers?|taxpayers?|salaried|senior citizen|tax[- ]free|exempt(?:ion)? limit|ITR|return of income|deduction)\b", re.I)
RELIEF = re.compile(r"\b(exempt|reduc|remov|lower|waive|nil|cut|abolish|extend(?:ed)? the exemption|relief|rationali[sz])", re.I)
COSTLIER = re.compile(r"\b(?:increas\w*|rais\w*|impos\w*|levy|hike|withdraw\w*)\b[^.]{0,40}\b(?:duty|BCD|rate|cess|tax|exemption|STT)\b", re.I)


def reader_extras(text: str, max_each: int = 8) -> dict:
    """Capital-market tax, personal tax and cheaper/costlier lists (rule-based)."""
    paras = split_paras(text)
    find = lambda rx: next((i for i, (_, p) in enumerate(paras) if re.search(rx, p, re.I)), None)
    d0 = find(r"proposals? (?:on|relating to|related to) direct tax|my proposals on direct")
    i0 = find(r"indirect tax(?:es)? (?:proposals|take up)|proposals? (?:on|related to|relating to) indirect|Customs and Central Excise|Customs rate structure")
    if d0 is None:
        d0 = next((i for i, (_, p) in enumerate(paras) if i >= 0.4 * len(paras) and re.search(r"direct tax|income tax", p, re.I)), len(paras) // 2)
    direct = paras[d0:i0] if i0 else paras[d0:]
    indirect = paras[i0:] if i0 else []
    fmt = lambda xs: [{"para": n, "text": gist(p, 300)} for n, p in xs[:max_each]]
    score = lambda t: -(len(MONEY.findall(t[1])) + len(ACTION.findall(t[1])))
    cap = sorted([t for t in direct if CAPMKT.search(t[1]) and ACTION.search(t[1]) and len(t[1]) > 50], key=score)
    per = sorted([t for t in direct if PERSONAL.search(t[1]) and ACTION.search(t[1]) and len(t[1]) > 50], key=score)
    cheaper = [t for t in indirect if RELIEF.search(t[1]) and not COSTLIER.search(t[1][:100]) and len(t[1]) > 50]
    costlier = [t for t in indirect if COSTLIER.search(t[1][:160]) and not re.search(r"duty[- ]free|\blimit\b", t[1][:160], re.I) and len(t[1]) > 50]
    return {"capital_markets": fmt(cap), "personal_tax": fmt(per), "cheaper": fmt(cheaper), "costlier": fmt(costlier)}


def debt_gdp(text: str):
    """Debt-to-GDP and fiscal-deficit-%-of-GDP statements: [(label, pct)] from the Speech."""
    t = re.sub(r"\s+", " ", text)
    out = {}
    m = re.search(r"fiscal deficit[^.]{0,80}?(\d+(?:\.\d+)?) (?:percent|per cent|%) of GDP", t, re.I)
    if m:
        out["fiscal_deficit_pct_gdp"] = float(m.group(1))
    m = re.search(r"debt[- ]to[- ]GDP[^.]{0,80}?(\d+(?:\.\d+)?) (?:percent|per cent|%)", t, re.I)
    if m:
        out["debt_gdp_pct"] = float(m.group(1))
    return out
