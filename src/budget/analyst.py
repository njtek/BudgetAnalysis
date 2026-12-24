"""Analyst-style text helpers: third-person rewrite of Speech lines, lead phrases, Indian number format."""
import re

SUBS = [
    (r"\bI am (?:happy|pleased|glad) to (?:announce|inform[^.]*?that)\s*", "The Budget announces "),
    (r"\bI am happy to inform this august House that\s*", ""),
    (r"\bI (?:also |further |now )?propose(?: that)?\b", "The Budget proposes"),
    (r"\bI (?:also |further )?announce\b", "The Budget announces"),
    (r"\bI (?:also )?shall now take up\b", "The Budget also covers"),
    (r"\bI shall\b", "The Government will"),
    (r"\bI (?:also )?propose to\b", "The Budget proposes to"),
    (r"\bI am\b", "The Government is"),
    (r"\bI have\b", "The Government has"),
    (r"\b[Mm]y (?:proposals?|commitment)\b", "The proposals"),
    (r"\b(?:[Oo]ur|[Tt]his) Government\b", "The Government"),
    (r"\bour (?:country|nation)\b", "the country"),
    (r"\bwe (?:have|will|shall)\b", "the Government will"),
    (r"\bWe (?:also |now |further )?propose\b", "The Budget proposes"),
    (r"\bWe\b", "The Government"),
    (r"\bour\b", "the"),
]
DROP = re.compile(r"(Hon.?ble|Speaker Sir|Madam|Mr\.? Speaker|Jai Hind|august House|commend the Budget|I now present|Now I present|Sir,)", re.I)
HDR_JUNK = re.compile(r"\s*\b(?:PART|Annexure|Page No)\b.*$", re.I)


def third_person(text: str, maxlen: int = 300) -> str:
    t = re.sub(r"\s+", " ", text).strip()
    t = HDR_JUNK.sub("", t)
    sents = re.split(r"(?<=[.;!?])\s+(?=[A-Z(])", t)
    sents = [s for s in sents if not DROP.search(s)] or sents
    t = " ".join(sents)
    for pat, rep in SUBS:
        t = re.sub(pat, lambda m, rep=rep: rep if (m.start() == 0 or t[max(0, m.start() - 2):m.start()] in (". ", "; ", "! ", "? ")) else rep[0].lower() + rep[1:] if rep.startswith("The ") else rep, t)
    t = re.sub(r"\bThe Budget proposes\s+to\b", "The Budget proposes to", t)
    t = re.sub(r"\bThe Budget proposes\s+that\b", "The Budget proposes that", t)
    t = re.sub(r"\s+", " ", t).strip()
    t = re.sub(r"\s+([.,;])", r"\1", t)
    t = re.sub(r"\b(\w{3,}) s\b", r"\1's", t)
    t = re.sub(r"^(?:\d+\s*)+(?=[A-Za-z])", "", t)
    if len(t) > maxlen:
        cut = t[:maxlen]
        last = max(cut.rfind(". "), cut.rfind("; "))
        comma = max(cut.rfind(", "), cut.rfind(": "))
        t = cut[: last + 1] if last > maxlen * 0.35 else cut[:comma] if comma > maxlen * 0.6 else cut.rsplit(" ", 1)[0]
    t = _tidy(t)
    t = _FYLONG.sub(lambda m: f"FY{m.group(2)}", t)
    return t[:1].upper() + t[1:]


_FYLONG = re.compile(r"\b(?:FY\s?)?(20\d\d)\s?[-\u2013]\s?(\d{2})\b")
_VARIANTS = ["The Budget proposes to", "It is proposed to", "The Government plans to", "The Budget seeks to"]
_FIRST = re.compile(r"\b(I|my|me)\b|Jai |move to\b")
_TAIL = [
    re.compile(r"\s+(?:Budget|Revised) Estimates? \d{4}-\d{2,4}$", re.I),
    re.compile(r"\s+\d{1,3}(?:\s+[A-Z][a-z]+)?\.?$"),
    re.compile(r"\s+[a-z]\.$"),
    re.compile(r"\s+(?:and|or|the|of|to|a|in|for|with|that|which|as|from|by|on|including),?\.?$"),
]


_NUM = r"(?:Rs\.? ?)?\d[\d,.]*(?: ?(?:lakh crore|crores?|lakh|percent|per cent|%|years?|months?|days))"
_KEY = [
    re.compile(r"\b(?:reduce|raise|increase|enhance|extend|cut|lower)d?\b(?:(?!\b(?:and|which)\b)[^.;:]){3,110}?\bfrom (?:the )?(?:current |present |existing )?" + _NUM + r" to " + _NUM, re.I),
    re.compile(r"\b(?:outlay|allocation|fund|corpus) of (?:up to )?" + _NUM + r"(?: over (?:the next |a period of )?\d+ years)", re.I),
]


def mark_key(t: str) -> str:
    """Mark the change a Speech extract announces, so that it is set bold: a rate or limit moved from one level to
    another, or an outlay. At most one mark; most extracts have none."""
    for rx in _KEY:
        if m := rx.search(t):
            return f"{t[:m.start()]}**{m.group()}**{t[m.end():]}"
    return t


def _tidy(t: str) -> str:
    """Make a clipped speech extract read like a finished sentence."""
    t = t.replace("...", "").replace("\u2026", "").strip()
    sents = re.split(r"(?<=[.;!?])\s+", t)
    kept = [x for x in sents if not _FIRST.search(x)] or sents
    t = " ".join(kept)
    for _ in range(3):
        for rx in _TAIL:
            t = rx.sub("", t).strip()
    t = re.sub(r"\s+[a-z]\.\s+(?=[A-Za-z])", " ", t)
    # vary the stock opener so bullets do not all read alike
    n = [0]

    def vary(m):
        n[0] += 1
        return _VARIANTS[(len(t) + n[0]) % len(_VARIANTS)]
    if t.startswith("The Budget proposes to"):
        t = vary(re.match(r"The Budget proposes to", t)) + t[len("The Budget proposes to"):]
    t = t.rstrip(" ,;:")
    if t and t[-1] not in ".!?":
        t += "."
    return t


def lead_and_rest(text: str, max_lead: int = 75) -> tuple[str, str]:
    """Split into an orange lead phrase and the remainder."""
    m = re.search(r"[,;:]| to | at | with | for | by | of ", text[20:])
    cut = 20 + m.start() if m else min(len(text), max_lead)
    if cut > max_lead:
        cut = text.rfind(" ", 0, max_lead)
    cut = max(cut, 15)
    return text[:cut].rstrip(), text[cut:]


def inr(v) -> str:
    """Indian digit grouping: 3036619 -> 30,36,619."""
    if v is None:
        return "n/a"
    n = int(round(abs(v)))
    s = str(n)
    if len(s) > 3:
        head, tail = s[:-3], s[-3:]
        parts = []
        while len(head) > 2:
            parts.insert(0, head[-2:])
            head = head[:-2]
        if head:
            parts.insert(0, head)
        s = ",".join(parts + [tail])
    return ("-" if v < 0 and n else "") + s


def lakh(v) -> str:
    return "n/a" if v is None else f"{v / 1e5:,.2f}"


def signed(v, dp=2):
    """Signed number without a sign on zero: +0.04, -0.30, 0.00."""
    s = f"{v:+.{dp}f}"
    return s[1:] if not float(s) else s


def bps(v, sign=True):
    """Basis points in brackets for a change given in percentage points: 0.05 -> (+5bps)."""
    s = signed(v * 100, 0) if sign else f"{abs(v) * 100:.0f}"
    return f"({s}bps)"


def pp(v, dp=2):
    """Signed change in percentage points with basis points: +0.05 pp (+5bps)."""
    return f"{signed(v, dp)} pp {bps(v)}"


def bp(v):
    """A change in percentage points written for a table cell, in basis points only: 0.05 -> +5bps."""
    return f"{signed(v * 100, 0)}bps"
