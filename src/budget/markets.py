"""Financial-market announcements from the Speech: theme, direction, who gains / who is hurt (rule-based)."""
import json
import re
from pathlib import Path

from . import analyst
from .datapoints import DATA
from .highlights import gist, split_paras

NOT_LENDING = re.compile(r"\bMAT\b|Minimum Alternate Tax|credit accumulation")  # tax credit is not bank credit

CFG = Path(__file__).resolve().parents[2] / "configs" / "market_themes.json"
ACTION = re.compile(r"\b(propos\w*|plan\w*|announc\w*|will|shall|seek\w*|introduc\w*|rais\w*|reduc\w*|exempt\w*|increas\w*|extend\w*|allow\w*|rationali[sz]\w*|levy|impose\w*|set up|establish\w*)\b", re.I)
TIGHT = re.compile(r"\b(increas\w*|rais\w*|hike\w*|impos\w*|levy|levies|withdraw\w*|higher|tighten\w*|curb\w*|restrict\w*)\b", re.I)
EASE = re.compile(r"\b(reduc\w*|exempt\w*|lower\w*|cut|cuts|abolish\w*|waive\w*|relief|rationali[sz]\w*|remov\w*|nil|incentiv\w*|support\w*|promot\w*|deepen\w*|encourag\w*|allow\w*|facilitat\w*|extend\w*|liberali[sz]\w*)\b", re.I)


def _kw(k):
    pat = r"\b" + re.escape(k.strip())
    return re.compile(pat, 0 if k.isupper() and len(k) <= 5 else re.I)


_RATE = r"(?:STT|tax|duty|cess|surcharge|rates?)"
COSTS_MORE = re.compile(rf"\b(?:increas|rais|hik)\w*[^.]{{0,40}}\b{_RATE}\b|\b{_RATE}\b[^.]{{0,160}}\b(?:increased|raised|hiked)\b", re.I)


WIDER = re.compile(r"\b(?:limits?|thresholds?|cover|cap)\b[^.]{0,120}\b(?:increas|rais|enhanc)\w*|\b(?:increas|rais|enhanc)\w*[^.]{0,40}\b(?:limits?|thresholds?|cover)\b", re.I)  # more room, not more tax


def direction(text: str, fixed=None) -> str:
    if fixed:
        return fixed
    if WIDER.search(text):
        return "positive"
    if COSTS_MORE.search(text) and not re.search(r"\breduc\w*", text, re.I):
        return "negative"
    t, e = TIGHT.search(text), EASE.search(text)
    if t and (not e or t.start() < e.start()):
        return "negative"
    if e:
        return "positive"
    return "watch"


def scan(text: str, cfg_path=None, per_theme=2, max_rows=14) -> list[dict]:
    themes = json.loads((cfg_path or CFG).read_text())["themes"]
    paras = [(n, p) for n, p in split_paras(text) if len(p) > 60 and ACTION.search(p) and "forgone" not in p and not re.search(r"co- ?operative (?:society|societies|federation)|inter-cooperative", p, re.I)]
    best = {}
    for n, p in paras:  # assign each paragraph to its best-matching theme
        scored = [(0 if (t["theme"].startswith("Banking") and NOT_LENDING.search(p)) or (t["theme"].startswith("Foreign portfolio") and not re.search(r"\binvest\w*", p, re.I)) else sum(1 for rx in [_kw(k) for k in t["kw"]] if rx.search(p)), i) for i, t in enumerate(themes)]
        k, i = max(scored)
        if k:
            best.setdefault(i, []).append((k + len(DATA.findall(p)) * 0.5, n, p))
    out = []
    for i, items in best.items():
        t = themes[i]
        for _, n, p in sorted(items, key=lambda x: -x[0])[:per_theme]:
            d = direction(p, t.get("fixed"))
            out.append({"para": n, "theme": t["theme"], "segment": t["segment"], "text": analyst.third_person(gist(p, 260), 260), "signal": d.capitalize(),
                        "core": t["core"], "opp": t.get("opp", []), "note": t["note"],
                        "why": {"Positive": t.get("up_why", ""), "Negative": t.get("dn_why", "")}.get(d.capitalize(), "Direction depends on the final rules") or t["note"], "score": len(DATA.findall(p))})
    out.sort(key=lambda r: -r["score"])
    return out[:max_rows]


def names_for(row) -> tuple[str, str]:
    """(likely to benefit, likely to be hurt) as comma strings."""
    core, opp = ", ".join(row["core"][:5]), ", ".join(row["opp"][:4])
    if row["signal"] == "Positive":
        return core, opp or "-"
    if row["signal"] == "Negative":
        return opp or "-", core
    return (f"Could go either way: {core}" if core else "-"), "-"
