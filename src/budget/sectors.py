"""Keyword sector signals from the Speech (rule-based, shown as a lead, not a verdict)."""
import json
import re
from pathlib import Path

from .datapoints import DATA
from .highlights import SENT, gist, split_paras

CFG = Path(__file__).resolve().parents[2] / "configs" / "sectors.json"
NEG = re.compile(r"(rationali[sz]ed to|\b(increas\w+ (?:in )?(?:the )?(?:duty|tax|rate|cess|BCD)|Transactions? Tax[^.]{0,80}increas\w+|impos\w+|levy|withdraw\w+ (?:the )?exemption|raise[sd]? (?:the )?(?:duty|tax|STT)|hike))", re.I)
POS = re.compile(r"\b(exempt|reduc\w+ (?:the )?(?:duty|tax|rate|TCS|TDS|BCD|customs)|incentive|outlay|mission|propose to (?:set up|establish|introduce)|waive|rebate|safe harbour|tax holiday|launch|support|extend)", re.I)


PROPOSES = re.compile(r"\b(propos\w*|will be|shall|outlay|launch|introduc\w*|set up|setting up|exempt\w*|reduc\w*|extend\w*|support|will (?:also )?(?:develop|build|create|provide|promote|expand))\b", re.I)
WEAK = set("affordable rural retail consumption credit digital component display industrial export heritage options exchange stock battery scrap grid deposit tariff".split()) | {re.escape("income tax")}  # too common to place a paragraph on their own
TOTALS = re.compile(r"Revised Estimates?|non-debt receipts|fiscal deficit|debt[- ]to[- ]GDP|market borrowing|Finance Commission|penalt|undisclosed|TDS|assessing officer", re.I)


# how a measure reaches company earnings: (what the announcement says, reason). The first match on the evidence shown wins.
HURTS = [
    (r"\bSTT\b|securit\w* transaction", "Costlier trades can cut volumes and fee income"),
    (r"\b(?:duty|cess|excise|tariff)\b", "Higher duty raises costs or prices"),
    (r"\btax\b|\brate\b", "Higher tax cuts profit or demand"),
]
HELPS = [
    (r"rationali[sz]ed to", "The upfront tax changes; the final tax does not"),
    (r"\bTCS\b|\bTDS\b", "Less tax collected upfront supports demand"),
    (r"safe harbour", "Settled tax treatment lowers dispute risk and cost"),
    (r"tax holiday", "A tax holiday draws long-term investment"),
    (r"(?:exempt|reduc|conce)\w*[^.]{0,80}\b(?:duty|duties|tariff|BCD)\b|\bBCD\b[^.]{0,60}exempt|exempted (?:capital goods|textile)|\bduty[- ](?:free|exempt|cut)", "Lower import duty cuts input costs"),
    (r"(?:time )?period for export|\bmonths?\b[^.]{0,30}\bto 1 year|deferral|consignment|clearance|value cap", "Easier export and customs terms cut cost and delay"),
    (r"guarantee", "Shared risk makes project loans easier to raise"),
    (r"\bREITs?\b|InvITs?|recycling|moneti[sz]", "Asset sales through trusts release capital and widen the investor base"),
    (r"corridor|\bports?\b|waterway|high[- ]speed|chemical parks?|clusters?|infrastructure|expressway|\bplants?\b|capital expenditure|capex", "New projects add orders and capacity"),
    (r"skill|train|institut|professional|\blabs?\b|universit|college", "A larger skilled workforce supports growth"),
    (r"farm|crop|fisher|cultivat|yield", "Higher farm incomes lift rural demand"),
    (r"loans?\b|credit|lending", "Wider credit support adds business volume"),
    (r"outlay|scheme|mission|\bfund\b|allocation|subsid", "Government funding supports orders and investment"),
    (r"\btax\b[^.]{0,60}(?:reduc|lower|exempt)|(?:reduc|lower|exempt)\w*[^.]{0,60}\btax\b|rebate", "Lower tax leaves more to spend or invest"),
]


def reason(text: str, signal: str) -> str:
    """One short reason why the announcement helps or hurts the sector's main names."""
    if signal == "Neutral":
        return "The direct effect is not clear yet"
    for rx, why in HURTS if signal == "Negative" else HELPS:
        if re.search(rx, text, re.I):
            return why
    return "Adverse wording; size not stated" if signal == "Negative" else "Supportive wording; size not stated"


def _rx(k):
    k = k.strip()
    return re.compile(r"\b" + re.escape(k) + (r"\b" if len(k) <= 6 else ""), 0 if k.isupper() else re.I)


def signals(text: str, cfg_path=None, per_sector=2) -> list[dict]:
    """A paragraph counts for a sector when it proposes something and is about that sector: it names it early, or more than
    once. Direction is read only from the sentences that name the sector."""
    cfg = json.loads((cfg_path or CFG).read_text())["sectors"]
    paras = [(n, re.sub(r"MAT credit|credit accumulation", "", p)) for n, p in split_paras(text) if len(p) > 60 and PROPOSES.search(p) and not TOTALS.search(p)]
    kws = {name: [_rx(k) for k in c["kw"]] for name, c in cfg.items()}
    shared = {rx.pattern: sum(1 for v in kws.values() if any(r.pattern == rx.pattern for r in v)) for v in kws.values() for rx in v}
    out = []
    for name, c in cfg.items():
        hits = []
        for n, p in paras:
            if c.get("skip") and re.search(c["skip"], p, re.I):
                continue
            found = [rx for rx in kws[name] if rx.search(p)]
            early = [rx for rx in found if rx.search(p[:150])]
            if len(found) < 2 and not any(rx.pattern.replace("\\b", "") not in WEAK for rx in early):
                continue
            own = " ".join(s for s in SENT.split(p) if any(rx.search(s) for rx in found))
            fit = sum(1 / shared[rx.pattern] for rx in found) + sum(1 / shared[rx.pattern] for rx in early)
            hits.append((fit + 0.1 * min(len(DATA.findall(own)), 3), n, p, own, re.compile("|".join(rx.pattern for rx in found), re.I)))
        if not hits:
            continue
        pos = sum(1 for h in hits if POS.search(h[3]))
        neg = sum(1 for h in hits if NEG.search(h[3]))
        sig = "Positive" if pos > neg else "Negative" if neg > pos else "Mixed" if pos else "Neutral"
        side = {"Positive": POS, "Negative": NEG}.get(sig)
        hits.sort(key=lambda t: (not (side and side.search(t[3])), -t[0]))  # the evidence shown must carry the call
        out.append({"sector": name, "index": c["index"], "mentions": len(hits), "pos": pos, "neg": neg, "signal": sig,
                    "core": c.get("core", []), "watch": c.get("watch", []), "net": pos - neg,
                    "top": [{"para": h[1], "text": gist(h[2], 260, h[4])} for h in hits[:per_sector]]})
        text = out[-1]["top"][0]["text"]
        out[-1].update(why=reason(text, sig), watch_why=c.get("watch_why", ""))
    return sorted(out, key=lambda x: -x["mentions"])
