"""Claude-written commentary. All numbers come from parsed data passed in the prompt."""
import json
import re

from . import agent, llm
from .metrics import as_prompt_table, fy, gdp_prompt_table, ratios

DEFAULT_MODEL = "claude-fable-5-2"
SECTION_KEYS = ["executive_summary", "fiscal_math", "borrowing", "receipts", "spending",
                "income_tax", "schemes", "sector_impact", "market_view", "faq", "what_to_watch"]
SPEECH_CAP = 150_000

SYSTEM = """You are a senior India macro and markets strategist writing a Union Budget report for \
clients and top management. Be precise, plain and concise. Use ONLY numbers given in the data or \
speech text; never invent figures. If data is missing, say so briefly. Rs crore unless stated. COMPARE YEARS ONLY IN NORMALISED TERMS: express every year-to-year comparison as % of nominal GDP and percentage-point (pp) change, using the % of GDP table, never as a change in rupee levels. Growth rates (%) and ratios or shares already in percent may be quoted as given. Quote rupee amounts only as reference alongside the % of GDP figure, never as the basis of a comparison. Label financial years in short form (FY26, FY27), never FY2025-26. Write like a human analyst. Use neutral sell-side language: no praise, blame or dramatic phrasing; state what the figures show and the risk to them. Every section is bullets: each line starts with "- ", one point per line, under 35 words, no paragraphs. Highlight sparingly: in at most one bullet out of three, put ** around the few words that carry the point (a phrase, never a lone figure). For faq use "Q: ..." then "A: ..." lines. Speech text marked not available means say that in one bullet for speech-dependent sections (income_tax, schemes, sector_impact); never guess its content. \
Return one JSON object only, no markdown fences."""

SPEC = {
    "executive_summary": "5-7 bullet-style sentences (use '- ' lines): headline takeaways and market read-through.",
    "fiscal_math": "Deficits vs previous BE and RE; consolidation path; quality of adjustment.",
    "borrowing": "Borrowing needs and read-through to G-sec yields, supply by tenor if data allows; mention special bonds/securities if present in data.",
    "receipts": "Tax vs non-tax, disinvestment, buoyancy-type observations.",
    "spending": "Capex vs revenue spending, interest burden, notable cuts or rises.",
    "income_tax": "Personal income tax changes announced (slabs, rebates, regime, deductions) from the speech, with who gains and consumption impact. If none found, say so.",
    "schemes": "Major schemes and announcements from the speech: 6-10 '- ' lines, each with what/why it matters.",
    "sector_impact": "Map to Nifty sectors: winners, losers, neutral, one line of reasoning each.",
    "faq": "5-6 plain-language Q&A pairs readers ask on budget day (format 'Q: ...' then 'A: ...' lines): e.g. is it good for markets, who gains from tax changes, what happens to bond yields and the rupee, is the deficit target credible, what is cheaper or costlier.",
    "what_to_watch": "5-6 '- ' lines: next triggers after the Budget (borrowing calendar, GST collections, RBI policy, Finance Bill changes, disinvestment progress, tax buoyancy data), each with why it matters.",
    "market_view": "Rates, INR and equities view. If user market levels are given, reference them; do not invent levels.",
}


def speech_text(path) -> str:
    import pdfplumber
    with pdfplumber.open(path) as pdf:
        t = "\n".join((p.extract_text() or "") for p in pdf.pages)
    return re.sub(r"[^\x00-\x7f]", " ", t)[:SPEECH_CAP]


def build_prompt(year: int, parsed: dict, bonds: dict | None, speech: str | None, market: dict | None) -> str:
    parts = [f"Budget year: {fy(year)}.", "## Budget at a Glance, normalised (% of nominal GDP)", gdp_prompt_table(parsed, year),
             "## Budget at a Glance, Rs crore (reference levels)", as_prompt_table(parsed, year),
             "## Ratios", json.dumps({k: (None if v is None else round(v, 4)) for k, v in ratios(parsed).items()})]
    if parsed.get("missing"):
        parts.append("Items not found in source: " + ", ".join(parsed["missing"]))
    if bonds:
        s = {c: v["hits"] for c, v in bonds.get("summary", {}).items() if v["hits"]}
        ex = [h["line"] for h in bonds.get("hits", [])[:15]]
        parts += ["## Special bond mentions (hit counts, sample lines)", json.dumps(s), "\n".join(ex)]
    parts.append("## User market levels\n" + (json.dumps(market) if market else "none given"))
    parts.append("## Budget speech text\n" + (speech or "not available"))
    parts.append("## Task\nReturn JSON with keys and guidance:\n" + json.dumps(SPEC, indent=1))
    return "\n\n".join(parts)


def parse_json(text: str) -> dict:
    text = text.strip()
    text = re.sub(r"^```(?:json)?|```$", "", text, flags=re.M).strip()
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        m = re.search(r"\{.*\}", text, re.S)
        return json.loads(m.group(0)) if m else {}


def check_numbers(sections: dict, prompt: str) -> list[str]:
    """Flag numbers in commentary absent from the prompt (possible invention)."""
    src = set(re.findall(r"\d[\d,]*(?:\.\d+)?", prompt.replace(",", "")))
    src |= {s.replace(",", "") for s in re.findall(r"\d[\d,]*(?:\.\d+)?", prompt)}
    warn = []
    for k, txt in sections.items():
        for n in re.findall(r"\d[\d,]*(?:\.\d+)?", str(txt)):
            n2 = n.replace(",", "")
            if len(n2) >= 3 and n2 not in src and not re.fullmatch(r"(19|20)\d\d", n2):
                warn.append(f"{k}: {n}")
    return warn


TOOL_NOTE = """

You may call tools, sparingly: list_datasets / get_dataset to read other stored parsed budget tables (earlier years, \
detail, expenditure, bonds) when the data above is not enough; web_search for current facts not in the data. If a \
dataset is not stored, say briefly that the document was not available. Treat web content as background; \
name the source in the text (e.g. 'per Reuters'). Numbers from tools are allowed, never invent any."""


def generate(year, parsed, api_key, bonds=None, speech=None, market=None,
             model=DEFAULT_MODEL, client=None, provider=llm.DEFAULT_PROVIDER, base_url="", max_tokens=None,
             tools=None) -> dict:
    """tools: agent.Toolbox or None. Falls back to single-shot if tool calling fails."""
    prompt = build_prompt(year, parsed, bonds, speech, market)
    warn, text = [], None
    if tools is not None:
        try:
            text = agent.complete(provider, api_key, model, SYSTEM + TOOL_NOTE, prompt, tools, max_tokens, base_url, client)
        except Exception as e:
            warn.append(f"Tool use unavailable, wrote without it: {str(e)[:200]}")
    if text is None:
        text = llm.complete(provider, api_key, model, SYSTEM, prompt, client=client, base_url=base_url, max_tokens=max_tokens)
    sections = {k: str(v) for k, v in parse_json(text).items() if k in SECTION_KEYS}
    src = prompt + "\n".join(tools.seen_text if tools else [])
    out = {"sections": sections, "warnings": warn + check_numbers(sections, src)}
    if tools is not None:
        out["sources"] = tools.sources
        out["datasets_used"] = sorted(set(tools.used))
        out["datasets_missing"] = sorted(set(tools.missing))
    return out
