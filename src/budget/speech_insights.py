"""Insights from the text of the Budget Speech: what it stresses, how that has shifted, what money it names,
and whether the allocations follow the words. Rule-based, so it needs no API key."""
import io
import random
import re
from collections import Counter

from . import analyst
from .analyst import inr
from .highlights import split_paras
from .metrics import fy
from .norm import short

# theme -> (words that signal it, ministries whose allocation funds it)
THEMES = {
    "Infrastructure and transport": (r"infrastructure|railways?|rail|roads?|highways?|freight|corridors?|ports?|waterways?|airports?|logistics|shipping|aviation",
                                     r"Railways|Road Transport|Ports, Shipping|Civil Aviation"),
    "Manufacturing and technology": (r"manufactur\w+|semiconductors?|electronics?|industr(?:y|ies|ial)|technolog\w+|AI|artificial intelligence|innovation|digital|textiles?",
                                     r"Electronics and Information|Heavy Industries|Promotion of Industry|Textiles|Science and Technology"),
    "Small firms, jobs and skills": (r"MSMEs?|small business\w*|entrepreneur\w*|start-?ups?|employment|jobs?|skill\w*|self-employed|artisans?",
                                     r"Micro, Small|Skill Development|Labour and Employment"),
    "Farms and villages": (r"agricultur\w+|farmers?|farming|farms?|crops?|rural|villages?|fisher\w*|fisheries|livestock|dairy|horticulture|irrigation",
                           r"Agriculture and Farmers|Agricultural Research|Rural Development|Fisheries|Animal Husbandry|Fertilisers"),
    "Health and education": (r"health\w*|hospitals?|medical|medicines?|education\w*|schools?|universit\w+|colleges?|students?|teachers?|AYUSH",
                             r"Health and Family|Health Research|School Education|Higher Education|Ayush"),
    "Energy and climate": (r"energy|power|solar|nuclear|electricity|renewable|green|climate|carbon|batter(?:y|ies)|hydrogen|coal|bio-?gas",
                           r"Ministry of Power|New and Renewable|Atomic Energy|Environment, Forests|Ministry of Coal"),
    "Cities, housing and water": (r"urban|cit(?:y|ies)|housing|houses?|metro|municipal\w*|sanitation|drinking water|sewage",
                                  r"Housing and Urban|Drinking Water"),
    "Women, youth and welfare": (r"women|woman|youth|yuva|girls?|divyang\w*|tribal|scheduled (?:castes?|tribes?)|senior citizens?|poor|garib|welfare|anganwadi",
                                 r"Women and Child|Social Justice|Tribal|Youth Affairs|Persons with Disabilities|Minority"),
    "Defence and security": (r"defence|armed forces|military|border|national security", r"^Defence Services|Capital Outlay on Defence"),
    "Finance and markets": (r"banks?|banking|bonds?|credit|insurance|NBFCs?|capital markets?|investors?|investments?|REITs?|InvITs?|securities", None),
    "Tax and compliance": (r"tax\w*|TDS|TCS|GST|customs|duty|duties|excise|cess|assessees?|returns?", None),
}
_RX = {k: re.compile(rf"\b(?:{w})\b", re.I) for k, (w, _) in THEMES.items()}
_RX["Manufacturing and technology"] = re.compile(_RX["Manufacturing and technology"].pattern.replace("|AI|", "|(?-i:AI)|"), re.I)
STOP = set("""a about above after again all also am an and any are as at be been being below between both but by can could did do does doing down
during each every few for from further had has have having he her here hers him his how i if in into is it its itself just may me more most must my no nor not
now of off on once one only or other our out over own per same shall she should so some such than that the their them then there these they this those through
to too two under until up upon very was we were what when where which while who whom why will with within without would you your
government budget india indian propose proposed proposal proposals proposes speaker hon ble honble sir madam august house year years crore lakh percent cent fy section act
provide provided providing provision new make made making making take taken set setting announce first second third three four five however various including
include existing current present used use using well many like need needs towards across based given high rate rates case period date april march february january
part number support ensure enable said therefore thereof respect amount certain specified person persons income sub-section measure value area process focus basic dedicated continue access enhance potential promote system
requirement sector scheme service iii available increase launch""".split())


def _words(paras):
    return re.findall(r"[A-Za-z][A-Za-z\-]+", " ".join(p for _, p in paras))


def theme_rates(text: str) -> dict:
    """Theme -> mentions per 1,000 words of the Speech (numbered paragraphs only, annexures left out)."""
    paras = split_paras(text)
    n = len(_words(paras))
    if n < 300:  # too short to compare
        return {}
    body = " ".join(p for _, p in paras)
    return {k: len(rx.findall(body)) / n * 1000 for k, rx in _RX.items()}


def _stem(k):
    """Fold plurals together; 'customs' and 'goods' are words of their own."""
    if k in ("customs", "goods") or not k.endswith("s") or k.endswith(("ss", "us", "is")) or len(k) < 5:
        return k
    return k[:-3] + "y" if k.endswith("ies") else k[:-1]


def terms(text: str):
    """(counts by word stem, stem -> the form the Speech uses most)."""
    out, form = Counter(), {}
    for w in (x.strip("-") for x in _words(split_paras(text))):
        k = _stem(w.lower())
        if len(k) < 3 or k in STOP or w.lower() in STOP or w.lower() + "s" in STOP:
            continue
        out[k] += 1
        form.setdefault(k, Counter())[w if w.isupper() else w.lower()] += 1
    return out, {k: c.most_common(1)[0][0] for k, c in form.items()}


def shifts(cur: str, prev: str, n=7, floor=5):
    """Words with the largest rise and fall in mentions per 1,000 words: [(word, change)]."""
    (a, fa), (b, fb) = terms(cur), terms(prev)
    na, nb = len(_words(split_paras(cur))), len(_words(split_paras(prev)))
    if min(na, nb) < 300:
        return [], []
    d = {w: a[w] / na * 1000 - b[w] / nb * 1000 for w in set(a) | set(b) if max(a[w], b[w]) >= floor}
    ranked = sorted(d.items(), key=lambda t: (-t[1], t[0]))
    name = lambda xs: [(fa.get(w) or fb[w], v) for w, v in xs]
    return name(x for x in ranked[:n] if x[1] > 0), name(x for x in ranked[::-1][:n] if x[1] < 0)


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
            name = _label(s, p)
            if v < 50 or not name:
                continue
            if not re.search(r"Rs|₹", s):
                s = re.sub(r"(?<![\d,.])(?=" + _AMT + ")", "Rs ", s)
            r = {"name": name, "crore": v, "text": analyst.third_person(re.sub(r"^\([a-z]\)\s*", "", s), 230), "para": no}
            if name not in best or v > best[name]["crore"]:
                best[name] = r
    return sorted(best.values(), key=lambda r: -r["crore"])[:n]


def words_and_money(cur: dict, prev: dict, ministries: list, total_growth: float | None) -> list[dict]:
    """For each theme with a budget line: change in emphasis next to change in allocation, BE over last year's RE."""
    out = []
    for k, (_, mins) in THEMES.items():
        ms = [m for m in ministries or [] if mins and re.search(mins, m["name"]) and m.get("be_next") and m.get("re")]
        if not ms or k not in cur or k not in prev:
            continue
        be, re_ = sum(m["be_next"] for m in ms), sum(m["re"] for m in ms)
        g, d = be / re_ - 1, cur[k] - prev[k]
        more, fast = d > 0, g > (total_growth or 0)
        read = ("Words and money up" if fast else "More words, slower money") if more else ("Quiet spending" if fast else "Slipping down the list")
        out.append({"theme": k, "cur": cur[k], "prev": prev[k], "change": d, "be": be, "growth": g, "read": read})
    return sorted(out, key=lambda r: -r["growth"])


def _font(size):
    from PIL import ImageFont
    for f in ("calibrib.ttf", "Carlito-Bold.ttf"):
        try:
            return ImageFont.truetype(f, size)
        except OSError:
            pass
    return ImageFont.load_default(size)


def word_cloud(text: str, size=(2100, 720), n=60) -> bytes | None:
    """PNG of the Speech's most used words, sized by frequency. The same speech always gives the same picture."""
    from PIL import Image, ImageDraw
    counts, form = terms(text)
    top = [(form[k], c) for k, c in counts.most_common(n)]
    if len(top) < 15:
        return None
    w, h = size
    im = Image.new("RGB", size, "white")
    d = ImageDraw.Draw(im)
    rnd, boxes = random.Random(7), []
    hi, lo = top[0][1], top[-1][1]
    colors = ["#1F3888", "#2457C5", "#C55A11", "#5B9BD5", "#7F8FB5"]
    for i, (word, c) in enumerate(top):
        px = int(44 + 130 * ((c - lo) / max(hi - lo, 1)) ** 0.7)
        f = _font(px)
        l, t, r, b = d.textbbox((0, 0), word, font=f)
        tw, th = r - l, b - t
        for step in range(900):  # widen the search outwards from the middle
            reach = step / 900
            x = int(w / 2 + rnd.uniform(-1, 1) * reach * w / 2 - tw / 2)
            y = int(h / 2 + rnd.uniform(-1, 1) * min(reach * 1.6, 1) * h / 2 - th / 2)
            box = (x - 9, y - 7, x + tw + 9, y + th + 7)
            if box[0] < 0 or box[1] < 0 or box[2] > w or box[3] > h:
                continue
            if all(box[2] < o[0] or box[0] > o[2] or box[3] < o[1] or box[1] > o[3] for o in boxes):
                boxes.append(box)
                d.text((x - l, y - t), word, font=f, fill=colors[0] if i < 4 else colors[i % len(colors)])
                break
    b = io.BytesIO()
    im.save(b, "PNG")
    return b.getvalue()


# ------------------------------------------------------------------ report section
def section(doc, year, speeches: dict, ministries=None, total_growth=None):
    """speeches: {year: text}. Needs this year's; last year's adds the comparisons."""
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Inches, RGBColor

    from . import design
    from .nchart import Chart, insert
    from .report_market import bullet, headline, join_and, lcf, tbl
    rates = {y: r for y, t in sorted((speeches or {}).items()) if t and (r := theme_rates(t))}
    if year not in rates:
        return
    text, cur, prev = speeches[year], rates[year], rates.get(year - 1)
    C, P = fy(year), fy(year - 1)
    src = "Source: Union Budget Speech; staff analysis. "
    doc.add_heading("What the Speech Says", 1)
    png = word_cloud(text)
    if png:
        design.exhibit(doc, f"The {C} Speech in words")
        doc.add_picture(io.BytesIO(png), width=Inches(design.W - 0.2))
        p = doc.paragraphs[-1]
        p.alignment, p.paragraph_format.keep_with_next = WD_ALIGN_PARAGRAPH.CENTER, True
        p._p.xpath(".//wp:docPr")[0].set("descr", f"Word cloud of the {C} Budget Speech")
        design.source(doc, src + "Larger words are used more often.")
    order = sorted((k for k in cur if k != "Tax and compliance"), key=lambda k: -cur[k])
    asks = money(text)
    pairs = words_and_money(cur, prev or {}, ministries, total_growth)
    if prev:
        up = max(order, key=lambda k: cur[k] - prev[k])
        down = min(order, key=lambda k: cur[k] - prev[k])
        headline(doc, f"{up} gains the most airtime; {lcf(down)} loses the most")
        bullet(doc, f"{up} comes up {cur[up]:.1f} times per 1,000 words, against {prev[up]:.1f} in the {P} Speech. {down} moves to {cur[down]:.1f} from {prev[down]:.1f}.")
    else:
        headline(doc, f"Beyond tax, the Speech dwells most on {join_and(lcf(k) for k in order[:2])}")
    if asks:
        a = asks[0]
        bullet(doc, f"The largest single outlay named is Rs {inr(a['crore'])} crore, for the {a['name']}.")
    for want, line in (("More words, slower money", "gets more words this year, but its allocation grows more slowly than total spending"),
                       ("Quiet spending", "gets fewer words, yet its allocation grows faster than total spending")):
        hit = [r for r in pairs if r["read"] == want]
        if hit:
            r = max(hit, key=lambda r: abs(r["change"]) if want.startswith("More") else r["growth"])
            bullet(doc, f"{r['theme']} {line} ({r['growth'] * 100:+.1f}% over RE-{P}).")
    ser = [(C, [round(cur[k], 2) for k in order], "1F3888")]
    if prev:
        ser.append((P, [round(prev[k], 2) for k in order], "9DC3E6"))
    insert(doc, Chart("barh", order, ser, "What the Speech talks about (mentions per 1,000 words)", "0.0", height=4.2 if prev else None,
                      note=src + "Counts theme words in the numbered paragraphs. Tax is left out because Part B is about little else."))
    if prev:
        rise, fall = shifts(text, speeches[year - 1])
        if rise and fall:
            both = rise + fall[::-1]
            insert(doc, Chart("barh", [w for w, _ in both], [("Change", [round(v, 2) for _, v in both], None)], f"Words that rose and fell, {C} against {P} (change in mentions per 1,000 words)",
                              "+0.0;-0.0", pcolors=["1F3888" if v > 0 else "C55A11" for _, v in both], height=3.8, note=src + "Words used at least five times in either Speech."))
    yrs = sorted(rates)[-8:]
    if len(yrs) >= 3:
        t = tbl(doc, ["Mentions per 1,000 words"] + [fy(y) for y in yrs], [[k] + [f"{rates[y][k]:.1f}" for y in yrs] for k in order],
                widths=[150] + [354 / len(yrs)] * len(yrs), title="How the emphasis has moved", src=src + "Darker cells = more mentions within the theme's own row.")
        for row, k in zip(t.rows[1:], order):
            vals = [rates[y][k] for y in yrs]
            lo, hi = min(vals), max(vals)
            for c, v in zip(row.cells[1:], vals):
                x = 0 if hi == lo else (v - lo) / (hi - lo)
                design.shade(c, "".join(f"{round(a + (b - a) * x):02X}" for a, b in zip((247, 250, 254), (95, 139, 212))))
                if x > 0.8:
                    for r in c.paragraphs[0].runs:
                        r.bold, r.font.color.rgb = True, RGBColor(255, 255, 255)
    if pairs:
        tbl(doc, ["Theme", f"Mentions, {P}", f"Mentions, {C}", f"BE-{C}, Rs crore", f"BE-{C} over RE-{P}", "Read"],
            [[r["theme"], f"{r['prev']:.1f}", f"{r['cur']:.1f}", inr(r["be"]), f"{r['growth'] * 100:+.1f}%", r["read"]] for r in pairs],
            widths=[140, 58, 58, 72, 66, 110], left_cols=(0, 5), title="Do the words match the money?",
            src="Source: Union Budget Speech; Expenditure Profile, Statement 3; staff analysis. Mentions are per 1,000 words. Allocation = the main ministries for each theme. "
                + (f"Money counts as up when it grows faster than total expenditure ({total_growth * 100:.1f}%)." if total_growth is not None else "Money counts as up when the allocation rises."))
    if asks:
        insert(doc, Chart("barh", [short(a["name"], 44) for a in asks], [("Rs crore", [a["crore"] for a in asks], "2457C5")], "Outlays named in the Speech (Rs crore)", "#,##0",
                          note=src + "Some run over several years; see the table."))
        t = tbl(doc, ["Announcement", "Rs crore", "What the Speech says", "Para"], [[a["name"], inr(a["crore"]), a["text"], a["para"]] for a in asks],
                widths=[125, 54, 295, 30], left_cols=(0, 2), title="The money behind the announcements", src=src + "Fiscal totals and tax limits are left out. Para = paragraph of the Speech.")
        for row in t.rows[1:]:
            row.cells[2].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT


