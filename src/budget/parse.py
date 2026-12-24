"""Parse Budget at a Glance PDF into data/parsed/<year>.json."""
import json
import re
import sys
from pathlib import Path

import pdfplumber

ROOT = Path(__file__).resolve().parents[2]
NUM = re.compile(r"\(?-?[\d,]+(?:\.\d+)?\)?")
COLS = ["actual", "be", "re", "be_next"]
# July 2024 printed a fifth column, provisional actuals, between Revised Estimates and the new Budget Estimates.
PROVISIONAL = re.compile(r"Actuals\s+Budget\s+Revised\s+Provisional\s+Budget", re.I)


def to_num(tok: str):
    t = tok.replace(",", "")
    neg = t.startswith("(") or t.startswith("-")
    t = t.strip("()-")
    if not t:
        return None
    v = float(t)
    return -v if neg else v


def _clean(line: str) -> str:
    """Drop non-ASCII (bilingual PDF Hindi text) and collapse whitespace."""
    return re.sub(r"\s+", " ", re.sub(r"[^\x00-\x7f]", " ", line)).strip()


def _tail(label: str) -> str:
    """Bilingual rows leave ASCII junk before the English label: keep text after the last 'N.' marker."""
    parts = re.split(r"(?:^|\s)\d{1,2}\.\s*(?=[A-Za-z])", label)
    return parts[-1].strip() if len(parts) > 1 else label


ROW = re.compile(r"^(?:[\d.]+\s+)*(.*?)((?:\s+\(?-?[\d,]+(?:\.\d+)?\)?){2,})$")
_TOK = re.compile(r"^\(?-?[\d,]+(?:\.\d+)?\)?$")


class _NumOnly:
    """Line made only of 3+ numeric tokens (linear scan, no regex backtracking)."""
    @staticmethod
    def match(text):
        toks = text.split()
        return len(toks) >= 3 and all(_TOK.match(t) for t in toks)


NUMONLY = _NumOnly


def parse_lines(lines, items: dict) -> dict:
    """Match row labels to items; take the trailing numeric columns.

    Handles bilingual PDFs (non-ASCII stripped) and rows whose label wraps onto
    a line above the numbers (numeric-only line -> look back at prior labels).
    """
    pats = {k: re.compile(p, re.I) for k, p in items.items()}
    out = {}
    recent = []  # previous cleaned lines, nearest last
    lines = list(lines)
    provisional = any(PROVISIONAL.search(_clean(x)) for x in lines)

    def take(key, nums):
        if provisional and len(nums) == len(COLS) + 1:
            nums = nums[:-2] + nums[-1:]  # leave out the provisional actuals
        vals = nums[-len(COLS):]
        out[key] = dict(zip(COLS[-len(vals):], vals))

    for raw in lines:
        text = _clean(raw)
        if not text:
            continue
        if NUMONLY.match(text):
            nums = [to_num(t) for t in NUM.findall(text)]
            for prev in reversed(recent[-3:]):
                label = _tail(re.sub(r"^(?:[\d.]+\s+)+", "", prev))
                hit = next((k for k, pat in pats.items() if k not in out and pat.search(label)), None)
                if hit:
                    take(hit, nums)
                    break
        else:
            m = ROW.match(text)
            if m:
                label = _tail(re.sub(r"^(?:\([^)]*\)\s*|[\d.]+\s+)+", "", m.group(1).strip()))
                nums = [to_num(t) for t in NUM.findall(m.group(2))]
                for key, pat in pats.items():
                    if key not in out and (pat.search(label) or pat.search(m.group(1))):
                        take(key, nums)
                        break
        recent.append(text)
    return out


def pdf_lines(path: Path):
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            yield from (page.extract_text() or "").splitlines()


def xlsx_lines(path: Path):
    """Flatten Excel rows to text lines so the same row matcher is used."""
    import pandas as pd
    for df in pd.read_excel(path, sheet_name=None, header=None).values():
        for row in df.itertuples(index=False):
            cells = [str(c).strip() for c in row if str(c) not in ("nan", "")]
            if cells:
                yield " ".join(cells)


def parse_bag(path: Path, cfg_path: Path | None = None) -> dict:
    items = json.loads((cfg_path or ROOT / "configs" / "bag_items.json").read_text())["items"]
    lines = xlsx_lines(path) if path.suffix in (".xlsx", ".xls") else pdf_lines(path)
    lines = list(lines)
    data = parse_lines(lines, items)
    from . import gdp as _gdp
    gd = _gdp.extract(lines)
    missing = sorted(set(items) - set(data))
    return {"items": data, "missing": missing, "gdp": {str(k): v for k, v in gd.items()}}


def parse_year(year: int, raw_dir: Path | None = None, out_dir: Path | None = None) -> Path:
    d = (raw_dir or ROOT / "data" / "raw") / str(year)
    raw = next((d / f"bag.{e}" for e in ("xlsx", "pdf") if (d / f"bag.{e}").exists()), d / "bag.pdf")
    res = parse_bag(raw)
    res["source"] = raw.suffix.lstrip(".")
    res["year"] = year
    out = (out_dir or ROOT / "data" / "parsed")
    out.mkdir(parents=True, exist_ok=True)
    p = out / f"{year}.json"
    p.write_text(json.dumps(res, indent=2))
    if res["missing"]:
        print(f"WARN {year}: missing {res['missing']}", file=sys.stderr)
    return p


if __name__ == "__main__":
    print(parse_year(int(sys.argv[1])))
