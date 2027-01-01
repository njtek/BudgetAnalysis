"""End to end: fetch/parse years, commentary, docx + pptx + xlsx bytes."""
import io
import json
from pathlib import Path

from . import agent, persist, bonds, cga, commentary, llm, detail, docyear, excel, fetch, highlights, live_market, markets, parse, quality, report, sectors, slides

ROOT = Path(__file__).resolve().parents[2]


def save_uploads(year: int, data: Path, uploads: dict | None) -> None:
    """Write uploaded documents to data/raw/<year>, refusing one from another Budget year."""
    raw = data / "raw" / str(year)
    raw.mkdir(parents=True, exist_ok=True)
    for key, (name, blob) in (uploads or {}).items():
        new = raw / f"new_{key}{Path(name).suffix.lower()}"
        new.write_bytes(blob)
        why = docyear.mismatch(new, key, year)
        if why:
            new.unlink()
            raise RuntimeError(f"Uploaded {name} does not fit Budget {year}: {why}. Pick the matching year or file.")
        for old in raw.glob(f"{key}.*"):
            old.unlink()
        new.rename(raw / f"{key}{new.suffix}")


def ensure_year(year: int, current_year: int, data: Path, uploads: dict | None = None, store=None) -> dict:
    """Parsed BAG for a year: the uploaded file if any, else cached JSON, else fetch then parse."""
    save_uploads(year, data, uploads)
    fresh = "bag" in (uploads or {})
    for base in () if fresh else (data, ROOT / "data"):  # temp cache first, then data bundled in the repo
        pj = base / "parsed" / f"{year}.json"
        if pj.exists():
            return json.loads(pj.read_text())
    if store and not fresh:  # saved earlier on the data branch
        persist.pull(store, year, data / "parsed")
        pj = data / "parsed" / f"{year}.json"
        if pj.exists():
            return json.loads(pj.read_text())
    raw = data / "raw" / str(year)
    if not any((raw / f"bag.{e}").exists() for e in ("pdf", "xlsx")):
        fetch.fetch_year(year, current_year, raw_dir=data / "raw", only=["bag", "speech"])
    if not any((raw / f"bag.{e}").exists() for e in ("pdf", "xlsx")):
        raise RuntimeError(
            f"Budget at a Glance for FY{year} is not available yet (not released, or indiabudget.gov.in blocks this server). "
            f"Upload the Budget at a Glance PDF for {year} in Settings and run again.")
    out = parse.parse_year(year, data / "raw", data / "parsed")
    if store:
        persist.push(store, year, data / "parsed")
    return json.loads(out.read_text())


def ensure_detail_docs(year: int, current_year: int, data: Path) -> list[str]:
    """Try the site for any Receipt Budget / Annex 14 / Expenditure Profile PDF still missing.
    Returns notes about documents that are unavailable (the report then skips those sections)."""
    raw = data / "raw" / str(year)
    raw.mkdir(parents=True, exist_ok=True)
    have = detail.load(year, data)
    need = [k for k, marker in (("receipt", "taxlines"), ("annex14", "redemptions"), ("expenditure_profile", "ministries"))
            if marker not in have and not (raw / f"{k}.pdf").exists()]
    if need:
        try:
            fetch.fetch_year(year, current_year, raw_dir=data / "raw", only=need)
        except Exception:
            pass
    return [f"{k} PDF not available for FY{year}: related report sections skipped" for k in need if not (raw / f"{k}.pdf").exists()]


def speech_path(year: int, data: Path):
    p = data / "raw" / str(year) / "speech.pdf"
    return p if p.exists() else None


def bundled_speech(year: int, data: Path) -> str | None:
    """Speech text saved in the repo (data/speech/<year>.txt), so the hosted app needs no download."""
    for base in (data, ROOT / "data"):
        p = base / "speech" / f"{year}.txt"
        if p.exists() and p.stat().st_size > 0:
            return p.read_text(errors="ignore")[:commentary.SPEECH_CAP]
    return None


def run(year: int, compare_years: list[int], api_key: str | None, market: dict | None = None,
        model: str = commentary.DEFAULT_MODEL, data: Path | None = None,
        uploads: dict | None = None, client=None, speech_text: str | None = None,
        provider: str = "anthropic", base_url: str = "", store=None, max_tokens: int | None = None,
        use_tools: bool = True, search_keys: dict | None = None, live: bool = True, gdp_series: str = "new") -> dict:
    data = data or ROOT / "data"
    detail.set_series(gdp_series)  # "new": MoSPI 2022-23 base; "budget": GDP as each Budget prints it
    by_year, skipped = {}, []
    latest = fetch.budget_year()
    if store:  # data saved by the yearly auto-fetch job (parsed JSON incl. detail, speech text)
        for y in {year, *compare_years}:
            if store.readonly and y != latest and (ROOT / "data" / "parsed" / f"{y}.json").exists():
                continue  # older years ship with the app
            persist.pull(store, y, data / "parsed", refresh=y == latest)
        for y in {year, *compare_years}:  # earlier speeches feed the "what changed" charts
            persist.pull_speech(store, y, data)
        persist.pull_accounts(store, data / "parsed")
    for y in sorted({year, *compare_years}):
        try:
            by_year[y] = ensure_year(y, latest, data, uploads if y == year else None, store)
        except Exception as e:
            if y == year:
                raise  # selected year is required; others are comparison only
            skipped.append(f"FY{y} comparison skipped: {e}")
    cleaned = {y: quality.clean(p) for y, p in by_year.items()}
    notes = skipped + [n for _, ns in cleaned.values() for n in ns]
    notes += quality.continuity(by_year[year], by_year.get(year - 1))
    by_year = {y: c for y, (c, _) in cleaned.items()}
    # Latest-data rule: for each FY the newest budget's GDP footnote wins; bundled config fills gaps.
    newest = {}
    for y in sorted(by_year):
        newest.update({int(k): v for k, v in by_year[y].get("gdp", {}).items()})
    detail.set_gdp(newest)
    gt = detail.gdp_table()
    for y, p in by_year.items():
        g = gt
        cols = {"actual": y - 2, "be": y - 1, "re": y - 1, "be_next": y}
        d = {c: g[f] for c, f in cols.items() if f in g}
        if d:
            p["items"]["gdp"] = d
    parsed = by_year[year]
    sp = speech_path(year, data)
    speech = speech_text or (commentary.speech_text(sp) if sp else None) or bundled_speech(year, data)
    if not speech:
        notes.append(f"Budget Speech for FY{year} not loaded: personal tax, cheaper/costlier, market proposals and sector read-through are left out. Upload it in Settings.")
    speeches = {y: t for y in by_year if y < year and (t := bundled_speech(y, data))}
    if speech:
        speeches[year] = speech
    bd = None
    if (data / "raw" / str(year)).exists():
        bd = bonds.scan_year(data / "raw" / str(year))
    com = {"sections": {}, "warnings": []}
    if api_key or client:
        try:
            tb = agent.Toolbox([data, ROOT / "data"], store, provider, api_key or "", search_keys, model) if use_tools else None
            com = commentary.generate(year, parsed, api_key, bd, speech, market, model, client, provider, base_url,
                                      max_tokens, tb)
            for n in com.get("datasets_missing", []):
                notes.append(f"Model asked for {n}: not stored. Upload that document to add it.")
        except Exception as e:  # report still builds without commentary
            msg = f"Commentary skipped: {e}"
            com["warnings"].append(msg)
            notes.append(msg)
    hl = highlights.extract(speech) if speech else None
    notes += ensure_detail_docs(year, latest, data)
    det = detail.load(year, data)
    extras = highlights.reader_extras(speech) if speech else None
    if extras is not None:
        extras["fiscal_pct"] = highlights.debt_gdp(speech)
    sect = sectors.signals(speech) if speech else None
    mrows = markets.scan(speech) if speech else []
    dets = {y: detail.load(y, data) for y in sorted(by_year) if y != year}
    moved = None
    if live:
        try:
            moved = live_market.fetch(year)
        except Exception as e:  # a changed feed must not stop the report
            notes.append(f"Market prices not loaded: {type(e).__name__}. Figures typed in the form are used instead.")
    doc = report.build(year, parsed, com, by_year, market, com["warnings"], hl, det, bd, extras, sect, dets, speech, mrows, speeches, moved)
    if store:  # save detail/bonds/expenditure JSON made this run
        for y in by_year:
            persist.push(store, y, data / "parsed")
    wb = excel.build_workbook(by_year, details={**dets, year: det}, accounts=cga.load(data / "parsed", ROOT / "data" / "parsed"))
    xb = io.BytesIO(); wb.save(xb)
    try:
        deck = slides.to_bytes(slides.build(year, parsed, by_year, det, dets, speech, hl, mrows, sect, market, com["sections"], speeches, moved))
    except Exception as e:  # the Word and Excel files must still reach the reader
        deck = None
        notes.append(f"PowerPoint skipped: {type(e).__name__}: {e}")
    return {"pptx": deck, "docx": report.to_bytes(doc), "xlsx": xb.getvalue(), "commentary": com, "parsed": parsed, "quality_notes": notes,
            "diagnostics": {"missing": parsed.get("missing", []), "number_checks": com["warnings"], "quality": notes,
                            "sections_without_commentary": [] if com["sections"] else ["all commentary sections (no API key)"]}}


if __name__ == "__main__":
    import os
    import sys
    yr = int(sys.argv[1])
    older = [int(a) for a in sys.argv[2:]] or list(range(yr - 12, yr))
    prov, key = llm.detect(llm.env_get)
    res = run(yr, older, key or None, model=os.environ.get("OPENAI_COMPAT_MODEL") or llm.default_model(prov),
              provider=prov, base_url=os.environ.get("OPENAI_COMPAT_BASE_URL", ""))
    out = ROOT / "data" / "out"
    out.mkdir(parents=True, exist_ok=True)
    (out / f"budget_{yr}.docx").write_bytes(res["docx"])
    (out / f"budget_{yr}.xlsx").write_bytes(res["xlsx"])
    if res["pptx"]:
        (out / f"budget_{yr}.pptx").write_bytes(res["pptx"])
    print("wrote", out, "quality notes:", len(res["quality_notes"]), "warnings:", res["commentary"]["warnings"][:5])
