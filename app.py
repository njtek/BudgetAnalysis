"""Streamlit UI: pick year, enter market levels, generate Word report, PowerPoint and Excel."""
import os
import sys
import tempfile
import threading
import time
import uuid
from pathlib import Path

import streamlit as st

sys.path.insert(0, str(Path(__file__).parent / "src"))
from budget import auth, browser_store, fetch, llm, persist, pipeline  # noqa: E402
from streamlit_js_eval import streamlit_js_eval  # noqa: E402

st.set_page_config(page_title="Union Budget Analysis", layout="centered")


def _secret(name, default=""):
    try:
        return st.secrets[name]
    except Exception:
        return os.environ.get(name, default)


def _gate() -> str:
    """Login + allowlist. Returns 'owner' or 'user'; stops the app otherwise. Fails closed."""
    if os.environ.get("BUDGET_LOCAL") == "1":  # local dev only
        return "owner"
    owner, allowed = _secret("OWNER_EMAIL"), _secret("ALLOWED_EMAILS")
    if not owner:
        st.error("App not configured: set OWNER_EMAIL and ALLOWED_EMAILS in Secrets (see DEPLOY.md).")
        st.stop()
    if not getattr(st.user, "is_logged_in", False):
        st.title("Union Budget Analysis")
        st.write("Sign in with an authorised account.")
        st.button("Sign in", on_click=st.login, type="primary")
        st.stop()
    r = auth.role(getattr(st.user, "email", None), owner, allowed)
    if r == "denied":
        st.error("This account is not authorised. Ask the owner to add your email.")
        st.button("Sign out", on_click=st.logout)
        st.stop()
    return r


ROLE = _gate()
if getattr(st.user, "is_logged_in", False):
    st.sidebar.write(f"{st.user.email} ({ROLE})")
    st.sidebar.button("Sign out", on_click=st.logout)
st.title("Union Budget Analysis")
st.caption("Pick the Budget by its Feb presentation year, e.g. Budget 2026 = FY27.")

DATA = Path(tempfile.gettempdir()) / "budget_data"
STORE = persist.make(_secret("GITHUB_TOKEN") if ROLE == "owner" else "") or persist.PublicStore()
LATEST = fetch.budget_year()  # moves to the new Budget on 1 Feb, India time


@st.cache_data(ttl=300, show_spinner=False)
def _ready(y: int) -> bool:
    return persist.ready(persist.PublicStore(), y, [DATA, pipeline.ROOT / "data"])


result_box = st.container()  # report result renders at the top, always in view
with st.form("inputs"):
    st.subheader("Report inputs")
    _have = sorted(int(p.stem) for p in (Path(__file__).parent / "data" / "parsed").glob("[0-9][0-9][0-9][0-9].json"))
    _years = sorted(set(_have) | set(range(2015, LATEST + 1)), reverse=True)
    _first = next((i for i, y in enumerate(_years) if _ready(y)), 0)  # newest Budget that has data
    if _first:
        st.info(f"Budget {_years[0]} is not loaded yet. It is picked up automatically once published on 1 Feb "
                "(usually by afternoon). To use it sooner, select it and upload its PDFs in Settings.")
    year = st.selectbox("Budget year", _years, index=_first, format_func=lambda y: f"Budget {y} (FY{(y + 1) % 100:02d})")
    older = st.multiselect("Older years for trend charts", list(range(year - 1, year - 13, -1)), default=list(range(year - 1, year - 7, -1)))
    gdp_series = st.radio("GDP for % of GDP ratios", ["new", "budget"], horizontal=True,
                          format_func=lambda x: "MoSPI 2022-23 base (new series)" if x == "new" else "As printed in each Budget (2011-12 base)")
    st.markdown("**Market levels at the Budget (optional)**")
    c1, c2, c3 = st.columns(3)
    g10 = c1.text_input("10Y G-sec yield %")
    usd = c2.text_input("USD/INR")
    nifty = c3.text_input("Nifty 50")
    st.markdown("**Budget-day reaction (optional)**")
    d1, d2, d3, d4 = st.columns(4)
    sx = d1.text_input("Sensex change %")
    nf = d2.text_input("Nifty change %")
    yb = d3.text_input("10Y yield change bps")
    fx = d4.text_input("USD/INR change %")
    st.markdown("**Market expectations before the Budget (optional, used to judge the bond-market read)**")
    e1, e2, e3 = st.columns(3)
    efd = e1.text_input("Expected fiscal deficit, % of GDP")
    egr = e2.text_input("Expected gross borrowing, Rs lakh cr")
    enb = e3.text_input("Expected net borrowing, Rs lakh cr")
    submitted = st.form_submit_button("Generate report", type="primary")
market = {k: v for k, v in {"10Y G-sec yield %": g10, "USD/INR": usd, "Nifty 50": nifty,
                            "Budget-day change: Sensex %": sx, "Budget-day change: Nifty %": nf,
                            "Budget-day change: 10Y yield bps": yb, "Budget-day change: USD/INR %": fx,
                            "Expected: Fiscal deficit % of GDP": efd, "Expected: Gross borrowing Rs lakh cr": egr,
                            "Expected: Net borrowing Rs lakh cr": enb}.items() if v.strip()}

with st.expander("Settings"):
    # Only the owner may use keys stored in Secrets/env. Others enter their own.
    # Their settings can be remembered in their own browser (localStorage), never on the server.
    def _get(name):
        return _secret(name) if ROLE == "owner" else ""
    det, key = llm.detect(_get)
    names = list(llm.PROVIDERS)
    skey = browser_store.storage_key(getattr(st.user, "email", "") if getattr(st.user, "is_logged_in", False) else "local")
    raw = streamlit_js_eval(js_expressions=browser_store.js_get(skey), key="ls_load")
    if raw is not None and not st.session_state.get("ls_applied"):
        saved = browser_store.loads(raw)
        st.session_state["ls_applied"] = True
        st.session_state["ls_saved"] = saved
        if saved.get("provider") in names:
            st.session_state["ai_provider"] = saved["provider"]
        for k, w in (("key", "ai_key"), ("base_url", "ai_url"), ("model", "ai_model")):
            if saved.get(k):
                st.session_state[w] = saved[k]
        st.rerun()
    st.session_state.setdefault("ai_provider", det)
    provider = st.selectbox("AI provider", names, key="ai_provider",
                            format_func=lambda p: llm.PROVIDERS[p]["label"])
    own_key = not _get(llm.PROVIDERS[provider]["env"])
    key = _get(llm.PROVIDERS[provider]["env"]) or st.text_input(
        f"{llm.PROVIDERS[provider]['label']} API key (your own)", type="password", key="ai_key")
    base_url = ""
    dm = llm.default_model(provider)
    if provider == "compat":
        preset = st.selectbox("Preset", ["(custom)"] + list(llm.COMPAT_PRESETS))
        pu, pm = llm.COMPAT_PRESETS.get(preset, ("", ""))
        st.session_state.setdefault("ai_url", _get("OPENAI_COMPAT_BASE_URL") or pu)
        base_url = st.text_input("Base URL", key="ai_url")
        dm = _get("OPENAI_COMPAT_MODEL") or pm
    if st.session_state.get("ai_model") and st.session_state.get("ls_saved", {}).get("provider") == provider:
        dm = st.session_state["ai_model"]
    mk = f"models_{provider}_{base_url}"
    if key and st.button("Fetch available models"):
        st.session_state[mk] = llm.list_models(provider, key, base_url)
        if not st.session_state[mk]:
            st.warning("Could not fetch models; type the name instead.")
    found = st.session_state.get(mk) or []
    if found:
        model = st.selectbox("Model", found, index=found.index(dm) if dm in found else 0, key=f"sel_{mk}")
    else:
        model = st.text_input("Model", dm, key=f"model_{provider}_{dm}")
    model = model or dm
    mt = None
    if provider == "compat":
        mt = int(st.number_input("Max tokens (lower if your plan caps it)", 1000, 128000,
                                 int(_get("OPENAI_COMPAT_MAX_TOKENS") or 16000), step=1000))
    use_tools = st.checkbox("Let the AI read stored budget data and search the web", value=True, key="ai_tools")
    tk = st.text_input("Search API key, Tavily (optional; Claude/OpenAI/Gemini search without it)", type="password", key="tavily_key")
    search_keys = {"tavily": tk or _get("TAVILY_API_KEY"), "brave": _get("BRAVE_API_KEY")}
    if own_key:
        remember = st.checkbox("Remember on this device (stored in this browser only, never on the server)",
                               value=True, key="ai_remember")
        cur = {"provider": provider, "key": key, "base_url": base_url, "model": model}
        n = st.session_state.get("ls_n", 0)
        known = st.session_state.get("ls_saved", {})
        def _forget():
            st.session_state.update(ai_key="", ls_n=n + 1, ls_saved={},
                                    ls_js=(browser_store.js_remove(skey), f"ls_op_{n}"))
            st.session_state.pop("ai_model", None)
        if st.button("Forget saved settings", on_click=_forget):
            pass
        elif remember and key:
            if browser_store.loads(browser_store.dumps(cur)) != known:
                st.session_state["ls_n"] = n + 1
                st.session_state["ls_saved"] = browser_store.loads(browser_store.dumps(cur))
                st.session_state["ls_js"] = (browser_store.js_set(skey, cur), f"ls_op_{n}")
        elif not remember and known:
            st.session_state["ls_n"] = n + 1
            st.session_state["ls_saved"] = {}
            st.session_state["ls_js"] = (browser_store.js_remove(skey), f"ls_op_{n}")
    if st.session_state.get("ls_js"):  # keep the pending browser write mounted until it has run
        streamlit_js_eval(js_expressions=st.session_state["ls_js"][0], key=st.session_state["ls_js"][1])
    st.caption("If the site cannot be reached, upload the PDFs for the selected year.")
    bag = st.file_uploader("Budget at a Glance PDF", type=["pdf", "xlsx"])
    speech = st.file_uploader("Budget Speech PDF", type=["pdf"])
    rcpt = st.file_uploader("Receipt Budget PDF (allrec.pdf, optional)", type=["pdf"])
    ann14 = st.file_uploader("Receipt Budget Annexure 14 PDF (optional)", type=["pdf"])
    expp = st.file_uploader("Expenditure Profile PDF (optional)", type=["pdf"])

@st.cache_resource
def _jobs() -> dict:
    return {}  # job id -> {"status", "res", "err", "t0"}; lives on the server, survives page/session resets


def _start_job(kwargs) -> str:
    jid = uuid.uuid4().hex[:12]
    job = {"status": "running", "res": None, "err": None, "t0": time.time()}
    _jobs()[jid] = job

    def work():
        try:
            job["res"] = pipeline.run(**kwargs)
            job["status"] = "done"
        except Exception as e:  # shown to the user, never silent
            job["err"] = f"{type(e).__name__}: {e}"
            job["status"] = "failed"
    threading.Thread(target=work, daemon=True).start()
    return jid


if submitted:
    uploads = {}
    if bag:
        uploads["bag"] = (bag.name, bag.getvalue())
    if speech:
        uploads["speech"] = (speech.name, speech.getvalue())
    for k, f in (("receipt", rcpt), ("annex14", ann14), ("expenditure_profile", expp)):
        if f:
            uploads[k] = (f.name, f.getvalue())
    jid = _start_job(dict(
        year=year, compare_years=older, api_key=key or None, market=market or None, model=model, provider=provider,
        base_url=base_url, max_tokens=mt, use_tools=use_tools, search_keys=search_keys, gdp_series=gdp_series,
        data=DATA, uploads=uploads or None,
        store=STORE))
    st.session_state["job"] = jid
    st.session_state["job_year"] = year
    st.session_state["job_nokey"] = not key
    st.query_params["job"] = jid  # lets a reloaded page find the running/finished report


@st.fragment(run_every=3)
def _show_job(jid):
    job = _jobs().get(jid)
    if job is None:
        st.warning("That report is no longer on the server (app restarted). Generate it again.")
        return
    if job["status"] == "running":
        st.info(f"Working on the report... {int(time.time() - job['t0'])}s. This page updates by itself; "
                "you can also reload it.")
        if st.session_state.get("job_nokey"):
            st.caption("No API key: the report will have tables and charts but no commentary.")
        return
    if job["status"] == "failed":
        st.error(f"Failed: {job['err']}")
        return
    st.rerun()  # done: leave the fragment and draw the buttons in a normal run


jid = st.session_state.get("job") or st.query_params.get("job")
job = _jobs().get(jid) if jid else None
with result_box:
    if jid and (job is None or job["status"] != "done"):
        _show_job(jid)
    elif job:
        res = job["res"]
        ry = st.session_state.get("job_year", year)
        st.success("Report ready.")
        st.download_button("Download Word report", res["docx"], f"budget_{ry}.docx",
                           "application/vnd.openxmlformats-officedocument.wordprocessingml.document", key="dl_docx")
        if res.get("pptx"):
            st.download_button("Download PowerPoint", res["pptx"], f"budget_{ry}.pptx",
                               "application/vnd.openxmlformats-officedocument.presentationml.presentation", key="dl_pptx")
        st.download_button("Download Excel", res["xlsx"], f"budget_{ry}.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_xlsx")
        try:
            dg = res.get("diagnostics", {})
            j = lambda k: ", ".join(str(x) for x in dg.get(k, [])) or "none"
            with st.expander("Run notes (not in the report)"):
                st.write("Items not found in source:", j("missing"))
                st.write("Numbers to verify in commentary:", j("number_checks"))
                st.write("Data checks:", j("quality"))
                st.write("Sections without commentary:", j("sections_without_commentary"))
        except Exception as e:
            st.caption(f"Run notes unavailable: {e}")
