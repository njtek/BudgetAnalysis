# BudgetAnalysis
Analyses the Indian Union Budget and produces a Word report (tables, charts, commentary), a PowerPoint deck and an Excel workbook.

**App: https://budgetanalysis.streamlit.app**

## Use the app
1. **Get access.** The app is private. Ask the owner to add your Google email to the allowlist.
2. **Sign in** with that Google account.
3. **Settings → add your own AI key.** Pick a provider (Anthropic, OpenAI, Gemini, or any OpenAI-compatible one such as Sarvam: base URL `https://api.sarvam.ai/v2`, model `sarvam-105b`) and paste your key. It is used for your session only, never saved or logged. No key = report without commentary.
4. **Pick the Budget year** (2025 = FY26, Budget of 1 Feb 2025) and older years for trends. Optionally enter market levels and Budget-day reactions.
5. **If the Budget site cannot be reached**, upload the Budget at a Glance and Speech PDFs for that year (Settings).
6. Click **Generate report**, then download the **Word**, **PowerPoint** and **Excel** files.
   Brand the Word file: click the logo box on the cover to pick your logo, and type your brand name once over `[Your brand name]`; Word repeats it in every header.

## Run locally
`pip install -r requirements.txt && BUDGET_LOCAL=1 streamlit run app.py` (`BUDGET_LOCAL=1` skips login; keys from env or typed in Settings: `ANTHROPIC_API_KEY`, `OPENAI_API_KEY`, `GEMINI_API_KEY`, or `OPENAI_COMPAT_API_KEY` + `_BASE_URL` + `_MODEL`).

## Owner / deploy
See [DEPLOY.md](DEPLOY.md) (Streamlit Cloud, Secrets, Google login, allowlist). Design: [PLAN.md](PLAN.md), [docs/design.md](docs/design.md).

## Extra documents
Receipt Budget (`allrec.pdf`), its Annexure 14 (`annex14.pdf`) and the Expenditure Profile can be fetched or uploaded in Settings. They add cess/surcharge, GST compensation cess, State-wise devolution, debt maturity, arrears and tax-expenditure sections. Parsers: `receipts_extra.py`; report: `report_extra.py`. Each budget revises the prior two years, so newer documents override stored figures.

## GDP series
% of GDP ratios use MoSPI's 2022-23 base series by default (back series to 2021-22, current series after; `configs/gdp_nas.json`, `nas.py`). A year MoSPI has not estimated yet takes the Budget's own nominal growth on MoSPI's latest level. The GDP each Budget prints (2011-12 base, `configs/gdp.json`) stays as the "budget" series: pick it in the app, or `detail.set_series("budget")`. The report's "New GDP Series" section and the Excel `GDP Series` sheet compare the two and show GVA sector shares; `configs/gdp_old_vs_new.json` holds MoSPI's own industry comparison of the two bases (press note of 27 Feb 2026).
Refresh after a MoSPI release: `PYTHONPATH=src python -m budget.nas` reads the `mospi-nas/` pages from the public data branch of njtek/india-open-data.

## PowerPoint deck
Up to 23 dense slides in the report's colours: charts and tables, icon cards with the analysis, and a one-line reading at the foot (`slides.py`, `pptx_kit.py`; icons from Lucide, ISC licence). Charts are editable. A slide is left out when its data is missing.
To brand it, open **Insert > Header & Footer**, type your brand name in **Footer** and click **Apply to All**; it changes on every slide, the cover included. The same box edits the Budget name (**Date and time > Fixed**) and the slide number. On the cover, click the box at top right to add a logo. AI commentary goes in the speaker notes.

## Excel workbook
The Cover sheet links to every sheet; each sheet links back and jumps to a Budget year. Besides Budget at a Glance it has Revenue, Receipts Trend, Cesses, Expenditure, Major Items (with % of GDP over time, `major.py`), Deficit Financing and Debt Trend (`deficit.py`; the debt chart is printed from Budget FY27), Ministries, Schemes and States, built from `data/parsed/<year>_detail.json` (`excel_detail.py`). A sheet or year with no stored data is left out.

**CGA sheets.** `CGA vs Budget` tests the Budget's growth for the running year against the monthly accounts from cga.nic.in, allowing for seasonality (`CGA Seasonality`, five full years without FY21); `CGA Monthly` holds the figures. Before 1 Feb it judges the Budget Estimates, afterwards the Revised Estimates and next year's growth. `fetch-cga.yml` refreshes `data/parsed/cga.json` on the parsed-data branch each month end (`cga.py`, `excel_cga.py`).
