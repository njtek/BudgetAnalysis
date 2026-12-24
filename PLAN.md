# BudgetAnalysis — Plan

Generates a client-ready Word report on India's Union Budget, focused on market impact.
Details: [docs/design.md](docs/design.md).

## Scope
- **Input:** documents from indiabudget.gov.in for the year you pick, plus older years for comparison. You can also enter market levels yourself (10Y G-sec, USD/INR, Nifty).
- **Output:** a .docx in Calibri 11 with a blue theme, containing charts, tables and commentary written by Claude.
- **Audience:** clients and top management.
- **Trigger:** manual. You pick the year and click Generate.

## Report sections
1. Executive summary (Claude)
2. Fiscal math: fiscal deficit, revenue deficit and primary deficit, with the glide path
3. Borrowing: gross and net G-sec, T-bills, NSSF. Read-through to bond yields
4. Receipts: tax buoyancy, direct vs indirect, disinvestment
5. Spending: capex vs revenue, subsidies, transfers to states
6. Personal income tax changes
7. Major schemes and announcements
8. Sector impact mapped to Nifty sectors
9. Market view: rates, INR, equities, with the user's market levels if given

## Stack
Python, with pdfplumber and pandas for extraction, matplotlib for charts, python-docx for the report, the Anthropic SDK for commentary, and Streamlit for the UI.

## Needs
- **Anthropic API key** for the commentary. Cost is pay-per-use, roughly cents per report.
- Hosting: options in [docs/design.md](docs/design.md#hosting).

## Milestones
1. Downloader and parser for the key Budget at a Glance tables, covering about 5 years
2. Metrics and charts
3. Word report builder with the template
4. Claude commentary
5. Streamlit UI and deploy
