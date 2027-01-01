# Design details

## Data sources (indiabudget.gov.in)
| Doc | Use |
|---|---|
| Budget at a Glance | Deficits, receipts and expenditure totals |
| Receipt Budget | Tax and non-tax breakdown, disinvestment |
| Expenditure Profile | Capex, subsidies, transfers to states |
| Expenditure Budget (demands) | Ministry and sector allocations |
| Finance Bill + Memorandum | Personal income tax and other tax changes |
| Budget Speech | Schemes and announcements, used for Claude summarisation |
| Medium-Term Fiscal Policy Statement | Deficit glide path |

Borrowing figures (gross and net market borrowing) come from the Receipt Budget and the speech.
Downloaded files are cached in `data/raw/<year>/`. Parsed tables go to `data/parsed/<year>.json`.
Past years are taken from the "Archive" section of the site, so that BE, RE and Actuals can be compared.

## Pipeline
`fetch -> parse -> metrics -> charts -> commentary -> docx`
- **parse:** pdfplumber table extraction, plus per-year mapping configs, because layouts change from year to year. Excel files are used where the site provides them.
- **metrics:** % of GDP, YoY growth, BE vs RE, and tax buoyancy (tax growth / nominal GDP growth). GDP is MoSPI's 2022-23 base series by default (`nas.py`); the Budget's printed GDP is kept as the "budget" series.
- **commentary:** Claude receives the structured metrics, speech excerpts and the user's market levels, and returns section text. Numbers in the prompt always come from parsed data, never from the model, and each section is checked against the tables.

## Market-impact logic
- Higher fiscal deficit or gross borrowing than consensus or the prior year points to upward pressure on G-sec yields.
- A larger T-bill or switch share changes supply at the short end vs the long end.
- Fiscal consolidation and a capex tilt support INR sentiment and rating outlook.
- Sector allocation changes and tax changes feed a Nifty sector mapping kept in a config table (for example, railways and defence capex lead to capital goods).
- Personal income tax cuts lead to consumption and FMCG.

## Report format
python-docx template with Calibri 11, blue headings and table styles, a cover page, table of contents, and a disclaimer.
Charts are native Word charts (editable). The speech word cloud and the logo box are PNGs.
Brand: `brand.py` adds a logo picture control and a brand-name control bound to the Company property.
Speech: `speech_insights.py` compares the selected year's speech with earlier ones; no year is hard-coded, and the section is left out until the speech is available.

## Hosting
| Option | Cost | Notes |
|---|---|---|
| **Streamlit Community Cloud** (recommended) | Free | Deploys from GitHub. API key goes in secrets. App sleeps when idle |
| Hugging Face Spaces | Free | Similar setup. Public by default |
| Render / Railway | Free tier to ~$5/mo | More control. Free tier spins down |
| Local only | Free | `streamlit run app.py` |

Since the reports go to clients, add a simple password gate so that no one else can use your API key.

## Open items
- Market levels are entered manually for now. A data feed could be added later.
- Optional "consensus" inputs (for example, the expected fiscal deficit) would allow surprise-vs-expectation analysis.
