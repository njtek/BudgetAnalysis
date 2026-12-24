# Deploy on Streamlit Community Cloud
1. Merge PRs to `main`. Sign in at https://share.streamlit.io with GitHub.
2. Create app: repo `njtek/BudgetAnalysis`, branch `main`, file `app.py`.
3. Advanced settings: Python 3.12. Secrets: paste one of `ANTHROPIC_API_KEY`, `OPENAI_API_KEY`, `GEMINI_API_KEY`, or the `OPENAI_COMPAT_*` trio for any OpenAI-compatible provider, e.g. Sarvam (see `.streamlit/secrets.toml.example`).
4. Deploy. No system packages needed (`packages.txt` not required; no LibreOffice).
Notes:
- indiabudget.gov.in may return 403 from cloud IPs. Use the app's Settings > upload Budget at a Glance + Speech PDFs.
- Bundled parsed data in `data/parsed` is used when present, so cached years need no download.
- Free apps sleep after inactivity; first load wakes them.

## Access control
App is closed by default. Set in Secrets: `OWNER_EMAIL`, `ALLOWED_EMAILS` (list) and an `[auth]` block (Google OIDC) as in `.streamlit/secrets.toml.example`.
- Owner: uses the key stored in Secrets.
- Allowed users: sign in with Google, enter their own API key in Settings. Key lives in the browser session only; never saved or logged. Secrets keys are not exposed to them.
- Add/remove a user: edit `ALLOWED_EMAILS`, save Secrets.
- Local dev: `BUDGET_LOCAL=1 streamlit run app.py` skips login.

## Persist parsed data (optional)
Streamlit disk is wiped on restart. With `GITHUB_TOKEN` in Secrets, parsed JSON (not PDFs) is saved to branch `parsed-data` and reused next run. Main is untouched, so no redeploy or CI. Only the owner's runs save.
Token: GitHub > Settings > Developer settings > Fine-grained tokens > Generate. Repo access: only `BudgetAnalysis`. Permission: Contents = Read and write. Paste into Secrets as `GITHUB_TOKEN = "..."`.

## New Budget (1 Feb)
Nothing to do by hand. The `fetch-budget` Action runs on 1 Feb at 13:00, 15:00, 17:00 and 20:00 IST, then daily at 10:00 IST to 7 Feb.
- The Budget site keeps the same addresses, so until it switches they still serve last year's PDFs. Each PDF's year is checked (`docyear.py`); wrong-year files are rejected.
- Last year's files move to `/budgetYYYY-YY/`; both places are tried.
- Parsed data goes to branch `parsed-data`. The app reads that branch (no token needed while the repo is public) and then opens on the new Budget by itself.
- A failed run after 3 Feb means the site changed: GitHub emails the owner. Upload the PDFs in the app's Settings meanwhile.
- Rehearse any time: Actions > fetch-budget > Run workflow, tick `rehearse` (saves nothing).
