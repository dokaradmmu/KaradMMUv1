# KaradMMU

MMU reporting for Karad Division. Streamlit web app, four pages:

| Page | Produces |
|---|---|
| Daily Report | `MMU Hub Daily Report dd.mm.yyyy.xlsx` (all sheets, incl. IDC Report, Raw Data, 2 COD sheets) |
| IDC Report | Standalone workbook with only the IDC Report sheet |
| Comparative Report | Two-month comparison workbook (14 sheets, no IDC) |
| IDC Comparative | Postman-wise IDC comparison, two months (one sheet) |

Page 5 (Cumulative Y2D, April onwards) is not built yet.

## Every run
Nothing is stored on the server. Pick the dates and upload every file each time, including the Office Master.
Dates come only from the pickers, never from file names. Missing data is blank in the output, never 0 %.
Output workbooks hold values only (no formulas).

## Checks (shown before you can generate)
- ❌ error: blocks the report (wrong columns / wrong slot, same file twice, single date larger than period, overlapping DTR parts, missing DTR or Master, aggregated DTR export without `receipt_date`)
- ⚠ warning: shown, does not block (offices not in Master are left out and named, missing non-Sunday dates, missing optional files)
- ℹ note / ✅ passed: collapsed
If an optional file is missing you must tick "Generate anyway?". A validation log can be downloaded as CSV or Excel.
If you change an input after generating, a notice says the report on screen is stale.

## Files
- `app.py` – navigation. `pages/` – the four pages. `kmmu/` – engine (`engine`, `render`, `build`, `compare`), `validate`, `runner`, `ui`.
- `assets/daily_template.xlsx` – the daily layout template; `assets/logo.png`. Replace the template to change the daily layout.
- `tests/` – regression scripts (take your own input folders; no data is shipped).
- `docs/Daily_Report_Spec_v1.md` – metric definitions and rules.

## Run locally
`pip install -r requirements.txt` then `streamlit run app.py`.
See DEPLOY.md for hosting.
