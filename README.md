# 📉 Collection Risk Model

Scores every active loan account for collection risk from one base-data extract - built for all-India files (tested to **1,000,000 accounts**).

* **Scope:** Was bucket = Current / 1-30 → Current bucket = Current / 1-30 / 31-60 (bad loan = 31-60, 1-30 = watchlist). No past-month payment columns needed.
* **Output per account:** 0-100 risk score, tier, roll-forward probability, POS at risk, early-warning flags and the **collection action**:

| Tier | Action |
|---|---|
| Low | Soft reminder before due date |
| Moderate | Daily calling |
| High | Regular home visit + AUM/UM visit |
| Critical | Regular home visit + UM/TSM visits |
| n/a (closed / not scored) | Account closed |

* **Tables:** State, Zone, Cluster, Branch and Field-officer risk tables - location is always in **separate columns** (Field officer → Branch → Cluster → Zone → State).
* **Scenario analysis:** POS at risk under every scenario, a stress-factor sensitivity grid, by zone and by state.
* **Payment projection:** every account gets its average paid day and this month's projected payment day (**Paid** when a payment already landed this month), from the main file's Last Paid Date plus an optional payment-history sheet (AccountID and any paid-date columns - LAST_PAID_DATE, Nov Paid Date, Oct. paid date, ...; a new month column such as `Dec paid date` is picked up automatically). The match report lists history accounts missing from the base file (new, or closed and removed) and closed ones.
* **Customer lookup** in the app (Zone → Cluster → Branch → Product → Loan ID, or type an AccountID) and in Excel.

## Excel outputs

| Workbook | When | What |
|---|---|---|
| **Live Excel model** | up to 100,000 accounts per workbook | `Assumptions` sheet drives *everything* by formula: Model, Summary, Roll_Rates, Scenario_Analysis, Customer_Lookup, By_*, Queue_*, Data_Quality. Change a yellow cell → whole workbook recalculates. |
| **Regional live workbooks** | files above 100,000 accounts | One live workbook per State (large states split by cluster), built on demand. They use the portfolio-wide roll rates (switchable on their Assumptions sheet) so they tie to the national numbers. |
| **National summary workbook** | any size, about a minute at 1,000,000 accounts | Static values for the whole portfolio (all tables, scenarios, queues) + the assumptions used. |

Tip: with a big live workbook set Excel to *Formulas → Calculation Options → Manual* while you change several assumptions, then press F9.

## Run locally

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Deploy on Streamlit Community Cloud

1. Push this folder to GitHub (`app.py` at the repo root).
2. share.streamlit.io → **Create app** → pick the repo, branch `main`, main file `app.py`.

**Capacity (measured at 1,000,000 accounts):** about **0.8 GB peak** while processing, settling to about **0.6 GB** afterwards - on top of the uploaded file, which Streamlit keeps in RAM (~0.3 GB for a 1M-row CSV, ~60 MB as Parquet). CSV/Parquet uploads are read in chunks twice: once on upload to build the small profile in the sidebar, once on **Generate model**, which scores chunk by chunk and compiles straight into the final table - the accounts are never held in two forms at once. Streamlit's free tier allows up to about 2.7 GB per app (older docs said 1 GB), so multi-million-row all-India runs fit. Building a regional Excel adds roughly 0.3 GB while it runs.
Tip: upload **Parquet** instead of CSV - a 1M-row CSV is ~300 MB and Streamlit keeps the uploaded file in RAM, while the same data as Parquet is ~60 MB. Convert once with `python convert_to_parquet.py base_data.csv`. Excel uploads are read whole and are fine up to ~200,000 rows.

> ⚠️ The data contains customer names and mobile numbers. Never commit data files (the `.gitignore` blocks `.xlsx/.csv`) and make the deployed app **private**.

## Files

| File | Purpose |
|---|---|
| `app.py` | Streamlit UI |
| `model.py` | Scoring engine, roll rates, scenario analysis, regional split |
| `excel_live.py` | Builds the live / regional / summary Excel workbooks |
| `sample_data.py` | Synthetic all-India data for the demo tick-box |
| `convert_to_parquet.py` | Converts a big CSV/Excel extract to a small Parquet file |
| `requirements.txt`, `.streamlit/config.toml`, `.gitignore` | Config |

Required columns: AccountID, ZONE, Cluster, Branch Name, Product-1, ProductID, MOB, TENURE, CURRENT_POS, CURRENT DPD, CURRENT_BUCKET, WAS_IS_BUCKET, TOTAL_ARREARS, STATUS. State, Field officer and everything else are optional.
