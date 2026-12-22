"""
Collection Risk Model - Streamlit app
Run:  streamlit run app.py
Upload your base-data Excel -> click "Generate model" -> explore results and download the Excel report.
"""
import datetime as dt
import hashlib

import numpy as np
import pandas as pd
import streamlit as st

import excel_live
import model
import sample_data


def _reload_if_changed(mod):
    """Streamlit reruns this script on code changes but keeps imported modules cached -
    reload our own modules when their file on disk changed."""
    stamp = hashlib.md5(open(mod.__file__, "rb").read()).hexdigest()
    if getattr(mod, "_STAMP", None) != stamp:
        import importlib
        mod = importlib.reload(mod)
        mod._STAMP = stamp
    return mod


model = _reload_if_changed(model)
excel_live = _reload_if_changed(excel_live)
sample_data = _reload_if_changed(sample_data)
STAMP = model._STAMP

st.set_page_config(page_title="Collection Risk Model", page_icon="📉", layout="wide")

TIER_COLORS = {"Critical": "#F8696B", "High": "#FFC000", "Moderate": "#FFEB84", "Low": "#C6E0B4"}
CARD_CSS = """<style>
.cr-title { font-size: 1.02rem; font-weight: 700; color: #1F3864; margin-bottom: .5rem; }
</style>"""


# ------------------------------------------------------------------ helpers
def fmt_for(col, s):
    c = str(col).lower()
    if s.dtype.kind not in "fi":
        return None
    if "%" in c or "rate" in c or "prob" in c:
        return "{:.1%}"
    if "(₹)" in c or c.startswith("pos") or "arrears" in c or c in ("emi", "loan amount"):
        return "{:,.0f}"
    if "factor" in c:
        return "{:.2f}"
    if "score" in c or "avg" in c:
        return "{:.1f}"
    return "{:,.0f}"


def show(df, height=None, tier_col=None):
    """Display a dataframe with sensible number formats."""
    fm = {c: f for c in df.columns if (f := fmt_for(c, df[c]))}
    sty = df.style.format(fm, na_rep="")
    if tier_col and tier_col in df.columns:
        fn = lambda v: f"background-color: {TIER_COLORS.get(v, 'transparent')}"
        sty = (sty.map if hasattr(sty, "map") else sty.applymap)(fn, subset=[tier_col])
    kw = {"height": height} if height else {}
    st.dataframe(sty, hide_index=True, width="stretch", **kw)


def kv_table(df):
    """Two-column label/value table; values are stringified so mixed types render cleanly."""
    df = df.copy()
    df[" "] = df[" "].map(lambda v: "" if v is None or (isinstance(v, float) and np.isnan(v)) else str(v))
    st.table(df.set_index(""))


def load_demo(n: int):
    return model.standardize(sample_data.make_sample(n, n_total=n))


def clear_results():
    for k in ("res", "sa", "files", "plan"):
        st.session_state.pop(k, None)


if "res" in st.session_state and st.session_state.get("res_stamp") != STAMP:
    # the results were built by an older version of the code - drop them instead of crashing on missing fields
    clear_results(); st.session_state.pop("res_stamp", None)
    st.info("The model code was updated - press **Generate model** again.")


# ------------------------------------------------------------------ sidebar: data + settings
LIVE_MAX = excel_live.LIVE_MAX_ROWS
st.sidebar.title("📉 Collection Risk Model")
st.sidebar.header("1. Base data")
up = st.sidebar.file_uploader("Upload base-data file", type=["csv", "parquet", "xlsx", "xlsm", "xls"],
                              help="One row per account, same columns as your base file. For all-India files (hundreds of thousands to 1,000,000 rows) use CSV or Parquet - "
                                   "they are streamed in chunks. Excel is read in one go (fine up to ~200,000 rows). Past-month payment columns are NOT needed.")
demo = st.sidebar.checkbox("Use demo data instead (synthetic, all-India)", value=False)
demo_n = st.sidebar.select_slider("Demo size (accounts)", [3_000, 20_000, 100_000, 300_000], value=3_000) if demo else 0

std, prof, info, source = None, None, None, None
if up is not None:
    key = ("file", up.name, up.size)
    if st.session_state.get("data_key") != key:
        clear_results()
        slot = st.sidebar.empty()
        if up.name.lower().endswith((".csv", ".txt", ".parquet")):
            # big files: stream once into a small profile (no accounts kept), score chunk by chunk later
            with st.spinner(f"Reading {up.name} in chunks ..."):
                prof, info = model.profile_source(up, up.name, progress=lambda n: slot.caption(f"Read {n:,} rows ..."))
            std = None
        else:
            with st.spinner(f"Reading {up.name} ..."):
                std, info = model.load_and_standardize(up, up.name)
            prof = model.profile_of(std) if std is not None else None
        slot.empty()
        st.session_state.update(data_key=key, std=std, info=info, prof=prof)
        model.trim_memory()
    std, prof, info = st.session_state.get("std"), st.session_state.get("prof"), st.session_state.get("info")
    source = up.name
elif demo:
    key = ("demo", demo_n)
    if st.session_state.get("data_key") != key:
        clear_results()
        with st.spinner("Creating demo data ..."):
            std, info = load_demo(demo_n)
        prof = model.profile_of(std)
        st.session_state.update(data_key=key, std=std, info=info, prof=prof)
    std, prof, info = st.session_state.get("std"), st.session_state.get("prof"), st.session_state.get("info")
    source = f"demo data ({demo_n:,} accounts)"
else:
    if st.session_state.get("data_key") is not None:
        clear_results()
        for k in ("std", "info", "prof", "data_key"):
            st.session_state.pop(k, None)

P = model.default_params()
if prof is not None:
    auto_date = prof["report_date"]
    P["report_date"] = st.sidebar.date_input("Report date (data as-of)", value=auto_date,
                                              help="Auto-detected from the latest Last Paid / Closed date. Change if your extract is as of another day.")

    st.sidebar.header("2. Payment history (optional)")
    ph = st.sidebar.file_uploader("Payment history sheet", type=["csv", "parquet", "xlsx", "xlsm", "xls"], key="payhist",
                                 help="AccountID plus paid-date columns (LAST_PAID_DATE, Nov Paid Date, Oct paid date, ...). "
                                      "New month columns are picked up automatically. Projects this month's payment day and marks accounts already paid.")
    hist = None
    if ph is not None:
        hk = ("payhist", ph.name, ph.size)
        if st.session_state.get("payhist_signature") != hk:
            clear_results()
            with st.spinner("Reading payment history ..."):
                h, missing = model.load_payment_history(ph, ph.name)
            st.session_state.update(payhist_signature=hk, payhist_data=h, payhist_missing=missing)
        hist = st.session_state.get("payhist_data")
        if hist is None:
            st.sidebar.error("Needs AccountID and LAST_PAID_DATE columns: " + ", ".join(st.session_state.get("payhist_missing") or []))
        else:
            st.sidebar.caption(f"{len(hist['table']):,} accounts · {int(hist['table']['n'].sum()):,} paid dates")
    elif st.session_state.get("payhist_signature") is not None:
        st.session_state.pop("payhist_data", None); st.session_state.pop("payhist_signature", None)

    st.sidebar.header("3. Settings (optional)")
    sig = hashlib.md5((str(source) + str(prof["rows"])).encode()).hexdigest()[:8]

    with st.sidebar.expander("Scoring weights (auto-normalised to 100%)"):
        for k, n in model.COMPONENTS:
            P["weights"][k] = st.number_input(n, 0, 100, int(P["weights"][k]), 1, key=f"w_{k}")
        tot = sum(P["weights"].values())
        st.caption(f"Total = {tot}" + ("" if tot == 100 else "  (will be rescaled to 100%)"))

    with st.sidebar.expander("Bucket floors, risk tiers & collection actions"):
        st.caption("Final score = floor + (100 - floor) x base score / 100.  31-60 is the bad bucket.")
        for b in model.BUCKETS:
            P["floors"][b] = st.number_input(f"Score floor - {b}", 0, 100, int(P["floors"][b]), 1, key=f"fl_{b}")
        mo = st.number_input("Tier 'Moderate' starts at score", 1, 100, 20, key="t_mod")
        hi = st.number_input("Tier 'High' starts at score", 1, 100, 42, key="t_hi")
        cr = st.number_input("Tier 'Critical' starts at score", 1, 100, 60, key="t_cr")
        acts = [t[2] for t in P["tiers"]]
        acts = [st.text_input(f"Action - {nm}", acts[i], key=f"act_{i}") for i, nm in enumerate(["Low", "Moderate", "High", "Critical"])]
        P["na_action"] = st.text_input("Action - n/a (closed / not scored)", P["na_action"], key="act_na")
        P["tiers"] = [(0, "Low", acts[0]), (mo, "Moderate", acts[1]), (hi, "High", acts[2]), (cr, "Critical", acts[3])]

    with st.sidebar.expander("Probability, roll rates & scenarios"):
        P["scenario"] = st.selectbox("Scenario", list(P["scenarios"]), index=0, help="Stresses flow rates: Mild x1.2, Severe x1.4, Improvement x0.85. The Scenario analysis tab compares all of them side by side.")
        P["flow_basis"] = st.radio("Roll-rate basis", ["Observed (Was -> Current)", "Projected month-end (assumes no further payment)"],
                                   help="Your file is a mid-month snapshot, so observed Was->Current understates a full month's roll. 'Projected' uses your PROJECTED_BUCKET column.")
        P["flow61"] = st.slider("Assumed 31-60 -> 61+ roll rate", 0.0, 1.0, P["flow61"], 0.01, help="Your range has no Was=31-60 accounts, so this cannot be observed.")
        P["tilt"] = st.slider("Probability tilt per 10 score points", 0.0, 0.5, P["tilt"], 0.01)
        c1, c2 = st.columns(2)
        P["mult_min"] = c1.number_input("Multiplier floor", 0.1, 1.0, P["mult_min"], 0.05)
        P["mult_max"] = c2.number_input("Multiplier cap", 1.0, 3.0, P["mult_max"], 0.05)
        P["lgd"] = st.slider("Loss given default (LGD) for expected loss", 0.0, 1.0, P["lgd"], 0.05)
        st.caption("Scenario names and factors (also editable in the Excel Assumptions sheet):")
        sc_ed = st.data_editor(pd.DataFrame({"Scenario": list(P["scenarios"]), "Factor": list(P["scenarios"].values())}), hide_index=True, key=f"scen_{sig}",
                               num_rows="dynamic", width="stretch")
        sc_ed = sc_ed.dropna()
        sc_ed = sc_ed[sc_ed["Scenario"].astype(str).str.strip() != ""]
        if len(sc_ed):
            P["scenarios"] = dict(zip(sc_ed["Scenario"].astype(str), sc_ed["Factor"].astype(float)))
            if P["scenario"] not in P["scenarios"]: P["scenario"] = next(iter(P["scenarios"]))

    with st.sidebar.expander("Early-warning flags & alerts"):
        P["stale_days"] = st.number_input("Stale payer: days since last paid >", 10, 365, P["stale_days"], key="stale")
        P["first_emi_mob"] = st.number_input("First-EMI default: MOB <=", 1, 12, P["first_emi_mob"], key="femi")
        P["high_ticket"]["GEL"] = st.number_input("High-ticket POS threshold - GEL (₹)", 0, 10_000_000, P["high_ticket"]["GEL"], 10_000)
        P["high_ticket"]["SG"] = st.number_input("High-ticket POS threshold - SG (₹)", 0, 10_000_000, P["high_ticket"]["SG"], 5_000)
        P["ew_points"] = st.number_input("Points per flag (S11)", 1, 100, P["ew_points"], key="ewp")
        P["pre_due_days"] = st.number_input("Pre-due alert window (days)", 1, 30, P["pre_due_days"], key="pdd")
        P["pre_due_min"] = st.number_input("Pre-due alert min score", 0, 100, P["pre_due_min"], key="pdm")

    with st.sidebar.expander("Score scaling caps"):
        P["max_dpd"] = st.number_input("Max DPD for scaling", 30, 120, P["max_dpd"], key="mdpd")
        P["arr_cap"] = st.slider("Arrears intensity cap (arrears / POS)", 0.05, 0.5, P["arr_cap"], 0.01)
        P["late_cap"] = st.number_input("Last-payment lateness cap (days)", 5, 60, P["late_cap"], key="lcap")
        P["grace"] = st.number_input("Recency grace (days)", 0, 90, P["grace"], key="grace")
        P["rec_cap"] = st.number_input("Recency cap (days)", 31, 365, P["rec_cap"], key="rcap")

    with st.sidebar.expander("NPA stage severity & scheme risk points"):
        stages = prof["npa_stages"]
        dfs = pd.DataFrame({"Was NPA stage": stages, "Severity (0-4)": [int(P["npa_sev"].get(s, 0)) for s in stages]})
        ed = st.data_editor(dfs, hide_index=True, disabled=["Was NPA stage"], key=f"npa_{sig}", width="stretch")
        P["npa_sev"] = dict(zip(ed["Was NPA stage"], ed["Severity (0-4)"]))
        sc = prof["schemes"]
        dsc = pd.DataFrame({"Scheme": sc["scheme"].values, "Product": sc["product"].values,
                            "Risk points (0-100)": [int(P["scheme_pts"].get(s, P["scheme_default"])) for s in sc["scheme"]]})
        es = st.data_editor(dsc, hide_index=True, disabled=["Scheme", "Product"], key=f"sch_{sig}", width="stretch")
        P["scheme_pts"] = dict(zip(es["Scheme"], es["Risk points (0-100)"]))
        st.caption("Calibrate scheme points against the 'Scheme' table bad rates after the first run.")

    with st.sidebar.expander("Priority queue"):
        P["queue_basis"] = st.selectbox("Rank accounts by", ["Score x POS", "POS at Risk"], key="qb")

# ------------------------------------------------------------------ main
st.title("Collection Risk Model")
st.caption("Was bucket: Current / 1-30  →  Current bucket: Current / 1-30 / 31-60   |   Bad loan = 31-60   |   1-30 = watchlist   |   no past-month payment data needed")

if prof is None:
    if info is not None and info["missing_required"]:
        st.error("These required columns were not found in your file: " +
                 ", ".join(f"**{model.FRIENDLY.get(c, c)}**" for c in info["missing_required"]))
        with st.expander("Columns I did find"):
            st.write(sorted(info["mapping"].values()))
    else:
        st.info("👈 Upload your base-data file in the sidebar (or tick *Use demo data*), then press **Generate model**.")
        st.markdown("""
**What you get** (built for all-India files up to 1,000,000 accounts)
- Customer-wise risk score (0-100), tier (Low / Moderate / High / Critical), roll-forward probability, POS at risk and the **collection action**
- Priority queues for Bad Loans (31-60), Watchlist (1-30) and early-warning Current accounts
- **Scenario analysis** - POS at risk under every scenario, a stress-factor sensitivity grid, by zone and by state
- State, Zone, Cluster, Branch and Field-officer risk tables - each with its **location in separate columns** (Branch → Cluster → Zone → State)
- Customer lookup, roll-rate matrices, data-quality checks
- **Live Excel model**: an Assumptions sheet drives every sheet by formula, including Scenario analysis and a Customer lookup sheet. For very large files you get a national summary workbook plus one live workbook per State.
""")
    st.stop()

# data loaded
m1, m2, m3, m4 = st.columns(4)
m1.metric("Rows read", f"{info['rows_in']:,}")
m2.metric("Accounts (after de-duplication)", f"{prof['rows']:,}")
m3.metric("Columns recognised", f"{len(info['mapping'])} / {len(model.ALIASES)}")
m4.metric("Report date", f"{P['report_date']:%d-%b-%Y}")
with st.expander("Data check - column mapping, missing columns, status mix"):
    c1, c2 = st.columns(2)
    c1.write("**Recognised columns** (model field ← your header)")
    c1.dataframe(pd.DataFrame({"Model field": list(info["mapping"]), "Your column": list(info["mapping"].values())}), hide_index=True, height=260)
    c2.write("**Not found (optional - defaults used):** " + (", ".join(info["missing_optional"]) or "none"))
    c2.write("**Duplicate AccountIDs dropped:** " + str(info["dups_dropped"]))
    bad_dates = {k: v for k, v in info["date_issues"].items() if v}
    c2.write("**Unreadable dates:** " + (str(bad_dates) if bad_dates else "none"))
    c2.write("**Status mix:**"); c2.dataframe(prof["status_mix"].rename_axis("STATUS").reset_index(name="Accounts"), hide_index=True)
    c2.write("**Current bucket mix:**"); c2.dataframe(prof["bucket_mix"].rename_axis("CURRENT_BUCKET").reset_index(name="Accounts"), hide_index=True)

if st.button("🚀 Generate model", type="primary"):
    clear_results()
    with st.spinner(f"Scoring {prof['rows']:,} accounts ..."):
        res = model.run_source(up, up.name, P, prof, history=hist) if std is None else model.run_model(std, P, history=hist)
        sa = model.scenario_analysis(res)
        model.trim_memory()
    st.session_state.update(res=res, sa=sa, info=info, generated=dt.datetime.now(), source=source, files={}, res_stamp=STAMP)
    kk = res["kpis"]; mt = res["tables"]["This month"]
    runs = st.session_state.setdefault("runs", [])
    runs.append({"When": dt.datetime.now().strftime("%d-%b %H:%M"), "Source": source, "Scenario": P["scenario"], "Active accounts": kk["Active in scope"], "POS (₹)": kk["Total POS (₹)"],
                 "Bad POS %": kk["Bad loan % of POS"], "POS at risk (₹)": kk["POS at risk next month (₹)"],
                 "Expected loss (₹)": kk["Expected loss next month (₹)"], "Paid %": mt.iloc[0]["% of active"],
                 "Resolved %": mt.iloc[1]["% of active"], "Collection eff": kk["Collection efficiency"]})
    del runs[:-50]
    st.success("Model generated.")

if "res" not in st.session_state:
    st.stop()

res, SA = st.session_state["res"], st.session_state["sa"]
K, T, D, PP = res["kpis"], res["tables"], res["df"], res["params"]
ACT = D["Active flag"].to_numpy() == 1
files = st.session_state.setdefault("files", {})

# ------------------------------------------------------------------ downloads
import io
import os
import tempfile
import zipfile

st.divider()
rdate = f"{res['report_date']:%Y%m%d}"
st.caption(f"Source: {st.session_state['source']}  |  generated {st.session_state['generated']:%d-%b-%Y %H:%M}  |  scenario: **{PP['scenario']}**  |  roll basis: {PP['flow_basis']}")
N = len(D)
with st.expander("📥 Excel models & downloads", expanded=True):
    st.markdown(CARD_CSS, unsafe_allow_html=True)
    guide = st.checkbox("Include guide notes", value=False, key="xl_guide",
                        help="Adds explanatory notes to the Excel workbooks (Assumptions sheet and next to the tables). Off = plain model.")
    xa, xb = st.columns(2)
    with xa, st.container(border=True):
        if N <= LIVE_MAX:
            st.markdown('<div class="cr-title">Live Excel model</div>', unsafe_allow_html=True)
            if st.button("Build live Excel model", key="b_live"):
                with st.spinner("Building live Excel model ..."):
                    files["live"] = (excel_live.build_live_excel(res, "live", guide=guide), f"Collection_Risk_Live_{rdate}.xlsx")
        else:
            st.markdown('<div class="cr-title">Live Excel models by region</div>', unsafe_allow_html=True)
            level = st.radio("Split by", ["State", "Zone"], horizontal=True, key="rg_level")
            plan = st.session_state.get("plan")
            if plan is None or plan["level"] != level:
                with st.spinner("Planning regional workbooks ..."):
                    cid, labels = model.plan_chunks(D, LIVE_MAX, level.lower())
                plan = {"level": level, "cid": cid, "labels": labels, "n": np.bincount(cid, minlength=len(labels))}
                st.session_state["plan"] = plan
            order = np.argsort(-plan["n"])
            pick = st.selectbox("Region", [int(i) for i in order], format_func=lambda i: f"{plan['labels'][i]}  ({plan['n'][i]:,} accounts)", key="rg_pick")
            b1, b2 = st.columns(2)
            if b1.button("Build this region", key="b_region"):
                with st.spinner(f"Building live workbook for {plan['labels'][pick]} ..."):
                    sub = model.subset_result(res, plan["cid"] == pick, plan["labels"][pick])
                    files["region"] = (excel_live.build_live_excel(sub, "live", guide=guide), f"Collection_Risk_Live_{plan['labels'][pick].replace(' ', '_')}_{rdate}.xlsx")
            if b2.button(f"Build all {len(plan['labels'])} regions (ZIP)", key="b_all", help="Slow, and needs a few GB of free disk - best run locally."):
                bar = st.progress(0.0, text="Starting ...")
                tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".zip"); tmp.close()
                with zipfile.ZipFile(tmp.name, "w", zipfile.ZIP_STORED) as zf:
                    for n_, i in enumerate(order):
                        lab_ = plan["labels"][i]; bar.progress(n_ / len(order), text=f"Building {lab_} ({n_ + 1}/{len(order)}) ...")
                        sub = model.subset_result(res, plan["cid"] == i, lab_)
                        zf.writestr(f"Collection_Risk_Live_{lab_.replace(' ', '_')}_{rdate}.xlsx", excel_live.build_live_excel(sub, "live", guide=guide))
                        del sub
                bar.progress(1.0, text="Done")
                files["allregions"] = (tmp.name, f"Collection_Risk_Live_ALL_REGIONS_{rdate}.zip")
    with xb, st.container(border=True):
        st.markdown('<div class="cr-title">National summary workbook</div>', unsafe_allow_html=True)
        if st.button("Build national summary workbook", key="b_sum"):
            with st.spinner("Building summary workbook ..."):
                files["summary"] = (excel_live.build_live_excel(res, "summary", guide=guide), f"Collection_Risk_National_Summary_{rdate}.xlsx")
    with xb, st.container(border=True):
        st.markdown('<div class="cr-title">Customer-wise CSV</div>', unsafe_allow_html=True)
        if st.button("Build customer-wise CSV", key="b_csv"):
            with st.spinner("Writing CSV ..."):
                cols = [("acct", "AccountID"), ("state", "State"), ("zone", "Zone"), ("cluster", "Cluster"), ("branch", "Branch"), ("fo", "Field Officer ID"),
                        ("cust_name", "Customer Name"), ("mobile", "Mobile"), ("product", "Product"), ("scheme", "Scheme"), ("bucket", "Current Bucket"), ("dpd", "DPD"),
                        ("pos", "POS"), ("tarr", "Total Arrears"), ("FINAL RISK SCORE", "Final Risk Score"), ("Risk tier", "Risk Tier"),
                        ("Roll-forward probability", "Roll-Fwd Probability"), ("POS at risk", "POS At Risk"), ("Priority index", "Priority Index"),
                        ("Early-warning flags", "Early-Warning Flags"), ("Pre-due alert", "Pre-Due Alert"), ("Avg paid day", "Avg Paid Day"),
                        ("Projected payment", "Projected Payment"), ("Paid day SD", "Paid Day SD"), ("Avg days late", "Avg Days Late"),
                        ("Payment state", "Payment State"), ("Pay next month prob", "P(Pay Next Month)"),
                        ("Collection action", "Collection Action"), ("Scope", "Scope")]
                cols = [c for c in cols if c[0] in D.columns]
                bio = io.BytesIO()
                D[[c[0] for c in cols]].rename(columns=dict(cols)).to_csv(bio, index=False, encoding="utf-8-sig",
                                                                          compression={"method": "zip", "archive_name": f"Collection_Risk_Customers_{rdate}.csv"})
                files["csv"] = (bio.getvalue(), f"Collection_Risk_Customers_{rdate}.zip")
    shown = [k for k in ("live", "region", "allregions", "summary", "csv") if k in files]
    if shown:
        st.markdown("**Ready to download**")
        dcols = st.columns(len(shown))
        labels_ = {"live": "⬇️ Live Excel model", "region": "⬇️ Regional live workbook", "allregions": "⬇️ All regional workbooks (ZIP)",
                   "summary": "⬇️ National summary workbook", "csv": "⬇️ Customer-wise CSV (ZIP)"}
        for col_, k in zip(dcols, shown):
            data, fname = files[k]
            mime = "application/zip" if fname.endswith(".zip") else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            if isinstance(data, str):
                with open(data, "rb") as fh:
                    col_.download_button(labels_[k], fh, file_name=fname, mime=mime, key=f"dl_{k}")
            else:
                col_.download_button(labels_[k], data, file_name=fname, mime=mime, key=f"dl_{k}", type="primary" if k in ("live", "summary", "region") else "secondary")

tabs = st.tabs(["📊 Summary", "🎯 Priority queue", "🔎 Customer lookup", "🗺️ Geography", "🧪 Scenario analysis", "🔁 Roll rates", "✅ Data quality"])

# ------------------------------------------------------------------ Summary
with tabs[0]:
    r1 = st.columns(5)
    r1[0].metric("Active loans (scored)", f"{K['Active in scope']:,}")
    r1[1].metric("Total POS", f"₹{K['Total POS (₹)']/1e7:,.2f} Cr")
    r1[2].metric("Bad loans (31-60)", f"{K['Bad loans (#)']:,}", f"{K['Bad loan % of POS']:.1%} of POS", delta_color="off")
    r1[3].metric("Watchlist (1-30)", f"{K['1-30 accounts']:,}", f"{K['1-30 % of POS']:.1%} of POS", delta_color="off")
    r1[4].metric("Critical tier", f"{K['Critical tier (#)']:,}")
    r2 = st.columns(5)
    r2[0].metric("Closed this period", f"{K['Closed']:,}")
    r2[1].metric("Not scored (out of scope / w-off)", f"{K['Out of scope / other'] + K['Written off']:,}")
    r2[2].metric("POS-weighted avg score", f"{K['POS-weighted avg risk score']:.1f}")
    r2[3].metric("POS at risk next month", f"₹{K['POS at risk next month (₹)']/1e7:,.2f} Cr")
    r2[4].metric("Bad loan POS", f"₹{K['Bad loan POS (₹)']/1e5:,.1f} L")
    st.subheader("This month - collections & resolution")
    mt = T["This month"]
    mc = st.columns(4)
    for col_, i_, lab_ in [(mc[0], 0, "Paid this month"), (mc[1], 1, "Resolved this month"), (mc[2], 4, "Closed this month")]:
        row_ = mt.iloc[i_]
        col_.metric(lab_, f"{int(row_['Accounts']):,}", f"{row_['% of active']:.1%} of active" if pd.notna(row_["% of active"]) else "", delta_color="off")
    mc[3].metric("Collection efficiency", f"{K['Collection efficiency']:.1%}", "paid EMI / due EMI", delta_color="off")
    show(mt)
    pc1, pc2 = st.columns(2)
    with pc1:
        st.markdown("**By product**"); show(T["This month x product"])
    with pc2:
        st.markdown("**By MOB band**"); show(T["This month x MOB band"])
    zc1, zc2 = st.columns(2)
    with zc1:
        st.markdown("**By zone**"); show(T["This month x zone"])
    with zc2:
        st.markdown("**By cluster**"); show(T["This month x cluster"])
    st.markdown("**By zone and product (SG / GEL)**"); show(T["This month x zone x product"])
    with st.expander("📊 Product view - SG and GEL"):
        pw1, pw2 = st.columns(2)
        for col_, prod in [(pw1, "SG"), (pw2, "GEL")]:
            with col_:
                st.markdown(f"**{prod}**")
                if f"Product {prod}" in T:
                    show(T[f"Product {prod}"]["summary"])
                    show(T[f"Product {prod}"]["bucket"])
                    st.caption("Expected payment day this month")
                    st.bar_chart(T[f"Product {prod}"]["projection"].set_index("Day"))
    with st.expander("📅 Date-wise collections", expanded=True):
        dm = st.radio("Measure", ["Accounts", "POS (₹)"], horizontal=True, key="dw_measure")
        wch = "accounts" if dm == "Accounts" else "pos"
        for k, lab in [("Datewise x zone", "By zone"), ("Datewise x product", "By product (SG / GEL)"),
                       ("Datewise x cluster", "By cluster"), ("Datewise x zone x product", "By zone and product")]:
            if k in T:
                st.markdown(f"**{lab}**")
                show(T[k][wch])
    with st.expander("📉 Unpaid account analysis", expanded=True):
        st.caption("How much is paid, not paid and resolved this month - overall, by product and by bucket")
        show(T["Unpaid analysis"])
        show(T["Unpaid"])
        st.markdown("**All unpaid breakdowns**")
        for k in ("Unpaid x product", "Unpaid x zone", "Unpaid x cluster", "Unpaid x MOB band",
                  "Unpaid x DPD band", "Unpaid x payment state", "Unpaid x projected day"):
            if k in T:
                st.markdown(f"**{k.replace('Unpaid x ', '')}**")
                show(T[k])
        st.markdown("**Top unpaid accounts** (highest priority)")
        show(T["Unpaid top accounts"].drop(columns=["Priority index"]))
    with st.expander(f"Score validation - Gini {K['Gini']:.2f} · KS {K['KS']:.2f}"):
        st.caption("Decile 1 = highest scores. Lift = share of bad POS captured by the top deciles.")
        show(T["Score deciles"])
        st.markdown("**Calibration** - average predicted next-month probability vs this month's observed roll")
        show(T["Calibration"])
        st.markdown("**Risk drivers** - POS-weighted share of the base score")
        show(T["Risk drivers"])
    if "Vintage" in T:
        with st.expander("Vintage curves - bad rate by disbursal cohort × MOB"):
            tv = T["Vintage"]
            pv = tv.pivot(index="MOB band", columns="Cohort", values="Bad rate")
            pv = pv.reindex(["1-3", "4-6", "7-12", "13-24", "25-36", "37+"])
            keep = sorted(pv.columns)[-6:]
            st.caption("Point-in-time vintage: each account appears once, at its current MOB, so read each cohort down its own curve.")
            st.line_chart(pv[keep], height=260)
            show(tv)
    st.subheader("Payment projection")
    pp = D.loc[ACT]
    paid = pp["Projected payment"] == "Paid"
    pc1, pc2 = st.columns([3, 2])
    with pc1:
        st.caption("Active accounts by expected payment day this month")
        st.bar_chart(T["Payment projection"].set_index("Day")[["Paid", "Expected"]], height=240)
    with pc2:
        st.metric("Paid this month", f"{int(paid.sum()):,}", f"{paid.mean():.1%} of active" if len(pp) else "", delta_color="off")
        st.metric("Expected later", f"{int((~paid & pp['Avg paid day'].notna()).sum()):,}")
        st.metric("No paid date", f"{int(pp['Avg paid day'].isna().sum()):,}")
    ca, cb = st.columns([3, 2])
    with ca:
        st.subheader("Bucket summary"); show(T["Bucket"])
        st.subheader("Risk tier × bucket"); show(T["Tier x bucket"], tier_col="Risk tier")
        act_tbl = pd.DataFrame({"Risk tier": [t[1] for t in sorted(PP["tiers"], key=lambda t: t[0])] + ["n/a"],
                                "Starts at score": [t[0] for t in sorted(PP["tiers"], key=lambda t: t[0])] + [None],
                                "Collection action": [t[2] for t in sorted(PP["tiers"], key=lambda t: t[0])] + [PP["na_action"]]})
        act_tbl["Accounts"] = act_tbl["Risk tier"].map(D["Risk tier"].astype(object).value_counts()).fillna(0).astype(int)
        st.subheader("Collection action by tier"); show(act_tbl, tier_col="Risk tier")
    with cb:
        st.caption("POS by bucket (₹)"); st.bar_chart(T["Bucket"].set_index("Bucket")["POS (₹)"], height=220)
        st.caption("Active accounts by risk tier"); st.bar_chart(T["Tier x bucket"].set_index("Risk tier")["Total"], height=220)
        st.caption("Risk × POS (5,000-account sample, POS clipped at its 99th percentile)")
        qs = D.loc[ACT, ["FINAL RISK SCORE", "pos", "Risk tier"]].copy()
        qs["pos"] = qs["pos"].clip(upper=qs["pos"].quantile(0.99))
        st.scatter_chart(qs.sample(min(5000, len(qs)), random_state=0), x="FINAL RISK SCORE", y="pos", color="Risk tier", height=220)
    st.subheader("Product"); show(T["Product"])
    st.subheader("Scheme (compare bad rate with assumed scheme points → recalibrate in Settings)"); show(T["Scheme"])
    c1, c2 = st.columns(2)
    with c1: st.subheader("Roll status"); show(T["Roll status"])
    with c2: st.subheader("Vintage (MOB band)"); show(T["MOB band"].astype({"MOB band": str}))
    st.subheader("Early-warning triggers"); show(T["Early warning"])
    if res.get("pay_match"):
        st.subheader("Payment history match"); show(pd.DataFrame({"Check": list(res["pay_match"]), "Accounts": list(res["pay_match"].values())}))
    if res.get("pay_chain") is not None:
        st.caption("Payment-state chain - month to month, from the payment history")
        show(res["pay_chain"])
        pmm = res["pay_chain"].loc["From Missed", "To Missed"] if "From Missed" in res["pay_chain"].index else np.nan
        if pd.notna(pmm):
            st.caption(f"After a missed month: {1 - pmm:.0%} chance of paying next month, expected wait to pay again "
                       f"{'never' if pmm >= 1 else f'{1 / (1 - pmm):.1f} months'}.")
    if st.session_state.get("runs"):
        with st.expander(f"Run history this session ({len(st.session_state['runs'])})"):
            rh = pd.DataFrame(st.session_state["runs"])
            prev = st.file_uploader("Add a previous run history (CSV exported below)", type=["csv"], key="runs_up")
            if prev is not None:
                rh = pd.concat([pd.read_csv(prev), rh], ignore_index=True)
            rh.insert(0, "Run", range(1, len(rh) + 1))
            show(rh)
            if len(rh) > 1:
                st.line_chart(rh.set_index("Run")[["POS at risk (₹)", "Expected loss (₹)"]], height=200)
            st.download_button("⬇️ Export run history (CSV)", rh.to_csv(index=False).encode(), "run_history.csv", "text/csv", key="runs_dl")


# ------------------------------------------------------------------ Priority queue
with tabs[1]:
    st.subheader("Priority queue")
    m = ACT.copy()
    f0, f1, f2, f3 = st.columns(4)
    seg = f0.selectbox("Segment", ["Bad Loan", "Watchlist 1-30", "Current", "All active"])
    sts = f1.multiselect("State", sorted(D.loc[m, "state"].unique()))
    if sts: m &= D["state"].isin(sts).to_numpy()
    zs = f2.multiselect("Zone", sorted(D.loc[m, "zone"].unique()))
    if zs: m &= D["zone"].isin(zs).to_numpy()
    cs = f3.multiselect("Cluster", sorted(D.loc[m, "cluster"].unique()))
    if cs: m &= D["cluster"].isin(cs).to_numpy()
    g0, g1, g2, g3 = st.columns(4)
    bs_ = g0.multiselect("Branch", sorted(D.loc[m, "branch"].unique()) if (sts or zs or cs) else [])
    if bs_: m &= D["branch"].isin(bs_).to_numpy()
    if (m.sum() < 200_000) and (D.loc[m, "fo"] != "").any():
        fos = g1.multiselect("Field officer", sorted(D.loc[m & (D["fo"] != "").to_numpy(), "fo"].unique()))
        if fos: m &= D["fo"].isin(fos).to_numpy()
    only_pre = g2.checkbox("Only pre-due 'Call now' alerts")
    topn = g3.slider("Rows to show", 10, 1000, 100, 10)
    if seg != "All active": m &= (D["Segment"] == seg).to_numpy()
    if only_pre: m &= (D["Pre-due alert"] == "Call now").to_numpy()
    st.caption(f"{int(m.sum()):,} accounts match. Ranked by {PP['queue_basis']}.  Showing top {min(topn, int(m.sum())):,}.")
    qcols = [("acct", "AccountID"), ("state", "State"), ("zone", "Zone"), ("cluster", "Cluster"), ("branch", "Branch"), ("fo", "Field Officer"), ("cust_name", "Customer"),
             ("mobile", "Mobile"), ("product", "Product"), ("scheme", "Scheme"), ("bucket", "Bucket"), ("dpd", "DPD"), ("pos", "POS (₹)"),
             ("tarr", "Total arrears (₹)"), ("EMIs in arrears", "EMIs in arrears"), ("roll_final", "Roll rate"), ("FINAL RISK SCORE", "Final score"),
             ("Risk tier", "Risk tier"), ("Roll-forward probability", "Roll-fwd prob"), ("POS at risk", "POS at risk (₹)"), ("Early-warning flags", "Early-warning flags"),
             ("Days since last paid", "Days since paid"), ("Avg paid day", "Avg paid day"), ("Projected payment", "Projected payment"),
             ("Payment state", "Payment state"), ("Pay next month prob", "P(pay next)"),
             ("Pre-due alert", "Pre-due alert"), ("Collection action", "Collection action")]
    qcols = [(a_, b_) for a_, b_ in qcols if a_ in D.columns]
    sub = D.loc[m, [a_ for a_, _ in qcols] + ["Priority index"]]
    top = sub.nlargest(topn, "Priority index")
    qv = top[[a_ for a_, _ in qcols]].copy(); qv.columns = [b_ for _, b_ in qcols]
    show(qv, height=520, tier_col="Risk tier")
    cap = min(len(sub), 100_000)
    st.download_button(f"⬇️ Download this queue (CSV, top {cap:,})", sub.nlargest(cap, "Priority index")[[a_ for a_, _ in qcols]].rename(columns=dict(qcols)).to_csv(index=False).encode("utf-8-sig"),
                       file_name="priority_queue.csv", mime="text/csv")

# ------------------------------------------------------------------ Customer lookup
with tabs[2]:
    st.subheader("Customer lookup  —  Zone → Cluster → Branch → Product → Loan ID")
    scope = st.radio("Show", ["Active scored loans", "All accounts in file"], horizontal=True, label_visibility="collapsed")
    pool = ACT if scope.startswith("Active") else np.ones(len(D), bool)
    l1, l2, l3, l4, l5 = st.columns(5)
    z = l1.selectbox("1. Zone", sorted(D.loc[pool, "zone"].unique()))
    m1_ = pool & (D["zone"] == z).to_numpy()
    c_ = l2.selectbox("2. Cluster", sorted(D.loc[m1_, "cluster"].unique()))
    m2_ = m1_ & (D["cluster"] == c_).to_numpy()
    b_ = l3.selectbox("3. Branch", sorted(D.loc[m2_, "branch"].unique()))
    m3_ = m2_ & (D["branch"] == b_).to_numpy()
    pr = l4.selectbox("4. Product", sorted(D.loc[m3_, "product"].unique()))
    m4_ = m3_ & (D["product"] == pr).to_numpy()
    p4 = D.loc[m4_, ["acct", "Priority index"]].sort_values("Priority index", ascending=False)
    loan_id = l5.selectbox(f"5. Loan ID ({int(m4_.sum()):,} loans)", p4["acct"].tolist(), help="Sorted by priority - riskiest first")
    direct = st.text_input("…or type any AccountID (overrides the dropdowns)")
    row = None
    if direct.strip():
        hit = np.flatnonzero((D["acct"] == direct.strip()).to_numpy())
        if len(hit): row = D.iloc[hit[0]]
        else: st.warning("AccountID not found in the file.")
    elif loan_id is not None:
        row = D.iloc[np.flatnonzero((D["acct"] == loan_id).to_numpy())[0]]
    if row is not None:
        tier = row["Risk tier"]; scored = row["Active flag"] == 1
        banner = (f"**{row['acct']}**  ·  {row['product']} {row['scheme']}  ·  {row['zone']} › {row['state']} › {row['cluster']} › {row['branch']}  ·  "
                  f"Field officer {row.get('fo', '')}")
        (st.error if tier == "Critical" else st.warning if tier in ("High", "Moderate") else st.success if scored else st.info)(banner)
        if not scored: st.info(f"Not scored: {row['Scope']}")
        v = st.columns(6)
        v[0].metric("Final risk score", f"{row['FINAL RISK SCORE']:.1f}"); v[1].metric("Risk tier", tier); v[2].metric("Segment", row["Segment"])
        v[3].metric("Roll-forward prob", f"{row['Roll-forward probability']:.1%}"); v[4].metric("POS at risk", f"₹{row['POS at risk']:,.0f}")
        v[5].metric("Pre-due alert", row["Pre-due alert"] or "—")
        st.write(f"**Recommended action:** {row['Collection action']}")
        p_, d_, y_ = st.columns(3)
        with p_:
            st.markdown("**Loan & location**")
            kv_table(pd.DataFrame({"": ["Customer", "Mobile", "State / Zone", "Cluster / Branch", "Disbursed", "Loan amount", "Tenure / MOB", "EMI", "Current POS", "POS % of loan"],
                                   " ": [row.get("cust_name", ""), row.get("mobile", ""), f"{row['state']} / {row['zone']}", f"{row['cluster']} / {row['branch']}",
                                         f"{row['disb_date']:%d-%b-%Y}" if pd.notna(row["disb_date"]) else "",
                                         f"₹{row['loan']:,.0f}", f"{row['tenure']:.0f} / {row['mob']:.0f}", f"₹{row['emi']:,.0f}", f"₹{row['pos']:,.0f}", f"{row['POS % Loan']:.0%}"]}))
        with d_:
            st.markdown("**Delinquency**")
            kv_table(pd.DataFrame({"": ["Current bucket / DPD", "Was bucket / DPD", "Roll rate", "Was NPA stage", "Total arrears", "EMIs in arrears", "Projected bucket (if unpaid)", "Early-warning flags"],
                                   " ": [f"{row['bucket']} / {row['dpd']:.0f}", f"{row['wbucket']} / {row['wdpd']:.0f}", row["roll_final"], row["wnpa"], f"₹{row['tarr']:,.0f}",
                                         int(row["EMIs in arrears"]), row.get("proj_bucket", ""), row["Early-warning flags"] or "none"]}))
        with y_:
            st.markdown("**Payment behaviour**")
            nd = row["Next EMI due date"]
            kv_table(pd.DataFrame({"": ["Last paid", "Days since last paid", "Last payment lateness", "Current month due date", "Next EMI due", "Days to next due",
                                        "Avg paid day", "Paid day spread", "Avg days late", "Projected payment", "Payment state", "Pay next month"],
                                   " ": [f"{row['lastpaid']:%d-%b-%Y}" if pd.notna(row["lastpaid"]) else "never / blank", f"{row['Days since last paid']:.0f}",
                                         f"{row['Last payment lateness (days)']:.0f} days", f"{row['cur_due']:%d-%b-%Y}" if pd.notna(row["cur_due"]) else "",
                                         f"{nd:%d-%b-%Y}" if pd.notna(nd) else "overdue", "" if pd.isna(row["Days to next due"]) else f"{row['Days to next due']:.0f}",
                                         "" if pd.isna(row.get("Avg paid day")) else f"{row['Avg paid day']:.0f}",
                                         "" if pd.isna(row.get("Paid day SD")) else f"± {row['Paid day SD']:.1f} days",
                                         "" if pd.isna(row.get("Avg days late")) else f"{row['Avg days late']:+.1f} days",
                                         row.get("Projected payment", ""),
                                         row.get("Payment state", ""), "" if pd.isna(row.get("Pay next month prob")) else f"{row['Pay next month prob']:.0%}"]}))
        if scored:
            w = np.array([PP["weights"][k] for k, _ in model.COMPONENTS], float); w = w / w.sum()
            bd = pd.DataFrame({"Component": [n for _, n in model.COMPONENTS], "Score (0-100)": [row[k] for k, _ in model.COMPONENTS],
                               "Weight": w, "Points": [row[k] * wi for (k, _), wi in zip(model.COMPONENTS, w)]})
            cc1, cc2 = st.columns([3, 2])
            with cc1:
                st.markdown("**Why this score** (base score = sum of points; final = floor + (100 − floor) × base / 100)")
                show(bd)
                st.caption(f"Base {row['Base risk score']:.1f}  →  floor {row['Score floor']:.0f}  →  final {row['FINAL RISK SCORE']:.1f}.   "
                           f"Biggest driver: **{bd.loc[bd['Points'].idxmax(), 'Component']}**")
            with cc2: st.bar_chart(bd.set_index("Component")["Points"], height=300)

# ------------------------------------------------------------------ Geography
with tabs[3]:
    lvl = st.radio("Level", [k for k in ["State", "Zone", "Cluster", "Branch", "Field officer"] if k in T], horizontal=True)
    t = T[lvl]
    loc_cols = model.GEO_COLS[lvl]
    st.caption("Location is shown in separate columns: " + "  |  ".join(loc_cols))
    ctrl = st.columns(5)
    sort_by = ctrl[0].selectbox("Sort by", ["Bad POS %", "Bad accounts", "Bad POS (₹)", "1-30 rate", "Avg risk score", "POS at risk (₹)", "Critical accounts", "POS (₹)"])
    min_acc = ctrl[1].number_input("Min active accounts", 0, 100000, 0, 10)
    nshow = ctrl[2].number_input("Rows", 5, 5000, 50, 5)
    if "State" in loc_cols and lvl != "State":
        sf = ctrl[3].multiselect("State filter", sorted(t["State"].unique()))
        if sf: t = t[t["State"].isin(sf)]
    if "Zone" in loc_cols and lvl not in ("Zone",):
        zf = ctrl[4].multiselect("Zone filter", sorted(t["Zone"].unique()))
        if zf: t = t[t["Zone"].isin(zf)]
    t = t[t["Active accounts"] >= min_acc].sort_values(sort_by, ascending=False).head(nshow)
    show(t, height=480)
    st.caption(f"Top 15 by {sort_by}")
    lab_series = t.head(15)[loc_cols[0]].astype(str) if len(loc_cols) == 1 else t.head(15)[loc_cols[0]].astype(str) + " (" + t.head(15)[loc_cols[-1]].astype(str) + ")"
    st.bar_chart(pd.Series(t.head(15)[sort_by].to_numpy(), index=lab_series.to_numpy()), height=260)
    if "Field officer scorecard" in T:
        with st.expander("Field-officer scorecard (paid, resolved, efficiency, bad rate)"):
            show(T["Field officer scorecard"])
    with st.expander("POS concentration (top-10 share, HHI)"):
        show(T["Concentration"])

# ------------------------------------------------------------------ Scenario analysis
with tabs[4]:
    st.subheader("Scenario analysis")
    st.caption("How much POS is expected to roll to a worse bucket next month under each scenario. A scenario only changes the roll (flow) rates; each account's risk multiplier is unchanged. "
               "Scenario names and factors are set in the sidebar (Probability, roll rates & scenarios).")
    sc = SA["scenarios"]; base = SA["base"]
    s1, s2, s3 = st.columns(3)
    sel = sc[sc["Scenario"] == PP["scenario"]].iloc[0]; bs = sc[sc["Scenario"] == base].iloc[0]
    s1.metric(f"POS at risk - {PP['scenario']}", f"₹{sel['POS at risk (₹)']/1e7:,.2f} Cr", f"{sel['POS at risk (₹)'] / bs['POS at risk (₹)'] - 1:+.1%} vs {base}", delta_color="inverse")
    s2.metric("…as % of total POS", f"{sel['% of total POS']:.1%}")
    s3.metric("Expected accounts rolling", f"{sel['Expected accounts rolling (#)']:,.0f}")
    show(sc)
    cc1, cc2 = st.columns(2)
    with cc1:
        st.markdown("**POS at risk by scenario and current bucket (₹)**")
        st.bar_chart(sc.set_index("Scenario")[["…of which Current (₹)", "…of which 1-30 (₹)", "…of which 31-60 (₹)"]], height=300)
    with cc2:
        st.markdown("**Sensitivity - POS at risk against the stress factor**")
        st.line_chart(SA["sensitivity"].set_index("Stress factor")[["POS at risk (₹)"]], height=300)
        show(SA["sensitivity"])
    st.markdown("**POS at risk under each scenario - by zone**"); show(SA["by_zone"])
    st.markdown("**POS at risk under each scenario - by state**")
    scen_names = list(PP["scenarios"])
    picks = st.multiselect("Scenarios to chart", scen_names, default=[n for n in (base, "Severe stress") if n in scen_names] or scen_names[:2])
    bst = SA["by_state"]
    show(bst, height=360)
    if picks:
        st.bar_chart(bst.head(15).set_index("State")[picks], height=300)
    st.subheader("Markov chain - multi-month projection")
    st.caption("Extends the roll rates: each month the portfolio moves Current → 1-30 → 31-60 → 61+ with the stressed matrix "
               "of the selected scenario (61+ absorbing - no exits or cures modelled).")
    mk = model.markov_roll(res)
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Expected months to 61+", f"{mk['expected_months']:.1f}", f"median {mk['median_months'] or '> 240'}", delta_color="off")
    k2.metric("Bad POS after 12 months", f"₹{mk['projection']['Bad POS (₹)'].iloc[-1]/1e7:,.2f} Cr")
    k3.metric("Still not 61+ after 12 months", f"{mk['projection']['Surviving %'].iloc[-1]:.0%}")
    k4.metric("Expected loss next month", f"₹{K['Expected loss next month (₹)']/1e7:,.2f} Cr", f"LGD {PP['lgd']:.0%}", delta_color="off")
    st.line_chart(mk["projection"].set_index("Month")[["Current", "1-30", "31-60", "61+"]], height=260)
    show(mk["projection"])
    with st.expander("Transition matrix & expected months to 61+ by bucket"):
        show(mk["matrix"]); show(mk["time_by_state"])

# ------------------------------------------------------------------ Roll rates
with tabs[5]:
    R = res["roll"]
    st.write(f"Scenario **{R['scenario']}** (stress factor {R['stress']:.2f})  |  basis: {R['basis']}")
    if any(R["fallback_used"]): st.warning("A Was-bucket row had no accounts - fallback rates were used.")
    c1, c2 = st.columns(2)
    with c1:
        st.markdown("**1. Observed count matrix**"); st.dataframe(R["counts"].style.format("{:,.0f}"), width="stretch")
        st.markdown("**2. Observed % matrix**"); st.dataframe(R["pct"].style.format("{:.2%}"), width="stretch")
    with c2:
        st.markdown("**3. Scenario-stressed matrix**"); st.dataframe(R["stressed"].style.format("{:.2%}"), width="stretch")
        st.markdown("**4. POS-weighted flow**"); show(R["posflow"])
    st.markdown("**Flow rate used by the model** (probability of moving to a worse bucket next month)")
    show(R["flow"])
    st.caption("31-60 → 61+ cannot be observed in your range (no Was=31-60 accounts), so it is the assumption set in Settings.")

# ------------------------------------------------------------------ Data quality
with tabs[6]:
    st.dataframe(res["dq"].style.map(lambda v: "background-color:#F8696B" if v == "REVIEW" else ("background-color:#C6E0B4" if v == "OK" else ""), subset=["Status"]),
                 hide_index=True, width="stretch")
    st.markdown("**Scope of the file**")
    st.dataframe(D["Scope"].astype(object).value_counts().rename_axis("Scope").reset_index(name="Accounts"), hide_index=True)
    nsm = (D["Scope"] != "In scope").to_numpy()
    if nsm.any():
        with st.expander(f"Accounts not scored ({int(nsm.sum()):,}) - first 5,000 shown"):
            cols_ = [c for c in ["acct", "state", "zone", "cluster", "branch", "product", "scheme", "bucket", "wbucket", "dpd", "pos", "status", "Scope"] if c in D.columns]
            st.dataframe(D.loc[nsm, cols_].head(5000), hide_index=True)
