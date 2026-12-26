"""
excel_live.py - builds the Excel workbooks.

mode="live"     LIVE MODEL: every number is an Excel formula tracing back to the 'Assumptions' sheet. Change an assumption and the
                Model, Summary, Roll_Rates, Scenario_Analysis, Customer_Lookup, By_* tables, Queue_* sheets and live Data_Quality
                checks all recalculate.  One workbook holds up to ~100,000 accounts (Excel limit in practice).
mode="summary"  NATIONAL SUMMARY (static values): same sheets without the account-level Model - this is what an all-India
                (up to 1,000,000+ accounts) run produces. Regional live workbooks are built per State from the same results.

The Python engine (model.py) prepares the data and pre-fills cached results, so the file shows correct numbers even before
Excel recalculates.
"""
import io

import numpy as np
import pandas as pd
from xlsxwriter import Workbook
from xlsxwriter.utility import xl_col_to_name as CN, xl_rowcol_to_cell as RC

import model as M

EPOCH = pd.Timestamp("1899-12-30")
BK = '{"Current","1-30","31-60"}'
TOP_TIER = "INDEX(TierName,ROWS(TierName))"
RS_LOCAL = "This workbook's accounts"
RS_NAT = "National (portfolio-wide)"
LIVE_MAX_ROWS = 100_000          # accounts per live workbook (build time ~3 min, file ~70 MB)
N_SCEN = 8                       # scenario rows in the Assumptions table (extra rows are spare)


# ----------------------------------------------------------------------------- small helpers
def _null(v):
    return v is None or v is pd.NaT or (isinstance(v, (float, np.floating)) and (np.isnan(v) or np.isinf(v)))


def _py(v):
    if _null(v):
        return None
    if isinstance(v, np.integer):
        return int(v)
    if isinstance(v, np.floating):
        return float(v)
    if isinstance(v, pd.Timestamp):
        return v.to_pydatetime()
    return v


def _serial(v):
    if _null(v):
        return ""
    return (pd.Timestamp(v) - EPOCH).total_seconds() / 86400.0


def _num(v, default=0.0):
    v = _py(v)
    return default if v is None or isinstance(v, str) else float(v)


def _rank(series, fallback=None):
    r = M._cmap(series, M.RANK, -1).astype(int)
    return r.where(r >= 0, 0 if fallback is None else fallback)


def _abs(r1, c1, r2=None, c2=None, sheet=None):
    a = RC(r1, c1, True, True) if r2 is None else RC(r1, c1, True, True) + ":" + RC(r2, c2, True, True)
    return f"='{sheet}'!{a}" if sheet else "=" + a


def _cv(v):
    """cached value for write_formula"""
    return "" if _null(v) else (v if isinstance(v, str) else float(v))


def build_live_excel(res, mode="live", roll_source=None, guide=False) -> bytes:
    live = mode == "live"
    d = res["df"].reset_index(drop=True) if live else None
    P, rd, T, K, Q, R = res["params"], res["report_date"], res["tables"], res["kpis"], res["queues"], res["roll"]
    region = res.get("region")
    N = len(d) if live else int(K["Total accounts in file"])
    roll_source = roll_source or (RS_NAT if region else RS_LOCAL)
    SA = M.scenario_analysis(res)
    buf = io.BytesIO()
    wb = Workbook(buf, {"constant_memory": True, "nan_inf_to_errors": True,
                        "strings_to_formulas": False, "strings_to_urls": False})

    # ------------------------------------------------------------------ formats
    def F(**k):
        return wb.add_format({"font_name": "Arial", "font_size": 10, **k})
    INR = '#,##0;(#,##0);"-"'
    fm = {"txt": F(), "int": F(num_format="0"), "n0": F(num_format="#,##0"), "inr": F(num_format=INR), "dec": F(num_format="0.0"),
          "pct": F(num_format="0.0%"), "date": F(num_format="dd-mmm-yy"), "p2": F(num_format="0.00%")}
    cell = {"txt": F(border=1), "int": F(num_format="#,##0", border=1), "inr": F(num_format=INR, border=1), "dec": F(num_format="0.0", border=1),
            "pct": F(num_format="0.0%", border=1), "date": F(num_format="dd-mmm-yy", border=1), "p2": F(num_format="0.00%", border=1),
            "d2": F(num_format="0.00", border=1)}
    title = F(bold=True, font_size=14); sub = F(bold=True, font_size=11, font_color="#1F3864")
    note = F(italic=True, font_color="#595959"); wrapnote = F(italic=True, font_color="#595959", text_wrap=True, valign="top")
    hdr = F(bold=True, font_color="white", bg_color="#1F3864", align="center", valign="vcenter", text_wrap=True, border=1)
    lab = F(border=1); labb = F(border=1, bold=True)
    INP = dict(font_color="#0000FF", bg_color="#FFF2CC", border=1)
    inp = {"txt": F(**INP), "int": F(num_format="0", **INP), "dec": F(num_format="0.0", **INP), "d2": F(num_format="0.00", **INP),
           "pct": F(num_format="0%", **INP), "p1": F(num_format="0.0%", **INP), "date": F(num_format="dd-mmm-yyyy", **INP),
           "inr": F(num_format="#,##0", **INP), "text": F(num_format="@", **INP)}
    calc = {"pct": F(num_format="0.0%", border=1, bg_color="#F2F2F2"), "d2": F(num_format="0.00", border=1, bg_color="#F2F2F2"),
            "txt": F(border=1, bg_color="#F2F2F2")}
    HG = {g: F(bold=True, font_color="white", bg_color=c, align="center", valign="vcenter", text_wrap=True, border=1)
          for g, c in {"id": "#1F3864", "loan": "#2E75B6", "dq": "#C55A11", "pay": "#1F6F6B", "ew": "#7F6000", "score": "#C55A11",
                       "res": "#5B3A8E", "calc": "#7F7F7F", "scope": "#404040"}.items()}
    wfmt = F(bold=True, font_color="#7F6000", bg_color="#FFF2CC", num_format="0.0%", align="center", border=1)

    def kind(col):
        c = str(col).lower()
        if c.startswith("flow") or c == "% of total pos":
            return "pct" if c == "% of total pos" else "p2"
        if "%" in c or "rate" in c or "prob" in c:
            return "pct"
        if "(₹)" in c or c.startswith("pos") or "arrears" in c or c in ("emi", "loan amount"):
            return "inr"
        if "score" in c or "avg" in c:
            return "dec"
        if "factor" in c:
            return "d2"
        return "int" if c in ("accounts", "active accounts") else "txt"

    def fw(ws, r, c, formula, f_, cached):
        """formula in live mode, plain value in summary (static) mode"""
        if live:
            ws.write_formula(r, c, formula, f_, cached)
        elif isinstance(cached, str):
            ws.write_string(r, c, cached, f_)
        else:
            ws.write_number(r, c, cached, f_)

    # ------------------------------------------------------------------ sheets (tab order)
    geo = [nm for nm in ["State", "Zone", "Cluster", "Branch", "Field officer"] if nm in T]
    order = ["Assumptions", "Summary", "This_Month", "Datewise", "Roll_Rates", "Scenario_Analysis", "Product_SG", "Product_GEL"]
    if live:
        order += ["Customer_Lookup"]
    order += [f"By_{nm.replace(' ', '_')}" for nm in geo]
    order += ["Queue_" + s.replace(" ", "_") for s in M.SEGMENT_ORDER]
    order += (["Model", "Not_Scored"] if live else []) + ["Data_Quality"]
    S = {nm: wb.add_worksheet(nm) for nm in order}
    ttl_suffix = f"  -  {region}" if region else ""

    # ======================================================================= ASSUMPTIONS
    ws = S["Assumptions"]
    ws.set_column(0, 0, 2); ws.set_column(1, 1, 72); ws.set_column(2, 4, 19); ws.set_column(5, 5, 46)
    ws.hide_gridlines(2)

    def dn(name, r1, c1, r2=None, c2=None):
        wb.define_name(name, _abs(r1, c1, r2, c2, "Assumptions"))

    r = 0
    atxt = (("ASSUMPTIONS  -  change the yellow cells; the whole workbook recalculates" if live else
             "ASSUMPTIONS USED FOR THIS RUN (reference - this is a static summary workbook)") if guide else "ASSUMPTIONS")
    ws.write(r, 1, atxt + ttl_suffix, title); r += 1
    if guide:
        if live:
            txt1 = ("Blue-on-yellow cells are inputs. Every figure in Model, Summary, Roll_Rates, Scenario_Analysis, Customer_Lookup, By_*, Queue_* and the live Data_Quality "
                    "checks is a formula linked to these cells. Grey cells are calculated here. Keep the MOB curve and tier cut-offs in ascending order and type scheme codes as text.")
            txt2 = ("Fixed data-prep columns (not driven by assumptions): scope classification, EMIs in arrears, arrears % POS, POS % loan, last-payment lateness. "
                    "By_* tables keep the row order they were generated in - use the filter arrows to re-sort after changing assumptions.")
        else:
            txt1 = ("This national summary is a SNAPSHOT of the assumptions below (values, not formulas) so that 1,000,000+ accounts can be reported. To change assumptions: "
                    "change them in the app and regenerate, or open a regional LIVE workbook (one per State) where every figure is a formula linked to this sheet.")
            txt2 = "The tables in this workbook are computed on the full portfolio, using the assumptions listed here."
        ws.merge_range(r, 1, r, 5, txt1, wrapnote); ws.set_row(r, 42); r += 1
        ws.merge_range(r, 1, r, 5, txt2, wrapnote); ws.set_row(r, 30)
    r += 2
    gn = (lambda r_, c_, t: ws.write(r_, c_, t, note)) if guide else (lambda r_, c_, t: None)

    def section(t):
        nonlocal r
        ws.write(r, 1, t, sub); r += 1

    def header(*cols):
        nonlocal r
        for j, h in enumerate(cols):
            ws.write(r, 1 + j, h, hdr)
        r += 1

    # ---- 1. general
    section("1. General & scenario")
    ws.write(r, 1, "Report date (data as-of)", lab); ws.write_datetime(r, 2, pd.Timestamp(rd).to_pydatetime(), inp["date"])
    gn(r, 3, "Drives 'days since last paid' and 'days to next due'"); dn("ReportDate", r, 2); r += 1
    ws.write(r, 1, "Scenario", lab); ws.write(r, 2, P["scenario"], inp["txt"]); gn(r, 3, "Pick from the scenario table below")
    dn("Scenario", r, 2); scen_cell = r; r += 1
    ws.write(r, 1, "Scenario stress factor (calculated)", lab)
    fw(ws, r, 2, "=VLOOKUP(Scenario,ScenTbl,2,FALSE)", calc["d2"], float(R["stress"])); gn(r, 3, "Multiplies roll rates; <1 = improvement")
    dn("ScenFactor", r, 2); r += 1
    ws.write(r, 1, "Roll-rate basis", lab); ws.write(r, 2, P["flow_basis"], inp["txt"])
    gn(r, 3, "'Observed' = Was->Current as in file; 'Projected' = uses PROJECTED_BUCKET"); dn("FlowBasis", r, 2); basis_cell = r; r += 1
    ws.write(r, 1, "Roll-rate source (counts & average score per bucket)", lab); ws.write(r, 2, roll_source, inp["txt"])
    gn(r, 3, "National = use the portfolio-wide figures in section 6c (regional workbooks); This workbook = recompute from its own accounts")
    dn("RollSource", r, 2); rs_cell = r; r += 1
    ws.write(r, 1, "Priority-queue ranking basis", lab); ws.write(r, 2, P["queue_basis"], inp["txt"]); gn(r, 3, "Score x POS   or   POS at Risk")
    dn("QueueBasis", r, 2); qb_cell = r; r += 1
    if guide:
        ws.write(r, 1, "Queue sheets list every account of each segment", lab)
    r += 2
    ws.data_validation(basis_cell, 2, basis_cell, 2, {"validate": "list", "source": ["Observed (Was -> Current)", "Projected month-end (assumes no further payment)"]})
    ws.data_validation(rs_cell, 2, rs_cell, 2, {"validate": "list", "source": [RS_LOCAL, RS_NAT]})
    ws.data_validation(qb_cell, 2, qb_cell, 2, {"validate": "list", "source": ["Score x POS", "POS at Risk"]})

    # ---- 2. weights
    section("2. Scoring weights (auto-normalised to 100%)")
    header("Component", "Raw weight", "Normalised weight")
    w0 = r
    wraw = np.array([P["weights"][k] for k, _ in M.COMPONENTS], float); wnorm = wraw / wraw.sum()
    for i, (k, n) in enumerate(M.COMPONENTS):
        ws.write(r, 1, n, lab)
        ws.write_number(r, 2, float(P["weights"][k]), inp["int"])
        fw(ws, r, 3, f"=C{r + 1}/SUM(W_raw)", calc["pct"], float(wnorm[i])); r += 1
    dn("W_raw", w0, 2, r - 1, 2); dn("W_norm", w0, 3, r - 1, 3)
    ws.write(r, 1, "Total", labb); fw(ws, r, 2, "=SUM(W_raw)", labb, float(wraw.sum()))
    fw(ws, r, 3, "=SUM(W_norm)", calc["pct"], 1.0); r += 2

    # ---- 3. caps
    section("3. Score scaling caps")
    for nm, key, txt_, f_ in [("MaxDPD", "max_dpd", "Max DPD for scaling (DPD score = DPD / this x 100)", "int"),
                              ("ArrCap", "arr_cap", "Arrears intensity cap (arrears / POS at which score = 100)", "d2"),
                              ("LateCap", "late_cap", "Last-payment lateness cap (days at which score = 100)", "int"),
                              ("Grace", "grace", "Recency grace (days since last paid before score starts)", "int"),
                              ("RecCap", "rec_cap", "Recency cap (days at which score = 100; also used when never paid)", "int")]:
        ws.write(r, 1, txt_, lab); ws.write_number(r, 2, float(P[key]), inp[f_]); dn(nm, r, 2); r += 1
    r += 1

    # ---- 4. component tables
    section("4a. Roll-direction score")
    header("Roll status", "Score (0-100)")
    t0 = r
    for k, v in P["roll_scores"].items():
        ws.write_string(r, 1, k, lab); ws.write_number(r, 2, float(v), inp["int"]); r += 1
    dn("RollTbl", t0, 1, r - 1, 2); r += 1

    section("4b. EMIs-in-arrears score")
    header("EMIs in arrears", "Score (0-100)")
    t0 = r
    for k, v in P["emi_scores"].items():
        ws.write_number(r, 1, k, lab); ws.write_number(r, 2, float(v), inp["int"]); r += 1
    dn("EmiTbl", t0, 1, r - 1, 2); r += 1

    section("4c. NPA-stage severity (Was NPA stage)  -  add new stages in the blank rows")
    header("Was NPA stage", "Severity (0-4)")
    t0 = r
    for k, v in P["npa_sev"].items():
        ws.write_string(r, 1, str(k), inp["text"]); ws.write_number(r, 2, float(v), inp["int"]); r += 1
    for _ in range(8):
        ws.write_blank(r, 1, None, inp["text"]); ws.write_blank(r, 2, None, inp["int"]); r += 1
    dn("NpaTbl", t0, 1, r - 1, 2); dn("NpaStages", t0, 1, r - 1, 1); dn("NpaSev", t0, 2, r - 1, 2); r += 1

    section("4d. MOB vintage curve (score applies from this MOB until the next row)")
    header("From MOB", "Score (0-100)")
    t0 = r
    for b_, v in sorted(P["mob_curve"]):
        ws.write_number(r, 1, float(b_), inp["int"]); ws.write_number(r, 2, float(v), inp["int"]); r += 1
    dn("MobFrom", t0, 1, r - 1, 1); dn("MobScore", t0, 2, r - 1, 2); r += 1

    section("4e. Scheme risk points  -  add new schemes in the blank rows (type the code as text)")
    header("Scheme (ProductID)", "Product", "Risk points (0-100)")
    t0 = r
    if live:
        prod_of = d.drop_duplicates("scheme").set_index("scheme")["product"].to_dict(); present = set(d["scheme"].unique())
    else:
        prod_of = T["Scheme"].set_index("Scheme")["Product"].to_dict(); present = set(T["Scheme"]["Scheme"])
    schemes = sorted(present | set(P["scheme_pts"].keys()))
    for s_ in schemes:
        ws.write_string(r, 1, str(s_), inp["text"]); ws.write_string(r, 2, str(prod_of.get(s_, "")), lab)
        ws.write_number(r, 3, float(P["scheme_pts"].get(s_, P["scheme_default"])), inp["int"]); r += 1
    for _ in range(10):
        ws.write_blank(r, 1, None, inp["text"]); ws.write_blank(r, 2, None, lab); ws.write_blank(r, 3, None, inp["int"]); r += 1
    dn("SchTbl", t0, 1, r - 1, 3); dn("SchemeList", t0, 1, r - 1, 1)
    ws.write(r, 1, "Default points for schemes not listed", lab); ws.write_number(r, 3, float(P["scheme_default"]), inp["int"]); dn("SchDefault", r, 3); r += 2

    # ---- 5. floors & tiers
    section("5a. Bucket score floors   (final score = floor + (100 - floor) x base score / 100)")
    header("Bucket", "Score floor")
    t0 = r
    for b_ in M.BUCKETS:
        ws.write(r, 1, b_, lab); ws.write_number(r, 2, float(P["floors"][b_]), inp["int"]); r += 1
    dn("FloorTbl", t0, 2, r - 1, 2); r += 1

    section("5b. Risk tiers & collection actions  (keep 'starts at score' ascending)")
    ws.write(r, 1, "Risk tier", hdr); ws.write(r, 2, "Starts at score", hdr); ws.merge_range(r, 3, r, 5, "Collection action", hdr); r += 1
    t0 = r
    for lo, nm, act in sorted(P["tiers"], key=lambda t: t[0]):
        ws.write_string(r, 1, nm, inp["txt"]); ws.write_number(r, 2, float(lo), inp["int"]); ws.merge_range(r, 3, r, 5, act, inp["txt"]); r += 1
    dn("TierName", t0, 1, r - 1, 1); dn("TierLow", t0, 2, r - 1, 2); dn("TierAct", t0, 3, r - 1, 3)
    ws.write(r, 1, "n/a  (not scored: closed / written off / out of scope)", lab); ws.write(r, 2, "n/a", lab)
    ws.merge_range(r, 3, r, 5, P.get("na_action", "Account closed"), inp["txt"]); dn("NAAction", r, 3); r += 2

    # ---- 6. probability
    section("6. Roll-forward probability")
    for nm, val, txt_, f_ in [("Flow61", P["flow61"], "Assumed 31-60 -> 61+ roll rate (not observable in this data range)", "pct"),
                              ("Tilt", P["tilt"], "Probability tilt per 10 score points above / below bucket average", "d2"),
                              ("MultMin", P["mult_min"], "Score multiplier floor", "d2"),
                              ("MultMax", P["mult_max"], "Score multiplier cap", "d2"),
                              ("Pcap", P["pcap"], "Maximum probability", "pct"),
                              ("LGD", P["lgd"], "Loss given default - expected loss = POS at risk x LGD", "pct"),
                              ("FB_Cur", P["fallback_flow"][0], "Fallback flow rate Current -> worse (only if no 'Was Current' accounts)", "pct"),
                              ("FB_130", P["fallback_flow"][1], "Fallback flow rate 1-30 -> 31-60 (only if no 'Was 1-30' accounts)", "pct"),
                              ("FB_Back", 0.02, "Fallback roll-back rate 1-30 -> Current (only if no 'Was 1-30' accounts)", "pct")]:
        ws.write(r, 1, txt_, lab); ws.write_number(r, 2, float(val), inp[f_]); dn(nm, r, 2); r += 1
    r += 1
    section(f"6b. Scenario table  (stress factor applied to roll rates; {N_SCEN - len(P['scenarios'])} spare rows for your own scenarios)")
    header("Scenario", "Factor")
    t0 = r
    items = list(P["scenarios"].items())
    for i in range(N_SCEN):
        if i < len(items):
            ws.write_string(r, 1, items[i][0], inp["txt"]); ws.write_number(r, 2, float(items[i][1]), inp["d2"])
        else:
            ws.write_blank(r, 1, None, inp["txt"]); ws.write_blank(r, 2, None, inp["d2"])
        r += 1
    dn("ScenTbl", t0, 1, r - 1, 2); dn("ScenNames", t0, 1, r - 1, 1); dn("ScenFactors", t0, 2, r - 1, 2)
    ws.data_validation(scen_cell, 2, scen_cell, 2, {"validate": "list", "source": f"=$B${t0 + 1}:$B${r}"}); r += 1
    section("6c. National reference - used when Roll-rate source = National")
    header("Roll counts (Was -> Is)", "Is Current", "Is 1-30", "Is 31-60")
    t0 = r
    for i in range(2):
        ws.write(r, 1, f"Was {M.BUCKETS[i]}", lab)
        for j in range(3):
            ws.write_number(r, 2 + j, float(R["counts"].iloc[i, j]), inp["int"])
        r += 1
    dn("NatCnt", t0, 2, r - 1, 4)
    ws.write(r, 1, "Average final score by current bucket (Current / 1-30 / 31-60)", lab)
    for j in range(3):
        ws.write_number(r, 2 + j, float(R["flow"]["Avg final score"].iloc[j]), inp["dec"])
    dn("NatAvgF", r, 2, r, 4); r += 2
    section("6d. Sensitivity grid - stress factors shown on Scenario_Analysis")
    t0 = r
    for i, f_ in enumerate(M.SENS_FACTORS):
        ws.write(r, 1, f"Sensitivity factor {i + 1}", lab); ws.write_number(r, 2, float(f_), inp["d2"]); r += 1
    dn("SensFactors", t0, 2, r - 1, 2); r += 1

    # ---- 7. early warning & alerts
    section("7. Early-warning flags & alerts")
    for nm, key, txt_, f_ in [("EwPoints", "ew_points", "Points per early-warning flag (S11 = flags x points, max 100)", "int"),
                              ("StaleDays", "stale_days", "EW5 Stale payer: Current bucket, days since last paid >", "int"),
                              ("FirstEmiMob", "first_emi_mob", "EW1 First-EMI default: MOB <=", "int"),
                              ("PreDueDays", "pre_due_days", "Pre-due 'Call now' window (days to next EMI)", "int"),
                              ("PreDueMin", "pre_due_min", "Pre-due alert minimum final score", "int")]:
        ws.write(r, 1, txt_, lab); ws.write_number(r, 2, float(P[key]), inp[f_]); dn(nm, r, 2); r += 1
    r += 1
    section("7b. EW4 high-ticket POS threshold by product (₹)  -  add products in the blank rows")
    header("Product", "POS threshold (₹)")
    t0 = r
    for k, v in P["high_ticket"].items():
        ws.write_string(r, 1, k, inp["text"]); ws.write_number(r, 2, float(v), inp["inr"]); r += 1
    for _ in range(4):
        ws.write_blank(r, 1, None, inp["text"]); ws.write_blank(r, 2, None, inp["inr"]); r += 1
    dn("HTTbl", t0, 1, r - 1, 2)
    ws.write(r, 1, "Default threshold for other products", lab); ws.write_number(r, 2, float(P["high_ticket_default"]), inp["inr"]); dn("HTDefault", r, 2); r += 1
    if live:
        # ======================================================================= MODEL columns
        crank = _rank(d["bucket"]); wrank = _rank(d["wbucket"]); prank = _rank(d["proj_bucket"], crank)
        use_proj = str(P["flow_basis"]).startswith("Projected")
        brank = prank if use_proj else crank
        pidx = pd.Series(np.where(d["Active flag"] == 1, d["Priority index"] + (np.arange(N) + 3) / 1e9, np.nan), index=d.index)
        spec = []
        fm["d2"] = F(num_format="0.00")

        def V(key, hdr_, grp, w, f_, series):
            spec.append(dict(key=key, hdr=hdr_, grp=grp, w=w, f=f_, kind="v", vals=series))

        def Fm(key, hdr_, grp, w, f_, tmpl, cached):
            spec.append(dict(key=key, hdr=hdr_, grp=grp, w=w, f=f_, kind="f", t=tmpl, vals=cached))

        g = lambda c: d[c] if c in d.columns else pd.Series([None] * N)
        V("Acct", "AccountID", "id", 17, "txt", g("acct")); V("Client", "CLIENTID", "id", 13, "txt", g("client")); V("Zone", "Zone", "id", 11, "txt", g("zone"))
        V("State", "State", "id", 11, "txt", g("state")); V("Cluster", "Cluster", "id", 15, "txt", g("cluster")); V("Branch", "Branch", "id", 16, "txt", g("branch"))
        V("Center", "Center Name", "id", 16, "txt", g("center_name")); V("FO", "Field Officer ID", "id", 12, "txt", g("fo"))
        V("Cust", "Customer Name", "id", 20, "txt", g("cust_name")); V("Mobile", "Mobile", "id", 13, "txt", g("mobile"))
        V("Product", "Product", "loan", 9, "txt", g("product")); V("Scheme", "Scheme", "loan", 9, "txt", g("scheme"))
        V("Disb", "Disbursal Date", "loan", 12, "date", g("disb_date")); V("Loan", "Loan Amount", "loan", 11, "inr", g("loan"))
        V("Tenure", "Tenure", "loan", 8, "int", g("tenure")); V("Mob", "MOB", "loan", 6, "int", g("mob")); V("Emi", "EMI", "loan", 9, "inr", g("emi"))
        V("Pos", "Current POS", "loan", 12, "inr", g("pos")); V("WasPos", "Was POS", "loan", 12, "inr", g("wpos"))
        V("Bucket", "Current Bucket", "dq", 10, "txt", g("bucket")); V("Dpd", "Current DPD", "dq", 8, "int", g("dpd"))
        V("WasBucket", "Was Bucket", "dq", 10, "txt", g("wbucket")); V("WNpa", "Was NPA Stage", "dq", 9, "txt", g("wnpa"))
        V("RollFinal", "Roll Rate", "dq", 10, "txt", g("roll_final")); V("Proj", "Projected Bucket", "dq", 11, "txt", g("proj_bucket"))
        V("TArr", "Total Arrears", "dq", 11, "inr", g("tarr")); V("Emis", "EMIs In Arrears", "dq", 9, "int", d["EMIs in arrears"])
        V("ArrPct", "Arrears % POS", "dq", 9, "pct", d["Arrears % POS"]); V("PosLoan", "POS % Loan", "dq", 9, "pct", d["POS % Loan"])
        V("LastPaid", "Last Paid Date", "pay", 12, "date", g("lastpaid")); V("CurDue", "Current Month Due Date", "pay", 12, "date", g("cur_due"))
        V("NextDue", "Next Month Due Date", "pay", 12, "date", g("next_due")); V("Late", "Last Pmt Lateness (days)", "pay", 10, "int", d["Last payment lateness (days)"])
        V("AvgPayDay", "Avg Paid Day", "pay", 8, "int", g("Avg paid day")); V("ProjPay", "Projected Payment", "pay", 12, "txt", g("Projected payment"))
        V("PayState", "Payment State", "pay", 12, "txt", g("Payment state")); V("PPay", "P(pay next mo)", "pay", 10, "pct", g("Pay next month prob"))
        V("PaidSD", "Paid Day SD", "pay", 7, "dec", g("Paid day SD")); V("AvgLate", "Avg Days Late", "pay", 8, "dec", g("Avg days late"))
        V("Scope", "Scope", "scope", 24, "txt", d["Scope"]); V("Active", "Active Flag", "scope", 7, "int", d["Active flag"])
        V("Segment", "Segment", "scope", 14, "txt", d["Segment"]); V("Bad", "Bad Loan Flag", "scope", 7, "int", d["Bad loan flag"])
        # ---- calculated: ranks and payment timing
        A_ = lambda L: f"{L['Active']}§"
        Fm("CurRank", "Current Bucket Rank", "calc", 8, "int", lambda L: f'=IFERROR(MATCH({L["Bucket"]}§,{BK},0)-1,0)', crank)
        Fm("WasRank", "Was Bucket Rank", "calc", 8, "int", lambda L: f'=IFERROR(MATCH({L["WasBucket"]}§,{BK},0)-1,0)', wrank)
        Fm("ProjRank", "Projected Bucket Rank", "calc", 9, "int", lambda L: f'=IFERROR(MATCH({L["Proj"]}§,{BK},0)-1,{L["CurRank"]}§)', prank)
        Fm("BasisRank", "Roll-Basis Rank", "calc", 9, "int", lambda L: f'=IF(LEFT(FlowBasis,9)="Projected",{L["ProjRank"]}§,{L["CurRank"]}§)', brank)
        Fm("DaysPaid", "Days Since Paid", "pay", 9, "int", lambda L: f'=IF(ISNUMBER({L["LastPaid"]}§),MAX(0,ReportDate-{L["LastPaid"]}§),RecCap)', d["Days since last paid"])
        Fm("Upcoming", "Next EMI Due", "pay", 12, "date", lambda L: f'=IF(ISNUMBER({L["NextDue"]}§),{L["NextDue"]}§,IF(AND(ISNUMBER({L["CurDue"]}§),{L["CurDue"]}§>=ReportDate),{L["CurDue"]}§,""))',
           d["Next EMI due date"].map(lambda v: _serial(v)))
        Fm("DaysNext", "Days To Next Due", "pay", 9, "int", lambda L: f'=IF(ISNUMBER({L["Upcoming"]}§),{L["Upcoming"]}§-ReportDate,"")', d["Days to next due"].map(lambda v: "" if _null(v) else float(v)))
        # ---- early warning
        ewf = [
            ("ew1", lambda L: f'=IF({A_(L)}=1,IF(AND(ISNUMBER({L["Mob"]}§),{L["Mob"]}§<=FirstEmiMob,{L["Dpd"]}§>0),1,0),0)'),
            ("ew2", lambda L: f'=IF({A_(L)}=1,IF(AND(ISNUMBER({L["Tenure"]}§),{L["Mob"]}§>={L["Tenure"]}§,{L["Pos"]}§>0),1,0),0)'),
            ("ew3", lambda L: f'=IF({A_(L)}=1,IF(AND({L["WasRank"]}§>=1,{L["CurRank"]}§>=1),1,0),0)'),
            ("ew4", lambda L: f'=IF({A_(L)}=1,IF(AND({L["CurRank"]}§>=1,{L["Pos"]}§>=IFERROR(VLOOKUP({L["Product"]}§,HTTbl,2,FALSE),HTDefault)),1,0),0)'),
            ("ew5", lambda L: f'=IF({A_(L)}=1,IF(AND({L["CurRank"]}§=0,{L["DaysPaid"]}§>StaleDays),1,0),0)'),
        ]
        for (k_, lab_, desc), (_, tf) in zip(M.EW_FLAGS, ewf):
            Fm(k_, f"EW: {lab_}", "ew", 9, "int", tf, d[k_])
        Fm("EwCount", "EW Count", "ew", 7, "int", lambda L: f'=SUM({L["ew1"]}§:{L["ew5"]}§)', d["EW flag count"])
        Fm("EwText", "Early-Warning Flags", "ew", 24, "txt",
           lambda L: '=TRIM(' + "&".join(f'IF({L[k_]}§=1,"{lab_} ","")' for k_, lab_, _ in M.EW_FLAGS) + ')', d["Early-warning flags"])
        # ---- component scores
        sc = {
            "s_dpd": lambda L: f'=IF({A_(L)}=1,MIN(100,MAX(0,{L["Dpd"]}§/MaxDPD*100)),0)',
            "s_roll": lambda L: f'=IF({A_(L)}=1,IF(AND({L["CurRank"]}§=0,{L["RollFinal"]}§="Stable"),0,IFERROR(VLOOKUP({L["RollFinal"]}§,RollTbl,2,FALSE),0)),0)',
            "s_arr": lambda L: f'=IF({A_(L)}=1,MIN(100,MAX(0,{L["ArrPct"]}§/ArrCap*100)),0)',
            "s_emi": lambda L: f'=IF({A_(L)}=1,IFERROR(VLOOKUP({L["Emis"]}§,EmiTbl,2,FALSE),0),0)',
            "s_late": lambda L: f'=IF({A_(L)}=1,MIN(100,MAX(0,{L["Late"]}§/LateCap*100)),0)',
            "s_rec": lambda L: f'=IF({A_(L)}=1,MIN(100,MAX(0,MAX(0,{L["DaysPaid"]}§-Grace)/MAX(1,RecCap-Grace)*100)),0)',
            "s_npa": lambda L: f'=IF({A_(L)}=1,IFERROR(VLOOKUP({L["WNpa"]}§,NpaTbl,2,FALSE),0)/MAX(1,MAX(NpaSev))*100,0)',
            "s_mob": lambda L: f'=IF({A_(L)}=1,LOOKUP(MAX(N({L["Mob"]}§),INDEX(MobFrom,1)),MobFrom,MobScore),0)',
            "s_sch": lambda L: f'=IF({A_(L)}=1,IFERROR(VLOOKUP({L["Scheme"]}§,SchTbl,3,FALSE),SchDefault),0)',
            "s_out": lambda L: f'=IF({A_(L)}=1,MIN(100,MAX(0,{L["PosLoan"]}§*100)),0)',
            "s_ew": lambda L: f'=IF({A_(L)}=1,MIN(100,MAX(0,{L["EwCount"]}§*EwPoints)),0)',
        }
        for i, (k_, n_) in enumerate(M.COMPONENTS):
            Fm(k_, n_, "score", 10, "dec", sc[k_], d[k_])
        # ---- results
        Fm("Base", "Base Risk Score", "res", 9, "dec", lambda L: f'=IF({A_(L)}=1,SUMPRODUCT({L["s_dpd"]}$1:{L["s_ew"]}$1,{L["s_dpd"]}§:{L["s_ew"]}§),0)', d["Base risk score"])
        Fm("Floor", "Score Floor", "res", 8, "int", lambda L: f'=IF({A_(L)}=1,INDEX(FloorTbl,{L["CurRank"]}§+1),0)', d["Score floor"])
        Fm("Final", "FINAL RISK SCORE", "res", 11, "dec", lambda L: f'=IF({A_(L)}=1,ROUND({L["Floor"]}§+(100-{L["Floor"]}§)*{L["Base"]}§/100,1),0)', d["FINAL RISK SCORE"])
        Fm("Tier", "Risk Tier", "res", 10, "txt", lambda L: f'=IF({A_(L)}=1,LOOKUP({L["Final"]}§,TierLow,TierName),"n/a")', d["Risk tier"])
        Fm("Action", "Collection Action", "res", 52, "txt", lambda L: f'=IF({A_(L)}=1,LOOKUP({L["Final"]}§,TierLow,TierAct),NAAction)', d["Collection action"])
        Fm("Mult", "Prob Multiplier", "calc", 9, "d2", lambda L: f'=IF({A_(L)}=1,MIN(MultMax,MAX(MultMin,1+Tilt*({L["Final"]}§-INDEX(AvgF,{L["CurRank"]}§+1))/10)),0)', d["Prob multiplier"])
        Fm("Prob", "Roll-Fwd Probability", "res", 11, "pct",
           lambda L: f'=IF({A_(L)}=1,MIN(Pcap,INDEX(FlowUsed,{L["CurRank"]}§+1)*{L["Mult"]}§),0)', d["Roll-forward probability"])
        Fm("PosAtRisk", "POS At Risk (₹)", "res", 12, "inr", lambda L: f'=ROUND({L["Pos"]}§*{L["Prob"]}§,0)', d["POS at risk"])
        Fm("Priority", "Priority Index", "res", 12, "inr",
           lambda L: f'=IF({A_(L)}=1,IF(QueueBasis="Score x POS",ROUND({L["Final"]}§/100*{L["Pos"]}§,2),{L["PosAtRisk"]}§),0)', d["Priority index"])
        Fm("PKey", "Priority Key (unique)", "calc", 12, "dec", lambda L: f'=IF({A_(L)}=1,{L["Priority"]}§+ROW()/1E9,"")', pidx.map(lambda v: "" if _null(v) else float(v)))
        Fm("PreDue", "Pre-Due Alert", "res", 10, "txt",
           lambda L: f'=IF(AND({A_(L)}=1,ISNUMBER({L["DaysNext"]}§),{L["DaysNext"]}§>=0,{L["DaysNext"]}§<=PreDueDays,{L["Final"]}§>=PreDueMin),"Call now","")', d["Pre-due alert"])

        L = {s["key"]: CN(j) for j, s in enumerate(spec)}
        JI = {s["key"]: j for j, s in enumerate(spec)}
        last = N + 2                                    # last Excel row of data (header row 2, data from row 3)
        for s in spec:
            wb.define_name("m_" + s["key"], f"=Model!${L[s['key']]}$3:${L[s['key']]}${max(last, 3)}")

        # ---- write Model
        ws = S["Model"]
        nsc = len(M.COMPONENTS); first_sc = JI["s_dpd"]
        ws.write(0, first_sc - 1, "Weight (from Assumptions) →", F(bold=True, align="right", font_color="#7F6000"))
        for i in range(nsc):
            ws.write_formula(0, first_sc + i, f"=INDEX(W_norm,{i + 1})", wfmt, float(wnorm[i]))
        for j, s in enumerate(spec):
            ws.write(1, j, s["hdr"], HG[s["grp"]]); ws.set_column(j, j, s["w"])
        ws.set_row(1, 42)
        cs = []
        for s in spec:
            fmt_ = fm[s["f"]]; isdate = s["f"] == "date" and s["kind"] == "v"
            if s["kind"] == "v":
                ser = s["vals"]
                if isdate:
                    vals = [None if _null(v) else pd.Timestamp(v).to_pydatetime() for v in ser]
                else:
                    vals = [_py(v) for v in ser]
                    vals = [("" if v == "" else v) for v in vals]
                cs.append(("v", fmt_, None, vals, isdate))
            else:
                tmpl = s["t"](L)
                vals = [("" if _null(v) else (v if isinstance(v, str) else float(v))) for v in s["vals"]]
                cs.append(("f", fmt_, tmpl, vals, False))
        ncol = len(cs)
        for i in range(N):
            rr = i + 2; xr = str(rr + 1)
            for j in range(ncol):
                kd, fmt_, tmpl, vals, isdate = cs[j]
                v = vals[i]
                if kd == "f":
                    ws.write_formula(rr, j, tmpl.replace("§", xr), fmt_, v)
                elif v is None or v == "":
                    continue
                elif isdate:
                    ws.write_datetime(rr, j, v, fmt_)
                elif isinstance(v, str):
                    ws.write_string(rr, j, v, fmt_)
                else:
                    ws.write_number(rr, j, v, fmt_)
        ws.freeze_panes(2, 2); ws.autofilter(1, 0, N + 1, ncol - 1)
        tc, fc, bc = JI["Tier"], JI["Final"], JI["Bucket"]
        for t_, colr in [("Critical", "#F8696B"), ("High", "#FFC000"), ("Moderate", "#FFEB84"), ("Low", "#C6E0B4")]:
            ws.conditional_format(2, tc, N + 1, tc, {"type": "cell", "criteria": "==", "value": f'"{t_}"', "format": wb.add_format({"bg_color": colr})})
        for t_, colr in [("31-60", "#F4B183"), ("1-30", "#FFE699")]:
            ws.conditional_format(2, bc, N + 1, bc, {"type": "cell", "criteria": "==", "value": f'"{t_}"', "format": wb.add_format({"bg_color": colr})})
        ws.conditional_format(2, fc, N + 1, fc, {"type": "3_color_scale", "min_type": "num", "min_value": 0, "min_color": "#63BE7B", "mid_type": "num", "mid_value": 40,
                                                 "mid_color": "#FFEB84", "max_type": "num", "max_value": 100, "max_color": "#F8696B"})



    # ======================================================================= ROLL RATES
    ws = S["Roll_Rates"]; ws.set_column(0, 0, 2); ws.set_column(1, 1, 28); ws.set_column(2, 6, 22); ws.hide_gridlines(2)
    ws.write(0, 1, "ROLL RATES & SCENARIO STRESS" + ttl_suffix, title)
    fw(ws, 1, 1, '="Scenario: "&Scenario&" (factor "&TEXT(ScenFactor,"0.00")&")  |  Flow basis: "&FlowBasis&"  |  Source: "&RollSource', note,
       f"Scenario: {R['scenario']} (factor {R['stress']:.2f})  |  Flow basis: {R['basis']}  |  Source: {roll_source}")
    cols3 = ["Is Current", "Is 1-30", "Is 31-60"]; rows2 = ["Was Current", "Was 1-30"]
    ws.write(3, 1, "1. Counts (Was -> Is)", sub)
    for j, h in enumerate([""] + cols3 + ["Row total"]):
        ws.write(4, 1 + j, h, hdr)
    for i in range(2):
        ws.write(5 + i, 1, rows2[i], lab)
        for j in range(3):
            fw(ws, 5 + i, 2 + j, f'=IF(RollSource="{RS_NAT}",INDEX(NatCnt,{i + 1},{j + 1}),COUNTIFS(m_Active,1,m_WasRank,{i},m_BasisRank,{j}))',
               cell["int"], float(R["counts"].iloc[i, j]))
        fw(ws, 5 + i, 5, f"=SUM(C{6 + i}:E{6 + i})", cell["int"], float(R["counts"].iloc[i].sum()))
    ws.write(8, 1, "2. % matrix (fallback rates from Assumptions if a Was-bucket row is empty)", sub)
    for j, h in enumerate([""] + cols3):
        ws.write(9, 1 + j, h, hdr)
    fb = [["=1-FB_Cur", "=FB_Cur", "=0"], ["=FB_Back", "=1-FB_Back-FB_130", "=FB_130"]]
    for i in range(2):
        ws.write(10 + i, 1, rows2[i], lab)
        for j in range(3):
            cl = CN(2 + j)
            fw(ws, 10 + i, 2 + j, f"=IF($F{6 + i}>0,{cl}{6 + i}/$F{6 + i},{fb[i][j][1:]})", cell["p2"], float(R["pct"].iloc[i, j]))
    ws.write(13, 1, "3. Scenario-stressed matrix", sub)
    for j, h in enumerate([""] + cols3):
        ws.write(14, 1 + j, h, hdr)
    st_f = [["=MAX(0,1-(D16+E16))", "=MIN(1,D11*ScenFactor)", "=MIN(1,E11*ScenFactor)"],
            ["=C12/ScenFactor", "=MAX(0,1-(C17+E17))", "=MIN(1,E12*ScenFactor)"]]
    for i in range(2):
        ws.write(15 + i, 1, rows2[i], lab)
        for j in range(3):
            fw(ws, 15 + i, 2 + j, st_f[i][j], cell["p2"], float(R["stressed"].iloc[i, j]))
    ws.write(18, 1, "4. Flow rate used by the model (probability of moving to a worse bucket)", sub)
    for j, h in enumerate(["Bucket", "Observed flow rate", "Scenario flow rate (USED)", "Avg final score", "Basis"]):
        ws.write(19, 1 + j, h, hdr)
    obs_f = ["=D11+E11", "=E12", "=Flow61"]; used_f = ["=D16+E16", "=E17", "=MIN(Pcap,Flow61*ScenFactor)"]
    for i, b_ in enumerate(M.BUCKETS):
        ws.write(20 + i, 1, b_, lab)
        fw(ws, 20 + i, 2, obs_f[i], cell["p2"], float(R["flow"]["Observed flow rate"].iloc[i]))
        fw(ws, 20 + i, 3, used_f[i], cell["p2"], float(R["flow"]["Scenario flow rate (USED)"].iloc[i]))
        fw(ws, 20 + i, 4, f'=IF(RollSource="{RS_NAT}",INDEX(NatAvgF,{i + 1}),IFERROR(AVERAGEIFS(m_Final,m_Active,1,m_CurRank,{i}),50))', cell["dec"],
           float(R["flow"]["Avg final score"].iloc[i]))
        ws.write(20 + i, 5, R["flow"]["Basis"].iloc[i], lab)
    wb.define_name("FlowUsed", "=Roll_Rates!$D$21:$D$23"); wb.define_name("AvgF", "=Roll_Rates!$E$21:$E$23")
    ws.write(24, 1, "5. POS-weighted flow" + ("" if live else " (portfolio)"), sub)
    for j, h in enumerate(["Bucket (was)", "POS that flowed (₹)", "Total Was POS (₹)", "POS flow rate"]):
        ws.write(25, 1 + j, h, hdr)
    for i in range(2):
        pf = R["posflow"].iloc[i]
        ws.write(26 + i, 1, M.BUCKETS[i], lab)
        fw(ws, 26 + i, 2, f'=SUMIFS(m_Pos,m_Active,1,m_WasRank,{i},m_CurRank,">{i}")', cell["inr"], float(pf["POS that flowed (₹)"]))
        fw(ws, 26 + i, 3, f"=SUMIFS(m_WasPos,m_Active,1,m_WasRank,{i})", cell["inr"], float(pf["Total Was POS (₹)"]))
        fw(ws, 26 + i, 4, f"=IFERROR(C{27 + i}/D{27 + i},0)", cell["pct"], float(pf["POS flow rate"]))
    if guide:
        ws.write(29, 1, "31-60 -> 61+ cannot be observed in this data range, so it is the assumption 'Flow61' on the Assumptions sheet.", note)

    # ======================================================================= table helper
    def ftable(ws, r, c0, ttl, df, fdict, fmts=None):
        """Table whose columns in fdict are formulas (static values in summary mode); fdict[col](xlrow, rowvals, colletters) -> formula."""
        ws.write(r, c0, ttl, sub)
        for j, col in enumerate(df.columns):
            ws.write(r + 1, c0 + j, str(col), hdr)
        letters = {col: CN(c0 + j) for j, col in enumerate(df.columns)}
        for i, row in enumerate(df.itertuples(index=False)):
            xr = r + 3 + i
            rv = dict(zip(df.columns, row))
            for j, col in enumerate(df.columns):
                v = _py(rv[col]); k_ = (fmts or {}).get(col) or kind(col)
                if col in fdict:
                    fw(ws, r + 2 + i, c0 + j, fdict[col](xr, rv, letters), cell[k_], _cv(v))
                elif isinstance(v, str) or v is None:
                    ws.write(r + 2 + i, c0 + j, "" if v is None else v, cell["txt"])
                else:
                    ws.write_number(r + 2 + i, c0 + j, float(v), cell[k_])
        return r + 2 + len(df) + 1

    def grp_f(parts, scheme=False):
        """parts = [(Model column key, label column in the table)]: every part must match (multi-criteria COUNTIFS)."""
        def crit(xr, l):
            return "m_Active,1," + ",".join(f"m_{mk},${l[lc]}{xr}" for mk, lc in parts)
        f = {
            "Active accounts": lambda xr, rv, l: f"=COUNTIFS({crit(xr, l)})",
            "POS (₹)": lambda xr, rv, l: f"=SUMIFS(m_Pos,{crit(xr, l)})",
            "1-30 accounts": lambda xr, rv, l: f'=COUNTIFS({crit(xr, l)},m_Bucket,"1-30")',
            "Bad accounts": lambda xr, rv, l: f"=COUNTIFS({crit(xr, l)},m_Bad,1)",
            "Bad rate (accts)": lambda xr, rv, l: f"=IFERROR({l['Bad accounts']}{xr}/{l['Active accounts']}{xr},0)",
            "1-30 rate": lambda xr, rv, l: f"=IFERROR({l['1-30 accounts']}{xr}/{l['Active accounts']}{xr},0)",
            "Bad POS (₹)": lambda xr, rv, l: f"=SUMIFS(m_Pos,{crit(xr, l)},m_Bad,1)",
            "Bad POS %": lambda xr, rv, l: f"=IFERROR({l['Bad POS (₹)']}{xr}/{l['POS (₹)']}{xr},0)",
            "Avg risk score": lambda xr, rv, l: f"=IFERROR(AVERAGEIFS(m_Final,{crit(xr, l)}),0)",
            "POS at risk (₹)": lambda xr, rv, l: f"=SUMIFS(m_PosAtRisk,{crit(xr, l)})",
            "Critical accounts": lambda xr, rv, l: f"=COUNTIFS({crit(xr, l)},m_Tier,{TOP_TIER})",
        }
        if scheme:
            f["Assumed scheme pts"] = lambda xr, rv, l: f"=IFERROR(VLOOKUP(${l['Scheme']}{xr},SchTbl,3,FALSE),SchDefault)"
        return f

    INTS = {"Active accounts": "int", "1-30 accounts": "int", "Bad accounts": "int", "Critical accounts": "int"}

    # ======================================================================= SUMMARY
    ws = S["Summary"]; ws.set_column(0, 0, 2); ws.set_column(1, 1, 44); ws.set_column(2, 14, 15)
    ws.write(0, 1, "COLLECTION RISK MODEL - SUMMARY" + ttl_suffix, title)
    fw(ws, 1, 1, '="As of "&TEXT(ReportDate,"dd-mmm-yyyy")&".  Scope: Was Current/1-30 -> Current/1-30/31-60.  Bad loan = 31-60.  Scenario: "&Scenario&"  |  Flow basis: "&FlowBasis', note,
       f"As of {rd.date():%d-%b-%Y}.  Scope: Was Current/1-30 -> Current/1-30/31-60.  Bad loan = 31-60.  Scenario: {P['scenario']}  |  Flow basis: {P['flow_basis']}")
    ws.write(3, 1, "Key figures", sub)
    kp = ["Report date", "Total accounts in file", "Active in scope", "Closed", "Written off", "Out of scope / other", "Total POS (₹)", "Bad loans (#)",
          "Bad loan POS (₹)", "Bad loan % of POS", "1-30 accounts", "1-30 % of POS", "POS-weighted avg risk score", "POS at risk next month (₹)", "Critical tier (#)"]
    adr = {k: f"C{5 + i}" for i, k in enumerate(kp)}
    kf = {
        "Report date": "=ReportDate", "Total accounts in file": "=COUNTA(m_Acct)", "Active in scope": "=SUM(m_Active)",
        "Closed": '=COUNTIFS(m_Scope,"Closed")', "Written off": '=COUNTIFS(m_Scope,"Written off")',
        "Out of scope / other": '=COUNTIFS(m_Scope,"Out of scope*")+COUNTIFS(m_Scope,"Other*")',
        "Total POS (₹)": "=SUMIFS(m_Pos,m_Active,1)", "Bad loans (#)": "=SUM(m_Bad)", "Bad loan POS (₹)": "=SUMIFS(m_Pos,m_Active,1,m_Bad,1)",
        "Bad loan % of POS": f"=IFERROR({adr['Bad loan POS (₹)']}/{adr['Total POS (₹)']},0)", "1-30 accounts": '=COUNTIFS(m_Active,1,m_Bucket,"1-30")',
        "1-30 % of POS": f'=IFERROR(SUMIFS(m_Pos,m_Active,1,m_Bucket,"1-30")/{adr["Total POS (₹)"]},0)',
        "POS-weighted avg risk score": f"=IFERROR(SUMPRODUCT(m_Final,m_Pos,m_Active)/{adr['Total POS (₹)']},0)",
        "POS at risk next month (₹)": "=SUM(m_PosAtRisk)", "Critical tier (#)": f"=COUNTIFS(m_Active,1,m_Tier,{TOP_TIER})",
    }
    for i, k in enumerate(kp):
        ws.write(4 + i, 1, k, cell["txt"])
        c_ = cell["date"] if k == "Report date" else cell[kind(k)] if kind(k) in ("pct", "inr", "dec") else cell["int"]
        cv = _serial(K[k]) if k == "Report date" else _num(K[k])
        fw(ws, 4 + i, 2, kf[k], c_, cv)
    r = 4 + len(kp) + 1
    b0 = r
    fb_ = {
        "Accounts": lambda xr, rv, l: f"=COUNTIFS(m_Active,1,m_Bucket,$B{xr})",
        "% accounts": lambda xr, rv, l: f"=IFERROR(D{xr}/SUM(m_Active),0)",
        "POS (₹)": lambda xr, rv, l: f"=SUMIFS(m_Pos,m_Active,1,m_Bucket,$B{xr})",
        "% POS": lambda xr, rv, l: f"=IFERROR(F{xr}/{adr['Total POS (₹)']},0)",
        "Total arrears (₹)": lambda xr, rv, l: f"=SUMIFS(m_TArr,m_Active,1,m_Bucket,$B{xr})",
        "Avg DPD": lambda xr, rv, l: f"=IFERROR(AVERAGEIFS(m_Dpd,m_Active,1,m_Bucket,$B{xr}),0)",
        "Avg risk score": lambda xr, rv, l: f"=IFERROR(AVERAGEIFS(m_Final,m_Active,1,m_Bucket,$B{xr}),0)",
        "POS at risk (₹)": lambda xr, rv, l: f"=SUMIFS(m_PosAtRisk,m_Active,1,m_Bucket,$B{xr})",
    }
    r = ftable(ws, r, 1, "1. Bucket summary (active loans)", T["Bucket"], fb_, {"Accounts": "int", "Avg DPD": "dec"})
    t0 = r
    dft = T["Tier x bucket"]
    tb_f = lambda bk: (lambda xr, rv, l: f'=COUNTIFS(m_Active,1,m_Tier,$B{xr},m_Bucket,"{bk}")')
    ft = {"Risk tier": lambda xr, rv, l: f"=INDEX(TierName,{xr - t0 - 2})",
          "Current": tb_f("Current"), "1-30": tb_f("1-30"), "31-60": tb_f("31-60"),
          "Total": lambda xr, rv, l: f"=SUM(C{xr}:E{xr})",
          "POS (₹)": lambda xr, rv, l: f"=SUMIFS(m_Pos,m_Active,1,m_Tier,$B{xr})",
          "POS at risk (₹)": lambda xr, rv, l: f"=SUMIFS(m_PosAtRisk,m_Active,1,m_Tier,$B{xr})",
          "% POS": lambda xr, rv, l: f"=IFERROR(G{xr}/{adr['Total POS (₹)']},0)"}
    r = ftable(ws, r, 1, "2. Risk tier x bucket", dft, ft, {"Current": "int", "1-30": "int", "31-60": "int", "Total": "int"})
    r = ftable(ws, r, 1, "3. Product view", T["Product"], grp_f([("Product", "Product")]), INTS)
    r = ftable(ws, r, 1, "4. Scheme view (compare bad rate with assumed scheme points)", T["Scheme"], grp_f([("Scheme", "Scheme")], True), {**INTS, "Assumed scheme pts": "int"})
    fr = {"Accounts": lambda xr, rv, l: f"=COUNTIFS(m_Active,1,m_RollFinal,$B{xr})",
          "% accounts": lambda xr, rv, l: f"=IFERROR(C{xr}/SUM(m_Active),0)",
          "POS (₹)": lambda xr, rv, l: f"=SUMIFS(m_Pos,m_Active,1,m_RollFinal,$B{xr})",
          "Total arrears (₹)": lambda xr, rv, l: f"=SUMIFS(m_TArr,m_Active,1,m_RollFinal,$B{xr})"}
    r = ftable(ws, r, 1, "5. Roll status (active loans)", T["Roll status"], fr, {"Accounts": "int"})
    bands = [(-1, 3), (3, 6), (6, 12), (12, 24), (24, 36), (36, 1000)]
    mbd = T["MOB band"].astype({"MOB band": str})
    bnd = {str(b): bands[i] for i, b in enumerate(mbd["MOB band"])}
    mob_crit = lambda rv: f'm_Active,1,m_Mob,">{bnd[rv["MOB band"]][0]}",m_Mob,"<={bnd[rv["MOB band"]][1]}"'
    fmb = {"Active accounts": lambda xr, rv, l: f"=COUNTIFS({mob_crit(rv)})",
           "POS (₹)": lambda xr, rv, l: f"=SUMIFS(m_Pos,{mob_crit(rv)})",
           "Bad accounts": lambda xr, rv, l: f"=COUNTIFS({mob_crit(rv)},m_Bad,1)",
           "Avg risk score": lambda xr, rv, l: f"=IFERROR(AVERAGEIFS(m_Final,{mob_crit(rv)}),0)",
           "Bad rate (accts)": lambda xr, rv, l: f"=IFERROR(E{xr}/C{xr},0)"}
    r = ftable(ws, r, 1, "6. Vintage (MOB band)", mbd, fmb, {"Active accounts": "int", "Bad accounts": "int"})
    ewmap = {desc: k_ for k_, _, desc in M.EW_FLAGS}
    fe = {"Accounts flagged": lambda xr, rv, l: f"=COUNTIFS(m_{ewmap[rv['Flag']]},1)",
          "% of active": lambda xr, rv, l: f"=IFERROR(C{xr}/SUM(m_Active),0)",
          "Of which bad": lambda xr, rv, l: f"=COUNTIFS(m_{ewmap[rv['Flag']]},1,m_Bad,1)",
          "Of which 1-30": lambda xr, rv, l: f'=COUNTIFS(m_{ewmap[rv["Flag"]]},1,m_Bucket,"1-30")',
          "Flagged but Current": lambda xr, rv, l: f'=COUNTIFS(m_{ewmap[rv["Flag"]]},1,m_Bucket,"Current")',
          "Avg risk score": lambda xr, rv, l: f"=IFERROR(AVERAGEIFS(m_Final,m_{ewmap[rv['Flag']]},1),0)"}
    r = ftable(ws, r, 1, "7. Early-warning triggers", T["Early warning"], fe, {k_: "int" for k_ in ["Accounts flagged", "Of which bad", "Of which 1-30", "Flagged but Current"]})
    ch = wb.add_chart({"type": "column"}); ch.set_title({"name": "POS by bucket (₹)"}); ch.set_legend({"none": True})
    ch.add_series({"categories": ["Summary", b0 + 2, 1, b0 + 4, 1], "values": ["Summary", b0 + 2, 5, b0 + 4, 5], "fill": {"color": "#2E75B6"},
                   "data_labels": {"value": True}})
    ws.insert_chart(3, 8, ch, {"x_scale": 1.1, "y_scale": 1.0})
    ch2 = wb.add_chart({"type": "column"}); ch2.set_title({"name": "Active accounts by risk tier"}); ch2.set_legend({"none": True})
    ch2.add_series({"categories": ["Summary", t0 + 2, 1, t0 + 5, 1], "values": ["Summary", t0 + 2, 5, t0 + 5, 5], "fill": {"color": "#C55A11"},
                    "data_labels": {"value": True}})
    ws.insert_chart(19, 8, ch2, {"x_scale": 1.1, "y_scale": 1.0})

    # ======================================================================= THIS MONTH
    ws = S["This_Month"]; ws.set_column(0, 0, 2); ws.set_column(1, 1, 40); ws.set_column(2, 9, 15); ws.hide_gridlines(2)
    ws.write(0, 1, "THIS MONTH - COLLECTIONS & RESOLUTION" + ttl_suffix, title)
    if guide:
        ws.merge_range(1, 1, 1, 8, "Collected = accounts whose Last Paid Date falls in the report month (the extract has no payment amount, so the EMI, arrears and POS of those accounts are shown). "
                       "Resolved = the current bucket is better than the was bucket this month (rolled back). Closed = accounts closed this month, all segments." if live else
                       "Collected = accounts whose Last Paid Date falls in the report month; resolved = rolled back this month. Values for the whole portfolio.", wrapnote)
        ws.set_row(1, 30)
    PAIDC = ("ISNUMBER(m_LastPaid)*(m_LastPaid>=DATE(YEAR(ReportDate),MONTH(ReportDate),1))"
             "*(m_LastPaid<DATE(YEAR(ReportDate),MONTH(ReportDate)+1,1))")
    MC = lambda extra="": f"(m_Active=1)*{PAIDC}{extra}"

    def m_crit(rv):
        if rv["Metric"] == "Resolved - rolled back":
            return "(m_Active=1)*(m_CurRank<m_WasRank)"
        if rv["Metric"] == "Paid and resolved":
            return MC("*(m_CurRank<m_WasRank)")
        if rv["Metric"] == "Unpaid this month":
            return f"(m_Active=1)*(1-{PAIDC})"
        return MC()

    fmon = {"Accounts": lambda xr, rv, l: f"=SUMPRODUCT({m_crit(rv)})",
            "% of active": lambda xr, rv, l: f"=IFERROR(C{xr}/SUM(m_Active),0)",
            "POS (₹)": lambda xr, rv, l: f"=SUMPRODUCT({m_crit(rv)}*m_Pos)",
            "EMI (₹)": lambda xr, rv, l: f"=SUMPRODUCT({m_crit(rv)}*m_Emi)",
            "Arrears (₹)": lambda xr, rv, l: f"=SUMPRODUCT({m_crit(rv)}*m_TArr)"}
    r = ftable(ws, 3, 1, "1. Collections & resolution (active loans)", T["This month"].iloc[:4], fmon, {"Accounts": "int", "% of active": "pct"})
    cr = T["This month"].iloc[4]
    ws.write(r, 1, "Closed this month (all accounts)", lab)
    ws.write_number(r, 2, float(cr["Accounts"]), cell["int"])
    ws.write_number(r, 4, float(cr["POS (₹)"]), cell["inr"])
    ws.write_number(r, 5, float(cr["EMI (₹)"]), cell["inr"])
    ws.write_number(r, 6, float(cr["Arrears (₹)"]), cell["inr"])
    r += 1
    ws.write(r, 1, "Collection efficiency (paid EMI / due EMI)", lab)
    fw(ws, r, 2, f"=IFERROR(SUMPRODUCT({MC()}*m_Emi)/SUM(m_Emi),0)", cell["pct"], float(K["Collection efficiency"]))
    ws.write(r, 4, "Expected loss next month (POS at risk x LGD)", lab)
    fw(ws, r, 5, "=SUM(m_PosAtRisk)*LGD", cell["inr"], float(K["Expected loss next month (₹)"]))
    r += 2

    def month_fdict(extra):
        """extra(xr, rv) -> additional criteria, e.g. '*(m_Product=$B5)'."""
        return {"Active accounts": lambda xr, rv, l: f"=SUMPRODUCT((m_Active=1){extra(xr, rv)})",
                "Paid this month": lambda xr, rv, l: f"=SUMPRODUCT({MC(extra(xr, rv))})",
                "Paid %": lambda xr, rv, l: f"=IFERROR({l['Paid this month']}{xr}/{l['Active accounts']}{xr},0)",
                "Resolved this month": lambda xr, rv, l: f"=SUMPRODUCT((m_Active=1)*(m_CurRank<m_WasRank){extra(xr, rv)})",
                "Resolved %": lambda xr, rv, l: f"=IFERROR({l['Resolved this month']}{xr}/{l['Active accounts']}{xr},0)",
                "EMI of paid (₹)": lambda xr, rv, l: f"=SUMPRODUCT({MC(extra(xr, rv))}*m_Emi)",
                "POS resolved (₹)": lambda xr, rv, l: f"=SUMPRODUCT((m_Active=1)*(m_CurRank<m_WasRank){extra(xr, rv)}*m_Pos)"}
    mf = {"Active accounts": "int", "Paid this month": "int", "Resolved this month": "int"}
    r = ftable(ws, r, 1, "2. By product", T["This month x product"], month_fdict(lambda xr, rv: f"*(m_Product=$B{xr})"), mf)
    r = ftable(ws, r, 1, "3. By MOB band", T["This month x MOB band"],
               month_fdict(lambda xr, rv: f'*(m_Mob>{bnd[rv["MOB band"]][0]})*(m_Mob<={bnd[rv["MOB band"]][1]})'), mf)
    r = ftable(ws, r, 1, "4. By zone", T["This month x zone"], month_fdict(lambda xr, rv: f"*(m_Zone=$B{xr})"), mf)
    r = ftable(ws, r, 1, "5. By cluster (location in separate columns)", T["This month x cluster"],
               month_fdict(lambda xr, rv: f"*(m_Cluster=$B{xr})"), mf)
    r = ftable(ws, r, 1, "5b. By zone and product", T["This month x zone x product"],
               month_fdict(lambda xr, rv: f"*(m_Zone=$B{xr})*(m_Product=$C{xr})"), mf)
    r = ftable(ws, r, 1, "6. Score validation - deciles and lift", T["Score deciles"], {})
    r = ftable(ws, r, 1, "7. Calibration - average predicted probability vs observed roll", T["Calibration"], {})
    fel = {"POS at risk (₹)": lambda xr, rv, l: f"=SUMIFS(m_PosAtRisk,m_Bucket,$B{xr})",
           "LGD": lambda xr, rv, l: "=LGD", "Expected loss (₹)": lambda xr, rv, l: f"=D{xr}*E{xr}"}
    r = ftable(ws, r, 1, "8. Expected loss by bucket", T["Expected loss"], fel, {"Accounts": "int", "LGD": "pct", "POS at risk (₹)": "inr", "Expected loss (₹)": "inr"})
    r = ftable(ws, r, 1, "9. POS concentration", T["Concentration"], {}, {"Units": "int", "Top-10 POS share": "pct", "HHI": "dec"})
    r = ftable(ws, r, 1, "10. Risk drivers - POS-weighted share of the base score", T["Risk drivers"], {}, {"Weight": "pct", "Share of score": "pct"})
    if "Vintage" in T:
        r = ftable(ws, r, 1, "11. Vintage - bad rate by disbursal cohort and MOB band", T["Vintage"], {}, {"Bad rate": "pct"})
    r0 = r
    r = ftable(ws, r, 1, "12. Payment projection - accounts by expected payment day", T["Payment projection"], {}, {"Day": "int"})
    npp = len(T["Payment projection"])
    if npp:
        chp = wb.add_chart({"type": "column", "subtype": "stacked"})
        chp.set_title({"name": "Payment projection - accounts by expected day"})
        chp.set_legend({"position": "bottom"})
        cat = ["This_Month", r0 + 2, 0, r0 + 1 + npp, 0]
        chp.add_series({"name": "Paid", "categories": cat, "values": ["This_Month", r0 + 2, 1, r0 + 1 + npp, 1], "fill": {"color": "#2E75B6"}})
        chp.add_series({"name": "Expected", "categories": cat, "values": ["This_Month", r0 + 2, 2, r0 + 1 + npp, 2], "fill": {"color": "#9DC3E6"}})
        ws.insert_chart(3, 10, chp, {"x_scale": 1.3, "y_scale": 1.1})
    def NETC(s=""):
        if s in M.BUCKETS: return f'(m_Active=1)*(m_Bucket="{s}")*'
        if s in ("GEL", "SG"): return f'(m_Active=1)*(m_Product="{s}")*'
        return "(m_Active=1)*"
    fnet = {"Accounts": lambda xr, rv, l: f"=SUMPRODUCT({NETC(rv['Segment'])}1)" if rv["Segment"] != "Total active" else "=SUM(m_Active)",
            "Paid accounts": lambda xr, rv, l: f"=SUMPRODUCT({NETC(rv['Segment'])}({PAIDC}))",
            "Not paid accounts": lambda xr, rv, l: f"=SUMPRODUCT({NETC(rv['Segment'])}(1-{PAIDC}))",
            "Paid POS (₹)": lambda xr, rv, l: f"=SUMPRODUCT({NETC(rv['Segment'])}({PAIDC})*m_Pos)",
            "Not paid POS (₹)": lambda xr, rv, l: f"=SUMPRODUCT({NETC(rv['Segment'])}(1-{PAIDC})*m_Pos)",
            "Resolved accounts": lambda xr, rv, l: f"=SUMPRODUCT({NETC(rv['Segment'])}(m_CurRank<m_WasRank))",
            "Resolved POS (₹)": lambda xr, rv, l: f"=SUMPRODUCT({NETC(rv['Segment'])}(m_CurRank<m_WasRank)*m_Pos)",
            "Not paid EMI (₹)": lambda xr, rv, l: f"=SUMPRODUCT({NETC(rv['Segment'])}(1-{PAIDC})*m_Emi)",
            "Not paid arrears (₹)": lambda xr, rv, l: f"=SUMPRODUCT({NETC(rv['Segment'])}(1-{PAIDC})*m_TArr)"}
    r = ftable(ws, r, 1, "13. Unpaid account analysis - paid, not paid and resolved POS", T["Unpaid analysis"], fnet,
               {"Accounts": "int", "Paid accounts": "int", "Not paid accounts": "int", "Resolved accounts": "int"})
    def UP(xr, bucket=None):
        s = f"(m_Active=1)*(1-{PAIDC})*(m_Tier=$B{xr})"
        return s + f'*(m_Bucket="{bucket}")' if bucket else s
    fu = {"Accounts": lambda xr, rv, l: f"=SUMPRODUCT({UP(xr)})",
          "Current": lambda xr, rv, l: f"=SUMPRODUCT({UP(xr, 'Current')})",
          "1-30": lambda xr, rv, l: f"=SUMPRODUCT({UP(xr, '1-30')})",
          "31-60": lambda xr, rv, l: f"=SUMPRODUCT({UP(xr, '31-60')})",
          "POS (₹)": lambda xr, rv, l: f"=SUMPRODUCT({UP(xr)}*m_Pos)",
          "Arrears (₹)": lambda xr, rv, l: f"=SUMPRODUCT({UP(xr)}*m_TArr)",
          "POS at risk (₹)": lambda xr, rv, l: f"=SUMPRODUCT({UP(xr)}*m_PosAtRisk)",
          "Expected loss (₹)": lambda xr, rv, l: f"={l['POS at risk (₹)']}{xr}*LGD"}
    r = ftable(ws, r, 1, "14. Unpaid by risk tier", T["Unpaid"], fu,
               {"Accounts": "int", "Current": "int", "1-30": "int", "31-60": "int"})
    for n_, (k_, ttl_) in enumerate([("Unpaid x product", "15. Unpaid by product"), ("Unpaid x zone", "16. Unpaid by zone"),
                                     ("Unpaid x cluster", "17. Unpaid by cluster"), ("Unpaid x MOB band", "18. Unpaid by MOB band"),
                                     ("Unpaid x DPD band", "19. Unpaid by DPD band"), ("Unpaid x payment state", "20. Unpaid by payment state")], 15):
        if k_ in T:
            df_ = T[k_]; key_ = df_.columns[0]
            r = ftable(ws, r, 1, ttl_, df_, {},
                       {"Accounts": "int", "Overdue": "int", "% of unpaid": "pct"})
    r = ftable(ws, r, 1, "21. Top unpaid accounts", T["Unpaid top accounts"], {}, {"dpd": "int", "pos": "inr", "tarr": "inr", "Priority index": "inr"})

    # ======================================================================= DATEWISE COLLECTIONS
    ws = S["Datewise"]; ws.set_column(0, 3, 22); ws.set_column(4, 40, 12); ws.hide_gridlines(2)
    ws.write(0, 1, "DATE-WISE COLLECTIONS - ACCOUNTS AND POS" + ttl_suffix, title)
    r = 3
    for nm, ttl_ in [("Datewise x zone", "1. By zone - accounts"), ("Datewise x product", "2. By product - accounts"),
                     ("Datewise x cluster", "3. By cluster - accounts"), ("Datewise x zone x product", "4. By zone and product - accounts"),
                     ("Datewise x zone", "5. By zone - POS (₹)"), ("Datewise x product", "6. By product - POS (₹)"),
                     ("Datewise x cluster", "7. By cluster - POS (₹)"), ("Datewise x zone x product", "8. By zone and product - POS (₹)")]:
        which = "pos" if ttl_.endswith("POS (₹)") else "accounts"
        df_ = T[nm][which]
        ws.write(r, 1, ttl_, sub)
        for j, col in enumerate(df_.columns[1:]):
            ws.write(r + 1, 1 + j, str(col), hdr)
        for i, row in enumerate(df_.itertuples(index=False)):
            for j, v in enumerate(row[1:]):
                if isinstance(v, str):
                    if v: ws.write_string(r + 2 + i, 1 + j, v, cell["txt"])
                elif v is not None:
                    ws.write_number(r + 2 + i, 1 + j, float(v), cell["inr"] if which == "pos" else cell["int"])
        r += 2 + len(df_) + 2

    # ======================================================================= PRODUCT SHEETS (SG / GEL)
    for prod in ("SG", "GEL"):
        pd_ = T[f"Product {prod}"]
        ws = S[f"Product_{prod}"]; ws.set_column(0, 0, 2); ws.set_column(1, 1, 36); ws.set_column(2, 8, 16); ws.hide_gridlines(2)
        ws.write(0, 1, f"{prod} - PRODUCT ANALYSIS" + ttl_suffix, title)
        PC = f'(m_Active=1)*(m_Product="{prod}")*'
        def pf(extra=""): return f"SUMPRODUCT({PC}{extra})"
        fsum = {"Accounts": lambda xr, rv, l: f"={pf()}",
                "% of active": lambda xr, rv, l: f"=IFERROR(C{xr}/{pf()},0)",
                "POS (₹)": lambda xr, rv, l: f"={pf('*m_Pos')}",
                "EMI (₹)": lambda xr, rv, l: f"={pf('*m_Emi')}",
                "Arrears (₹)": lambda xr, rv, l: f"={pf('*m_TArr')}"}
        def smc(rv):
            if rv["Metric"] == "Unpaid this month": return "(1-" + PAIDC + ")"
            if rv["Metric"] == "Resolved - rolled back": return "(m_CurRank<m_WasRank)"
            return PAIDC
        fsum = {"Accounts": lambda xr, rv, l: f"={pf(smc(rv))}",
                "% of active": lambda xr, rv, l: f"=IFERROR(C{xr}/{pf()},0)",
                "POS (₹)": lambda xr, rv, l: f"={pf(smc(rv) + '*m_Pos')}",
                "EMI (₹)": lambda xr, rv, l: f"={pf(smc(rv) + '*m_Emi')}",
                "Arrears (₹)": lambda xr, rv, l: f"={pf(smc(rv) + '*m_TArr')}"}
        r = ftable(ws, 3, 1, "1. Collections & resolution", pd_["summary"], fsum, {"Accounts": "int", "% of active": "pct"})
        fb_ = lambda xr, rv, l: f'={pf(f"(m_Bucket=$B{xr})")}'
        fbk = {"Active accounts": fb_,
               "POS (₹)": lambda xr, rv, l: f'={pf(f"(m_Bucket=$B{xr})*m_Pos")}',
               "POS at risk (₹)": lambda xr, rv, l: f'={pf(f"(m_Bucket=$B{xr})*m_PosAtRisk")}',
               "Expected loss (₹)": lambda xr, rv, l: f"=E{xr}*LGD"}
        r = ftable(ws, r, 1, "2. Bucket risk & expected loss", pd_["bucket"], fbk, {"Active accounts": "int"})
        r0 = r
        r = ftable(ws, r, 1, "3. Payment projection - accounts by expected day", pd_["projection"], {}, {"Day": "int"})
        npp = len(pd_["projection"])
        if npp:
            chp = wb.add_chart({"type": "column", "subtype": "stacked"})
            chp.set_title({"name": f"{prod} - payment projection"})
            chp.set_legend({"position": "bottom"})
            cat = [f"Product_{prod}", r0 + 2, 0, r0 + 1 + npp, 0]
            chp.add_series({"name": "Paid", "categories": cat, "values": [f"Product_{prod}", r0 + 2, 1, r0 + 1 + npp, 1], "fill": {"color": "#2E75B6"}})
            chp.add_series({"name": "Expected", "categories": cat, "values": [f"Product_{prod}", r0 + 2, 2, r0 + 1 + npp, 2], "fill": {"color": "#9DC3E6"}})
            ws.insert_chart(3, 7, chp, {"x_scale": 1.3, "y_scale": 1.1})

    # ======================================================================= GEOGRAPHY (location in separate columns)
    gparts = {"State": [("State", "State")], "Zone": [("Zone", "Zone")], "Cluster": [("Cluster", "Cluster"), ("Zone", "Zone")],
              "Branch": [("Branch", "Branch"), ("Cluster", "Cluster"), ("Zone", "Zone")], "Field officer": [("FO", "Field Officer ID")]}
    for nm in geo:
        ws = S[f"By_{nm.replace(' ', '_')}"]; df = T[nm]; nl = len(M.GEO_COLS[nm])
        ws.set_column(0, nl - 1, 22); ws.set_column(nl, nl + 12, 14)
        ftable(ws, 0, 0, f"Risk by {nm.lower()}" + ttl_suffix, df, grp_f(gparts[nm]), INTS)
        ws.freeze_panes(2, nl); ws.autofilter(1, 0, 1 + len(df), len(df.columns) - 1)

    # ======================================================================= SCENARIO ANALYSIS
    ws = S["Scenario_Analysis"]; ws.set_column(0, 0, 2); ws.set_column(1, 1, 26); ws.set_column(2, 15, 17); ws.hide_gridlines(2)
    sc_df, sens_df = SA["scenarios"], SA["sensitivity"]; base = SA["base"]
    ws.write(0, 1, "SCENARIO ANALYSIS" + ttl_suffix, title)
    if guide:
        ws.merge_range(1, 1, 1, 13, "How much POS is expected to roll to a worse bucket next month under each scenario. A scenario only changes the roll (flow) rates; each account's "
                       "risk multiplier is unchanged. Edit scenario names/factors and the sensitivity grid on the Assumptions sheet." if live else
                       "How much POS is expected to roll to a worse bucket next month under each scenario (portfolio-wide). Scenario names/factors are listed on the Assumptions sheet.", wrapnote)
        ws.set_row(1, 30)
    fm_sc = ["txt", "d2", "p2", "p2", "p2", "inr", "inr", "inr", "inr", "pct", "inr", "pct", "int"]
    if live:
        cap = lambda f: f"(({f}*m_Mult+Pcap-ABS({f}*m_Mult-Pcap))/2)"
        par = lambda f, b, crit="": f"SUMPRODUCT({crit}(m_CurRank={b})*ROUND(m_Pos*{cap(f)},0))"
        cnt = lambda f, b: f"SUMPRODUCT((m_CurRank={b})*{cap(f)})"
        flows = lambda c: [f"MIN(1,Roll_Rates!$D$11*{c})+MIN(1,Roll_Rates!$E$11*{c})", f"MIN(1,Roll_Rates!$E$12*{c})", f"MIN(Pcap,Flow61*{c})"]
        ws.write(3, 1, "1. Scenario comparison", sub)
        for j, h in enumerate(list(sc_df.columns) + ["Selected"]):
            ws.write(4, 1 + j, h, hdr)
        sel = P["scenario"]
        for k in range(N_SCEN):
            r_ = 5 + k; xr = r_ + 1; row = sc_df.iloc[k] if k < len(sc_df) else None
            cvv = lambda i: "" if row is None else _cv(row.iloc[i])
            B = f"$B{xr}"; g_ = lambda body: f'=IF({B}="","",{body})'
            ws.write_formula(r_, 1, f'=IF(INDEX(ScenNames,{k + 1})="","",INDEX(ScenNames,{k + 1}))', cell["txt"], cvv(0))
            ws.write_formula(r_, 2, g_(f"INDEX(ScenFactors,{k + 1})"), cell["d2"], cvv(1))
            for j, fx in enumerate(flows(f"$C{xr}")):
                ws.write_formula(r_, 3 + j, g_(fx), cell["p2"], cvv(2 + j))
            D_, E_, F_ = f"$D{xr}", f"$E{xr}", f"$F{xr}"
            for j, (fc, b) in enumerate([(D_, 0), (E_, 1), (F_, 2)]):
                ws.write_formula(r_, 7 + j, g_(par(fc, b)), cell["inr"], cvv(6 + j))
            ws.write_formula(r_, 6, g_(f"SUM(H{xr}:J{xr})"), cell["inr"], cvv(5))
            ws.write_formula(r_, 10, g_("IFERROR(G%d/SUMIFS(m_Pos,m_Active,1),0)" % xr), cell["pct"], cvv(9))
            ws.write_formula(r_, 11, g_(f"G{xr}-$C$15"), cell["inr"], cvv(10))
            ws.write_formula(r_, 12, g_(f"IFERROR(G{xr}/$C$15-1,0)"), cell["pct"], cvv(11))
            ws.write_formula(r_, 13, g_("+".join(cnt(fc, b) for fc, b in [(D_, 0), (E_, 1), (F_, 2)])), cell["int"], cvv(12))
            ws.write_formula(r_, 14, f'=IF({B}="","",IF({B}=Scenario,"◄ selected",""))', cell["txt"], "◄ selected" if (row is not None and row.iloc[0] == sel) else "")
        ws.write(14, 1, "Base POS at risk (₹)", labb)
        ws.write_formula(14, 2, '=IFERROR(INDEX($G$6:$G$13,MATCH("Base",$B$6:$B$13,0)),$G$6)', cell["inr"],
                         float(sc_df.loc[sc_df["Scenario"] == base, "POS at risk (₹)"].iloc[0]))
        # sensitivity
        ws.write(16, 1, "2. Sensitivity - POS at risk against the stress factor", sub)
        for j, h in enumerate(["Stress factor", "Flow Current → worse", "Flow 1-30 → 31-60", "Flow 31-60 → 61+", "POS at risk (₹)", "% of total POS", f"Change vs {base} %", "Expected accounts rolling (#)"]):
            ws.write(17, 1 + j, h, hdr)
        pct_np = R["pct"].to_numpy()
        for k in range(len(M.SENS_FACTORS)):
            r_ = 18 + k; xr = r_ + 1; sr = sens_df.iloc[k]; fu = M._stress(pct_np, float(sr["Stress factor"]), P)[1]
            ws.write_formula(r_, 1, f"=INDEX(SensFactors,{k + 1})", cell["d2"], float(sr["Stress factor"]))
            for j, fx in enumerate(flows(f"$B{xr}")):
                ws.write_formula(r_, 2 + j, "=" + fx, cell["p2"], float(fu[j]))
            C_, D_, E_ = f"$C{xr}", f"$D{xr}", f"$E{xr}"
            ws.write_formula(r_, 5, "=" + "+".join(par(fc, b) for fc, b in [(C_, 0), (D_, 1), (E_, 2)]), cell["inr"], float(sr["POS at risk (₹)"]))
            ws.write_formula(r_, 6, f"=IFERROR(F{xr}/SUMIFS(m_Pos,m_Active,1),0)", cell["pct"], float(sr["% of total POS"]))
            ws.write_formula(r_, 7, f"=IFERROR(F{xr}/$C$15-1,0)", cell["pct"], float(sr.iloc[3]))
            ws.write_formula(r_, 8, "=" + "+".join(cnt(fc, b) for fc, b in [(C_, 0), (D_, 1), (E_, 2)]), cell["int"], float(sr["Expected accounts rolling (#)"]))

        def geo_block(r0, ttl_, key, df, lab_cols):
            """POS at risk by geography under each scenario (scenario columns follow the scenario table)."""
            ws.write(r0, 1, ttl_, sub)
            nl = len(lab_cols)
            for j, h in enumerate(lab_cols + ["Active POS (₹)"]):
                ws.write(r0 + 1, 1 + j, h, hdr)
            names = list(P["scenarios"])
            for k in range(N_SCEN):
                ws.write_formula(r0 + 1, 2 + nl + k, f'=IF(INDEX(ScenNames,{k + 1})="","",INDEX(ScenNames,{k + 1}))', hdr, names[k] if k < len(names) else "")
            ws.write(r0 + 1, 2 + nl + N_SCEN, "Selected scenario % of POS", hdr)
            hdr_x = r0 + 2
            for i, row in enumerate(df.itertuples(index=False)):
                rr_ = r0 + 2 + i; xr = rr_ + 1; rv = dict(zip(df.columns, row))
                for j, lc in enumerate(lab_cols):
                    ws.write(rr_, 1 + j, rv[lc], cell["txt"])
                crit = f"(m_{key}=$B{xr})*"
                pos_c = CN(1 + nl)
                ws.write_formula(rr_, 1 + nl, f"=SUMIFS(m_Pos,m_Active,1,m_{key},$B{xr})", cell["inr"], float(rv["Active POS (₹)"]))
                for k in range(N_SCEN):
                    sx = 6 + k; fcs = [f"$D${sx}", f"$E${sx}", f"$F${sx}"]
                    hc = f"{CN(2 + nl + k)}${hdr_x}"
                    body = "+".join(par(fc, b, crit) for b, fc in enumerate(fcs))
                    ws.write_formula(rr_, 2 + nl + k, f'=IF({hc}="","",{body})', cell["inr"], _cv(rv[names[k]]) if k < len(names) else "")
                first, lastc = CN(2 + nl), CN(1 + nl + N_SCEN)
                ws.write_formula(rr_, 2 + nl + N_SCEN, f'=IFERROR(INDEX({first}{xr}:{lastc}{xr},MATCH(Scenario,{first}${hdr_x}:{lastc}${hdr_x},0))/{pos_c}{xr},0)',
                                 cell["pct"], _cv(row[-1]))
            return r0 + 2 + len(df) + 1

        r2 = 27
        r2 = geo_block(r2, "3. POS at risk by zone under each scenario", "Zone", SA["by_zone"], ["Zone"])
        geo_block(r2 + 1, "4. POS at risk by state under each scenario", "State", SA["by_state"], ["State", "Zone"])
        ws.set_column(1, 1, 26)
    else:
        fm_geo = lambda df: {c: ("pct" if str(c).endswith("% of POS") else "inr" if c not in ("Zone", "State") else "txt") for c in df.columns}
        r2 = ftable(ws, 3, 1, "1. Scenario comparison", sc_df, {}, dict(zip(sc_df.columns, fm_sc)))
        r2 = ftable(ws, r2, 1, "2. Sensitivity - POS at risk against the stress factor", sens_df, {}, {"Stress factor": "d2", "Expected accounts rolling (#)": "int"})
        r2 = ftable(ws, r2, 1, "3. POS at risk by zone under each scenario", SA["by_zone"], {}, fm_geo(SA["by_zone"]))
        ftable(ws, r2, 1, "4. POS at risk by state under each scenario", SA["by_state"], {}, fm_geo(SA["by_state"]))

    # ======================================================================= CUSTOMER LOOKUP (live)
    if live:
        ws = S["Customer_Lookup"]; ws.set_column(0, 0, 2); ws.set_column(1, 1, 30); ws.set_column(2, 2, 26); ws.set_column(3, 3, 3)
        ws.set_column(4, 4, 30); ws.set_column(5, 5, 26); ws.set_column(6, 6, 3); ws.set_column(7, 7, 30); ws.set_column(8, 8, 26); ws.hide_gridlines(2)
        li = int(d.loc[d["Active flag"] == 1, "Priority index"].idxmax()) if (d["Active flag"] == 1).any() else 0
        cells = {}
        put = lambda r_, c_, *a: cells.__setitem__((r_, c_), a)
        def cached(key):
            sp = spec[JI[key]]; v = sp["vals"].iloc[li]
            if sp["f"] == "date" and sp["kind"] == "v":
                return _serial(v)
            return _cv(_py(v))
        put(0, 1, "s", "CUSTOMER LOOKUP" + ttl_suffix, title)
        if guide:
            put(1, 1, "s", "Pick or type an AccountID in the yellow cell, or narrow down with the lists on the right - everything below is looked up live from the Model sheet."
                           + (" Only accounts in this regional workbook can be found." if region else ""), note)
        put(2, 1, "s", "AccountID", labb); put(2, 2, "i", str(d["acct"].iloc[li]), inp["txt"])
        put(2, 4, "f", '=IF(LookupRow="","AccountID not found in this workbook","Found (Model row "&LookupRow&")")', note, f"Found (Model row {li + 1})")
        # cascade pickers (right of the AccountID box): Zone -> Cluster -> Branch -> Product -> Loan
        # the lists are Excel 365 dynamic arrays (hidden helper columns); the AccountID box above always works on its own
        ws.set_column(9, 9, 16); ws.set_column(10, 10, 28); ws.set_column(11, 11, 2); ws.set_column(12, 22, 18, None, {"hidden": True})
        put(2, 9, "s", "or narrow by", labb)
        levels = [("Zone", 2, "m_Zone", 'm_Zone<>""'),
                  ("Cluster", 3, "m_Cluster", '(m_Zone=$K$3)*(m_Cluster<>"")'),
                  ("Branch", 4, "m_Branch", '(m_Cluster=$K$4)*(m_Branch<>"")'),
                  ("Product", 5, "m_Product", '(m_Branch=$K$5)*(m_Product<>"")'),
                  ("Loan", 6, "m_Acct", '(m_Product=$K$6)*(m_Branch=$K$5)*(m_Acct<>"")')]
        for lab_, r_, name, crit in levels:
            put(r_, 9, "s", lab_, lab); put(r_, 10, "i", "", inp["txt"])
        put(7, 9, "s", "Lookup ID", lab); put(7, 10, "f", '=IF(K7<>"",K7,C3)', cell["txt"], "")
        zones = sorted(str(z) for z in d["zone"].dropna().unique())
        for j, (lab_, r_, name, crit) in enumerate(levels):
            src = f"=$M$61:$M${60 + max(1, len(zones))}" if j == 0 else f"=${CN(18 + j)}$61:${CN(18 + j)}$110"
            ws.data_validation(r_, 10, r_, 10, {"validate": "list", "source": src,
                                                "error_type": "information", "error_title": "Pick from the list",
                                                "error_message": "Choose one of the values shown, or type it exactly."})
        put(3, 1, "s", "Model row (helper)", lab); put(3, 2, "f", '=IFERROR(MATCH(LookupID,m_Acct,0),"")', cell["int"], li + 1)
        lk = lambda key: f'=IF(LookupRow="","",IF(INDEX(m_{key},LookupRow)="","",INDEX(m_{key},LookupRow)))'
        blocks = [
            (1, "LOAN", [("Customer", "Cust", "txt"), ("Mobile", "Mobile", "txt"), ("Zone", "Zone", "txt"), ("State", "State", "txt"), ("Cluster", "Cluster", "txt"),
                         ("Branch", "Branch", "txt"), ("Field officer", "FO", "txt"), ("Product", "Product", "txt"), ("Scheme", "Scheme", "txt"),
                         ("Disbursed", "Disb", "date"), ("Loan amount (₹)", "Loan", "inr"), ("Tenure (months)", "Tenure", "int"), ("MOB", "Mob", "int"),
                         ("EMI (₹)", "Emi", "inr"), ("Current POS (₹)", "Pos", "inr")]),
            (4, "DELINQUENCY", [("Current bucket", "Bucket", "txt"), ("Current DPD", "Dpd", "int"), ("Was bucket", "WasBucket", "txt"), ("Was NPA stage", "WNpa", "txt"),
                                ("Roll rate", "RollFinal", "txt"), ("Total arrears (₹)", "TArr", "inr"), ("EMIs in arrears", "Emis", "int"),
                                ("Arrears % POS", "ArrPct", "pct"), ("Projected bucket (if unpaid)", "Proj", "txt"), ("Early-warning flags", "EwText", "txt"),
                                ("Scope", "Scope", "txt")]),
            (7, "PAYMENT BEHAVIOUR", [("Last paid", "LastPaid", "date"), ("Days since last paid", "DaysPaid", "int"), ("Last payment lateness (days)", "Late", "int"),
                                      ("Current month due date", "CurDue", "date"), ("Next EMI due", "Upcoming", "date"), ("Days to next due", "DaysNext", "int"),
                                      ("Pre-due alert", "PreDue", "txt")]),
        ]
        for c0, ttl_, items in blocks:
            put(5, c0, "s", ttl_, hdr); put(5, c0 + 1, "s", "", hdr)
            for i, (lbl, key, f_) in enumerate(items):
                put(6 + i, c0, "s", lbl, lab); put(6 + i, c0 + 1, "f", lk(key), cell[f_], cached(key))
        put(22, 1, "s", "RISK RESULT", hdr)
        for c_ in (2, 3, 4, 5, 6, 7, 8): put(22, c_, "s", "", hdr)
        res_items = [("Final risk score", "Final", "dec"), ("Risk tier", "Tier", "txt"), ("Segment", "Segment", "txt"), ("Roll-forward probability", "Prob", "pct"), ("POS at risk (₹)", "PosAtRisk", "inr")]
        rows_res = [(23, 1, res_items[0]), (23, 4, res_items[1]), (23, 7, res_items[2]), (24, 1, res_items[3]), (24, 4, res_items[4])]
        for r_, c_, (lbl, key, f_) in rows_res:
            put(r_, c_, "s", lbl, labb); put(r_, c_ + 1, "f", lk(key), cell[f_], cached(key))
        put(24, 7, "s", "Pre-due alert", labb); put(24, 8, "f", lk("PreDue"), cell["txt"], cached("PreDue"))
        put(25, 1, "s", "Recommended collection action", labb); put(25, 2, "f", lk("Action"), cell["txt"], cached("Action"))
        # score breakdown
        put(27, 1, "s", "WHY THIS SCORE", hdr)
        for j, h in enumerate(["Score (0-100)", "Weight", "Points"]): put(27, 2 + (j if j == 0 else j + 1), "s", h, hdr)
        for i, (k, n) in enumerate(M.COMPONENTS):
            r_ = 28 + i; wv = float(wnorm[i]); sv = cached(k)
            put(r_, 1, "s", n, lab); put(r_, 2, "f", lk(k), cell["dec"], sv)
            put(r_, 4, "f", f"=INDEX(W_norm,{i + 1})", cell["pct"], wv)
            put(r_, 5, "f", f'=IF(C{r_ + 1}="","",C{r_ + 1}*E{r_ + 1})', cell["dec"], (sv * wv) if sv != "" else "")
        e = 28 + len(M.COMPONENTS)
        put(e, 1, "s", "Base risk score (sum of points)", labb); put(e, 5, "f", f'=IF(LookupRow="","",SUM(F29:F{e}))', cell["dec"], cached("Base"))
        put(e + 1, 1, "s", "Bucket score floor", lab); put(e + 1, 5, "f", lk("Floor"), cell["dec"], cached("Floor"))
        put(e + 2, 1, "s", "FINAL RISK SCORE  (= floor + (100 - floor) x base / 100)", labb); put(e + 2, 5, "f", lk("Final"), cell["dec"], cached("Final"))
        put(e + 3, 1, "s", "Biggest driver", lab)
        pts = [cached(k) for k, _ in M.COMPONENTS]; pts = [(p * wnorm[i]) if p != "" else 0 for i, p in enumerate(pts)]
        put(e + 3, 2, "f", f'=IF(LookupRow="","",INDEX(B29:B{e},MATCH(MAX(F29:F{e}),F29:F{e},0)))', cell["txt"], M.COMPONENTS[int(np.argmax(pts))][1])
        for (r_, c_) in sorted(cells):
            kd, *a = cells[(r_, c_)]
            if kd == "s":
                if a[1] is None: ws.write(r_, c_, a[0]) if a[0] is not None else None
                else: ws.write(r_, c_, a[0], a[1])
            elif kd == "i":
                ws.write_string(r_, c_, a[0], a[1])
            else:
                ws.write_formula(r_, c_, a[0], a[1], a[2])
        # classic cascade helpers (AGGREGATE, no dynamic arrays): one distinct parent criterion at a time
        crits = ['(m_Zone=$K$3)', '(m_Zone=$K$3)*(m_Cluster=$K$4)',
                 '(m_Zone=$K$3)*(m_Cluster=$K$4)*(m_Branch=$K$5)',
                 '(m_Zone=$K$3)*(m_Cluster=$K$4)*(m_Branch=$K$5)*(m_Product=$K$6)']
        for k in range(50):
            ws.write_string(60 + k, 12, zones[k] if k < len(zones) else "")
            for j in range(1, len(levels)):
                name = levels[j][2]
                row_idx = f"ROW({name})-ROW(INDEX({name},1))+1"
                f = f'=IFERROR(INDEX({name},_xlfn.AGGREGATE(15,6,({row_idx})/({crits[j - 1]}),ROW()-60)),"")'
                ws.write_formula(60 + k, 18 + j, f, None, "")
        wb.define_name("LookupID", "=Customer_Lookup!$K$8"); wb.define_name("LookupRow", "=Customer_Lookup!$C$4")
        ws.data_validation(2, 2, 2, 2, {"validate": "list", "source": "=m_Acct", "error_type": "information", "error_title": "Not in list",
                                        "error_message": "AccountID not found in the list - the lookup will say so."})
        ws.conditional_format(23, 5, 23, 5, {"type": "no_blanks", "format": wb.add_format({"bold": True})})

    # ======================================================================= QUEUES
    qmap = [("acct", "AccountID", "Acct", "txt"), ("state", "State", "State", "txt"), ("zone", "Zone", "Zone", "txt"), ("cluster", "Cluster", "Cluster", "txt"),
            ("branch", "Branch", "Branch", "txt"), ("fo", "Field Officer", "FO", "txt"), ("cust_name", "Customer", "Cust", "txt"), ("mobile", "Mobile", "Mobile", "txt"),
            ("product", "Product", "Product", "txt"), ("scheme", "Scheme", "Scheme", "txt"), ("bucket", "Bucket", "Bucket", "txt"), ("dpd", "DPD", "Dpd", "int"),
            ("pos", "POS (₹)", "Pos", "inr"), ("tarr", "Total arrears (₹)", "TArr", "inr"), ("EMIs in arrears", "EMIs in arrears", "Emis", "int"),
            ("roll_final", "Roll rate", "RollFinal", "txt"), ("FINAL RISK SCORE", "FINAL RISK SCORE", "Final", "dec"), ("Risk tier", "Risk tier", "Tier", "txt"),
            ("Roll-forward probability", "Roll-fwd prob", "Prob", "pct"), ("POS at risk", "POS at risk", "PosAtRisk", "inr"),
            ("Early-warning flags", "Early-warning flags", "EwText", "txt"), ("Days since last paid", "Days since last paid", "DaysPaid", "int"),
            ("Next EMI due date", "Next EMI due", "Upcoming", "date"), ("Pre-due alert", "Pre-due alert", "PreDue", "txt"),
            ("Payment state", "Payment state", "PayState", "txt"), ("Pay next month prob", "P(pay next mo)", "PPay", "pct"),
            ("Collection action", "Collection action", "Action", "txt")]
    dd = res["df"]
    for seg in M.SEGMENT_ORDER:
        ws = S["Queue_" + seg.replace(" ", "_")]
        qd = dd.loc[Q[seg], [q[0] for q in qmap if q[0] in dd.columns]]      # every account of the segment, ranked
        qm = [q for q in qmap if q[0] in qd.columns]
        ws.write(0, 0, f"All {len(qd):,} {seg} accounts by priority ({P['queue_basis']})" + ttl_suffix, sub)
        for j, (_, h, _, _) in enumerate(qm):
            ws.write(1, j, h, hdr)
        if not len(qd):
            ws.write(2, 0, "No accounts in this segment for this workbook.", lab)
        cols = []
        for src, _, mk, kd in qm:
            s = qd[src]
            if kd == "date":
                vals = [None if _null(v) else _serial(v) for v in s]
            elif kd in ("int", "inr", "dec", "pct"):
                vals = [None if _null(v) else float(v) for v in s]
            else:
                vals = [None if _null(v) else str(v) for v in s]
            cols.append((vals, cell[kd]))
        for i in range(len(qd)):                       # constant_memory requires row-major writes
            for j, (vals, fmt_) in enumerate(cols):
                v = vals[i]
                if v is None:
                    continue
                if isinstance(v, str):
                    ws.write_string(2 + i, j, v, fmt_)
                else:
                    ws.write_number(2 + i, j, v, fmt_)
        ws.set_column(0, len(qm) - 1, 14); ws.set_column(len(qm) - 1, len(qm) - 1, 40)
        ws.freeze_panes(2, 0); ws.autofilter(1, 0, 1 + len(qd), len(qm) - 1)

    # ======================================================================= NOT SCORED (live workbook only)
    if live:
        ws = S["Not_Scored"]
        nsc_cols = [c for c in ["acct", "state", "zone", "cluster", "branch", "product", "scheme", "bucket", "wbucket", "dpd", "pos", "status", "Scope"] if c in d.columns]
        oos = d.loc[d["Scope"] != "In scope", nsc_cols].head(100_000)
        for j, c in enumerate(nsc_cols):
            ws.write(0, j, c, hdr)
        for i, row in enumerate(oos.itertuples(index=False)):
            for j, v in enumerate(row):
                v = _py(v)
                if v is not None:
                    ws.write(1 + i, j, v)
        ws.set_column(0, 12, 16)

    # ======================================================================= DATA QUALITY
    ws = S["Data_Quality"]; ws.set_column(0, 0, 66); ws.set_column(1, 1, 12); ws.set_column(2, 2, 12); ws.set_column(3, 3, 60)
    for j, h in enumerate(["Check", "Count", "Status", "Note"]):
        ws.write(0, j, h, hdr)
    live_dq = {
        "Was NPA stage values not in severity table": "=SUMPRODUCT((m_Active=1)*(COUNTIF(NpaStages,m_WNpa)=0))",
        "Schemes not in scheme-points table": "=SUMPRODUCT((m_Active=1)*(COUNTIF(SchemeList,m_Scheme)=0))",
        "Was-bucket row with no accounts (fallback flow rate used)": "=(Roll_Rates!$F$6=0)+(Roll_Rates!$F$7=0)",
    }
    dq = res["dq"]
    for i, row in enumerate(dq.itertuples(index=False)):
        xr = i + 2
        ws.write(i + 1, 0, row.Check, cell["txt"])
        lf = next((f_ for k_, f_ in live_dq.items() if row.Check.startswith(k_)), None)
        if lf:
            fw(ws, i + 1, 1, lf, cell["int"], int(row.Count))
        else:
            ws.write_number(i + 1, 1, int(row.Count), cell["int"])
        fw(ws, i + 1, 2, f'=IF(B{xr}=0,"OK","REVIEW")', cell["txt"], row.Status)
        ws.write(i + 1, 3, row.Note, cell["txt"])
    nrow = len(dq)
    ws.conditional_format(1, 2, nrow, 2, {"type": "cell", "criteria": "==", "value": '"REVIEW"', "format": wb.add_format({"bg_color": "#F8696B"})})
    ws.conditional_format(1, 2, nrow, 2, {"type": "cell", "criteria": "==", "value": '"OK"', "format": wb.add_format({"bg_color": "#C6E0B4"})})
    ws.write(nrow + 2, 0, "Rows marked live recalculate with the Assumptions sheet; the others describe the source extract and do not change." if live else
             "Data-quality checks on the full source extract.", note)

    S["Assumptions"].activate()
    wb.close()
    return buf.getvalue()
