"""
model.py - Collection risk model engine (no Streamlit dependency).

Scope  : Was bucket = Current / 1-30   ->   Current bucket = Current / 1-30 / 31-60
         Bad loan = 31-60.  1-30 = watchlist.  Current = early warning.
Input  : your base-data extract (one row per account). NO past-month payment columns needed.
Output : scored customer table, summary tables, roll-rate matrices, priority queues, Excel report.
"""
import io
import re
import datetime as dt
import numpy as np
import pandas as pd

CHUNK_ROWS = 50_000          # rows per read chunk - the raw CSV chunk is the biggest transient, so keep it small
BUCKETS = ["Current", "1-30", "31-60"]
RANK = {b: i for i, b in enumerate(BUCKETS)}
SEGMENT = {"Current": "Current", "1-30": "Watchlist 1-30", "31-60": "Bad Loan"}
SEGMENT_ORDER = ["Bad Loan", "Watchlist 1-30", "Current"]
COMPONENTS = [("s_dpd", "S1 DPD"), ("s_roll", "S2 Roll Direction"), ("s_arr", "S3 Arrears Intensity"),
              ("s_emi", "S4 EMIs In Arrears"), ("s_late", "S5 Last-Payment Lateness"), ("s_rec", "S6 Recency"),
              ("s_npa", "S7 NPA History"), ("s_mob", "S8 MOB Vintage"), ("s_sch", "S9 Scheme Risk"),
              ("s_out", "S10 Outstanding %"), ("s_ew", "S11 Early-Warning Flags")]
EW_FLAGS = [("ew1", "FirstEMI", "EW1 First-EMI default (MOB<=3 and DPD>0)"),
            ("ew2", "PastMaturity", "EW2 Past maturity with POS outstanding (MOB>=Tenure)"),
            ("ew3", "ConsecDelinq", "EW3 Consecutive delinquency (was 1-30, still 1-30 or worse)"),
            ("ew4", "HighTicket", "EW4 High-ticket delinquent"),
            ("ew5", "StalePayer", "EW5 Stale payer (Current bucket, long since last payment)")]


def default_params():
    return {
        "report_date": None,                       # None => auto-detect from data
        "weights": {"s_dpd": 22, "s_roll": 14, "s_arr": 12, "s_emi": 11, "s_late": 6, "s_rec": 5,
                    "s_npa": 8, "s_mob": 5, "s_sch": 5, "s_out": 4, "s_ew": 8},
        "max_dpd": 60, "arr_cap": 0.15, "late_cap": 30, "grace": 30, "rec_cap": 120,
        "roll_scores": {"Flow": 100, "Stable": 40, "Roll back": 10},
        "emi_scores": {0: 0, 1: 40, 2: 75, 3: 100},
        "npa_sev": {"-": 0, "P": 0, "REGULAR": 0, "A": 1, "N": 2, "F": 2, "NPA 1": 3, "NPA 3": 4},
        "mob_curve": [(0, 70), (4, 90), (7, 100), (13, 70), (25, 40), (37, 25)],
        "scheme_pts": {"302": 35, "303": 40, "305": 50, "570": 60, "538": 70, "581": 50, "G221": 55, "G223": 70},
        "scheme_default": 50,
        "floors": {"Current": 0, "1-30": 0, "31-60": 60},
        "tiers": [(0, "Low", "Soft reminder before due date"),
                  (20, "Moderate", "Daily calling"),
                  (42, "High", "Regular home visit + AUM/UM visit"),
                  (60, "Critical", "Regular home visit + UM/TSM visits")],
        "na_action": "Account closed",             # action text for n/a (not scored / closed) accounts
        "flow61": 0.60, "mult_min": 0.5, "mult_max": 1.5, "tilt": 0.20, "pcap": 0.95, "lgd": 0.60,
        "scenarios": {"Base": 1.0, "Mild stress": 1.2, "Severe stress": 1.4, "Improvement": 0.85},
        "scenario": "Base",
        "flow_basis": "Observed (Was -> Current)",   # or "Projected month-end"
        "fallback_flow": [0.21, 0.80],             # used only if a Was-bucket row has no accounts
        "pre_due_days": 7, "pre_due_min": 25,
        "ew_points": 34, "stale_days": 45, "first_emi_mob": 3,
        "high_ticket": {"GEL": 250000, "SG": 50000}, "high_ticket_default": 250000,
        "queue_basis": "Score x POS",
    }


# ----------------------------------------------------------------------------- column mapping
# canonical: (exact normalised names, prefixes)
ALIASES = {
    "acct": (["ACCOUNTID", "ACCOUNT_ID", "ACCOUNT_NO", "ACCOUNT_NUMBER", "LOANID", "LOAN_ID"], []),
    "client": (["CLIENTID", "CLIENT_ID"], []),
    "branch_id": (["OURBRANCHID", "BRANCH_ID", "BRANCHID"], []),
    "branch": (["BRANCH_NAME", "BRANCHNAME", "BRANCH"], []),
    "state": (["STATE"], []),
    "cluster": (["CLUSTER", "CLUSTER_NAME", "CLUSTERNAME"], []),
    "zone": (["ZONE", "ZONE_NAME", "ZONENAME"], []),
    "center_id": (["CENTER_ID", "CENTRE_ID", "CENTERID"], []),
    "center_name": (["CENTER_NAME", "CENTRE_NAME", "CENTERNAME"], []),
    "cust_name": (["CUSTOMER_NAME", "CUSTOMERNAME", "CLIENT_NAME"], []),
    "mobile": (["MOBILE", "MOBILE_NO", "PHONE"], []),
    "disb_date": (["DISBURSALDATE", "DISBURSAL_DATE", "DISBURSEMENT_DATE"], []),
    "scheme": (["PRODUCTID", "PRODUCT_ID", "SCHEME", "SCHEME_CODE"], []),
    "scheme_desc": (["SCHEMEDESC", "SCHEME_DESC", "SCHEME_DESCRIPTION"], []),
    "product": (["PRODUCT_1", "PRODUCT1", "PRODUCT", "PRODUCT_TYPE"], []),
    "secured": (["SECURED_UNSECURED"], ["SECURED"]),
    "emi": (["CURRENT_INSTALLMENT", "CURRENT_INSTALLMENT_AMOUNT"], ["CURRENT_INSTALL"]),
    "mob": (["MOB"], []), "tenure": (["TENURE"], []),
    "pos": (["CURRENT_POS"], []), "dpd": (["CURRENT_DPD"], []), "bucket": (["CURRENT_BUCKET"], []),
    "cur_npa": (["CURRENT_NPA_STAGE", "CURRENT_NPA_STAGE_ID"], ["CURRENT_NPA"]),
    "wpos": (["WAS_IS_POS"], []), "wdpd": (["WAS_IS_DPD"], []), "wbucket": (["WAS_IS_BUCKET"], []),
    "wnpa": (["WAS_IS_NPA_STAGE", "WAS_IS_NPA_STAGE_ID"], ["WAS_IS_NPA"]),
    "parr": (["PRINCIPAL_ARREARS"], ["PRINCIPAL_ARREA"]), "iarr": (["INTEREST_ARREARS"], ["INTEREST_ARREA"]),
    "tarr": (["TOTAL_ARREARS"], ["TOTAL_ARREA"]),
    "fo": (["FIELD_OFFICER_ID", "FIELD_OFFICER", "FO_ID"], []),
    "first_emi": (["FIRSTEMIDATE", "FIRST_EMI_DATE"], []), "last_emi": (["LASTEMIDATE", "LAST_EMI_DATE"], []),
    "status": (["STATUS"], []), "lastpaid": (["LAST_PAID_DATE", "LASTPAIDDATE"], []),
    "closed_date": (["CLOSEDDATE", "CLOSED_DATE"], []), "wo_date": (["WRITEOFF_DATE", "WRITE_OFF_DATE"], []),
    "wo_pos": (["WRITTENOFF_POS", "WRITTEN_OFF_POS"], []), "system": (["SYSTEM"], []),
    "int_rec": (["INTEREST_RECOVERED"], ["INTEREST_RECOV"]),
    "prin_rec": (["PRINCIPLE_RECOVERED", "PRINCIPAL_RECOVERED"], ["PRINCIPLE_RECOV", "PRINCIPAL_RECOV"]),
    "loan": (["LOANAMOUNT", "LOAN_AMOUNT"], []),
    "roll": (["ROLL_RATES", "ROLL_RATE"], []),
    "proj_dpd": (["PROJECTED_DPD"], []), "proj_bucket": (["PROJECTED_BUCKET"], ["PROJECTED_BUCK"]),
    "cur_due": (["CURRENT_MONTH_DUE_DATE"], ["CURRENT_MONTH_DU"]),
    "cur_emi": (["CURRENT_MONTH_EMI", "CURRENT_MONTH_EMI_AMOUNT"], ["CURRENT_MONTH_E"]),
    "next_due": (["NEXT_MONTH_DUE_DATE"], ["NEXT_MONTH_DU"]),
    "next_emi": (["NEXT_MONTH_EMI_AMOUNT", "NEXT_MONTH_EMI"], ["NEXT_MONTH_EMI"]),
}
REQUIRED = ["acct", "zone", "cluster", "branch", "product", "scheme", "mob", "tenure", "pos", "dpd",
            "bucket", "wbucket", "tarr", "status"]
FRIENDLY = {"acct": "AccountID", "zone": "ZONE", "cluster": "Cluster", "branch": "Branch Name", "product": "Product-1",
            "scheme": "ProductID", "mob": "MOB", "tenure": "TENURE", "pos": "CURRENT_POS", "dpd": "CURRENT DPD",
            "bucket": "CURRENT_BUCKET", "wbucket": "WAS_IS_BUCKET", "tarr": "TOTAL_ARREARS", "status": "STATUS"}


def _norm(h):
    return re.sub(r"[^A-Z0-9]+", "_", str(h).upper()).strip("_")


def map_columns(columns):
    """Return {canonical: source_header}. Exact names first, then prefixes (headers truncated in Excel)."""
    normed = [(c, _norm(c)) for c in columns]
    used, mapping = set(), {}
    for canon, (exact, _) in ALIASES.items():
        for c, n in normed:
            if c not in used and n in exact:
                mapping[canon] = c; used.add(c); break
    for canon, (_, prefixes) in ALIASES.items():
        if canon in mapping or not prefixes:
            continue
        for c, n in normed:
            if c not in used and any(n.startswith(p) for p in prefixes):
                mapping[canon] = c; used.add(c); break
    return mapping


# ----------------------------------------------------------------------------- parsing helpers
_BLANKS = {"-", "", " ", "nan", "NaN", "NaT", "None", "NULL", "null", "N/A", "NA"}


def _str(s):
    x = s.astype(object).where(s.notna(), "").astype(str).str.strip()
    x = x.str.replace(r"\.0$", "", regex=True)
    return x.where(~x.isin(_BLANKS), "")


def _num(s):
    if s.dtype.kind in "fiu":
        return s.astype(float)
    t = s.astype(object).where(s.notna(), "").astype(str).str.replace(",", "", regex=False).str.strip()
    return pd.to_numeric(t, errors="coerce")


_DATE_FORMATS = ("%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y", "%Y-%m-%d %H:%M:%S", "%d-%b-%Y", "%d-%b-%y")


def _date(s):
    if pd.api.types.is_datetime64_any_dtype(s):
        return s
    out = pd.Series(pd.NaT, index=s.index, dtype="datetime64[ns]")
    types = s.map(type)
    is_dt = types.isin([pd.Timestamp, dt.datetime, dt.date])
    if is_dt.any():
        out[is_dt] = pd.to_datetime(s[is_dt].astype(object), errors="coerce")
    isnum = types.isin([int, float, np.int64, np.float64, np.int32, np.float32]) & s.notna()
    if isnum.any():                                  # Excel serial numbers
        out[isnum] = pd.to_datetime(s[isnum].astype(float), unit="D", origin="1899-12-30", errors="coerce")
    rest = ~(is_dt | isnum)
    if rest.any():
        txt = s[rest].astype(object).where(s[rest].notna(), "").astype(str).str.strip()
        txt = txt.where(~txt.isin(_BLANKS))
        p = pd.Series(pd.NaT, index=txt.index, dtype="datetime64[ns]")
        for fmt in _DATE_FORMATS:
            miss = p.isna() & txt.notna()
            if not miss.any():
                break
            p[miss] = pd.to_datetime(txt[miss], format=fmt, errors="coerce")
        out[txt.index] = p
    return out


def _bucket(s):
    t = s.astype(object).where(s.notna(), "").astype(str).str.upper().str.replace(r"\s+", "", regex=True)
    out = pd.Series(np.nan, index=s.index, dtype=object)
    out[t.isin(["CURRENT", "CUR", "0", "REGULAR", "NODUE"])] = "Current"
    out[t.isin(["1-30", "01-30", "1TO30", "1-30DPD"])] = "1-30"
    out[t.isin(["30-60", "31-60", "30TO60", "31TO60", "31-60DPD"])] = "31-60"
    other = out.isna() & ~t.isin(["", "-", "NAN", "NONE"])
    out[other] = "Other:" + t[other]
    return out


def _roll(s):
    t = s.astype(object).where(s.notna(), "").astype(str).str.upper().str.replace(r"[\s_]+", "", regex=True)
    out = pd.Series(np.nan, index=s.index, dtype=object)
    out[t == "FLOW"] = "Flow"; out[t == "STABLE"] = "Stable"; out[t.isin(["ROLLBACK", "ROLLBK"])] = "Roll back"
    return out


def _nonblank(s):
    t = s.astype(object).where(s.notna(), "").astype(str).str.strip()
    return ~t.isin(_BLANKS)


def _bio(source):
    if isinstance(source, (bytes, bytearray)):
        return io.BytesIO(source)
    source.seek(0)
    return source


def peek_columns(source, filename):
    """Header names of a CSV / Parquet file without reading the data (None for Excel)."""
    name = filename.lower()
    if name.endswith((".csv", ".txt")):
        bio = _bio(source)
        cols = list(pd.read_csv(bio, nrows=0, dtype=str).columns)
        bio.seek(0)
        return cols
    if name.endswith(".parquet"):
        import pyarrow.parquet as pq
        return list(pq.ParquetFile(_bio(source)).schema_arrow.names)
    return None


def iter_raw(source, filename, usecols, chunk_rows=100_000):
    """Yield raw DataFrames of at most chunk_rows rows, reading only the columns the model needs."""
    name = filename.lower()
    bio = _bio(source)
    if name.endswith((".csv", ".txt")):
        yield from pd.read_csv(bio, dtype=str, keep_default_na=False, usecols=usecols, chunksize=chunk_rows)
    else:
        import pyarrow.parquet as pq
        for batch in pq.ParquetFile(bio).iter_batches(batch_size=chunk_rows, columns=usecols):
            yield batch.to_pandas()


def load_raw(data, filename: str):
    """Read a whole Excel / CSV file into one DataFrame (fine up to ~200k rows; use load_and_standardize for more)."""
    bio = _bio(data)
    if filename.lower().endswith((".csv", ".txt")):
        return pd.read_csv(bio, dtype=object, keep_default_na=False)
    last = None
    for eng in ("calamine", "openpyxl"):
        try:
            bio.seek(0)
            return pd.read_excel(bio, dtype=object, engine=eng)
        except Exception as e:      # noqa
            last = e
    raise last


KEEP = {"acct", "zone", "cluster", "branch", "state", "fo", "cust_name", "mobile", "product", "scheme", "disb_date", "loan", "tenure", "mob", "emi",
        "cur_emi", "pos", "wpos", "bucket", "dpd", "wbucket", "wdpd", "wnpa", "roll", "proj_bucket", "tarr", "parr", "iarr", "lastpaid", "first_emi",
        "cur_due", "next_due", "status", "closed_date", "wo_date", "wo_pos", "client", "center_name"}
LEAN_ROWS = 150_000          # above this many accounts client / center_name are dropped to save memory
LOWCARD = ["zone", "cluster", "branch", "state", "center_name", "product", "scheme", "status", "wnpa", "cur_npa", "secured",
           "fo", "branch_id", "scheme_desc", "system", "bucket", "wbucket", "proj_bucket", "roll"]


def _new_info(mapping):
    return {"mapping": mapping, "missing_required": [c for c in REQUIRED if c not in mapping],
            "missing_optional": [c for c in ALIASES if c not in mapping and c not in REQUIRED],
            "rows_in": 0, "dups_dropped": 0, "date_issues": {}}


def _standardize(raw: pd.DataFrame, mapping: dict):
    """Rename to canonical fields and parse types for one chunk. Returns (df, date_issue_counts)."""
    raw = raw.reset_index(drop=True)
    d = pd.DataFrame(index=raw.index)
    for canon, src in mapping.items():
        if canon in KEEP:
            d[canon] = raw[src]
    for c in ["acct", "client", "fo", "cust_name", "mobile"]:
        if c in d: d[c] = _str(d[c])
    for c in ["zone", "cluster", "branch", "state", "center_name"]:
        d[c] = _str(d[c]) if c in d else "Unknown"
        d[c] = d[c].replace("", "Unknown")
    d["product"] = _str(d["product"]).str.upper().replace("", "UNKNOWN")
    d["scheme"] = _str(d["scheme"]).str.upper().replace("", "UNKNOWN")
    d["status"] = _str(d["status"]).str.upper()
    d["wnpa"] = _str(d["wnpa"]).str.upper().replace("", "-") if "wnpa" in d else "-"
    for c in ["mob", "tenure", "pos", "dpd", "wpos", "wdpd", "parr", "iarr", "tarr", "emi", "loan", "cur_emi", "wo_pos"]:
        d[c] = _num(d[c]) if c in d else np.nan
    issues = {}
    for c in ["disb_date", "first_emi", "lastpaid", "closed_date", "wo_date", "cur_due", "next_due"]:
        if c in d:
            before = int(_nonblank(raw[mapping[c]]).sum())
            d[c] = _date(d[c])
            issues[c] = before - int(d[c].notna().sum())
        else:
            d[c] = pd.NaT
    d["bucket"] = _bucket(d["bucket"]); d["wbucket"] = _bucket(d["wbucket"])
    d["proj_bucket"] = _bucket(d["proj_bucket"]) if "proj_bucket" in d else np.nan
    d["roll"] = _roll(d["roll"]) if "roll" in d else np.nan
    d["tarr"] = d["tarr"].fillna(d["parr"].fillna(0) + d["iarr"].fillna(0)).fillna(0)
    d["dpd"] = d["dpd"].fillna(0)
    d["pos"] = d["pos"].fillna(0)
    d["wdpd"] = d["wdpd"].fillna(0)
    for c in LOWCARD:          # repeated labels -> int codes + a tiny label list (about 50x smaller than one string per row)
        if c in d:
            d[c] = d[c].astype("category")
    return d, issues


def _concat(parts):
    if len(parts) == 1:
        return parts[0]
    from pandas.api.types import union_categoricals
    out = {}
    for c in parts[0].columns:
        cols = [p[c] for p in parts]
        if isinstance(cols[0].dtype, pd.CategoricalDtype):
            try:
                out[c] = pd.Series(union_categoricals(cols, ignore_order=True))
            except TypeError:                     # e.g. a chunk where the column was entirely blank
                out[c] = pd.concat([x.astype(object) for x in cols], ignore_index=True).astype("category")
        else:
            out[c] = pd.concat(cols, ignore_index=True)
    return pd.DataFrame(out)


def _finish(parts, info):
    d = _concat(parts)
    del parts
    dup = d["acct"].duplicated(keep="first")
    info["dups_dropped"] = int(dup.sum())
    bad = dup | (d["acct"] == "")
    if bad.any():
        d = d[~bad].reset_index(drop=True)
    if len(d) > LEAN_ROWS:
        d = d.drop(columns=[c for c in ("client", "center_name") if c in d.columns])
    for c in LOWCARD:                              # drop unused labels (e.g. blank placeholders) so tables stay tidy
        if c in d and isinstance(d[c].dtype, pd.CategoricalDtype):
            d[c] = d[c].cat.remove_unused_categories()
    trim_memory()
    return d


def standardize(raw: pd.DataFrame):
    """Whole-DataFrame version (demo data, small files, tests). Returns (df, info)."""
    mapping = map_columns(list(raw.columns))
    info = _new_info(mapping); info["rows_in"] = len(raw)
    if info["missing_required"]:
        return None, info
    d, iss = _standardize(raw, mapping)
    info["date_issues"] = iss
    return _finish([d], info), info


def load_and_standardize(source, filename, chunk_rows=100_000, progress=None):
    """Memory-lean loader for big files (CSV / Parquet are streamed in chunks - recommended above ~200k rows;
    Excel is read in one go). source = bytes or a file-like object. Returns (df, info)."""
    cols = peek_columns(source, filename)
    if cols is None:                                   # Excel
        return standardize(load_raw(source, filename))
    mapping = map_columns(cols)
    info = _new_info(mapping)
    if info["missing_required"]:
        return None, info
    parts, iss = [], {}
    for raw in iter_raw(source, filename, list(mapping.values()), chunk_rows):
        d, di = _standardize(raw, mapping)
        parts.append(d); info["rows_in"] += len(raw)
        for k, v in di.items():
            iss[k] = iss.get(k, 0) + v
        if progress:
            progress(info["rows_in"])
    info["date_issues"] = iss
    return _finish(parts, info), info


_MONTHS = {m: i for i, names in enumerate(
    [("JAN", "JANUARY"), ("FEB", "FEBRUARY"), ("MAR", "MARCH"), ("APR", "APRIL"), ("MAY",), ("JUN", "JUNE"),
     ("JUL", "JULY"), ("AUG", "AUGUST"), ("SEP", "SEPT", "SEPTEMBER"), ("OCT", "OCTOBER"), ("NOV", "NOVEMBER"), ("DEC", "DECEMBER")], 1)
    for m in names}


def _history_cols(columns):
    """AccountID column and every paid-date column (LAST_PAID_DATE or any month column, e.g. 'Nov Paid Date',
    'Dec paid date') - new month columns are picked up automatically. 'Average paid date' has no month token."""
    mapping = map_columns(columns)
    acct = mapping.get("acct")
    dcols = list(dict.fromkeys(([mapping["lastpaid"]] if "lastpaid" in mapping else [])
                              + [c for c in columns if c != acct and any(t in _MONTHS for t in re.split(r"[^A-Z0-9]+", str(c).upper()))]))
    missing = ([] if acct else ["acct"]) + ([] if dcols else ["lastpaid"])
    return acct, dcols, missing


def _history_long(raw, acct, dcols):
    """(AccountID, paid date) rows from one chunk, one pair per month column."""
    a = _str(raw[acct])
    return pd.concat([pd.DataFrame({"acct": a, "lastpaid": _date(raw[c])}) for c in dcols], ignore_index=True)


def load_payment_history(source, filename, chunk_rows=CHUNK_ROWS):
    """Per-account payment timing from an optional payment-history sheet: AccountID plus paid-date columns
    (LAST_PAID_DATE and/or month columns such as Nov / Oct / Sept Paid Date). Returns (table, missing) -
    table is indexed by AccountID with avg_day, latest and n; missing lists required columns not found."""
    cols = peek_columns(source, filename)
    if cols is None:                                   # Excel: read in one go
        raw = load_raw(source, filename)
        acct, dcols, missing = _history_cols(list(raw.columns))
        if missing:
            return None, missing
        frames = [_history_long(raw, acct, dcols)]
    else:
        acct, dcols, missing = _history_cols(cols)
        if missing:
            return None, missing
        frames = (_history_long(raw, acct, dcols)
                  for raw in iter_raw(source, filename, list(dict.fromkeys([acct] + dcols)), chunk_rows))
    aggs, months = [], []
    for h in frames:
        h = h[(h["acct"] != "") & h["lastpaid"].notna()].drop_duplicates(["acct", "lastpaid"])   # shortcut: de-duped per chunk
        if len(h):
            h["day"] = h["lastpaid"].dt.day
            h["day2"] = h["day"].astype(float) ** 2
            aggs.append(h.groupby("acct").agg(day_sum=("day", "sum"), day_sq=("day2", "sum"), n=("day", "size"), latest=("lastpaid", "max")))
            h["mnum"] = (h["lastpaid"].dt.year * 12 + h["lastpaid"].dt.month - 1).astype("int32")
            months.append(h.groupby(["acct", "mnum"], as_index=False)["day"].max())
    if not aggs:
        return {"table": pd.DataFrame(columns=["avg_day", "sd_day", "latest", "n"]), "monthly": None}, []
    a = pd.concat(aggs).groupby(level=0).agg(day_sum=("day_sum", "sum"), day_sq=("day_sq", "sum"), n=("n", "sum"), latest=("latest", "max"))
    a["avg_day"] = a["day_sum"] / a["n"]
    a["sd_day"] = np.sqrt(np.maximum(0, a["day_sq"] / a["n"] - a["avg_day"] ** 2))   # spread of paid days
    # compact month-by-month record (account code, month number, paid day) for the payment-state chain
    mm = pd.concat(months, ignore_index=True)
    codes = a.index.get_indexer(mm["acct"].to_numpy()).astype("int32")
    keep = codes >= 0
    monthly = pd.DataFrame({"acct": codes[keep], "mnum": mm["mnum"].to_numpy()[keep], "day": mm["day"].to_numpy()[keep].astype("int8")})
    monthly = monthly.groupby(["acct", "mnum"], as_index=False)["day"].max()   # an account split across chunks
    return {"table": a[["avg_day", "sd_day", "latest", "n"]], "monthly": monthly}, []


def detect_report_date(d):
    cands = [d["lastpaid"].max(), d["closed_date"].max()]
    cands = [c for c in cands if pd.notna(c)]
    return (max(cands).date() if cands else dt.date.today())


# ----------------------------------------------------------------------------- the model
def _mob_score(mob, curve):
    curve = sorted(curve)
    bounds = np.array([b for b, _ in curve], dtype=float); vals = np.array([v for _, v in curve], dtype=float)
    idx = np.clip(np.searchsorted(bounds, np.nan_to_num(mob, nan=0.0), side="right") - 1, 0, len(vals) - 1)
    return vals[idx]


def _stress(pct, s, P):
    """Stressed roll matrix and flow rates for stress factor s (same logic as the Excel Roll_Rates sheet)."""
    st = np.zeros((2, 3))
    for i in range(2):
        for j in range(3):
            st[i, j] = min(1, pct[i, j] * s) if i < j else (pct[i, j] / s if i > j else 0)
        st[i, i] = max(0, 1 - (st[i].sum() - st[i, i]))
    flow_used = np.array([st[0, 1] + st[0, 2], st[1, 2], min(P["pcap"], P["flow61"] * s)])
    return st, flow_used


def _labels(items):
    return np.array(items, dtype=object)


def trim_memory():
    """Give freed memory back to the OS (glibc) - keeps the resident size low after big frames are released."""
    import gc
    gc.collect()
    try:
        import ctypes
        ctypes.CDLL("libc.so.6").malloc_trim(0)
    except Exception:       # noqa  (not Linux / not glibc)
        pass


def _cmap(s, mapping, default=np.nan):
    """Vectorised dict lookup for category / string columns: maps the few categories, then indexes by code
    (never builds a million Python objects). Returns a float Series."""
    if isinstance(s.dtype, pd.CategoricalDtype):
        cats = s.cat.categories
        out = np.full(len(s), float(default) if default == default else np.nan)
        if len(cats):
            lut = np.array([float(mapping[c]) if c in mapping else (float(default) if default == default else np.nan) for c in cats])
            codes = s.cat.codes.to_numpy()
            ok = codes >= 0
            out[ok] = lut[codes[ok]]
        return pd.Series(out, index=s.index)
    r = s.map(mapping)
    return r.fillna(default) if default == default else r


def _cat(labels, idx):
    """Categorical from integer positions into a label list (labels may repeat -> merged)."""
    uniq = list(dict.fromkeys(labels))
    remap = np.array([uniq.index(l) for l in labels])
    return pd.Categorical.from_codes(remap[np.asarray(idx, dtype=int)], uniq)


def _score(d, P, rd):
    """Per-account scoring: scope, roll direction, payment features, early-warning flags,
    component scores, final score, tier, action and segment. Adds the columns to d."""
    idx = d.index

    # ---------------- scope (integer codes -> shared label objects, cheap at 1M rows)
    f64 = lambda c: d[c].to_numpy(dtype=float)
    wo = (d["wo_date"].notna() | (d["wo_pos"].fillna(0) > 0) | d["status"].isin(["W", "WO", "WRITTENOFF", "WRITTEN OFF"])).to_numpy()
    stat_a = d["status"].eq("A").to_numpy()
    in_cur = d["bucket"].isin(BUCKETS).to_numpy(); in_was = d["wbucket"].isin(["Current", "1-30"]).to_numpy()
    scope_code = np.select([wo, d["status"].eq("C").to_numpy(), ~stat_a, stat_a & ~in_cur, stat_a & ~in_was], [0, 1, 2, 3, 4], 5)
    SCOPE_LABELS = ["Written off", "Closed", "Other status", "Out of scope - Current bucket", "Out of scope - Was bucket", "In scope"]
    d["Scope"] = pd.Categorical.from_codes(scope_code, SCOPE_LABELS)
    act = scope_code == 5
    crank = _cmap(d["bucket"], RANK, 0).astype(int).to_numpy()
    wrank = _cmap(d["wbucket"], RANK, 0).astype(int).to_numpy()
    d["crank"] = crank.astype(np.int8); d["wrank"] = wrank.astype(np.int8)

    # ---------------- roll direction
    R3 = ["Flow", "Stable", "Roll back"]
    rcode = np.where(crank > wrank, 0, np.where(crank < wrank, 2, 1))
    gcode = _cmap(d["roll"], {"Flow": 0, "Stable": 1, "Roll back": 2}, -1).to_numpy().astype(int)
    roll_ok = gcode >= 0
    d["roll_final"] = pd.Categorical.from_codes(np.where(roll_ok, gcode, rcode), R3)
    d["roll_derived"] = pd.Categorical.from_codes(rcode, R3)

    # ---------------- payment / arrears features (no past-month payment columns needed)
    emi_ref = d["emi"].where(d["emi"] > 0, d["cur_emi"]).fillna(0)
    ratio = np.where(emi_ref > 0, d["tarr"] / emi_ref.replace(0, np.nan), np.nan)
    emis = np.where(emi_ref > 0, np.where(np.nan_to_num(ratio) < 0.1, 0, np.maximum(1, np.round(np.nan_to_num(ratio)))), crank)
    d["EMIs in arrears"] = np.clip(emis, 0, 3).astype(np.int8)
    due_day = d["cur_due"].dt.day.fillna(d["first_emi"].dt.day).fillna(5)
    p = d["lastpaid"]
    day = np.minimum(due_day, p.dt.days_in_month)
    cand = pd.to_datetime(pd.DataFrame({"year": p.dt.year, "month": p.dt.month, "day": day}), errors="coerce")
    cand = cand.where(cand <= p, cand - pd.DateOffset(months=1))
    d["Last payment lateness (days)"] = (p - cand).dt.days.clip(lower=0).fillna(0).astype(np.float32)
    d["Days since last paid"] = (rd - p).dt.days.clip(lower=0).fillna(P["rec_cap"]).astype(np.float32)
    del cand
    nd, cd = d["next_due"], d["cur_due"]
    upcoming = nd.where(nd.notna(), cd.where(cd >= rd))
    d["Next EMI due date"] = upcoming
    d["Days to next due"] = (upcoming - rd).dt.days
    d["Arrears % POS"] = pd.Series(np.where(d["pos"] > 0, d["tarr"] / d["pos"].replace(0, np.nan), 0.0), index=idx).fillna(0)
    d["POS % Loan"] = pd.Series(np.where(d["loan"] > 0, d["pos"] / d["loan"].replace(0, np.nan), 0.0), index=idx).fillna(0)

    # ---------------- early-warning flags
    ht = _cmap(d["product"], P["high_ticket"], P["high_ticket_default"])
    ew = {"ew1": (d["mob"] <= P["first_emi_mob"]) & (d["dpd"] > 0),
          "ew2": (d["mob"] >= d["tenure"]) & (d["pos"] > 0) & d["tenure"].notna(),
          "ew3": pd.Series((wrank >= 1) & (crank >= 1), index=idx),
          "ew4": pd.Series(crank >= 1, index=idx) & (d["pos"] >= ht),
          "ew5": pd.Series(crank == 0, index=idx) & (d["Days since last paid"] > P["stale_days"])}
    bits = np.zeros(len(d), dtype=np.int64)
    for b, (k, _, _) in enumerate(EW_FLAGS):
        d[k] = (ew[k].to_numpy() & act).astype(np.int8)
        bits += d[k].to_numpy().astype(np.int64) << b
    d["EW flag count"] = d[[k for k, _, _ in EW_FLAGS]].sum(axis=1).astype(np.int8)
    d["Early-warning flags"] = pd.Categorical.from_codes(bits, [" ".join(lab for b, (_, lab, _) in enumerate(EW_FLAGS) if m >> b & 1) for m in range(1 << len(EW_FLAGS))])

    # ---------------- component scores (0-100) - accumulated one at a time (no big temporary table)
    wv = np.array([P["weights"][k] for k, _ in COMPONENTS], dtype=float); wv = wv / wv.sum()
    wmap = {k: wv[i] for i, (k, _) in enumerate(COMPONENTS)}
    base = np.zeros(len(d))

    def comp(k, arr):
        nonlocal base
        arr = np.asarray(arr, dtype=float) * act
        base += wmap[k] * arr
        d[k] = np.round(arr, 1).astype(np.float32)

    comp("s_dpd", np.clip(f64("dpd") / P["max_dpd"] * 100, 0, 100))
    comp("s_roll", np.where((crank == 0) & (d["roll_final"] == "Stable").to_numpy(), 0, _cmap(d["roll_final"], P["roll_scores"], 0).to_numpy()))
    comp("s_arr", np.clip(f64("Arrears % POS") / P["arr_cap"] * 100, 0, 100))
    comp("s_emi", d["EMIs in arrears"].astype(int).map(P["emi_scores"]).fillna(0).to_numpy())
    comp("s_late", np.clip(f64("Last payment lateness (days)") / P["late_cap"] * 100, 0, 100))
    comp("s_rec", np.clip(np.maximum(0, f64("Days since last paid") - P["grace"]) / max(1, P["rec_cap"] - P["grace"]) * 100, 0, 100))
    comp("s_npa", _cmap(d["wnpa"], P["npa_sev"], 0).to_numpy() / max(1, max(P["npa_sev"].values())) * 100)
    comp("s_mob", _mob_score(f64("mob"), P["mob_curve"]))
    comp("s_sch", _cmap(d["scheme"], P["scheme_pts"], P["scheme_default"]).to_numpy())
    comp("s_out", np.clip(f64("POS % Loan") * 100, 0, 100))
    comp("s_ew", np.clip(d["EW flag count"].to_numpy(dtype=float) * P["ew_points"], 0, 100))
    floors = np.array([P["floors"]["Current"], P["floors"]["1-30"], P["floors"]["31-60"]], dtype=float)[crank]
    final = np.where(act, np.round(floors + (100 - floors) * base / 100, 1), 0.0)
    tiers = sorted(P["tiers"], key=lambda t: t[0])
    lows = np.array([t[0] for t in tiers], dtype=float)
    tier_idx = np.clip(np.searchsorted(lows, final, side="right") - 1, 0, len(tiers) - 1)
    tcode = np.where(act, tier_idx, len(tiers))
    d["Base risk score"] = np.round(base, 1).astype(np.float32)
    d["Score floor"] = np.where(act, floors, 0).astype(np.float32)
    d["FINAL RISK SCORE"] = final
    d["Risk tier"] = pd.Categorical.from_codes(tcode, [t[1] for t in tiers] + ["n/a"])
    d["Collection action"] = _cat([t[2] for t in tiers] + [P.get("na_action", "Account closed")], tcode)
    SEG3 = [SEGMENT[b] for b in BUCKETS]
    d["Segment"] = pd.Categorical.from_codes(np.where(act, crank, 3 + scope_code), SEG3 + SCOPE_LABELS)
    d["Bad loan flag"] = (act & (crank == 2)).astype(np.int8)
    d["Active flag"] = act.astype(np.int8)
    del base
    return d


def _counts(d):
    """Active mask, current / was bucket ranks and final scores as plain arrays."""
    act = d["Active flag"].to_numpy() == 1
    crank = d["crank"].to_numpy().astype(int)
    wrank = d["wrank"].to_numpy().astype(int)
    return act, crank, wrank, d["FINAL RISK SCORE"].to_numpy()


def _roll_add(acc, d, P):
    """Add one frame's roll counts and per-bucket score sums to acc = [cnt, score_sum, score_n]."""
    act, crank, wrank, final = _counts(d)
    prank = crank
    if str(P["flow_basis"]).startswith("Projected"):
        pk = _cmap(d["proj_bucket"], RANK, -1).to_numpy().astype(int)
        prank = np.where(pk >= 0, pk, crank)
    for i in range(2):
        for j in range(3):
            acc[0][i, j] += ((wrank == i) & (prank == j) & act).sum()
    for i in range(3):
        m = act & (crank == i)
        acc[1][i] += final[m].sum()
        acc[2][i] += m.sum()


def _roll_stats(acc, P):
    """Observed / stressed roll matrices, flow rates and average final score per current bucket."""
    cnt, ssum, scnt = acc
    rowsum = cnt.sum(axis=1)
    pct = np.zeros((2, 3)); fb_used = [False, False]
    fb = [[1 - P["fallback_flow"][0], P["fallback_flow"][0], 0.0], [0.02, 1 - 0.02 - P["fallback_flow"][1], P["fallback_flow"][1]]]
    for i in range(2):
        if rowsum[i] > 0: pct[i] = cnt[i] / rowsum[i]
        else: pct[i] = fb[i]; fb_used[i] = True
    s = P["scenarios"][P["scenario"]]
    st, flow_used = _stress(pct, s, P)
    flow_obs = np.array([pct[0, 1] + pct[0, 2], pct[1, 2], P["flow61"]])
    avgF = np.where(scnt > 0, ssum / np.maximum(scnt, 1), 50.0)
    return {"cnt": cnt, "pct": pct, "st": st, "flow_used": flow_used, "flow_obs": flow_obs, "avgF": avgF, "s": s, "fb_used": fb_used}


def _prob_fields(d, P, flow_used, avgF):
    """Multiplier, roll-forward probability, POS at risk, priority index and pre-due alert."""
    act, crank, _, final = _counts(d)
    mult = np.clip(1 + P["tilt"] * (final - avgF[crank]) / 10, P["mult_min"], P["mult_max"])
    prob = np.where(act, np.minimum(P["pcap"], flow_used[crank] * mult), 0.0)
    d["Prob multiplier"] = np.where(act, mult, 0.0)
    d["Roll-forward probability"] = np.round(prob, 4)
    d["POS at risk"] = np.round(d["pos"] * prob, 0)
    d["Priority index"] = np.where(act, np.round(final / 100 * d["pos"], 2) if P["queue_basis"] == "Score x POS" else d["POS at risk"], 0.0)
    dtn = d["Days to next due"].to_numpy(dtype=float)
    d["Pre-due alert"] = pd.Categorical.from_codes((act & (dtn >= 0) & (dtn <= P["pre_due_days"]) & (final >= P["pre_due_min"])).astype(int), ["", "Call now"])


PAY_STATES = ["On time", "Late", "Missed"]


def _payment_chain(d, table, monthly, rd):
    """Markov chain of the monthly payment state (On time / Late / Missed) from the history's
    paid dates (plus the main file's Last Paid Date). Adds 'Payment state' and
    'Pay next month prob' to d and returns the transition matrix table."""
    if monthly is None or not len(monthly):
        return None
    base_ids = pd.Index(d["acct"].astype(str))
    pos = base_ids.get_indexer(table.index)[monthly["acct"].to_numpy()]     # history code -> base position
    mnum = monthly["mnum"].to_numpy().astype(int)
    day = monthly["day"].to_numpy().astype(int)
    ok = pos >= 0
    if not ok.any():
        return None
    pos, mnum, day = pos[ok], mnum[ok], day[ok]
    # the main file's Last Paid Date is one more month
    bl = d["lastpaid"].to_numpy()
    m = pd.notna(bl)
    if m.any():
        b = pd.DatetimeIndex(bl[m])
        pos = np.concatenate([pos, np.flatnonzero(m)])
        mnum = np.concatenate([mnum, b.year * 12 + b.month - 1])
        day = np.concatenate([day, b.day.to_numpy()])
    order = np.lexsort((day, mnum, pos))
    pos, mnum, day = pos[order], mnum[order], day[order]
    keep = np.r_[(pos[1:] != pos[:-1]) | (mnum[1:] != mnum[:-1]), True]   # one row per account-month, newest day
    pos, mnum, day = pos[keep], mnum[keep], day[keep]
    due = d["cur_due"].dt.day.fillna(d["first_emi"].dt.day).fillna(5).to_numpy()[pos]
    first = pd.to_datetime(pd.DataFrame({"year": mnum // 12, "month": mnum % 12 + 1, "day": 1}))
    due_c = np.minimum(due, first.dt.days_in_month.to_numpy())
    state = (day > due_c).astype(np.int8)                                   # 0 on time, 1 late
    uq, inv = np.unique(pos, return_inverse=True)                           # habitual lateness vs the due date
    gsum, gcnt = np.bincount(inv, weights=(day - due_c).astype(float)), np.bincount(inv)
    late_arr = np.full(len(d), np.nan); late_arr[uq] = gsum / gcnt
    d["Avg days late"] = late_arr
    same = pos[1:] == pos[:-1]
    gap = (mnum[1:] - mnum[:-1])[same]
    prev, cur = state[:-1][same], state[1:][same]
    pc = np.zeros(9)
    one = gap == 1
    pc += np.bincount(prev[one] * 3 + cur[one], minlength=9)
    two = gap >= 2
    pc += np.bincount(prev[two] * 3 + 2, minlength=9)                       # paid month -> first missed
    pc[8] += (gap[two] - 2).sum()                                           # missed -> missed repeats
    pc += np.bincount(6 + cur[two], minlength=9)                            # missed -> paid again
    C = pc.reshape(3, 3).astype(int)
    rs = C.sum(axis=1, keepdims=True)
    Mat = np.where(rs > 0, C / np.maximum(rs, 1), np.nan)
    out = pd.DataFrame(Mat, index=[f"From {x}" for x in PAY_STATES], columns=[f"To {x}" for x in PAY_STATES])
    out["Times observed"] = C.sum(axis=1)
    # current state = state of the newest observed month (a missed month if nothing since the previous one)
    last = np.r_[pos[1:] != pos[:-1], True]
    lp, lm, ls = pos[last], mnum[last], state[last]
    cur_m = rd.year * 12 + rd.month - 1
    cs = np.where(lm == cur_m, ls, np.where(lm < cur_m - 1, 2, ls))
    arr = np.full(len(d), np.nan); arr[lp] = 1 - Mat[cs, 2]                  # P(pay next month) = 1 - P(missed)
    d["Pay next month prob"] = arr
    lab = np.array(PAY_STATES, dtype=object)
    stt = np.full(len(d), "", dtype=object); stt[lp] = lab[cs]
    d["Payment state"] = pd.Series(stt, index=d.index)
    return out


def add_payment_projection(d, hist, report_date):
    """Adds 'Avg paid day' and 'Projected payment': 'Paid' when a payment already landed this month,
    else the projected day in the report month. The main file's Last Paid Date is always one of the
    payment samples (e.g. December) plus every month column of an uploaded history (Nov, Oct, ...).
    With a history it also runs the payment-state chain and returns a match report."""
    rd = pd.Timestamp(report_date)
    base_last = d["lastpaid"].reset_index(drop=True)
    base_day = base_last.dt.day
    match, chain = None, None
    if hist is not None:
        table = hist["table"]
        base_ids = pd.Index(d["acct"].astype(str))
        h = table.reindex(base_ids).reset_index(drop=True)
        n = h["n"].fillna(0)
        extra = base_last.notna() & (h["latest"].isna() | (base_last > h["latest"]))   # newer month than the history
        n_all = n + extra
        day_sum = h["avg_day"].fillna(0) * n + np.where(extra, base_day, 0)
        avg = pd.Series(np.where(n_all > 0, day_sum / n_all.replace(0, 1), np.nan))
        latest = pd.concat([h["latest"], base_last], axis=1).max(axis=1)   # newest paid date of either source
        in_base = table.index.intersection(base_ids)
        closed = d.loc[d["acct"].astype(str).isin(in_base), "Scope"].isin(["Closed", "Written off"])
        match = {"Matched accounts": len(in_base),
                 "In payment history, not in base file (new, or closed and removed)": len(table.index.difference(base_ids)),
                 "Matched but closed / written off in base": int(closed.sum()),
                 "Base accounts with no payment history": len(base_ids.difference(table.index))}
        chain = _payment_chain(d, table, hist.get("monthly"), rd)
    else:
        avg, latest = base_day, base_last
    has = avg.notna()
    day = avg.clip(upper=rd.days_in_month).fillna(1).astype(int)
    proj = pd.to_datetime(pd.DataFrame({"year": rd.year, "month": rd.month, "day": day.to_numpy()}), errors="coerce")
    paid = has & (latest.dt.year == rd.year) & (latest.dt.month == rd.month)
    label = np.where(paid, "Paid", proj.dt.strftime("%d-%b"))
    d["Avg paid day"] = avg.astype("float32").to_numpy()
    d["Paid day SD"] = (h["sd_day"].astype("float32").to_numpy() if hist is not None else np.full(len(d), np.nan, "float32"))
    d["Projected payment"] = pd.Series(np.where(has, label, ""), index=d.index)
    return {"match": match, "chain": chain}


def _roll_dict(d, P, R):
    """The roll-rate result block (matrices, flow table, POS-weighted flow)."""
    act, crank, wrank, _ = _counts(d)
    posw = []
    for i in range(2):
        m = act & (wrank == i)
        posw.append({"Bucket (was)": BUCKETS[i], "POS that flowed (₹)": d.loc[m & (crank > i), "pos"].sum(),
                     "Total Was POS (₹)": d.loc[m, "wpos"].sum()})
    posw = pd.DataFrame(posw); posw["POS flow rate"] = np.where(posw["Total Was POS (₹)"] > 0, posw["POS that flowed (₹)"] / posw["Total Was POS (₹)"].replace(0, np.nan), 0)
    return {
        "counts": pd.DataFrame(R["cnt"].astype(int), index=[f"Was {b}" for b in BUCKETS[:2]], columns=[f"Is {b}" for b in BUCKETS]),
        "pct": pd.DataFrame(R["pct"], index=[f"Was {b}" for b in BUCKETS[:2]], columns=[f"Is {b}" for b in BUCKETS]),
        "stressed": pd.DataFrame(R["st"], index=[f"Was {b}" for b in BUCKETS[:2]], columns=[f"Is {b}" for b in BUCKETS]),
        "flow": pd.DataFrame({"Bucket": BUCKETS, "Observed flow rate": R["flow_obs"], "Scenario flow rate (USED)": R["flow_used"],
                              "Avg final score": R["avgF"],
                              "Basis": ["Observed", "Observed", "Assumed (no Was=31-60 in range)"]}),
        "posflow": posw, "scenario": P["scenario"], "stress": R["s"], "fallback_used": R["fb_used"], "basis": P["flow_basis"],
    }


def run_model(d_in: pd.DataFrame, P: dict, history=None):
    d = d_in.copy(deep=False)                       # shares the input columns; only new columns are added
    rd = pd.Timestamp(P["report_date"] or detect_report_date(d))
    _score(d, P, rd)
    acc = [np.zeros((2, 3)), np.zeros(3), np.zeros(3)]
    _roll_add(acc, d, P)
    R = _roll_stats(acc, P)
    _prob_fields(d, P, R["flow_used"], R["avgF"])
    pm = add_payment_projection(d, history, rd)
    roll = _roll_dict(d, P, R)
    trim_memory()
    out = finalize(d, P, rd, roll)
    out["pay_match"], out["pay_chain"] = pm["match"], pm["chain"]
    return out


# ----------------------------------------------------------------------------- summaries
METRICS = ["Active accounts", "POS (₹)", "1-30 accounts", "Bad accounts", "Bad rate (accts)", "1-30 rate",
           "Bad POS (₹)", "Bad POS %", "Avg risk score", "POS at risk (₹)", "Critical accounts"]
GEO_LABELS = {"zone": "Zone", "state": "State", "cluster": "Cluster", "branch": "Branch", "fo": "Field Officer ID"}
# table -> (grouping keys, location attributes shown next to it, in display order)
GEO_SPEC = {"State": (["state"], []), "Zone": (["zone"], []), "Cluster": (["zone", "cluster"], ["state"]),
            "Branch": (["zone", "cluster", "branch"], ["state"]), "Field officer": (["fo"], ["branch", "cluster", "zone", "state"])}
GEO_COLS = {"State": ["State"], "Zone": ["Zone"], "Cluster": ["Cluster", "Zone", "State"],
            "Branch": ["Branch", "Cluster", "Zone", "State"], "Field officer": ["Field Officer ID", "Branch", "Cluster", "Zone", "State"]}


def _grp(a, by, top_tier, attrs=()):
    """Vectorised risk table. by = grouping column(s); attrs = location columns attached by 'most accounts' rule."""
    by = list(by)
    tmp = a[by].copy()
    tmp["n"] = 1; tmp["pos"] = a["pos"].to_numpy(); tmp["w130"] = (a["bucket"] == "1-30").to_numpy().astype(np.int32)
    tmp["bad"] = a["Bad loan flag"].to_numpy().astype(np.int32); tmp["badpos"] = a["pos"].to_numpy() * tmp["bad"]
    tmp["score"] = a["FINAL RISK SCORE"].to_numpy(); tmp["par"] = a["POS at risk"].to_numpy()
    tmp["crit"] = (a["Risk tier"] == top_tier).to_numpy().astype(np.int32)
    g = tmp.groupby(by, sort=False, observed=True).sum()
    t = pd.DataFrame({"Active accounts": g["n"], "POS (₹)": g["pos"], "1-30 accounts": g["w130"], "Bad accounts": g["bad"],
                      "Bad POS (₹)": g["badpos"], "Avg risk score": g["score"] / g["n"], "POS at risk (₹)": g["par"], "Critical accounts": g["crit"]})
    t["Bad rate (accts)"] = t["Bad accounts"] / t["Active accounts"]
    t["1-30 rate"] = t["1-30 accounts"] / t["Active accounts"]
    t["Bad POS %"] = np.where(t["POS (₹)"] > 0, t["Bad POS (₹)"] / t["POS (₹)"].replace(0, np.nan), 0)
    t = t[METRICS]
    if attrs:
        c = a.groupby(by + list(attrs), sort=False, observed=True).size().rename("n").reset_index()
        c = c.sort_values("n", ascending=False, kind="stable").drop_duplicates(by).set_index(by)[list(attrs)]
        t = c.join(t, how="right")
    t = t.reset_index()
    for c in by + list(attrs):
        t[c] = t[c].astype(object)
    return t


def _geo_table(a, name, top_tier):
    by, attrs = GEO_SPEC[name]
    t = _grp(a, by, top_tier, attrs).rename(columns=GEO_LABELS)
    return t[GEO_COLS[name] + METRICS].sort_values("Bad POS %", ascending=False).reset_index(drop=True)


def finalize(d, P, rd, roll, act_arr=None):
    amask = d["Active flag"].to_numpy() == 1
    need = ["pos", "bucket", "Bad loan flag", "FINAL RISK SCORE", "POS at risk", "Risk tier", "tarr", "dpd", "mob", "roll_final", "product",
            "scheme", "zone", "state", "cluster", "branch", "fo", "Segment", "Priority index",
            "lastpaid", "emi", "crank", "wrank", "Roll-forward probability", "Avg paid day", "Projected payment", "Payment state"] + [k for k, _, _ in EW_FLAGS]
    a = d.loc[amask, [c for c in need if c in d.columns]]
    tot_pos = a["pos"].sum()
    tier_names = [t[1] for t in sorted(P["tiers"], key=lambda t: t[0])]
    top_tier = tier_names[-1]
    badm = a["Bad loan flag"] == 1
    k = {
        "Report date": rd.date(), "Total accounts in file": len(d), "Active in scope": len(a),
        "Closed": int((d["Scope"] == "Closed").sum()), "Written off": int((d["Scope"] == "Written off").sum()),
        "Out of scope / other": int(d["Scope"].isin(["Out of scope - Current bucket", "Out of scope - Was bucket", "Other status"]).sum()),
        "Total POS (₹)": tot_pos,
        "Bad loans (#)": int(badm.sum()),
        "Bad loan POS (₹)": a.loc[badm, "pos"].sum(),
        "Bad loan % of POS": (a.loc[badm, "pos"].sum() / tot_pos) if tot_pos else 0,
        "1-30 accounts": int((a["bucket"] == "1-30").sum()),
        "1-30 % of POS": (a.loc[a["bucket"] == "1-30", "pos"].sum() / tot_pos) if tot_pos else 0,
        "POS-weighted avg risk score": (np.average(a["FINAL RISK SCORE"], weights=a["pos"]) if tot_pos else 0),
        "POS at risk next month (₹)": a["POS at risk"].sum(),
        "Critical tier (#)": int((a["Risk tier"] == top_tier).sum()),
    }
    T = {}
    rows = []
    for b in BUCKETS:
        x = a[a["bucket"] == b]
        rows.append({"Bucket": b, "Segment": SEGMENT[b], "Accounts": len(x), "% accounts": len(x) / max(1, len(a)),
                     "POS (₹)": x["pos"].sum(), "% POS": x["pos"].sum() / tot_pos if tot_pos else 0,
                     "Total arrears (₹)": x["tarr"].sum(), "Avg DPD": x["dpd"].mean() if len(x) else 0,
                     "Avg risk score": x["FINAL RISK SCORE"].mean() if len(x) else 0, "POS at risk (₹)": x["POS at risk"].sum()})
    T["Bucket"] = pd.DataFrame(rows)
    tb = pd.crosstab(a["Risk tier"], a["bucket"]).reindex(index=tier_names, columns=BUCKETS, fill_value=0)
    tb["Total"] = tb.sum(axis=1)
    tb["POS (₹)"] = a.groupby("Risk tier", observed=True)["pos"].sum().reindex(tier_names).fillna(0)
    tb["POS at risk (₹)"] = a.groupby("Risk tier", observed=True)["POS at risk"].sum().reindex(tier_names).fillna(0)
    tb["% POS"] = tb["POS (₹)"] / tot_pos if tot_pos else 0
    T["Tier x bucket"] = tb.reset_index()
    T["Product"] = _grp(a, ["product"], top_tier).rename(columns={"product": "Product"}).sort_values("Product").reset_index(drop=True)
    sch = _grp(a, ["scheme"], top_tier).rename(columns={"scheme": "Scheme"}).sort_values("Scheme").reset_index(drop=True)
    pm = a.drop_duplicates("scheme")[["scheme", "product"]]
    sch.insert(1, "Product", sch["Scheme"].map(dict(zip(pm["scheme"].astype(str), pm["product"].astype(str)))))
    sch["Assumed scheme pts"] = sch["Scheme"].map(P["scheme_pts"]).fillna(P["scheme_default"])
    T["Scheme"] = sch
    for nm in ["State", "Zone", "Cluster", "Branch"]:
        T[nm] = _geo_table(a, nm, top_tier)
    if "fo" in a and (a["fo"] != "").any():
        T["Field officer"] = _geo_table(a[a["fo"] != ""], "Field officer", top_tier)
    rs = []
    for stn in ["Flow", "Stable", "Roll back"]:
        x = a[a["roll_final"] == stn]
        rs.append({"Roll status": stn, "Accounts": len(x), "% accounts": len(x) / max(1, len(a)), "POS (₹)": x["pos"].sum(), "Total arrears (₹)": x["tarr"].sum()})
    T["Roll status"] = pd.DataFrame(rs)
    mb = pd.cut(a["mob"], [-1, 3, 6, 12, 24, 36, 1000], labels=["1-3", "4-6", "7-12", "13-24", "25-36", "37+"])
    g = a.groupby(mb, observed=False)
    T["MOB band"] = pd.DataFrame({"Active accounts": g.size(), "POS (₹)": g["pos"].sum(), "Bad accounts": g["Bad loan flag"].sum(),
                                  "Avg risk score": g["FINAL RISK SCORE"].mean()}).reset_index().rename(columns={"mob": "MOB band"})
    T["MOB band"]["Bad rate (accts)"] = T["MOB band"]["Bad accounts"] / T["MOB band"]["Active accounts"].replace(0, np.nan)
    ewr = []
    for kk, lab, desc in EW_FLAGS:
        x = a[a[kk] == 1]
        ewr.append({"Flag": desc, "Accounts flagged": len(x), "% of active": len(x) / max(1, len(a)), "Of which bad": int(x["Bad loan flag"].sum()),
                    "Of which 1-30": int((x["bucket"] == "1-30").sum()), "Flagged but Current": int((x["bucket"] == "Current").sum()),
                    "Avg risk score": x["FINAL RISK SCORE"].mean() if len(x) else 0})
    T["Early warning"] = pd.DataFrame(ewr)

    # this month: what has been collected and resolved so far
    lp = a["lastpaid"]
    paid_m = ((lp.dt.year == rd.year) & (lp.dt.month == rd.month)).to_numpy()
    cured = (a["crank"] < a["wrank"]).to_numpy()
    cd = d["closed_date"]
    closed_m = (d["Scope"] == "Closed").to_numpy() & (cd.dt.year == rd.year).to_numpy() & (cd.dt.month == rd.month).to_numpy()

    def mrow(name, m):
        x = a.loc[m]
        return {"Metric": name, "Accounts": int(m.sum()), "% of active": m.sum() / max(1, len(a)),
                "POS (₹)": x["pos"].sum(), "EMI (₹)": x["emi"].sum(), "Arrears (₹)": x["tarr"].sum()}

    T["This month"] = pd.DataFrame([
        mrow("Paid this month", paid_m), mrow("Resolved - rolled back", cured), mrow("Paid and resolved", paid_m & cured),
        mrow("Unpaid this month", ~paid_m),
        {"Metric": "Closed this month (all accounts)", "Accounts": int(closed_m.sum()), "% of active": np.nan,
         "POS (₹)": d.loc[closed_m, "pos"].sum(), "EMI (₹)": d.loc[closed_m, "emi"].sum(), "Arrears (₹)": d.loc[closed_m, "tarr"].sum()}])

    def mtable(keys, attrs=()):
        """keys = {column label: values} - one or more grouping columns; attrs = location columns attached by the most-accounts rule."""
        kd = pd.DataFrame({lab: np.asarray(v, dtype=object) for lab, v in keys.items()})
        kcols = list(kd.columns)
        f = pd.DataFrame({"pos": a["pos"].to_numpy(), "emi": a["emi"].to_numpy(), "tarr": a["tarr"].to_numpy(),
                          "paid": paid_m, "cured": cured})
        for at in attrs:
            f[at] = a[at].to_numpy()
        f = pd.concat([kd, f], axis=1)
        f["paid_pos"] = np.where(paid_m, f["pos"], 0); f["paid_emi"] = np.where(paid_m, f["emi"], 0); f["cured_pos"] = np.where(cured, f["pos"], 0)
        g = f.groupby(kcols).agg(Active=("pos", "size"), POS=("pos", "sum"), Paid=("paid", "sum"), PaidPOS=("paid_pos", "sum"),
                                 PaidEMI=("paid_emi", "sum"), Cured=("cured", "sum"), CuredPOS=("cured_pos", "sum"))
        t = pd.DataFrame({"Active accounts": g["Active"], "Paid this month": g["Paid"],
                          "Paid %": g["Paid"] / g["Active"].replace(0, np.nan), "Resolved this month": g["Cured"],
                          "Resolved %": g["Cured"] / g["Active"].replace(0, np.nan), "EMI of paid (₹)": g["PaidEMI"],
                          "POS resolved (₹)": g["CuredPOS"]})
        if attrs:                                  # location columns, attached by the most-accounts rule
            cc = f.groupby(kcols + list(attrs)).size().rename("n").reset_index()
            cc = cc.sort_values("n", ascending=False, kind="stable").drop_duplicates(kcols).set_index(kcols)[list(attrs)]
            t = cc.join(t, how="right")
        t = t.reset_index().rename(columns={at: at.title() for at in attrs})
        return t.sort_values("Active accounts", ascending=False).reset_index(drop=True)

    T["This month x product"] = mtable({"Product": a["product"].to_numpy()})
    T["This month x MOB band"] = mtable({"MOB band": pd.cut(a["mob"], [-1, 3, 6, 12, 24, 36, 1000], labels=["1-3", "4-6", "7-12", "13-24", "25-36", "37+"])})
    T["This month x zone"] = mtable({"Zone": a["zone"].to_numpy()})
    T["This month x cluster"] = mtable({"Cluster": a["cluster"].to_numpy()}, ["zone", "state"])
    T["This month x zone x product"] = mtable({"Zone": a["zone"].to_numpy(), "Product": a["product"].to_numpy()}).sort_values(["Zone", "Product"])

    # payment projection by day (Paid vs Expected) - charted in the app and the This_Month sheet
    pm_ = a["Avg paid day"].notna()
    pj = pd.DataFrame({"Day": a.loc[pm_, "Avg paid day"].round().astype(int),
                       "Paid": (a.loc[pm_, "Projected payment"] == "Paid").astype(int)})
    pj = pj.groupby("Day").agg(Paid=("Paid", "sum"), Accounts=("Paid", "size")).reset_index()
    pj["Expected"] = pj["Accounts"] - pj["Paid"]
    T["Payment projection"] = pj[["Day", "Paid", "Expected"]]

    # unpaid this month, by risk tier (with the bucket split and the money at stake)
    ut = a.loc[~paid_m]
    tier_order = [t[1] for t in sorted(P["tiers"], key=lambda t: t[0])]
    ug = pd.DataFrame({"tier": ut["Risk tier"].astype(object).to_numpy(), "bucket": ut["bucket"].astype(object).to_numpy(),
                       "pos": ut["pos"].to_numpy(), "tarr": ut["tarr"].to_numpy(), "par": ut["POS at risk"].to_numpy()})
    cnt = pd.crosstab(ug["tier"], ug["bucket"]).reindex(index=tier_order, columns=BUCKETS, fill_value=0)
    tot = ug.groupby("tier").agg(**{"POS (₹)": ("pos", "sum"), "Arrears (₹)": ("tarr", "sum"), "POS at risk (₹)": ("par", "sum")}).reindex(tier_order).fillna(0)
    un = pd.DataFrame({"Risk tier": tier_order, "Accounts": cnt.sum(axis=1).to_numpy(), **{b: cnt[b].to_numpy() for b in BUCKETS},
                       **{c: tot[c].to_numpy() for c in ["POS (₹)", "Arrears (₹)", "POS at risk (₹)"]}})
    un["Expected loss (₹)"] = un["POS at risk (₹)"] * P["lgd"]
    T["Unpaid"] = un

    # headline money view: paid vs not paid vs resolved POS, overall / by product / by bucket
    net_rows = []
    for lab_, mask_ in [("Total active", np.ones(len(a), bool)), ("GEL", a["product"].to_numpy() == "GEL"),
                        ("SG", a["product"].to_numpy() == "SG")] + [(b, a["bucket"].to_numpy() == b) for b in BUCKETS]:
        x = a.loc[mask_]
        p_ = paid_m[mask_]; c_ = cured[mask_]
        net_rows.append({"Segment": lab_, "Accounts": int(mask_.sum()),
                         "Paid accounts": int(p_.sum()), "Not paid accounts": int((~p_).sum()),
                         "Paid POS (₹)": x.loc[p_, "pos"].sum(), "Not paid POS (₹)": x.loc[~p_, "pos"].sum(),
                         "Resolved accounts": int(c_.sum()), "Resolved POS (₹)": x.loc[c_, "pos"].sum(),
                         "Not paid EMI (₹)": x.loc[~p_, "emi"].sum(), "Not paid arrears (₹)": x.loc[~p_, "tarr"].sum()})
    T["Unpaid analysis"] = pd.DataFrame(net_rows)

    # detailed unpaid analysis across the dimensions collections teams act on
    u = a.loc[~paid_m]
    dpd = u["dpd"].to_numpy(dtype=float)
    dpd_band = pd.cut(dpd, [-1, 0, 7, 15, 30, 60, 10000], labels=["0 (due today)", "1-7", "8-15", "16-30", "31-60", "61+"])
    pay_proj = u["Projected payment"].to_numpy(dtype=object)
    proj_day = np.where(pay_proj == "Paid", "", pay_proj)
    day_m = rd.month
    overdue_day = pd.Series([bool(s) and s != "Paid" and int(s[:2]) < rd.day for s in proj_day], index=u.index)
    dims = {
        "Unpaid x product": (u["product"].to_numpy(dtype=object), "Product"),
        "Unpaid x zone": (u["zone"].to_numpy(dtype=object), "Zone"),
        "Unpaid x cluster": (u["cluster"].to_numpy(dtype=object), "Cluster"),
        "Unpaid x MOB band": (pd.cut(u["mob"], [-1, 3, 6, 12, 24, 36, 1000], labels=["1-3", "4-6", "7-12", "13-24", "25-36", "37+"]), "MOB band"),
        "Unpaid x DPD band": (dpd_band, "DPD band"),
        "Unpaid x payment state": (u["Payment state"].to_numpy(dtype=object) if "Payment state" in u else "", "Payment state"),
        "Unpaid x projected day": (proj_day, "Projected day"),
    }
    for name, (keys, label) in dims.items():
        if not np.asarray(keys, dtype=object).size:
            continue
        f = pd.DataFrame({label: np.asarray(keys, dtype=object), "pos": u["pos"].to_numpy(), "tarr": u["tarr"].to_numpy(),
                          "emi": u["emi"].to_numpy(), "par": u["POS at risk"].to_numpy(), "overdue": overdue_day.to_numpy()})
        f["cured_pos"] = np.where(cured[~paid_m], f["pos"], 0)
        g = f.groupby(label, observed=True).agg(Accounts=("pos", "size"), Overdue=("overdue", "sum"), POS=("pos", "sum"),
                                                EMI=("emi", "sum"), Arrears=("tarr", "sum"), Par=("par", "sum"), CuredPos=("cured_pos", "sum"))
        t = g.reset_index()
        t["% of unpaid"] = t["Accounts"] / max(1, len(u))
        t["Expected loss (₹)"] = t["Par"] * P["lgd"]
        t = t.rename(columns={"POS": "Not paid POS (₹)", "EMI": "Not paid EMI (₹)", "Arrears": "Not paid arrears (₹)",
                              "Par": "POS at risk (₹)", "CuredPos": "Resolved POS (₹)"})
        T[name] = t.sort_values("Accounts", ascending=False).reset_index(drop=True)
    ucols = ["acct", "state", "zone", "cluster", "branch", "fo", "product", "scheme", "bucket", "dpd", "pos", "tarr",
             "FINAL RISK SCORE", "Risk tier", "POS at risk", "Projected payment", "Collection action", "Priority index"]
    T["Unpaid top accounts"] = d.loc[u.nlargest(200, "Priority index").index, [c for c in ucols if c in d.columns]].reset_index(drop=True)

    # product-specific views (SG and GEL have different customers and products)
    for prod in ("SG", "GEL"):
        pmask = amask & (d["product"].to_numpy() == prod)
        px = d.loc[pmask]
        pp_ = paid_m[d["product"].to_numpy()[amask] == prod]
        cc_ = (d["crank"].to_numpy() < d["wrank"].to_numpy())[pmask]
        rows_ = [{"Metric": lab, "Accounts": int(m_.sum()), "% of active": m_.sum() / max(1, len(px)),
                  "POS (₹)": px.loc[m_, "pos"].sum(), "EMI (₹)": px.loc[m_, "emi"].sum(), "Arrears (₹)": px.loc[m_, "tarr"].sum()}
                 for lab, m_ in [("Paid this month", pp_), ("Unpaid this month", ~pp_), ("Resolved - rolled back", cc_)]]
        t_ = pd.DataFrame(rows_)
        g_ = px.groupby("bucket", observed=True).agg(Active=("pos", "size"), POS=("pos", "sum"), Par=("POS at risk", "sum"))
        t_b = pd.DataFrame({"Bucket": list(BUCKETS), "Active accounts": [int(g_["Active"].get(b, 0)) for b in BUCKETS],
                            "POS (₹)": [g_["POS"].get(b, 0) for b in BUCKETS], "POS at risk (₹)": [g_["Par"].get(b, 0) for b in BUCKETS]})
        t_b["Expected loss (₹)"] = t_b["POS at risk (₹)"] * P["lgd"]
        P_ = px["Avg paid day"].notna() if "Avg paid day" in px else pd.Series(False, index=px.index)
        pj_ = pd.DataFrame({"Day": px.loc[P_, "Avg paid day"].round().astype(int),
                            "Paid": (px.loc[P_, "Projected payment"] == "Paid").astype(int)})
        pj_ = pj_.groupby("Day").agg(Paid=("Paid", "sum"), Accounts=("Paid", "size")).reset_index()
        pj_["Expected"] = pj_["Accounts"] - pj_["Paid"]
        T[f"Product {prod}"] = {"summary": t_, "bucket": t_b, "projection": pj_[["Day", "Paid", "Expected"]]}

    # date-wise collections: paid dates (columns) x geography / product (rows)
    lp_a = a["lastpaid"].reset_index(drop=True)
    has_pay = paid_m & lp_a.notna()
    pdate = lp_a[has_pay].dt.strftime("%d-%b-%Y").to_numpy(dtype=object)
    dates = sorted(set(pdate))                                # paid dates inside the report month
    cash = pd.DataFrame({"pos": a["pos"].to_numpy()[has_pay], "emi": a["emi"].to_numpy()[has_pay],
                         "date": pdate, "zone": a["zone"].to_numpy(dtype=object)[has_pay],
                         "cluster": a["cluster"].to_numpy(dtype=object)[has_pay],
                         "product": a["product"].to_numpy(dtype=object)[has_pay]})
    for name, keys in [("Datewise x zone", ["zone"]), ("Datewise x cluster", ["cluster", "zone"]),
                       ("Datewise x product", ["product"]), ("Datewise x zone x product", ["zone", "product"])]:
        agg = cash.groupby(keys + ["date"]).agg(Accounts=("pos", "size"), POS=("pos", "sum"), EMI=("emi", "sum")).reset_index()
        piv = agg.pivot(index=keys, columns="date", values="Accounts").reindex(columns=dates, fill_value=0).fillna(0).astype(int)
        ppiv = agg.pivot(index=keys, columns="date", values="POS").reindex(columns=dates, fill_value=0).fillna(0)
        order = piv.sum(axis=1).sort_values(ascending=False).index
        piv, ppiv = piv.loc[order], ppiv.loc[order]
        piv["Total"], ppiv["Total"] = piv.sum(axis=1), ppiv.sum(axis=1)
        t = piv.reset_index().rename(columns={c: c.title() for c in keys})
        t.insert(0, "Datewise collected accounts", "")
        pt = ppiv.reset_index().rename(columns={c: c.title() for c in keys})
        pt.insert(0, "Datewise collected POS (₹)", "")
        T[name] = {"accounts": t, "pos": pt}

    # score validation: deciles, lift, Gini / KS
    n_a = max(1, len(a))
    srt = np.argsort(-a["FINAL RISK SCORE"].to_numpy(), kind="stable")
    dec = np.minimum((np.arange(len(a)) * 10) // n_a, 9) + 1
    val = pd.DataFrame({"Decile": dec, "Score": a["FINAL RISK SCORE"].to_numpy()[srt],
                        "Bad": a["Bad loan flag"].to_numpy()[srt], "POS": a["pos"].to_numpy()[srt],
                        "Prob": a["Roll-forward probability"].to_numpy()[srt]})
    val["BadPOS"] = val["Bad"] * val["POS"]
    gd = val.groupby("Decile").agg(**{"Min score": ("Score", "min"), "Max score": ("Score", "max"), "Accounts": ("Bad", "size"),
                                      "Bad accounts": ("Bad", "sum"), "POS (₹)": ("POS", "sum"), "Bad POS (₹)": ("BadPOS", "sum"),
                                      "Avg predicted prob": ("Prob", "mean")})
    gd["Bad rate"] = gd["Bad accounts"] / gd["Accounts"]
    gd["% accounts (cum)"] = gd["Accounts"].cumsum() / n_a
    gd["% bad POS captured"] = gd["Bad POS (₹)"].cumsum() / max(1e-9, gd["Bad POS (₹)"].sum())
    T["Score deciles"] = gd.reset_index()
    xs = np.r_[0, gd["% accounts (cum)"].to_numpy()]; ys = np.r_[0, gd["% bad POS captured"].to_numpy()]
    k["Gini"] = float(np.sum((xs[1:] - xs[:-1]) * (ys[1:] + ys[:-1])) - 1)   # 2 x area under the lift curve - 1
    k["KS"] = float(np.max(ys - xs))

    # calibration: predicted next-month probability vs this month's observed roll
    cal = []
    for i, b in enumerate(BUCKETS[:2]):
        m = a["wrank"].to_numpy() == i
        if m.any():
            cal.append({"Was bucket": f"Was {b}", "Accounts": int(m.sum()),
                        "Avg predicted prob": float(a.loc[m, "Roll-forward probability"].mean()),
                        "Observed roll rate": float((a["crank"].to_numpy()[m] > i).mean())})
    T["Calibration"] = pd.DataFrame(cal)

    # expected loss at an editable LGD, and this month's collection efficiency
    el = a.groupby("bucket", observed=True).agg(Accounts=("pos", "size"), **{"POS at risk (₹)": ("POS at risk", "sum")})
    el["LGD"] = P["lgd"]; el["Expected loss (₹)"] = el["POS at risk (₹)"] * P["lgd"]
    T["Expected loss"] = el.reindex(BUCKETS).reset_index().rename(columns={"bucket": "Bucket"})
    k["Expected loss next month (₹)"] = float(a["POS at risk"].sum() * P["lgd"])
    k["Collection efficiency"] = float(a.loc[paid_m, "emi"].sum() / a["emi"].sum()) if a["emi"].sum() else 0.0

    # field-officer scorecard
    fo_ok = a["fo"].astype(str).to_numpy() != ""
    if fo_ok.any():
        f = pd.DataFrame({"key": a["fo"].to_numpy(dtype=object), "pos": a["pos"].to_numpy(), "emi": a["emi"].to_numpy(),
                          "paid_emi": np.where(paid_m, a["emi"].to_numpy(), 0), "paid": paid_m, "cured": cured,
                          "bad": a["Bad loan flag"].to_numpy(), "par": a["POS at risk"].to_numpy()})
        for at in ("branch", "zone", "state"):
            f[at] = a[at].to_numpy()
        f = f[fo_ok]
        g = f.groupby("key").agg(Active=("pos", "size"), POS=("pos", "sum"), Paid=("paid", "sum"), PaidEMI=("paid_emi", "sum"),
                                 EMI=("emi", "sum"), Cured=("cured", "sum"), Bad=("bad", "sum"), Par=("par", "sum"))
        loc = f.groupby(["key", "branch", "zone", "state"]).size().rename("n").reset_index()
        loc = loc.sort_values("n", ascending=False, kind="stable").drop_duplicates("key").set_index("key")[["branch", "zone", "state"]]
        t = loc.join(pd.DataFrame({"Active accounts": g["Active"], "POS (₹)": g["POS"], "Paid this month": g["Paid"],
                                   "Paid %": g["Paid"] / g["Active"].replace(0, np.nan), "Resolved this month": g["Cured"],
                                   "Resolved %": g["Cured"] / g["Active"].replace(0, np.nan),
                                   "Collection eff %": g["PaidEMI"] / g["EMI"].replace(0, np.nan),
                                   "Bad rate": g["Bad"] / g["Active"].replace(0, np.nan), "POS at risk (₹)": g["Par"]}), how="right")
        t.insert(0, "Field Officer", t.index.astype(str))
        T["Field officer scorecard"] = t.rename(columns={"branch": "Branch", "zone": "Zone", "state": "State"}).sort_values("POS (₹)", ascending=False).reset_index(drop=True)

    # POS concentration
    conc = []
    for lvl, col in [("State", "state"), ("Zone", "zone"), ("Cluster", "cluster"), ("Branch", "branch"), ("Field officer", "fo")]:
        g = a.groupby(col, observed=True)["pos"].sum().sort_values(ascending=False)
        sh = g / g.sum() if g.sum() else g
        conc.append({"Level": lvl, "Units": int(len(g)), "Top-10 POS share": float(sh.head(10).sum()), "HHI": float((sh ** 2).sum() * 10000)})
    T["Concentration"] = pd.DataFrame(conc)

    # vintage: bad rate by disbursal cohort and MOB band (each account at its current MOB - a point-in-time vintage)
    vo = d["disb_date"].notna().to_numpy() & amask
    if vo.any():
        vf = pd.DataFrame({"Cohort": d.loc[vo, "disb_date"].dt.to_period("M").astype(str).to_numpy(dtype=object),
                           "MOB band": pd.cut(d.loc[vo, "mob"], [-1, 3, 6, 12, 24, 36, 1000], labels=["1-3", "4-6", "7-12", "13-24", "25-36", "37+"]).to_numpy(dtype=object),
                           "bad": d.loc[vo, "Bad loan flag"].to_numpy(), "pos": d.loc[vo, "pos"].to_numpy()})
        g = vf.groupby(["Cohort", "MOB band"], observed=True).agg(**{"Accounts": ("bad", "size"), "Bad accounts": ("bad", "sum"), "POS (₹)": ("pos", "sum")}).reset_index()
        g["Bad rate"] = g["Bad accounts"] / g["Accounts"]
        last = sorted(g["Cohort"].unique())[-40:]
        T["Vintage"] = g[g["Cohort"].isin(last)].sort_values(["Cohort", "MOB band"], ascending=[False, True]).reset_index(drop=True)

    # risk-driver attribution: POS-weighted share of the base score per component
    w_ = np.array([P["weights"][c] for c, _ in COMPONENTS], float); w_ = w_ / w_.sum()
    pos_a = d["pos"].to_numpy()[amask]
    tot = float((d["Base risk score"].to_numpy()[amask] * pos_a).sum()) or 1.0
    drv = []
    for (c_, n_), wi in zip(COMPONENTS, w_):
        pts = d[c_].to_numpy(dtype=float)[amask] * wi
        drv.append({"Component": n_, "Weight": wi, "Avg points": pts.mean() if len(pts) else 0.0,
                    "POS-weighted points": float((pts * pos_a).sum()), "Share of score": float((pts * pos_a).sum() / tot)})
    T["Risk drivers"] = pd.DataFrame(drv).sort_values("Share of score", ascending=False).reset_index(drop=True)

    # full priority list per segment (ranked row labels only - the Excel queue sheets list every account)
    Q = {}
    seg_vals = a["Segment"].to_numpy(dtype=object); pri = a["Priority index"].to_numpy(); aidx = a.index.to_numpy()
    for seg in SEGMENT_ORDER:
        m = seg_vals == seg
        Q[seg] = aidx[m][np.argsort(-pri[m], kind="stable")]

    # data-quality
    dq = []
    def add(name, n, note=""): dq.append({"Check": name, "Count": int(n), "Status": "OK" if n == 0 else "REVIEW", "Note": note})
    inact = d.loc[amask, ["bucket", "dpd", "tarr", "parr", "iarr", "lastpaid", "cur_due", "mob", "tenure", "pos", "wnpa", "scheme"]]
    rr = d["roll"].isin(["Flow", "Stable", "Roll back"])
    add("Roll Rate column differs from bucket-movement logic", (rr & (d["roll"].astype(object) != d["roll_derived"].astype(object)) & amask).sum(), "Given ROLL_Rates vs Was/Current bucket")
    add("Roll Rate column blank / unrecognised (derived instead)", (~rr & amask).sum())
    bad_dpd = ((inact["bucket"] == "Current") & (inact["dpd"] != 0)) | ((inact["bucket"] == "1-30") & ~inact["dpd"].between(1, 30)) | ((inact["bucket"] == "31-60") & ~inact["dpd"].between(31, 60))
    add("Current DPD inconsistent with Current bucket", bad_dpd.sum())
    add("Total arrears <> principal + interest arrears", ((inact["tarr"] - (inact["parr"].fillna(0) + inact["iarr"].fillna(0))).abs() > 0.5).sum())
    add("Closed loans still showing POS > 0", ((d["Scope"] == "Closed") & (d["pos"] > 0)).sum())
    add("Out of scope: Current bucket not Current/1-30/31-60 (active loans)", (d["Scope"] == "Out of scope - Current bucket").sum(), "Excluded from scoring - listed in the Not_Scored sheet")
    add("Out of scope: Was bucket not Current/1-30 (active loans)", (d["Scope"] == "Out of scope - Was bucket").sum(), "Excluded from scoring")
    add("Active loans with no Last Paid Date", (inact["lastpaid"].isna()).sum(), "Recency treated as maximum risk")
    add("Active loans with no Current Month Due Date", (inact["cur_due"].isna()).sum(), "Due day estimated from first EMI date")
    add("MOB >= Tenure with POS outstanding (past maturity)", ((inact["mob"] >= inact["tenure"]) & (inact["pos"] > 0)).sum(), "Raised as early-warning flag EW2")
    add("Was-bucket row with no accounts (fallback flow rate used)", sum(roll["fallback_used"]))
    seen = set(P["npa_sev"].keys())
    add("Was NPA stage values not in severity table", (~inact["wnpa"].isin(seen)).sum(), "Treated as severity 0 - set them in Settings")
    add("Schemes not in scheme-points table", (~inact["scheme"].isin(P["scheme_pts"].keys())).sum(), f"Default {P['scheme_default']} points used")
    return {"df": d, "kpis": k, "tables": T, "queues": Q, "roll": roll, "dq": pd.DataFrame(dq), "params": P, "report_date": rd, "region": None}


# ----------------------------------------------------------------------------- streaming pipeline (big files)
def profile_of(d):
    """The small pre-run profile (settings screen / data check) from an already-loaded frame."""
    return {"rows": len(d), "rows_in": len(d), "mask": None, "cats": {},
            "report_date": detect_report_date(d),
            "status_mix": d["status"].astype(object).value_counts(),
            "bucket_mix": d["bucket"].astype(object).fillna("(blank)").value_counts(),
            "npa_stages": sorted(d["wnpa"].unique()),
            "schemes": d[["scheme", "product"]].drop_duplicates("scheme").sort_values("scheme").reset_index(drop=True)}


def profile_source(source, filename, chunk_rows=CHUNK_ROWS, progress=None):
    """Stream a CSV / Parquet file once and return (profile, info) without keeping the accounts.
    The profile carries what the settings screen and data check need, plus the duplicate-row mask
    and the global category labels that run_source() compiles into. Returns (None, None) for Excel."""
    cols = peek_columns(source, filename)
    if cols is None:
        return None, None
    mapping = map_columns(cols)
    info = _new_info(mapping)
    if info["missing_required"]:
        return None, info
    cats, status_c, bucket_c, stages, schemes = {}, {}, {}, {}, {}
    hashes, nonblank = [], []
    max_date = pd.NaT
    for raw in iter_raw(source, filename, list(mapping.values()), chunk_rows):
        d, iss = _standardize(raw, mapping)
        info["rows_in"] += len(raw)
        for k, v in iss.items():
            info["date_issues"][k] = info["date_issues"].get(k, 0) + v
        for c in LOWCARD:
            if c in d and isinstance(d[c].dtype, pd.CategoricalDtype):
                reg = cats.setdefault(c, {})
                for lab in d[c].cat.categories:
                    reg.setdefault(lab, None)
        for v, n in d["status"].value_counts().items():
            status_c[v] = status_c.get(v, 0) + n
        for v, n in d["bucket"].astype(object).fillna("(blank)").value_counts().items():
            bucket_c[v] = bucket_c.get(v, 0) + n
        for v in d["wnpa"].unique():
            stages[v] = None
        for s_, p_ in d[["scheme", "product"]].drop_duplicates().itertuples(index=False):
            schemes.setdefault(str(s_), str(p_))
        md = max(d["lastpaid"].max(), d["closed_date"].max())
        if pd.notna(md) and (pd.isna(max_date) or md > max_date):
            max_date = md
        hashes.append(pd.util.hash_array(d["acct"].to_numpy(dtype=object)))
        nonblank.append(d["acct"].to_numpy(dtype=object) != "")
        if progress:
            progress(info["rows_in"])
    h = np.concatenate(hashes) if hashes else np.zeros(0, dtype=np.uint64)
    nb = np.concatenate(nonblank) if nonblank else np.zeros(0, dtype=bool)
    first = ~pd.Series(h).duplicated().to_numpy()     # shortcut: 64-bit hash, a collision would drop a unique account (~1 in 2^64)
    mask = first & nb
    info["dups_dropped"] = int((~first).sum())
    prof = {"rows": int(mask.sum()), "rows_in": info["rows_in"], "mask": mask,
            "cats": {c: list(reg) for c, reg in cats.items()},
            "report_date": (max_date.date() if pd.notna(max_date) else dt.date.today()),
            "status_mix": pd.Series(status_c).sort_values(ascending=False),
            "bucket_mix": pd.Series(bucket_c).sort_values(ascending=False),
            "npa_stages": sorted(stages),
            "schemes": pd.DataFrame({"scheme": list(schemes), "product": list(schemes.values())}).sort_values("scheme").reset_index(drop=True)}
    return prof, info


def _codes_dtype(n_cats):
    """The code dtype pandas itself would use for a categorical with n_cats labels."""
    return np.int8 if n_cats < 2 ** 7 else (np.int16 if n_cats < 2 ** 15 else np.int32)


def _allocate(d, cap, cats):
    """One preallocated buffer per column, sized for the whole run (the compiled result)."""
    out = {}
    for c in d.columns:
        s = d[c]
        if isinstance(s.dtype, pd.CategoricalDtype):
            labels = cats.get(c) or list(s.cat.categories)
            out[c] = (pd.Index(labels), np.empty(cap, dtype=_codes_dtype(len(labels))))
        elif isinstance(s.dtype, pd.StringDtype):     # Arrow-backed strings: keep the compact chunk arrays
            out[c] = []
        else:
            out[c] = np.empty(cap, dtype=s.dtype)
    return out


def _fill(out, d, k0):
    """Copy one scored chunk into the preallocated buffers at offset k0; returns the new offset."""
    k1 = k0 + len(d)
    for c in d.columns:
        s = d[c]
        ent = out[c]
        if isinstance(ent, tuple):
            gidx, arr = ent
            codes = s.cat.codes.to_numpy()
            pos = gidx.get_indexer(s.cat.categories).astype(arr.dtype)
            m = codes >= 0
            arr[k0:k1] = -1
            if m.any():
                arr[k0:k1][m] = pos[codes[m]]
        elif isinstance(ent, list):
            ent.append(s.array)
        else:
            ent[k0:k1] = s.to_numpy()
    return k1


def _assemble(out, used):
    """Turn the filled buffers into the final frame (slices are views - no full copy)."""
    data = {}
    for c, ent in out.items():
        if isinstance(ent, tuple):
            gidx, arr = ent
            data[c] = pd.Categorical.from_codes(arr[:used], gidx.tolist())
        elif isinstance(ent, list):                 # one compact Arrow concat per string column
            data[c] = pd.concat(map(pd.Series, ent), ignore_index=True)[:used]
            ent.clear()
        else:
            data[c] = ent[:used]
    return pd.DataFrame(data, copy=False)


def run_source(source, filename, P, profile, chunk_rows=CHUNK_ROWS, progress=None, history=None):
    """Streaming equivalent of load_and_standardize + run_model for CSV / Parquet files.
    Reads the file once in chunks, scores each chunk and compiles the result into a
    preallocated buffer, so only one chunk is held in memory on top of the result."""
    mapping = map_columns(peek_columns(source, filename))
    if profile["rows"] > LEAN_ROWS:
        mapping = {k: v for k, v in mapping.items() if k not in ("client", "center_name")}
    if P.get("report_date") is None:
        P = {**P, "report_date": profile["report_date"]}
    rd = pd.Timestamp(P["report_date"])
    mask, cap = profile["mask"], int(profile["rows"])
    out, used, off = None, 0, 0
    for raw in iter_raw(source, filename, list(mapping.values()), chunk_rows):
        d, _ = _standardize(raw, mapping)
        m = mask[off:off + len(d)]; off += len(d)
        d = d[m]
        if not len(d):
            continue
        _score(d, P, rd)
        if out is None:
            out = _allocate(d, cap, profile["cats"])
        used = _fill(out, d, used)
        if progress:
            progress(used)
    if out is None:
        raise ValueError("No accounts left after de-duplication - check the AccountID column.")
    d = _assemble(out, used)
    acc = [np.zeros((2, 3)), np.zeros(3), np.zeros(3)]
    _roll_add(acc, d, P)
    R = _roll_stats(acc, P)
    _prob_fields(d, P, R["flow_used"], R["avgF"])
    pm = add_payment_projection(d, history, rd)
    roll = _roll_dict(d, P, R)
    trim_memory()
    out = finalize(d, P, rd, roll)
    out["pay_match"], out["pay_chain"] = pm["match"], pm["chain"]
    return out


# ----------------------------------------------------------------------------- scenario analysis
SENS_FACTORS = [0.5, 0.75, 1.0, 1.25, 1.5, 1.75, 2.0, 2.5]


def scenario_analysis(res, sens=SENS_FACTORS):
    """Compare every scenario (and a sensitivity grid of stress factors) side by side.
    Probability multiplier per account does not depend on the scenario, so each scenario only changes the flow rates."""
    d, P, R = res["df"], res["params"], res["roll"]
    amask = d["Active flag"].to_numpy() == 1
    crank = d["crank"].to_numpy().astype(int); pos = d["pos"].to_numpy(); mult = d["Prob multiplier"].to_numpy()
    pct = R["pct"].to_numpy()
    tot_pos = pos[amask].sum()

    def run(s):
        _, fu = _stress(pct, s, P)
        prob = np.where(amask, np.minimum(P["pcap"], fu[crank] * mult), 0.0)
        return fu, prob, np.round(pos * prob, 0)

    names = list(P["scenarios"]); base_name = "Base" if "Base" in P["scenarios"] else names[0]
    base_par = run(P["scenarios"][base_name])[2].sum()
    rows, par_by = [], {}
    for nm in names:
        s = P["scenarios"][nm]; fu, prob, par = run(s); par_by[nm] = par
        rows.append({"Scenario": nm, "Stress factor": s, "Flow Current → worse": fu[0], "Flow 1-30 → 31-60": fu[1], "Flow 31-60 → 61+": fu[2],
                     "POS at risk (₹)": par.sum(), "…of which Current (₹)": par[crank == 0].sum(), "…of which 1-30 (₹)": par[crank == 1].sum(),
                     "…of which 31-60 (₹)": par[crank == 2].sum(), "% of total POS": par.sum() / tot_pos if tot_pos else 0,
                     f"Change vs {base_name} (₹)": par.sum() - base_par, f"Change vs {base_name} %": (par.sum() / base_par - 1) if base_par else 0,
                     "Expected accounts rolling (#)": prob.sum()})
    out = {"scenarios": pd.DataFrame(rows), "base": base_name, "selected": P["scenario"]}
    srows = []
    for f in sens:
        fu, prob, par = run(f)
        srows.append({"Stress factor": f, "POS at risk (₹)": par.sum(), "% of total POS": par.sum() / tot_pos if tot_pos else 0,
                      f"Change vs {base_name} %": (par.sum() / base_par - 1) if base_par else 0, "Expected accounts rolling (#)": prob.sum()})
    out["sensitivity"] = pd.DataFrame(srows)
    for key, nm in [("zone", "Zone"), ("state", "State")]:
        codes, uniq = pd.factorize(d[key][amask])
        uniq = np.asarray(uniq, dtype=object)
        tbl = pd.DataFrame({nm: uniq, "Active POS (₹)": np.bincount(codes, weights=pos[amask])})
        if key == "state":
            tbl.insert(1, "Zone", d.loc[amask, ["state", "zone"]].drop_duplicates("state").set_index("state")["zone"].reindex(uniq).to_numpy())
        for sc in names:
            tbl[sc] = np.bincount(codes, weights=par_by[sc][amask], minlength=len(uniq))
        tbl[f"{P['scenario']} as % of POS"] = tbl[P["scenario"]] / tbl["Active POS (₹)"].replace(0, np.nan)
        out["by_" + key] = tbl.sort_values(P["scenario"], ascending=False).reset_index(drop=True)
    return out


def markov_roll(res, horizon=12):
    """Multi-month bucket projection (Markov chain) from the stressed roll matrix.
    States: Current / 1-30 / 31-60 / 61+; 61+ is absorbing (no exits or cures are modelled)."""
    d, P, R = res["df"], res["params"], res["roll"]
    act = d["Active flag"].to_numpy() == 1
    crank = d["crank"].to_numpy().astype(int)
    pos = d["pos"].to_numpy(dtype=float)
    st = R["stressed"].to_numpy()
    flow61 = float(R["flow"]["Scenario flow rate (USED)"].iloc[2])
    M = np.zeros((4, 4))
    M[0, :3], M[1, :3] = st[0], st[1]
    M[2, 2], M[2, 3] = 1 - flow61, flow61
    M[3, 3] = 1.0
    n0 = np.bincount(crank[act], minlength=4).astype(float)
    p = np.bincount(crank[act], weights=pos[act], minlength=4)
    n = n0.copy()
    total = n0.sum() or 1.0
    rows = []
    for k in range(horizon + 1):
        rows.append({"Month": k, "Current": n[0], "1-30": n[1], "31-60": n[2], "61+": n[3],
                     "Bad (31+) accounts": n[2] + n[3], "Surviving %": 1 - n[3] / total,
                     "POS (₹)": p.sum(), "Bad POS (₹)": p[2] + p[3],
                     "Bad % of POS": (p[2] + p[3]) / p.sum() if p.sum() else 0.0})
        n, p = n @ M, p @ M
    try:                                                   # expected months to reach 61+ (fundamental matrix)
        t = np.linalg.inv(np.eye(3) - M[:3, :3]) @ np.ones(3)
    except np.linalg.LinAlgError:                           # a zero flow makes 31-60 absorbing
        t = np.full(3, np.inf)
    start = n0[:3] / n0[:3].sum() if n0[:3].sum() else np.array([1.0, 0.0, 0.0])
    x, median = start.copy(), None                          # median months to 61+ (survival crosses 50%)
    for k in range(1, 241):
        x = x @ M[:3, :3]
        if 1 - x.sum() >= 0.5:
            median = k; break
    names = ["Current", "1-30", "31-60", "61+"]
    return {"matrix": pd.DataFrame(M, index=[f"From {x}" for x in names], columns=[f"To {x}" for x in names]),
            "projection": pd.DataFrame(rows),
            "time_by_state": pd.DataFrame({"Bucket": names[:3], "Expected months to 61+": t}),
            "expected_months": float(start @ t), "median_months": median}


# ----------------------------------------------------------------------------- regions (for live Excel workbooks)
def region_counts(d):
    """Accounts per state with its zone - used to pick regional live workbooks."""
    g = d.groupby("state", observed=True).agg(accounts=("acct", "size"), zone=("zone", lambda x: x.value_counts().index[0]))
    return g.sort_values("accounts", ascending=False)


def plan_chunks(d, max_rows, level="state"):
    """Split the portfolio into workbook-sized chunks: whole States (or Zones) where they fit, otherwise
    split by cluster/branch. Returns (chunk_id array aligned to d, labels list)."""
    keys = [level, "cluster", "branch"]
    gid = d.groupby(keys, sort=True, observed=True).ngroup().to_numpy()
    sizes = np.bincount(gid)
    first = d.groupby(keys, sort=True, observed=True).head(1).drop_duplicates(keys).sort_values(keys)
    tops = first[level].to_numpy()
    chunk_of = np.zeros(len(sizes), dtype=int); labels, cur, cur_rows, cur_top = [], -1, 0, None
    parts = {}
    for g_, top in enumerate(tops):
        if top != cur_top or cur_rows + sizes[g_] > max_rows:
            cur += 1; cur_rows = 0; cur_top = top; parts.setdefault(top, []).append(cur)
        chunk_of[g_] = cur; cur_rows += sizes[g_]
    labels = [None] * (cur + 1)
    for top, ids in parts.items():
        for n, c in enumerate(ids, 1):
            labels[c] = str(top) if len(ids) == 1 else f"{top} (part {n} of {len(ids)})"
    return chunk_of[gid], labels


def subset_result(res, mask, label=None):
    """Result object for a region: its own tables/KPIs/queues, but the portfolio-wide roll rates and probabilities."""
    d_sub = res["df"].loc[mask].reset_index(drop=True)
    r = finalize(d_sub, res["params"], res["report_date"], res["roll"])
    r["region"] = label
    return r


# ----------------------------------------------------------------------------- Excel report
MODEL_COLS = [  # (column, header, group, width, fmt)
    ("acct", "AccountID", "id", 17, None), ("client", "CLIENTID", "id", 14, None), ("zone", "Zone", "id", 11, None), ("state", "State", "id", 11, None),
    ("cluster", "Cluster", "id", 14, None), ("branch", "Branch", "id", 16, None), ("center_name", "Center Name", "id", 18, None),
    ("fo", "Field Officer ID", "id", 12, None), ("cust_name", "Customer Name", "id", 20, None), ("mobile", "Mobile", "id", 13, None),
    ("product", "Product", "loan", 9, None), ("scheme", "Scheme", "loan", 9, None), ("disb_date", "Disbursal Date", "loan", 12, "date"),
    ("loan", "Loan Amount", "loan", 11, "inr"), ("tenure", "Tenure", "loan", 8, "int"), ("mob", "MOB", "loan", 6, "int"),
    ("emi", "EMI", "loan", 9, "inr"), ("pos", "Current POS", "loan", 12, "inr"), ("wpos", "Was POS", "loan", 12, "inr"),
    ("bucket", "Current Bucket", "dq", 10, None), ("dpd", "Current DPD", "dq", 8, "int"), ("wbucket", "Was Bucket", "dq", 10, None),
    ("wnpa", "Was NPA Stage", "dq", 9, None), ("roll_final", "Roll Rate", "dq", 10, None), ("proj_bucket", "Projected Bucket", "dq", 11, None),
    ("tarr", "Total Arrears", "dq", 11, "inr"), ("EMIs in arrears", "EMIs In Arrears", "dq", 9, "int"), ("Arrears % POS", "Arrears % POS", "dq", 9, "pct"),
    ("lastpaid", "Last Paid Date", "pay", 12, "date"), ("Days since last paid", "Days Since Paid", "pay", 9, "int"),
    ("Last payment lateness (days)", "Last Pmt Lateness (days)", "pay", 10, "int"), ("cur_due", "Current Month Due Date", "pay", 12, "date"),
    ("Next EMI due date", "Next EMI Due", "pay", 12, "date"), ("Days to next due", "Days To Next Due", "pay", 9, "int"),
    ("Early-warning flags", "Early-Warning Flags", "ew", 24, None), ("EW flag count", "EW Count", "ew", 7, "int"),
] + [(k, n, "score", 10, "dec") for k, n in COMPONENTS] + [
    ("Base risk score", "Base Risk Score", "res", 9, "dec"), ("Score floor", "Score Floor", "res", 8, "int"),
    ("FINAL RISK SCORE", "FINAL RISK SCORE", "res", 11, "dec"), ("Risk tier", "Risk Tier", "res", 10, None), ("Segment", "Segment", "res", 14, None),
    ("Roll-forward probability", "Roll-Fwd Probability", "res", 11, "pct"), ("POS at risk", "POS At Risk (₹)", "res", 12, "inr"),
    ("Priority index", "Priority Index", "res", 12, "inr"), ("Pre-due alert", "Pre-Due Alert", "res", 10, None),
    ("Collection action", "Collection Action", "res", 52, None), ("Scope", "Scope", "res", 24, None)]
