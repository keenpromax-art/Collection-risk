"""
sample_data.py - synthetic base-data generator (demo mode and scale tests).

Produces a DataFrame that looks like the raw extract the model expects (one row per account, same headers),
with an India-wide hierarchy:  Zone > State > Cluster > Branch > Field officer.
Fully vectorised, so a million rows takes well under a minute.  Use `start`/`n_total` to generate big files in chunks.
"""
import datetime as dt

import numpy as np
import pandas as pd

ZONES = {
    "North": ["Punjab", "Haryana", "Uttar Pradesh", "Delhi", "Rajasthan", "Uttarakhand"],
    "South": ["Karnataka", "Tamil Nadu", "Telangana", "Andhra Pradesh", "Kerala"],
    "East": ["Bihar", "West Bengal", "Odisha", "Jharkhand", "Assam"],
    "West": ["Gujarat", "Maharashtra", "Goa"],
    "Central": ["Madhya Pradesh", "Chhattisgarh"],
}
STATE_W = {"Uttar Pradesh": 9, "Maharashtra": 8, "Bihar": 7, "Karnataka": 6, "Tamil Nadu": 6, "West Bengal": 6, "Madhya Pradesh": 5, "Gujarat": 5,
           "Rajasthan": 4, "Odisha": 4, "Telangana": 3, "Andhra Pradesh": 3, "Punjab": 3, "Haryana": 3, "Jharkhand": 2, "Assam": 2,
           "Chhattisgarh": 2, "Kerala": 2, "Uttarakhand": 1, "Delhi": 1, "Goa": 1}
# (product, scheme, secured, loan range, tenure choices, weight)
SCHEMES = [
    ("GEL", "302", "Unsecured", (50_000, 150_000), [12, 18, 24], 0.22),
    ("GEL", "303", "Unsecured", (60_000, 200_000), [18, 24, 36], 0.18),
    ("GEL", "305", "Unsecured", (100_000, 300_000), [24, 36, 36], 0.12),
    ("GEL", "570", "Unsecured", (150_000, 400_000), [24, 36, 36], 0.08),
    ("SG", "538", "Secured", (30_000, 90_000), [12, 18, 24], 0.14),
    ("SG", "581", "Secured", (40_000, 100_000), [18, 24, 24], 0.10),
    ("SG", "G221", "Secured", (30_000, 80_000), [12, 18, 18], 0.09),
    ("SG", "G223", "Secured", (30_000, 80_000), [12, 18, 18], 0.07),
]
FIRST = np.array(["Asha", "Ravi", "Sunita", "Mohan", "Lakshmi", "Imran", "Priya", "Kiran", "Geeta", "Anil", "Farida", "Suresh", "Meena", "Ramesh", "Kavita"], dtype=object)
LAST = np.array(["Sharma", "Reddy", "Patel", "Singh", "Khan", "Das", "Nair", "Yadav", "Gupta", "Mishra", "Verma", "Joshi", "Rao", "Kumar", "Devi"], dtype=object)
FO_PER_BRANCH = 4


def _structure(n_total):
    """Branch master: one row per branch with zone/state/cluster/branch/ids and a sampling weight."""
    nb_total = int(np.clip(n_total // 200, 40, 6000))
    states = [(z, s) for z, ss in ZONES.items() for s in ss]
    w = np.array([STATE_W[s] for _, s in states], float); w /= w.sum()
    per_state = np.maximum(2, np.round(w * nb_total).astype(int))
    rows = []
    for (z, s), nb in zip(states, per_state):
        for b in range(nb):
            rows.append((z, s, f"{s} Cluster {b // 5 + 1}", f"{s.split()[0][:4]} Branch {b + 1:03d}"))
    m = pd.DataFrame(rows, columns=["zone", "state", "cluster", "branch"])
    m["branch_id"] = [f"BR{i + 1000}" for i in range(len(m))]
    sw = np.repeat(w, per_state) / np.repeat(per_state, per_state)      # a state's weight split across its branches
    m["w"] = sw / sw.sum()
    return m


def make_sample(n: int = 3000, seed: int = 42, start: int = 0, n_total: int = None) -> pd.DataFrame:
    rng = np.random.default_rng(seed)
    rd = pd.Timestamp(dt.date.today())
    geo = _structure(n_total or n)
    bi = rng.choice(len(geo), n, p=geo["w"].to_numpy())
    g = geo.iloc[bi].reset_index(drop=True)
    fo = np.char.add("FO", (bi * FO_PER_BRANCH + rng.integers(0, FO_PER_BRANCH, n) + 10000).astype(str))

    # ---- scheme / loan
    w = np.array([s[5] for s in SCHEMES]); sch = rng.choice(len(SCHEMES), n, p=w / w.sum())
    product = np.array([s[0] for s in SCHEMES], dtype=object)[sch]; scheme = np.array([s[1] for s in SCHEMES], dtype=object)[sch]
    secured = np.array([s[2] for s in SCHEMES], dtype=object)[sch]
    lo = np.array([s[3][0] // 5_000 for s in SCHEMES])[sch]; hi = np.array([s[3][1] // 5_000 for s in SCHEMES])[sch]
    loan = rng.integers(lo, hi + 1) * 5_000.0
    ten_opts = np.array([s[4] for s in SCHEMES], float); tenure = ten_opts[sch, rng.integers(0, 3, n)]
    mob = np.minimum(rng.integers(1, 40, n), tenure + 2).astype(float)
    rate = 0.22 / 12
    emi = np.round(loan * rate / (1 - (1 + rate) ** (-tenure)), 0)
    paid_frac = np.clip(mob / tenure, 0, 1)
    pos = np.round(loan * (1 - paid_frac * 0.85) * rng.uniform(0.9, 1.0, n), 0)
    pos = np.where(mob >= tenure, np.round(loan * rng.uniform(0.0, 0.15, n)), pos)
    disb = rd - pd.to_timedelta((mob * 30.4).astype(int) + rng.integers(0, 25, n), unit="D")

    # ---- buckets: Was in {Current, 1-30}; Current in {Current, 1-30, 31-60}   (delinquency a little higher in East/Central)
    bump = np.where(np.isin(g["zone"].to_numpy(), ["East", "Central"]), 0.05, 0.0)
    wb = np.where(rng.random(n) < 0.78 - bump, "Current", "1-30")
    u = rng.random(n)
    cb = np.where(wb == "Current", np.where(u < 0.90 - bump / 2, "Current", "1-30"),
                  np.where(u < 0.38, "Current", np.where(u < 0.78, "1-30", "31-60")))
    dpd = np.select([cb == "Current", cb == "1-30"], [0, rng.integers(1, 31, n)], rng.integers(31, 61, n)).astype(float)
    wdpd = np.where(wb == "Current", 0, rng.integers(1, 31, n)).astype(float)
    cr = np.select([cb == "Current", cb == "1-30"], [0, 1], 2); wr = np.where(wb == "Current", 0, 1)
    roll = np.where(cr > wr, "Flow", np.where(cr < wr, "Roll back", "Stable"))

    # ---- arrears
    emis_due = cr + (rng.random(n) < 0.12) * (cr > 0)
    tarr = np.round(emi * emis_due * rng.uniform(0.95, 1.05, n), 0)
    parr = np.round(tarr * 0.7, 0); iarr = tarr - parr
    wpos = np.round(pos + emi * 0.7 * rng.uniform(0.8, 1.2, n), 0)
    wnpa = np.where(wb == "Current", "REGULAR", rng.choice(["REGULAR", "A", "N"], n, p=[0.5, 0.35, 0.15]))
    pu = rng.random(n)
    proj = np.select([cb == "Current", cb == "1-30"], [np.where(pu < 0.85, "Current", "1-30"), np.where(pu < 0.45, "1-30", "31-60")],
                     np.where(pu < 0.5, "31-60", "61-90"))

    # ---- dates
    due_day = rng.integers(1, 29, n)
    cur_due = pd.to_datetime(pd.DataFrame({"year": rd.year, "month": rd.month, "day": due_day}))
    next_due = cur_due + pd.DateOffset(months=1)
    days_ago = np.select([cb == "Current", cb == "1-30", cb == "31-60"], [rng.integers(1, 40, n), rng.integers(8, 70, n), rng.integers(25, 110, n)])
    lastpaid = pd.Series(rd - pd.to_timedelta(days_ago, unit="D"))
    lastpaid[rng.random(n) < 0.01] = pd.NaT
    first_emi = pd.Series(disb + pd.DateOffset(months=1))

    # ---- status mix
    s = rng.random(n)
    status = np.where(s < 0.93, "A", np.where(s < 0.985, "C", "W"))
    closed_date = pd.Series(pd.NaT, index=range(n), dtype="datetime64[ns]")
    ci = np.where(status == "C")[0]
    closed_date.iloc[ci] = rd - pd.to_timedelta(rng.integers(0, 25, len(ci)), unit="D")
    pos = np.where(status == "C", 0, pos)
    wo_pos = np.where(status == "W", pos, 0)

    def fmt(x):
        x = pd.Series(x)
        return x.dt.strftime("%d-%m-%Y").where(x.notna(), "")

    ids = np.arange(start, start + n)
    return pd.DataFrame({
        "AccountID": np.char.add("LN", (100000 + ids).astype(str)), "CLIENTID": np.char.add("CL", (500000 + ids).astype(str)),
        "OurBranchID": g["branch_id"].to_numpy(), "Branch Name": g["branch"].to_numpy(), "STATE": g["state"].to_numpy(),
        "Cluster": g["cluster"].to_numpy(), "ZONE": g["zone"].to_numpy(),
        "Center_ID": np.char.add("C", rng.integers(1000, 9999, n).astype(str)), "Center_Name": np.char.add("Centre ", rng.integers(1, 80, n).astype(str)),
        "Customer_Name": FIRST[rng.integers(0, len(FIRST), n)] + " " + LAST[rng.integers(0, len(LAST), n)],
        "Mobile": rng.integers(6_000_000_000, 9_999_999_999, n).astype(str),
        "DisbursalDate": fmt(disb), "ProductID": scheme, "Product-1": product, "Secured_Unsecured": secured,
        "Current_Installment": emi, "MOB": mob, "TENURE": tenure, "CURRENT_POS": pos, "CURRENT DPD": dpd, "CURRENT_BUCKET": cb,
        "WAS_IS_POS": wpos, "WAS_IS_DPD": wdpd, "WAS_IS_BUCKET": wb, "WAS_IS_NPA_STAGE": wnpa,
        "PRINCIPAL_ARREARS": parr, "INTEREST_ARREARS": iarr, "TOTAL_ARREARS": tarr, "FIELD_OFFICER_ID": fo,
        "FirstEMIDate": fmt(first_emi), "STATUS": status, "LAST_PAID_DATE": fmt(lastpaid), "ClosedDate": fmt(closed_date),
        "WRITTENOFF_POS": wo_pos, "LoanAmount": loan, "ROLL_Rates": roll, "PROJECTED_BUCKET": proj,
        "CURRENT_MONTH_DUE_DATE": fmt(cur_due), "NEXT_MONTH_DUE_DATE": fmt(next_due),
    })
