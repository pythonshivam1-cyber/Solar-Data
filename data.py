"""
data.py - Plant-wise 15-minute analysis for one month.

INPUT  Data_File.xlsx - three fixed sheets (same folder as this script)
    Plant_Master        Co_Plant, Plant Name, Region, Plant Capacity (kWp), Portal Name
                        (capacity is read ONLY from this sheet)
    data_series_15min   row 1 = "<portal meter> - ENERGY-METER", row 2 = KPI, then 15-min rows
                        KPIs used: Export_Energy_Diff (generation), Insolation (IR),
                                   Plant / Grid Availability
    GHI_series_15min    row 1 = "<portal meter> - ENERGY-METER", row 2 = GHI KPI, then 15-min rows

OUTPUT Plant_Analysis_<MONTH>.xlsx (written by this script)
    Plant_Wise_Analysis  one row per plant: generation, yield, CUF, PR (IR), PR (GHI), best / worst
                         day, zero-generation days, working hours, typical start / stop, peak power,
                         availability, rank and an automatic remark
    Daily_Analysis       day x plant
    Hourly_Data          hour x plant, only hours in which the plant was working
    Loss_Analysis        day x plant: late start, breakdown, plant-unavailable and grid-unavailable
                         time and generation loss, on a GHI basis and (where IR exists) an IR basis
    Working_Hours        day x plant matrix of working hours
    Generation_Matrix    day x plant matrix of generation
    Data_Issues          spikes removed, plants without data, coverage notes

Definitions
    Yield   = generation / capacity                      (kWh/kWp)
    CUF     = generation / (capacity x 24 h)
    PR (IR) = generation / (capacity x IR)               IR  = sum of 15-min Insolation (kWh/m2)
    PR (GHI)= generation / (capacity x GHI)              GHI = sum of 15-min GHI (kWh/m2)
    Working interval = generation > WORKING_PCT x capacity x 0.25 h   (default 1 % of rated)
    Working hours    = working intervals x 0.25
    Sun window       intervals with irradiance >= SUN_MIN_KW_M2 (GHI basis, and IR basis if IR exists)
    Down interval    sun is up, generation is known, but the plant is not working
    Late start       down intervals BEFORE the first working interval of the day, only if there are
                     more than LATE_TOL_INTERVALS of them (a 15-min start-up gap is normal)
    Other downtime   down intervals between the first and last working interval, and after the last
                     one if longer than the tolerance. A day with no generation at all = all down.
    Cause            checked per down interval:  grid availability < 100  -> grid unavailable loss
                                                 else plant availability < 100 -> plant unavailable loss
                                                 else (both 100, or not reported) -> breakdown
    Loss             expected - actual per down interval, expected = reference PR x capacity x
                     irradiance of that interval; reference PR = REF_PR_QUANTILE of the plant's
                     daily PR on complete days
    Plant totals use COMPLETE days only; a partial last day is shown in Daily_Analysis but kept
    out of the plant totals so CUF is not understated.
"""
import datetime as dt
import re
import sys
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ================================ SETTINGS =================================
HERE = Path(__file__).resolve().parent
INPUT_FILE = HERE / "Data_File.xlsx"
MASTER_SHEET = "Plant_Master"
DATA_SHEET = "data_series_15min"
GHI_SHEET = "GHI_series_15min"
MONTH = "2026-12"                       # month to analyse (YYYY-MM)
OUTPUT_FILE = HERE / f"Plant_Analysis_{MONTH}.xlsx"
SUFFIX = " - ENERGY-METER"              # removed from portal names
H = 0.25                                # hours in one 15-min interval
SPIKE_SHARE = 0.25                      # one interval > 25 % of median daily energy = spike
WORKING_PCT = 0.01                      # working interval = > 1 % of rated output
DATA_END_MIN_KWH = 1.0                  # all-plant energy needed to call an interval "real data"
PARTIAL_BEFORE = "17:30"                # last reading before this time -> partial day
LATE_SUN = "16:30"                      # irradiance that ends after this time ended its day normally
SUN_MIN_KW_M2 = 0.05                    # irradiance (kW/m2) from which the sun counts as "up"
LATE_TOL_INTERVALS = 1                  # a start / stop gap of up to 1 interval (15 min) is normal
REF_PR_QUANTILE = 0.90                  # reference PR = this quantile of the plant's daily PR


# ================================= HELPERS =================================
def norm(s):
    """Lower-case letters and digits only, so portal names match despite case or symbols."""
    return re.sub(r"[^a-z0-9]", "", str(s).lower())


def kpi_block(name):
    """Which block a KPI belongs to."""
    n = str(name).lower()
    if "avail" in n:
        return "gavail" if "grid" in n else "pavail"
    if "ghi" in n:
        return "ghi"
    if "insolation" in n or "irradiance" in n:
        return "ir"
    if "energy" in n:
        return "gen"
    return None


def read_master():
    raw = pd.read_excel(INPUT_FILE, sheet_name=MASTER_SHEET, header=None)
    hdr = next((i for i in range(min(10, len(raw))) if "Co_Plant" in raw.iloc[i].astype(str).str.strip().tolist()), None)
    if hdr is None:
        sys.exit(f"STOP - no 'Co_Plant' header found in sheet {MASTER_SHEET}")
    m = raw.iloc[hdr + 1:].copy()
    m.columns = [str(c).strip() for c in raw.iloc[hdr]]
    need = ["Co_Plant", "Plant Name", "Region", "Plant Capacity (kWp)", "Portal Name"]
    miss = [c for c in need if c not in m.columns]
    if miss:
        sys.exit(f"STOP - {MASTER_SHEET} is missing columns: {miss}")
    m = m[m["Co_Plant"].notna()][need].reset_index(drop=True)
    m["Plant Capacity (kWp)"] = pd.to_numeric(m["Plant Capacity (kWp)"], errors="coerce")
    return m


def parse_export(sheet, master, issues):
    """Read a portal-style sheet -> {block: DataFrame(time x Co_Plant)}."""
    raw = pd.read_excel(INPUT_FILE, sheet_name=sheet, header=None)
    names = raw.iloc[0, 1:].astype(str).str.replace(SUFFIX, "", regex=False).str.strip()
    kpis = raw.iloc[1, 1:].astype(str).str.strip()
    ts = pd.to_datetime(raw.iloc[2:, 0].astype(str).str.strip(), errors="coerce")
    vals = raw.iloc[2:, 1:].apply(pd.to_numeric, errors="coerce")
    vals.index = pd.DatetimeIndex(ts)
    vals = vals[vals.index.notna()]
    vals = vals[~vals.index.duplicated(keep="first")].sort_index()

    to_co = {norm(p): c for p, c in zip(master["Portal Name"], master["Co_Plant"])}
    cols = {}
    for j, (n, k) in enumerate(zip(names, kpis)):
        block, co = kpi_block(k), to_co.get(norm(n))
        if co is None:
            issues["unmapped"].append((sheet, n))
        elif block is not None:
            cols.setdefault(block, {})[co] = vals.iloc[:, j]
    return {b: pd.DataFrame(d) for b, d in cols.items()}


def clean_energy(gen, issues):
    """Blank negative / spike readings (one interval above SPIKE_SHARE of the plant's median day)."""
    daily = gen.groupby(gen.index.normalize()).sum(min_count=1)
    median_day = daily.where(daily > 0).median()
    bad = (gen < 0) | gen.gt(SPIKE_SHARE * median_day, axis=1)
    for co in gen.columns:
        for t, v in gen[co][bad[co]].items():
            issues["spikes"].append((co, t, float(v)))
    return gen.mask(bad)


def last_real_time(df, min_sum):
    s = df.sum(axis=1, min_count=1)
    s = s[s > min_sum]
    return s.index.max() if len(s) else None


def to_time(x):
    return x.time() if pd.notna(x) else None


def minutes_of_day(s):
    return (s - s.dt.normalize()).dt.total_seconds() / 60


def hhmm(mins):
    return dt.time(int(mins // 60), int(mins % 60)) if pd.notna(mins) else None


def matrix(daily, col, plants, total_label):
    """Date x plant matrix with an all-plant column and a total row."""
    m = daily.pivot(index="Date", columns="Co_Plant", values=col)[plants]
    m.insert(0, total_label, m.mean(axis=1) if "avg" in total_label else m.sum(axis=1))
    out = m.reset_index()
    total = {"Date": "Total"} | {c: m[c].sum() for c in m.columns}
    return pd.concat([out, pd.DataFrame([total])], ignore_index=True)


def loss_days(times, gen, irr, ghi, ir, pa, ga, work, cap_p, ref):
    """Late start / breakdown / availability losses for ONE plant on ONE irradiance basis.
    All arrays run over every interval; returns {day: metrics}."""
    days = times.normalize().values
    exp = ref * cap_p * irr                              # expected kWh per interval
    sun = np.nan_to_num(irr, nan=0.0) / H >= SUN_MIN_KW_M2
    down = sun & ~np.isnan(gen) & ~work
    loss = np.clip(exp - np.nan_to_num(gen), 0, None)
    out = {}
    with np.errstate(invalid="ignore"):
        for day in np.unique(days):
            s = np.flatnonzero(days == day)
            w, d, su = work[s], down[s], sun[s]
            pos = np.arange(len(s))
            none = np.zeros(len(s), dtype=bool)
            if w.any():
                fw, lw = pos[w][0], pos[w][-1]
                lead, trail = d & (pos < fw), d & (pos > lw)
                mid = d & (pos > fw) & (pos < lw)
                late = lead.sum() > LATE_TOL_INTERVALS
                keep = mid | (lead if late else none) | (trail if trail.sum() > LATE_TOL_INTERVALS else none)
                late_m = lead if late else none
            else:
                fw, keep, late_m = None, d.copy(), none
            gc = keep & (ga[s] < 100)
            pc = keep & ~gc & (pa[s] < 100)
            bc = keep & ~gc & ~pc
            lv = loss[s]
            tot = (lambda m: float(lv[m].sum()) if ref == ref else np.nan)
            late_ir = ir[s][late_m]
            late_pa, late_ga = pa[s][late_m], ga[s][late_m]
            out[day] = {
                "sun_h": su.sum() * H,
                "sun_start": times[s][su][0] if su.any() else None,
                "gen_start": times[s][fw] if fw is not None else None,
                "no_gen": (not w.any()) and bool(su.any()),
                "late_h": late_m.sum() * H,
                "late_loss": tot(late_m),
                "late_ghi": float(ghi[s][late_m].sum()) if late_m.any() else np.nan,
                "late_ir": float(np.nansum(late_ir)) if late_m.any() and not np.isnan(late_ir).all() else np.nan,
                "late_pa": float(np.nanmean(late_pa)) if late_m.any() and not np.isnan(late_pa).all() else np.nan,
                "late_ga": float(np.nanmean(late_ga)) if late_m.any() and not np.isnan(late_ga).all() else np.nan,
                "bd_h": bc.sum() * H, "bd_loss": tot(bc),
                "pl_h": pc.sum() * H, "pl_loss": tot(pc),
                "gr_h": gc.sum() * H, "gr_loss": tot(gc),
                "down_h": keep.sum() * H, "tot_loss": tot(keep),
                "no_avail": bool((keep & np.isnan(pa[s]) & np.isnan(ga[s])).any()),
            }
    return out


def make_remark(m):
    """Plain-English remark for one plant-day (GHI basis)."""
    parts = []
    if m["no_gen"]:
        parts.append(f"No generation all day ({m['sun_h']:.2f} h of sun)")
    if m["late_h"] > 0:
        txt = (f"Late start {m['late_h']:.2f} h (GHI from {m['sun_start']:%H:%M}, "
               f"generation from {m['gen_start']:%H:%M})")
        notes = []
        if m["late_ga"] == m["late_ga"] and m["late_ga"] < 100:
            notes.append(f"grid availability {m['late_ga']:.0f}%")
        if m["late_pa"] == m["late_pa"] and m["late_pa"] < 100:
            notes.append(f"plant availability {m['late_pa']:.0f}%")
        parts.append(txt + (" - " + ", ".join(notes) if notes else ""))
    if m["bd_h"] > 0:
        parts.append(f"Breakdown {m['bd_h']:.2f} h (plant and grid available)")
    if m["pl_h"] > 0:
        parts.append(f"Plant unavailable {m['pl_h']:.2f} h")
    if m["gr_h"] > 0:
        parts.append(f"Grid unavailable {m['gr_h']:.2f} h")
    if m["no_avail"]:
        parts.append("availability not reported, counted as breakdown")
    return ". ".join(parts)


# ================================== MAIN ===================================
def main():
    issues = {"spikes": [], "unmapped": [], "notes": []}
    sheets = pd.ExcelFile(INPUT_FILE).sheet_names
    missing = [s for s in (MASTER_SHEET, DATA_SHEET, GHI_SHEET) if s not in sheets]
    if missing:
        sys.exit(f"STOP - sheets not found in {INPUT_FILE.name}: {missing}. Found: {sheets}")
    master = read_master()
    cap = master.set_index("Co_Plant")["Plant Capacity (kWp)"]
    if cap.isna().any():
        sys.exit(f"STOP - capacity missing in {MASTER_SHEET} for: {cap[cap.isna()].index.tolist()}")
    order = master["Co_Plant"].tolist()

    # ---- 1. read ----------------------------------------------------------
    blocks = parse_export(DATA_SHEET, master, issues)
    if "gen" not in blocks:
        sys.exit("STOP - no Export_Energy_Diff columns found in the data sheet")
    ghi_blocks = parse_export(GHI_SHEET, master, issues)
    if "ghi" not in ghi_blocks:
        sys.exit(f"STOP - no GHI columns found in sheet {GHI_SHEET}")
    blocks["ghi"] = ghi_blocks["ghi"]

    # ---- 2. clean + trim to real data ------------------------------------
    gen = clean_energy(blocks["gen"], issues)
    data_end = last_real_time(gen, DATA_END_MIN_KWH)
    if data_end is None:
        sys.exit("STOP - no generation data found")
    period = pd.Period(MONTH)
    idx = gen.index[(gen.index >= period.start_time) & (gen.index <= min(period.end_time, data_end))]
    if len(idx) == 0:
        sys.exit(f"STOP - no data for {MONTH}")
    gen = gen.loc[idx]

    def block(name):
        df = blocks.get(name, pd.DataFrame())
        df = df.reindex(index=idx, columns=gen.columns)
        if name in ("ir", "ghi", "gen"):
            df = df.mask(df < 0)
        return df

    ir, ghi, pav, gav = block("ir"), block("ghi"), block("pavail"), block("gavail")
    for name, df in (("IR", ir), ("GHI", ghi)):      # irradiance that stops before the generation data
        end = last_real_time(df, 0.01)
        if end is not None and end < data_end - pd.Timedelta(hours=1):
            cut = end.normalize() + (pd.Timedelta(days=1) if end.time() >= pd.Timestamp(LATE_SUN).time() else pd.Timedelta(0))
            df.loc[df.index >= cut] = np.nan
            issues["notes"].append((f"{name} coverage", f"{name} data ends {end:%d-%b %H:%M}; {name} left blank from {cut:%d-%b}"))

    last_day = idx.max().normalize()
    partial = data_end.time() < pd.Timestamp(PARTIAL_BEFORE).time()
    issues["notes"].append(("GHI source", f"sheet {GHI_SHEET}"))
    issues["notes"].append(("Generation data ends", f"{data_end:%d-%b-%Y %H:%M}" + (f" - {last_day:%d-%b} is a partial day" if partial else "")))
    plants = [p for p in order if p in gen.columns and gen[p].notna().any()]
    for p in order:
        if p not in plants:
            issues["notes"].append(("No generation data", p))
    for name, df in (("IR", ir), ("GHI", ghi), ("Plant availability", pav), ("Grid availability", gav)):
        miss = [p for p in plants if not df[p].notna().any()]
        if miss:
            issues["notes"].append((f"No {name} data", ", ".join(miss)))

    # ---- 3. working intervals ---------------------------------------------
    thr = (WORKING_PCT * cap * H).reindex(gen.columns)
    work = gen.gt(thr, axis=1)
    date, hour = idx.normalize(), idx.floor("h")
    ts_series = idx.to_series()

    # ---- 4. daily analysis -------------------------------------------------
    G = gen.groupby(date).sum(min_count=1)
    IR = ir.groupby(date).sum(min_count=1)
    GH = ghi.groupby(date).sum(min_count=1)
    PA = pav.groupby(date).mean()
    GA = gav.groupby(date).mean()
    WH = work.groupby(date).sum() * H
    parts = []
    for p in plants:
        first = ts_series.where(work[p]).groupby(date).min()
        last = ts_series.where(work[p]).groupby(date).max()
        d = pd.DataFrame({"gen": G[p], "ir": IR[p], "ghi": GH[p], "wh": WH[p], "pa": PA[p], "ga": GA[p],
                          "first": first.map(to_time), "last": last.map(to_time),
                          "first_min": minutes_of_day(first), "last_min": minutes_of_day(last)})
        d.index.name = "Date"
        d.insert(0, "Co_Plant", p)
        parts.append(d.reset_index())
    daily = pd.concat(parts, ignore_index=True)
    m = master.set_index("Co_Plant")
    c = daily["Co_Plant"].map(cap)
    daily["Plant Name"] = daily["Co_Plant"].map(m["Plant Name"])
    daily["Region"] = daily["Co_Plant"].map(m["Region"])
    daily["Plant Capacity (kWp)"] = c
    daily["Yield (kWh/kWp)"] = daily.gen / c
    daily["CUF"] = daily.gen / (c * 24)
    daily["PR - IR"] = daily.gen / (c * daily.ir.where(daily.ir > 0))
    daily["PR - GHI"] = daily.gen / (c * daily.ghi.where(daily.ghi > 0))
    daily["Day Status"] = np.where((daily.Date == last_day) & partial, "Partial day", "Complete")
    daily = daily.rename(columns={"gen": "Generation (kWh)", "ir": "IR (kWh/m2)", "ghi": "GHI (kWh/m2)",
                                  "wh": "Working Hours", "first": "First Generation", "last": "Last Generation",
                                  "pa": "Plant Avail (%)", "ga": "Grid Avail (%)"})
    daily["Co_Plant"] = pd.Categorical(daily["Co_Plant"], categories=order, ordered=True)
    daily = daily.sort_values(["Date", "Co_Plant"]).reset_index(drop=True)
    daily["Co_Plant"] = daily["Co_Plant"].astype(str)
    daily_cols = ["Date", "Co_Plant", "Plant Name", "Region", "Plant Capacity (kWp)", "Generation (kWh)",
                  "Yield (kWh/kWp)", "CUF", "IR (kWh/m2)", "PR - IR", "GHI (kWh/m2)", "PR - GHI",
                  "Working Hours", "First Generation", "Last Generation", "Late Start Time (h)",
                  "GHI in Late Start (kWh/m2)", "IR in Late Start (kWh/m2)", "Late Start Loss (kWh)",
                  "Plant Avail (%)", "Grid Avail (%)", "Day Status", "Remark"]

    # ---- 4b. late start, breakdown and availability losses --------------------
    complete_days = [d_ for d_ in G.index if not (d_ == last_day and partial)]
    bases = {}
    for key, irr_df, daily_irr in (("g", ghi, GH), ("i", ir, IR)):
        ref = {}
        for p in plants:
            pr_d = G.loc[complete_days, p] / (cap[p] * daily_irr.loc[complete_days, p].where(daily_irr.loc[complete_days, p] > 0))
            pr_d = pr_d[G.loc[complete_days, p] > 0].dropna()
            ref[p] = float(pr_d.quantile(REF_PR_QUANTILE)) if len(pr_d) else np.nan
        bases[key] = (irr_df, ref)
    lrows = []
    for p in plants:
        per = {}
        for key, (irr_df, ref) in bases.items():
            if not irr_df[p].notna().any():
                continue                                  # no IR sensor -> no IR basis
            per[key] = loss_days(idx, gen[p].values, irr_df[p].values, ghi[p].values, ir[p].values,
                                 pav[p].values, gav[p].values, work[p].values, cap[p], ref[p])
        for day in per.get("g", {}):
            r = {"Date": pd.Timestamp(day), "Co_Plant": p}
            for key, res in per.items():
                for k, v in res[day].items():
                    r[f"{key}_{k}"] = v
            r["Remark"] = make_remark(per["g"][day])
            lrows.append(r)
    L = pd.DataFrame(lrows)
    daily = daily.merge(L[["Date", "Co_Plant", "g_late_h", "g_late_ghi", "g_late_ir", "g_late_loss", "Remark"]],
                        on=["Date", "Co_Plant"], how="left").rename(columns={
        "g_late_h": "Late Start Time (h)", "g_late_ghi": "GHI in Late Start (kWh/m2)",
        "g_late_ir": "IR in Late Start (kWh/m2)", "g_late_loss": "Late Start Loss (kWh)"})
    daily["Co_Plant"] = pd.Categorical(daily["Co_Plant"], categories=order, ordered=True)
    daily = daily.sort_values(["Date", "Co_Plant"]).reset_index(drop=True)
    daily["Co_Plant"] = daily["Co_Plant"].astype(str)

    # Loss_Analysis sheet (one row per plant-day)
    la = L.merge(daily[["Date", "Co_Plant", "Plant Name", "Region", "Plant Capacity (kWp)",
                        "Generation (kWh)", "Day Status"]], on=["Date", "Co_Plant"])
    la = la.rename(columns={"Generation (kWh)": "Day Generation (kWh)"})
    for key, lab in (("g", "GHI"), ("i", "IR")):
        if f"{key}_sun_h" not in la:
            continue
        la[f"Total Working Hours by {lab} (h)"] = la[f"{key}_sun_h"]
        la[f"{lab} Start"] = la[f"{key}_sun_start"].map(to_time)
        la[f"Late Start Time - {lab} (h)"] = la[f"{key}_late_h"]
        la[f"Late Start Loss - {lab} (kWh)"] = la[f"{key}_late_loss"]
        la[f"Total Breakdown Time - {lab} (h)"] = la[f"{key}_bd_h"]
        la[f"Breakdown Loss - {lab} (kWh)"] = la[f"{key}_bd_loss"]
        la[f"Plant Unavail Time - {lab} (h)"] = la[f"{key}_pl_h"]
        la[f"Plant Unavail Loss - {lab} (kWh)"] = la[f"{key}_pl_loss"]
        la[f"Grid Unavail Time - {lab} (h)"] = la[f"{key}_gr_h"]
        la[f"Grid Unavail Loss - {lab} (kWh)"] = la[f"{key}_gr_loss"]
        la[f"Total Downtime - {lab} (h)"] = la[f"{key}_down_h"]
        la[f"Total Loss - {lab} (kWh)"] = la[f"{key}_tot_loss"]
        la[f"Day Gen + Breakdown Loss - {lab} (kWh)"] = la["Day Generation (kWh)"] + la[f"{key}_bd_loss"]
        la[f"Day Gen + Total Loss - {lab} (kWh)"] = la["Day Generation (kWh)"] + la[f"{key}_tot_loss"]
    la["Generation Start"] = la["g_gen_start"].map(to_time)
    la["GHI in Late Start (kWh/m2)"] = la["g_late_ghi"]
    la["IR in Late Start (kWh/m2)"] = la["g_late_ir"]
    la["Plant Avail in Late Start (%)"] = la["g_late_pa"]
    la["Grid Avail in Late Start (%)"] = la["g_late_ga"]
    la["Co_Plant"] = pd.Categorical(la["Co_Plant"], categories=order, ordered=True)
    la = la.sort_values(["Date", "Co_Plant"]).reset_index(drop=True)
    la["Co_Plant"] = la["Co_Plant"].astype(str)
    la_cols = ["Date", "Plant Name", "Co_Plant", "Region", "Plant Capacity (kWp)", "Day Generation (kWh)", "Day Status"]
    for lab in ("GHI", "IR"):
        if f"Total Working Hours by {lab} (h)" not in la:
            continue
        la_cols += [f"Total Working Hours by {lab} (h)", f"{lab} Start"]
        if lab == "GHI":
            la_cols += ["Generation Start"]
        la_cols += [f"Late Start Time - {lab} (h)"]
        if lab == "GHI":
            la_cols += ["GHI in Late Start (kWh/m2)", "IR in Late Start (kWh/m2)"]
        la_cols += [f"Late Start Loss - {lab} (kWh)"]
        if lab == "GHI":
            la_cols += ["Plant Avail in Late Start (%)", "Grid Avail in Late Start (%)"]
        la_cols += [f"Total Breakdown Time - {lab} (h)", f"Breakdown Loss - {lab} (kWh)",
                    f"Plant Unavail Time - {lab} (h)", f"Plant Unavail Loss - {lab} (kWh)",
                    f"Grid Unavail Time - {lab} (h)", f"Grid Unavail Loss - {lab} (kWh)",
                    f"Total Downtime - {lab} (h)", f"Total Loss - {lab} (kWh)",
                    f"Day Gen + Breakdown Loss - {lab} (kWh)", f"Day Gen + Total Loss - {lab} (kWh)"]
    la_cols += ["Remark"]

    # ---- 5. hourly data (working hours only) ---------------------------------
    HG = gen.groupby(hour).sum(min_count=1)
    HI = ir.groupby(hour).sum(min_count=1)
    HGH = ghi.groupby(hour).sum(min_count=1)
    HPA, HGA = pav.groupby(hour).mean(), gav.groupby(hour).mean()
    HW = work.groupby(hour).sum() * 15                      # working minutes in the hour
    hp = []
    for p in plants:
        keep = HW.index[HW[p] > 0]
        h = pd.DataFrame({"gen": HG.loc[keep, p], "ir": HI.loc[keep, p], "ghi": HGH.loc[keep, p],
                          "min": HW.loc[keep, p], "pa": HPA.loc[keep, p], "ga": HGA.loc[keep, p]})
        h.index.name = "ts"
        h.insert(0, "Co_Plant", p)
        hp.append(h.reset_index())
    hourly = pd.concat(hp, ignore_index=True)
    hc = hourly["Co_Plant"].map(cap)
    hourly["Date"] = hourly["ts"].dt.normalize()
    hourly["Hour"] = hourly["ts"].dt.strftime("%H:00") + " - " + (hourly["ts"] + pd.Timedelta(hours=1)).dt.strftime("%H:00")
    hourly["Plant Name"] = hourly["Co_Plant"].map(m["Plant Name"])
    hourly["Region"] = hourly["Co_Plant"].map(m["Region"])
    hourly["Plant Capacity (kWp)"] = hc
    hourly["Yield (kWh/kWp)"] = hourly.gen / hc
    hourly["PR - IR"] = hourly.gen / (hc * hourly.ir.where(hourly.ir > 0))
    hourly["PR - GHI"] = hourly.gen / (hc * hourly.ghi.where(hourly.ghi > 0))
    hourly = hourly.rename(columns={"gen": "Generation (kWh)", "ir": "IR (kWh/m2)", "ghi": "GHI (kWh/m2)",
                                    "min": "Working Minutes", "pa": "Plant Avail (%)", "ga": "Grid Avail (%)"})
    hourly["Co_Plant"] = pd.Categorical(hourly["Co_Plant"], categories=order, ordered=True)
    hourly = hourly.sort_values(["ts", "Co_Plant"]).reset_index(drop=True)
    hourly["Co_Plant"] = hourly["Co_Plant"].astype(str)
    hourly = hourly[["Date", "Hour", "Co_Plant", "Plant Name", "Region", "Plant Capacity (kWp)",
                     "Generation (kWh)", "Yield (kWh/kWp)", "IR (kWh/m2)", "PR - IR", "GHI (kWh/m2)",
                     "PR - GHI", "Working Minutes", "Plant Avail (%)", "Grid Avail (%)"]]

    # ---- 6. plant-wise analysis (complete days) -------------------------------
    full = daily[daily["Day Status"] == "Complete"]
    spikes_n = pd.Series([c_ for c_, _, _ in issues["spikes"]], dtype=object).value_counts()
    rows = []
    for p in order:
        r = {"Co_Plant": p, "Plant Name": m.loc[p, "Plant Name"], "Region": m.loc[p, "Region"],
             "Plant Capacity (kWp)": cap[p]}
        if p not in plants:
            r["Remark"] = "No generation data in the period."
            rows.append(r)
            continue
        f = full[full.Co_Plant == p]
        days = f.Date.nunique()
        gen_t = f["Generation (kWh)"].sum()
        fi = f[f["IR (kWh/m2)"] > 0]
        fg = f[f["GHI (kWh/m2)"] > 0]
        good = f[(f["Generation (kWh)"] > 0) & f["PR - GHI"].notna()]
        zero_days = f.loc[f["Generation (kWh)"].fillna(0) <= 0, "Date"]
        peak_kw = gen[p].max() / H
        lf = L[(L.Co_Plant == p) & L.Date.isin(f.Date)]
        tot_loss = lf["g_tot_loss"].sum()
        r.update({
            "Late Start Days": int((lf["g_late_h"] > 0).sum()),
            "Total Late Start Time (h)": lf["g_late_h"].sum(),
            "Late Start Loss (kWh)": lf["g_late_loss"].sum(),
            "Breakdown Time (h)": lf["g_bd_h"].sum(),
            "Breakdown Loss (kWh)": lf["g_bd_loss"].sum(),
            "Plant Unavail Loss (kWh)": lf["g_pl_loss"].sum(),
            "Grid Unavail Loss (kWh)": lf["g_gr_loss"].sum(),
            "Total Loss (kWh)": tot_loss,
            "Loss % of Potential": tot_loss / (gen_t + tot_loss) if (gen_t + tot_loss) > 0 else np.nan,
            "Days Analysed": days,
            "Generation (kWh)": gen_t,
            "Avg Daily Generation (kWh)": gen_t / days if days else np.nan,
            "Yield (kWh/kWp)": gen_t / cap[p],
            "Avg Daily Yield (kWh/kWp)": gen_t / cap[p] / days if days else np.nan,
            "CUF": gen_t / (cap[p] * 24 * days) if days else np.nan,
            "IR (kWh/m2)": fi["IR (kWh/m2)"].sum() if len(fi) else np.nan,
            "PR - IR": fi["Generation (kWh)"].sum() / (cap[p] * fi["IR (kWh/m2)"].sum()) if len(fi) else np.nan,
            "GHI (kWh/m2)": fg["GHI (kWh/m2)"].sum() if len(fg) else np.nan,
            "PR - GHI": fg["Generation (kWh)"].sum() / (cap[p] * fg["GHI (kWh/m2)"].sum()) if len(fg) else np.nan,
            "Best Day": good.loc[good["PR - GHI"].idxmax(), "Date"] if len(good) else None,
            "Best Day PR - GHI": good["PR - GHI"].max() if len(good) else np.nan,
            "Worst Day": good.loc[good["PR - GHI"].idxmin(), "Date"] if len(good) else None,
            "Worst Day PR - GHI": good["PR - GHI"].min() if len(good) else np.nan,
            "Zero-Generation Days": len(zero_days),
            "Total Working Hours": f["Working Hours"].sum(),
            "Avg Working Hours / Day": f["Working Hours"].sum() / days if days else np.nan,
            "Typical Start": hhmm(f["first_min"].median()),
            "Typical Stop": hhmm(f["last_min"].median()),
            "Peak Power (kW)": peak_kw,
            "Peak Power (% of capacity)": peak_kw / cap[p],
            "Plant Avail (%)": f["Plant Avail (%)"].mean(),
            "Grid Avail (%)": f["Grid Avail (%)"].mean(),
            "Spikes Removed": int(spikes_n.get(p, 0)),
        })
        notes = []
        if len(zero_days):
            lst = ", ".join(f"{d:%d-%b}" for d in zero_days[:5])
            notes.append(f"Zero generation on {lst}" + (f" and {len(zero_days) - 5} more" if len(zero_days) > 5 else "") + ".")
        if r["Spikes Removed"]:
            notes.append(f"{r['Spikes Removed']} spike / negative reading(s) removed.")
        if r["Late Start Days"]:
            notes.append(f"Late start on {r['Late Start Days']} day(s), {r['Total Late Start Time (h)']:.2f} h in total.")
        if not ir[p].notna().any():
            notes.append("No IR data.")
        if not pav[p].notna().any():
            notes.append("No availability data.")
        r["Remark"] = " ".join(notes)
        rows.append(r)
    plant_wise = pd.DataFrame(rows)
    plant_wise["PR - GHI Rank"] = plant_wise["PR - GHI"].rank(ascending=False, method="min")
    pw_cols = ["Co_Plant", "Plant Name", "Region", "Plant Capacity (kWp)", "Days Analysed", "Generation (kWh)",
               "Avg Daily Generation (kWh)", "Yield (kWh/kWp)", "Avg Daily Yield (kWh/kWp)", "CUF",
               "IR (kWh/m2)", "PR - IR", "GHI (kWh/m2)", "PR - GHI", "PR - GHI Rank", "Best Day",
               "Best Day PR - GHI", "Worst Day", "Worst Day PR - GHI", "Zero-Generation Days",
               "Late Start Days", "Total Late Start Time (h)", "Late Start Loss (kWh)", "Breakdown Time (h)",
               "Breakdown Loss (kWh)", "Plant Unavail Loss (kWh)", "Grid Unavail Loss (kWh)", "Total Loss (kWh)",
               "Loss % of Potential", "Total Working Hours", "Avg Working Hours / Day", "Typical Start", "Typical Stop",
               "Peak Power (kW)", "Peak Power (% of capacity)", "Plant Avail (%)", "Grid Avail (%)",
               "Spikes Removed", "Remark"]
    plant_wise = plant_wise.reindex(columns=pw_cols)

    wh_out = matrix(daily, "Working Hours", plants, "All Plants (avg)")
    gm_out = matrix(daily, "Generation (kWh)", plants, "All Plants (total)")

    # ---- 7. write Excel ------------------------------------------------------
    fmt = {"Date": "dd-mm-yyyy", "Plant Capacity (kWp)": "#,##0.00", "Generation (kWh)": "#,##0.00",
           "Avg Daily Generation (kWh)": "#,##0.00", "Yield (kWh/kWp)": "0.00", "Avg Daily Yield (kWh/kWp)": "0.00",
           "CUF": "0.0%", "IR (kWh/m2)": "0.00", "PR - IR": "0.0%", "GHI (kWh/m2)": "0.00", "PR - GHI": "0.0%",
           "Working Hours": "0.00", "Working Minutes": "0", "First Generation": "hh:mm", "Last Generation": "hh:mm",
           "Plant Avail (%)": "0.0", "Grid Avail (%)": "0.0", "Avg Working Hours / Day": "0.00",
           "Total Working Hours": "0.00", "Days Analysed": "0", "Reading (kWh)": "#,##0.00",
           "Timestamp": "dd-mm-yyyy hh:mm", "PR - GHI Rank": "0", "Best Day": "dd-mm-yyyy",
           "Worst Day": "dd-mm-yyyy", "Best Day PR - GHI": "0.0%", "Worst Day PR - GHI": "0.0%",
           "Zero-Generation Days": "0", "Typical Start": "hh:mm", "Typical Stop": "hh:mm",
           "Peak Power (kW)": "#,##0.0", "Peak Power (% of capacity)": "0.0%", "Spikes Removed": "0",
           "Late Start Time (h)": "0.00", "GHI in Late Start (kWh/m2)": "0.000", "IR in Late Start (kWh/m2)": "0.000",
           "Late Start Loss (kWh)": "#,##0.00", "Late Start Days": "0", "Total Late Start Time (h)": "0.00",
           "Breakdown Time (h)": "0.00", "Breakdown Loss (kWh)": "#,##0.00", "Plant Unavail Loss (kWh)": "#,##0.00",
           "Grid Unavail Loss (kWh)": "#,##0.00", "Total Loss (kWh)": "#,##0.00", "Loss % of Potential": "0.0%",
           "Day Generation (kWh)": "#,##0.00", "Generation Start": "hh:mm", "GHI Start": "hh:mm", "IR Start": "hh:mm",
           "Plant Avail in Late Start (%)": "0.0", "Grid Avail in Late Start (%)": "0.0"}
    for lab_ in ("GHI", "IR"):
        for name_ in ("Total Working Hours by {} (h)", "Late Start Time - {} (h)", "Total Breakdown Time - {} (h)",
                      "Plant Unavail Time - {} (h)", "Grid Unavail Time - {} (h)", "Total Downtime - {} (h)"):
            fmt[name_.format(lab_)] = "0.00"
        for name_ in ("Late Start Loss - {} (kWh)", "Breakdown Loss - {} (kWh)", "Plant Unavail Loss - {} (kWh)",
                      "Grid Unavail Loss - {} (kWh)", "Total Loss - {} (kWh)", "Day Gen + Breakdown Loss - {} (kWh)",
                      "Day Gen + Total Loss - {} (kWh)"):
            fmt[name_.format(lab_)] = "#,##0.00"
    head_fill = PatternFill("solid", fgColor="1F4E78")

    def write(xw, sheet, df, title, note, row0=0, formats=None, freeze=True):
        df.to_excel(xw, sheet_name=sheet, index=False, startrow=row0 + 2)
        ws = xw.sheets[sheet]
        if row0 == 0:
            ws["A1"], ws["A2"] = title, note
            ws["A1"].font, ws["A2"].font = Font(name="Arial", size=14, bold=True), Font(name="Arial", size=10, italic=True)
        for j, col in enumerate(df.columns, 1):
            h = ws.cell(row0 + 3, j)
            h.font, h.fill = Font(name="Arial", size=10, bold=True, color="FFFFFF"), head_fill
            h.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            f = (formats or fmt).get(col)
            for r in range(row0 + 4, row0 + 4 + len(df)):
                ws.cell(r, j).font = Font(name="Arial", size=10)
                if f:
                    ws.cell(r, j).number_format = f
            ws.column_dimensions[get_column_letter(j)].width = max(10, min(36, len(str(col)) + 2))
        ws.row_dimensions[row0 + 3].height = 32
        if freeze and row0 == 0:
            ws.freeze_panes = ws.cell(4, 3)
        return ws

    def bold_last_row(ws, n_rows, n_cols):
        for j in range(1, n_cols + 1):
            ws.cell(n_rows + 3, j).font = Font(name="Arial", size=10, bold=True)
        ws.cell(n_rows + 3, 1).number_format = "General"

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as xw:
        note = f"{MONTH}, 15-minute data. Generation data ends {data_end:%d-%b %H:%M}" + (f" ({last_day:%d-%b} is a partial day)." if partial else ".")
        ws = write(xw, "Plant_Wise_Analysis", plant_wise, f"Plant-wise analysis - {MONTH}",
                   "Complete days only. PR = generation / (capacity x irradiation). Rank 1 = highest PR - GHI.")
        ws.column_dimensions["Z"].width = 12
        ws.column_dimensions[get_column_letter(len(pw_cols))].width = 70
        ws = write(xw, "Daily_Analysis", daily[daily_cols], f"Daily analysis - {MONTH}", note)
        ws.column_dimensions[get_column_letter(len(daily_cols))].width = 70
        ws = write(xw, "Loss_Analysis", la[la_cols], f"Late start, breakdown and availability losses - {MONTH}",
                   f"Sun window = irradiance >= {SUN_MIN_KW_M2} kW/m2. Breakdown = plant not working while plant AND grid availability are 100%. "
                   "Plant / Grid Unavail = same, but availability < 100%. Late start = no generation before the first working interval "
                   f"(gap > {LATE_TOL_INTERVALS * 15} min). Loss = reference PR x capacity x irradiance of the lost intervals.")
        ws.column_dimensions[get_column_letter(len(la_cols))].width = 90
        write(xw, "Hourly_Data", hourly, f"Hourly data, plant working hours only - {MONTH}",
              f"Only hours with at least one working interval (> {WORKING_PCT:.0%} of rated output in 15 min). Hour = timestamp hour.")
        for sheet, df, ttl, nt in (("Working_Hours", wh_out, "Plant working hours, day wise",
                                    "Working hours = working 15-min intervals x 0.25. Last row = month total."),
                                   ("Generation_Matrix", gm_out, "Generation (kWh), day wise",
                                    "Cleaned generation. Last row = month total (includes the partial day).")):
            f_ = {"Date": "dd-mm-yyyy", **{col: "#,##0.00" if "Gen" in sheet else "0.00" for col in df.columns if col != "Date"}}
            ws = write(xw, sheet, df, f"{ttl} - {MONTH}", nt, formats=f_)
            bold_last_row(ws, len(df), len(df.columns))
        sp = pd.DataFrame(issues["spikes"], columns=["Co_Plant", "Timestamp", "Reading (kWh)"])
        sp["Treatment"] = "Blanked (negative or spike reading)"
        nd = pd.DataFrame(issues["notes"], columns=["Item", "Detail"])
        un = pd.DataFrame(sorted(set(issues["unmapped"])), columns=["Sheet", "Portal name not in Plant_Master"])
        write(xw, "Data_Issues", sp, "Data issues", "A. Spike / negative energy readings removed before the analysis.", formats=fmt)
        r = len(sp) + 5
        write(xw, "Data_Issues", nd, "", "", row0=r, formats=fmt, freeze=False)
        xw.sheets["Data_Issues"].cell(r + 2, 1).value = "B. Coverage notes"
        xw.sheets["Data_Issues"].cell(r + 2, 1).font = Font(name="Arial", size=10, bold=True)
        if len(un):
            r2 = r + len(nd) + 4
            write(xw, "Data_Issues", un, "", "", row0=r2, formats=fmt, freeze=False)
            xw.sheets["Data_Issues"].cell(r2 + 2, 1).value = "C. Portal columns not matched to Plant_Master (skipped)"
            xw.sheets["Data_Issues"].cell(r2 + 2, 1).font = Font(name="Arial", size=10, bold=True)
        xw.sheets["Data_Issues"].column_dimensions["A"].width = 30
        xw.sheets["Data_Issues"].column_dimensions["B"].width = 60

    # ---- 8. console summary ----------------------------------------------------
    print(f"Month {MONTH}: {len(idx)} intervals, {date.nunique()} days, data ends {data_end:%d-%b %H:%M}"
          + (" (last day partial)" if partial else ""))
    print(f"Plants with data: {len(plants)} of {len(order)} | spikes removed: {len(issues['spikes'])} "
          f"| unmapped columns: {len(set(issues['unmapped']))}")
    print(f"Daily rows: {len(daily)} | hourly rows: {len(hourly)} | total generation: {daily['Generation (kWh)'].sum():,.0f} kWh")
    cl = L[L.Date.isin(full.Date.unique())]
    print(f"Complete days, GHI basis: late start {int((cl.g_late_h > 0).sum())} plant-days ({cl.g_late_loss.sum():,.0f} kWh), "
          f"breakdown {cl.g_bd_h.sum():.1f} h ({cl.g_bd_loss.sum():,.0f} kWh), plant unavailable {cl.g_pl_loss.sum():,.0f} kWh, "
          f"grid unavailable {cl.g_gr_loss.sum():,.0f} kWh")
    ranked = plant_wise.dropna(subset=["PR - GHI"]).sort_values("PR - GHI", ascending=False)
    if len(ranked):
        print("Highest PR - GHI:", ", ".join(f"{a} {b:.1%}" for a, b in zip(ranked.Co_Plant[:3], ranked["PR - GHI"][:3])))
        print("Lowest  PR - GHI:", ", ".join(f"{a} {b:.1%}" for a, b in zip(ranked.Co_Plant[-3:], ranked["PR - GHI"][-3:])))
    print("Saved:", OUTPUT_FILE)


if __name__ == "__main__":
    main()

print("Done.")    