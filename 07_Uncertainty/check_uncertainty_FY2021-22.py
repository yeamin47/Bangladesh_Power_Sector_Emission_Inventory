"""Independent check of 07_Uncertainty\\Bangladesh_power_uncertainty_FY2021-22.xlsx (after Excel recalculation).

Re-reads the master and the two factor workbooks, re-derives every distribution from the rules (D1, D2), recomputes the
best totals and Approach 1, and runs its own Monte Carlo with scipy.stats and a third seed. It compares everything with
the workbook's cached values. Exit code 0 only if every check passes.
    python -I 07_Uncertainty\\check_uncertainty_FY2021-22.py
"""
import os
import sys

import numpy as np
import openpyxl
from scipy import stats

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
MASTER = os.path.join(ROOT, "02_Emission_Master", "Bangladesh_power_emission_master_FY2021-22.xlsx")
GEN = os.path.join(ROOT, "01_Emission_Factors", "Bangladesh_power_EF_table_2022.xlsx")
LIT = os.path.join(ROOT, "01_Emission_Factors", "Bangladesh_power_EF_literature_2022.xlsx")
UNC = os.path.join(HERE, "Bangladesh_power_uncertainty_FY2021-22.xlsx")
TECHS = ["G1", "G2", "G3", "G4", "O1", "D1", "D2", "C1", "C2"]
SPECIES = ["CO2", "CH4", "N2O", "NOx", "CO", "NMVOC", "SO2", "PM10", "PM2.5", "BC", "OC", "Pb"]
SETS = ["Lit", "Gen"]
SEED_INDEPENDENT = 4242
FAIL = []


def check(name, ok, detail=""):
    print("%-4s %s %s" % ("OK" if ok else "FAIL", name, detail))
    if not ok:
        FAIL.append(name)


def rel(a, b):
    return abs(a - b) / max(abs(b), 1e-300)


u = openpyxl.load_workbook(UNC, data_only=True)
m = openpyxl.load_workbook(MASTER, data_only=True, read_only=True)

# ------------------------------------------------------------------ inputs from the workbook's Inputs sheet
inp = {r[0]: r[2] for r in u["Inputs"].iter_rows(min_row=4, values_only=True) if r[0]}
N, U_MET, U_EST = int(inp["n_draws"]), float(inp["u_met"]), float(inp["u_est"])
SYM_LO, SYM_HI, Z = float(inp["sym_lo"]), float(inp["sym_hi"]), float(inp["z"])
check("Inputs: activity uncertainty 2 % / 10 % (decision D1)", U_MET == 2 and U_EST == 10)

# ------------------------------------------------------------------ activity
act = []
for r in m["Activity"].iter_rows(min_row=3, values_only=True):
    if r[0] and str(r[0]).startswith("R"):
        gj = float(r[13] or 0)
        cls = "None" if gj <= 0 else ("Metered" if str(r[9]).startswith("Metered") else "Estimated")
        act.append((str(r[0]), str(r[2]), gj, cls))
rows = [r for r in u["Rows"].iter_rows(min_row=4, values_only=True) if r[0] and str(r[0]).startswith("R")]
check("Rows: 169 plant rows", len(act) == 169 and len(rows) == 169)
check("Rows: id, tech, fuel energy and activity class match the master",
      all(a[0] == r[0] and a[1] == r[2] and abs(a[2] - r[5]) <= 1e-6 * max(1, a[2]) and a[3] == r[4] for a, r in zip(act, rows)))

# ------------------------------------------------------------------ factors: master vs workbook
efm = {}
for sheet, s in (("EF_Lit", "Lit"), ("EF_Gen", "Gen")):
    for r in m[sheet].iter_rows(min_row=3, values_only=True):
        if r[1] in TECHS and r[2] in SPECIES:
            efm[(s, r[1], r[2])] = (float(r[3]), float(r[4]), float(r[5]))
efd = {}
for r in u["EF_Dist"].iter_rows(min_row=4, values_only=True):
    if r[0]:
        efd[(r[1], r[2], r[3])] = dict(c=r[4], lo=r[5], hi=r[6], basis=r[8], dist=r[9], ratio=r[10], sl=r[11], sh=r[12],
                                       frac=None if r[13] is None else (r[14], r[13], r[15]), chk=r[16], s1=r[18])
check("EF_Dist: 216 rows", len(efd) == 216)
check("EF_Dist: central/low/high equal the master EF sheets",
      all(all(abs(a - b) <= 1e-9 * max(1, abs(b)) for a, b in zip((efd[k]["c"], efd[k]["lo"], efd[k]["hi"]), v)) for k, v in efm.items()))

# range basis re-derived from the factor workbooks
g = openpyxl.load_workbook(GEN, data_only=True, read_only=True)
grt = {(r[1], r[5]): r[13] for r in g["EF_table"].iter_rows(min_row=4, values_only=True) if r[1] in TECHS}
gfr = {(r[1], r[5]): (r[11], r[10], r[12]) for r in g["EF_table"].iter_rows(min_row=4, values_only=True) if r[1] in TECHS}
for t in TECHS:
    grt[(t, "Pb")] = "EMEP 95% CI"
l = openpyxl.load_workbook(LIT, data_only=True, read_only=True)
lst = {(r[1], r[4]): r[12] for r in l["EF_selected"].iter_rows(min_row=4, values_only=True) if r[1] in TECHS}

CI = ("EMEP 95% CI", "IPCC default range", "Factor of 3")
bad = []
for (s, t, sp), d in efd.items():
    c, lo, hi = efm[(s, t, sp)]
    if s == "Gen":
        basis = grt[(t, sp)]
    else:
        same = all(abs(a - b) <= 1e-9 * max(1, abs(b)) for a, b in zip((c, lo, hi), efm[("Gen", t, sp)]))
        basis = grt[(t, sp)] if (lst[(t, sp)] == "Fallback" and same) else "Literature range (%s)" % lst[(t, sp)]
    if sp in ("BC", "OC") and c > 0:
        exp = "Fraction of PM2.5 (triangular)" if d["frac"] and abs(d["frac"][0] - d["frac"][2]) > 1e-12 else "Fraction of PM2.5 (constant)"
    elif lo == c == hi:
        exp = "Constant"
    elif basis in CI:
        if c > lo and hi > c and SYM_LO <= (hi - c) / (c - lo) <= SYM_HI:
            exp = "Normal (split)"
        else:
            exp = "Lognormal (two-piece)" if lo > 0 else "Triangular"
    else:
        exp = "Triangular"
    if d["basis"] != basis or d["dist"] != exp or d["chk"] != "OK":
        bad.append((s, t, sp, d["basis"], basis, d["dist"], exp))
    # S1: triangular factors become 95 % intervals
    if exp == "Triangular":
        if c > lo and hi > c and SYM_LO <= (hi - c) / (c - lo) <= SYM_HI:
            e1 = "Normal (split)"
        else:
            e1 = "Lognormal (two-piece)" if lo > 0 else "Triangular"
    else:
        e1 = exp
    if d["s1"] != e1:
        bad.append(("S1", s, t, sp, d["s1"], e1))
check("EF_Dist: range basis and distribution follow the rules (main and S1)", not bad, str(bad[:3]))

# General BC/OC fractions equal the EF_table fraction columns
badf = [(t, sp) for t in TECHS for sp in ("BC", "OC") if efd[("Gen", t, sp)]["frac"] is not None
        and any(abs(a - b) > 1e-12 for a, b in zip(efd[("Gen", t, sp)]["frac"], gfr[(t, sp)]))]
check("EF_Dist: General BC/OC fractions equal the EF_table fraction columns", not badf, str(badf))
# every fraction triplet, scaled when BC + OC > 1, reproduces the BC/OC factors
badf = []
for s in SETS:
    for t in TECHS:
        fb, fo = efd[(s, t, "BC")]["frac"], efd[(s, t, "OC")]["frac"]
        if fo is None:
            continue
        fb = fb or (0.0, 0.0, 0.0)
        pm_c, pm_lo, pm_hi = efm[(s, t, "PM2.5")]
        for k, pm_k, j in ((0, pm_lo, 1), (1, pm_c, 0), (2, pm_hi, 2)):    # fraction order (lo, c, hi); master (c, lo, hi)
            sc = min(1.0, 1.0 / (fb[k] + fo[k]))
            for f, sp in ((fb, "BC"), (fo, "OC")):
                if efd[(s, t, sp)]["frac"] is not None and rel(f[k] * sc * pm_k, efm[(s, t, sp)][j]) > 1e-6:
                    badf.append((s, t, sp, k))
check("EF_Dist: BC/OC fractions reproduce the master factors (with the BC + OC <= PM2.5 scaling)", not badf, str(badf))

# ------------------------------------------------------------------ best totals
gj = np.array([a[2] for a in act])
tech = [a[1] for a in act]
best = {}
for s in SETS:
    for sp in SPECIES:
        best[(s, sp)] = sum(gj[i] * efm[(s, tech[i], sp)][0] for i in range(len(act))) / 1e6
summ = {}
for r in m["Summary"].iter_rows(min_row=4, max_row=15, values_only=True):
    summ[("Lit", r[0])], summ[("Gen", r[0])] = r[2], r[5]
mc = {(r[0], r[1]): r for r in u["MC_Results"].iter_rows(min_row=4, values_only=True) if r[0] in SETS}
check("Best totals: recomputed = master Summary = workbook (1e-9)",
      all(rel(best[k], summ[k]) < 1e-9 and rel(mc[k][3], summ[k]) < 1e-9 for k in best))

# ------------------------------------------------------------------ Approach 1
a1 = {(r[0], r[1]): r for r in u["Approach1"].iter_rows(min_row=5, max_row=28, values_only=True)}
bad = []
for s in SETS:
    for sp in SPECIES:
        e_t = {t: 0.0 for t in TECHS}
        sq_met, e_est = 0.0, 0.0
        for (cid, t, x, cls) in act:
            e = x * efm[(s, t, sp)][0] / 1e6
            e_t[t] += e
            if cls == "Metered":
                sq_met += e * e
            elif cls == "Estimated":
                e_est += e
        var = sum(((100 * max(efm[(s, t, sp)][0] - efm[(s, t, sp)][1], efm[(s, t, sp)][2] - efm[(s, t, sp)][0])
                    / efm[(s, t, sp)][0] if efm[(s, t, sp)][0] else 0) * e_t[t]) ** 2 for t in TECHS)
        var += U_MET ** 2 * sq_met + (U_EST * e_est) ** 2
        U = np.sqrt(var) / best[(s, sp)]
        fc = ((-0.720 + 1.0921 * U - 1.63e-3 * U ** 2 + 1.11e-5 * U ** 3) / U) ** 2 if U > 100 else 1.0
        uc = U * fc
        lnsg = np.sqrt(np.log(1 + (uc / 200) ** 2))
        mg = np.exp(-0.5 * np.log(1 + (uc / 200) ** 2))
        lo_, hi_ = (mg * np.exp(-1.96 * lnsg) - 1) * 100, (mg * np.exp(1.96 * lnsg) - 1) * 100
        r = a1[(s, sp)]
        ok = rel(r[7], U) < 1e-9 and rel(r[9], uc) < 1e-9
        if U <= 230:
            ok = ok and abs(r[13] - lo_) < 1e-6 and abs(r[14] - hi_) < 1e-6
        else:
            ok = ok and r[13] in ("", None) and r[14] in ("", None)
        if not ok:
            bad.append((s, sp, r[7], U, r[13], lo_))
check("Approach 1: U, correction and lognormal range recomputed (blank where U > 230 %)", not bad, str(bad[:2]))
# IPCC worked example (Vol. 1 Ch. 3, U = 100 % -> -65 % / +126 %)
lnsg = np.sqrt(np.log(1.25))
check("Approach 1: IPCC worked example reproduced", round((np.exp(-0.5 * np.log(1.25)) * np.exp(-1.96 * lnsg) - 1) * 100) == -65
      and round((np.exp(-0.5 * np.log(1.25)) * np.exp(1.96 * lnsg) - 1) * 100) == 126)

# ------------------------------------------------------------------ independent Monte Carlo (scipy.stats, own seed)
rng = np.random.default_rng(SEED_INDEPENDENT)
tidx = np.array([TECHS.index(t) for t in tech])
met = np.array([a[3] == "Metered" for a in act])
est = np.array([a[3] == "Estimated" for a in act])
act_draw = np.tile(gj, (N, 1))
act_draw[:, met] *= stats.norm(loc=1, scale=U_MET / 100 / Z).rvs(size=(N, met.sum()), random_state=rng)
act_draw[:, est] *= stats.norm(loc=1, scale=U_EST / 100 / Z).rvs(size=N, random_state=rng)[:, None]
act_t = np.column_stack([act_draw[:, tidx == i].sum(axis=1) for i in range(len(TECHS))])


def ppf(d, q):
    c, lo, hi = d["c"], d["lo"], d["hi"]
    if d["dist"] == "Constant":
        return np.full(q.shape, c)
    if d["dist"] == "Triangular":
        return stats.triang(c=(c - lo) / (hi - lo), loc=lo, scale=hi - lo).ppf(q)
    zq = stats.norm.ppf(q)
    if d["dist"] == "Normal (split)":
        return np.clip(np.where(zq < 0, c + (c - lo) / Z * zq, c + (hi - c) / Z * zq), 0, None)
    if d["dist"] == "Lognormal (two-piece)":
        return np.where(zq < 0, stats.lognorm(s=np.log(c / lo) / Z if lo < c else 1e-12, scale=c).ppf(q),
                        stats.lognorm(s=np.log(hi / c) / Z if hi > c else 1e-12, scale=c).ppf(q))
    raise ValueError(d["dist"])


def mc_totals(key_dist):
    out = {}
    for s in SETS:
        ef = {}
        for t in TECHS:
            q_pm = rng.random(N)
            for sp in SPECIES:
                if sp in ("BC", "OC"):
                    continue
                d = dict(efd[(s, t, sp)])
                d["dist"] = d[key_dist]
                ef[(t, sp)] = ppf(d, q_pm if sp in ("PM10", "PM2.5") else rng.random(N))
            ef[(t, "PM2.5")] = np.minimum(ef[(t, "PM2.5")], ef[(t, "PM10")])
            fr = {}
            for sp in ("BC", "OC"):
                f = efd[(s, t, sp)]["frac"]
                if f is None:
                    fr[sp] = None
                elif abs(f[2] - f[0]) < 1e-15:
                    fr[sp] = np.full(N, f[1])
                else:
                    fr[sp] = stats.triang(c=(f[1] - f[0]) / (f[2] - f[0]), loc=f[0], scale=f[2] - f[0]).ppf(rng.random(N))
            tot = (fr["BC"] if fr["BC"] is not None else 0) + (fr["OC"] if fr["OC"] is not None else 0)
            sc = np.where(tot > 1, 1 / np.maximum(tot, 1e-300), 1.0)
            for sp in ("BC", "OC"):
                ef[(t, sp)] = (np.full(N, efd[(s, t, sp)]["c"]) if fr[sp] is None else fr[sp] * sc * ef[(t, "PM2.5")])
        for sp in SPECIES:
            out[(s, sp)] = sum(ef[(t, sp)] * act_t[:, i] for i, t in enumerate(TECHS)) / 1e6
    return out


ind = mc_totals("dist")
bad, worst = [], 0.0
for k, x in ind.items():
    p = np.percentile(x, (2.5, 97.5))
    wb_lo, wb_hi = mc[k][6], mc[k][7]
    width = wb_hi - wb_lo
    dev = max(abs(p[0] - wb_lo), abs(p[1] - wb_hi)) / width * 100
    worst = max(worst, dev)
    if dev > 2.0:
        bad.append((k, round(dev, 2)))
check("Independent Monte Carlo: 2.5th and 97.5th percentiles within 2 % of the interval width", not bad,
      "(largest %.2f %%) %s" % (worst, bad[:3]))

sens = {(r[0], r[1]): r for r in u["Sensitivity"].iter_rows(min_row=4, values_only=True) if r[0] in SETS}
ind1 = mc_totals("s1")
bad, worst = [], 0.0
for k, x in ind1.items():
    p = np.percentile(x, (2.5, 97.5))
    width = sens[k][7] - sens[k][6]
    dev = max(abs(p[0] - sens[k][6]), abs(p[1] - sens[k][7])) / width * 100
    worst = max(worst, dev)
    if dev > 2.0:
        bad.append((k, round(dev, 2)))
check("Independent Monte Carlo, sensitivity S1: within 2 % of the interval width", not bad, "(largest %.2f %%) %s" % (worst, bad[:3]))

# ------------------------------------------------------------------ workbook-level checks
contrib = [r for r in u["Contribution"].iter_rows(min_row=4, values_only=True) if r[0] in SETS]
check("Contribution: 24 rows, each sums to 100 %", len(contrib) == 24 and all(abs(sum(r[2:13]) - 100) < 1e-6 for r in contrib))
qc = [r for r in u["QC"].iter_rows(min_row=4, values_only=True) if r[0] == "Overall"]
check("QC sheet: Overall reads ALL OK", bool(qc) and qc[0][3] == "ALL OK")
errs = sum(1 for ws in u.worksheets for row in ws.iter_rows(values_only=True) for v in row
           if isinstance(v, str) and v.startswith("#") and v.rstrip("!?0/").upper() in ("#DIV", "#N/A", "#VALUE", "#REF", "#NAME", "#NUM", "#NULL")
           or (isinstance(v, str) and v in ("#DIV/0!", "#N/A", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#NULL!")))
check("No Excel error values in cached cells", errs == 0, str(errs))

print("\n%d check(s) failed" % len(FAIL) if FAIL else "\nALL CHECKS PASSED")
sys.exit(1 if FAIL else 0)
