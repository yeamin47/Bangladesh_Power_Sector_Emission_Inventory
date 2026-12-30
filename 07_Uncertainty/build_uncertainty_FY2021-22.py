"""Uncertainty of the v2.1 power-sector inventory, FY2021-22.

Builds 07_Uncertainty\\Bangladesh_power_uncertainty_FY2021-22.xlsx:
  * Approach 2 (Monte Carlo) of IPCC 2006 Vol. 1 Ch. 3, run here in Python; results are typed into the workbook.
  * Approach 1 (error propagation, IPCC Eq. 3.1-3.7) as live Excel formulas, as a cross-check.
No emission factor, activity value or best estimate is changed: everything is read from the cached values of
the master and the two emission factor workbooks, which must be recalculated in Excel first.

Run from the sector root (the folder that holds 02_Emission_Master):
    python -I 07_Uncertainty\\build_uncertainty_FY2021-22.py
then recalculate the new workbook in Excel and run 07_Uncertainty\\check_uncertainty_FY2021-22.py.

Project decisions (15 Dec 2026):
  D1 activity: IPCC 2006 Vol. 2 Table 2.15 upper ends, less developed statistical systems, main activity power:
     metered fuel +/-2 %, estimated fuel +/-10 %; the estimated-fuel error is one draw shared by all estimated rows.
  D2 factor shapes by range type: 95 % intervals (EMEP 95 % CI, IPCC default range, factor of 3) -> split normal when
     near-symmetric (upper/lower half-range ratio 0.8-1.25, EMEP Part A Ch. 5 default), else two-piece lognormal;
     min-max spans (Literature set ranges, scenario bounds, technology span, CI with low set to 0) -> triangular.
  D3 the two factor sets are reported separately.
  D4 outputs: this workbook, report Section 9.1, Executive Summary sentence.
"""
import datetime
import hashlib
import os
import sys

import numpy as np
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from scipy.stats import norm, rankdata

sys.stdout.reconfigure(encoding="utf-8")

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
MASTER = os.path.join(ROOT, "02_Emission_Master", "Bangladesh_power_emission_master_FY2021-22.xlsx")
GEN = os.path.join(ROOT, "01_Emission_Factors", "Bangladesh_power_EF_table_2022.xlsx")
LIT = os.path.join(ROOT, "01_Emission_Factors", "Bangladesh_power_EF_literature_2022.xlsx")
OUT = os.path.join(HERE, "Bangladesh_power_uncertainty_FY2021-22.xlsx")

TECHS = ["G1", "G2", "G3", "G4", "O1", "D1", "D2", "C1", "C2"]
SPECIES = ["CO2", "CH4", "N2O", "NOx", "CO", "NMVOC", "SO2", "PM10", "PM2.5", "BC", "OC", "Pb"]
SETS = ["Lit", "Gen"]
SET_NAME = {"Lit": "Literature", "Gen": "General"}
UNIT = {sp: ("kg" if sp == "Pb" else "t") for sp in SPECIES}

N_DRAWS = 100000  # 10,000 and 50,000 failed the two-seed check (largest 95 % bound shift 1.7 % and 1.5 % of the interval width)
SEED_MAIN = 20221231
SEED_CHECK = 8
U_MET = 2.0      # % (95 % half-range)
U_EST = 10.0     # %
SYM_LO, SYM_HI = 0.8, 1.25
Z = 1.96
CI_TYPES = ("EMEP 95% CI", "IPCC default range", "Factor of 3")
FRACTION_TYPES = ("Fraction of PM2.5", "Profile share", "Profile share, capped")

for p in (MASTER, GEN, LIT):
    lock = os.path.join(os.path.dirname(p), "~$" + os.path.basename(p))
    if os.path.exists(lock):
        raise SystemExit("Close %s in Excel first (lock file found)." % os.path.basename(p))
    if os.path.exists(OUT):
        lock_out = os.path.join(HERE, "~$" + os.path.basename(OUT))
        if os.path.exists(lock_out):
            raise SystemExit("Close the uncertainty workbook in Excel first.")


def sha16(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()[:16]


def close(a, b, rel=1e-9):
    return abs(a - b) <= rel * max(1.0, abs(a), abs(b))


# =================================================================== read inputs (cached values)
mwb = openpyxl.load_workbook(MASTER, data_only=True, read_only=True)
ACT = []
for r in mwb["Activity"].iter_rows(min_row=3, values_only=True):
    if r[0] and str(r[0]).startswith("R"):
        src = str(r[9] or "")
        gj = float(r[13] or 0.0)
        if gj <= 0:
            cls = "None"
        elif src.startswith("Metered"):
            cls = "Metered"
        elif src.startswith(("BPDB FY2020-21 efficiency", "BPDB REB efficiency", "Tech median efficiency")):
            cls = "Estimated"
        else:
            raise SystemExit("Unknown fuel source for %s: %s" % (r[0], src))
        ACT.append(dict(cid=str(r[0]), plant=str(r[1]), tech=str(r[2]), src=src, gj=gj, cls=cls))
assert len(ACT) == 169, len(ACT)
assert all(a["tech"] in TECHS for a in ACT)

EFM = {}
for sheet, s in (("EF_Lit", "Lit"), ("EF_Gen", "Gen")):
    for r in mwb[sheet].iter_rows(min_row=3, values_only=True):
        if r[1] in TECHS and r[2] in SPECIES:
            EFM[(s, r[1], r[2])] = dict(c=float(r[3]), lo=float(r[4]), hi=float(r[5]), unit=str(r[6]), status=str(r[7]))
assert len(EFM) == 216, len(EFM)

SUMMARY = {}
for r in mwb["Summary"].iter_rows(min_row=1, max_row=20, values_only=True):
    if r[0] in SPECIES and isinstance(r[2], (int, float)) and r[0] not in [k[1] for k in SUMMARY]:
        SUMMARY[("Lit", r[0])] = (float(r[2]), float(r[3]), float(r[4]))
        SUMMARY[("Gen", r[0])] = (float(r[5]), float(r[6]), float(r[7]))
assert len(SUMMARY) == 24, len(SUMMARY)

gwb = openpyxl.load_workbook(GEN, data_only=True, read_only=True)
GEN_RT, GEN_FR, GEN_V = {}, {}, {}
for r in gwb["EF_table"].iter_rows(min_row=4, values_only=True):
    if r[1] in TECHS and r[5] in SPECIES:
        k = (r[1], r[5])
        GEN_V[k] = (float(r[6]), float(r[7]), float(r[8]))
        GEN_RT[k] = str(r[13])
        GEN_FR[k] = tuple(None if v is None else float(v) for v in (r[10], r[11], r[12]))
assert len(GEN_V) == 99, len(GEN_V)
for t in TECHS:   # Pb was added in the master from EMEP/EEA 2023 1.A.1 tables (95 % CI as printed)
    GEN_RT[(t, "Pb")] = "EMEP 95% CI"
    assert EFM[("Gen", t, "Pb")]["status"].startswith("Added for Pb: EMEP/EEA 2023"), t

lwb = openpyxl.load_workbook(LIT, data_only=True, read_only=True)
LIT_ST, LIT_V = {}, {}
for r in lwb["EF_selected"].iter_rows(min_row=4, values_only=True):
    if r[1] in TECHS and r[4] in SPECIES:
        LIT_V[(r[1], r[4])] = (float(r[6]), float(r[7]), float(r[8]))
        LIT_ST[(r[1], r[4])] = str(r[12])
assert len(LIT_V) == 108, len(LIT_V)

# the master must carry exactly the values of the two EF workbooks
for (t, sp), v in GEN_V.items():
    m = EFM[("Gen", t, sp)]
    assert all(close(a, b) for a, b in zip(v, (m["c"], m["lo"], m["hi"]))), ("Gen", t, sp, v, m)
for (t, sp), v in LIT_V.items():
    m = EFM[("Lit", t, sp)]
    assert all(close(a, b) for a, b in zip(v, (m["c"], m["lo"], m["hi"]))), ("Lit", t, sp, v, m)
print("master factors equal the EF workbooks: 216 rows")

# =================================================================== BC and OC as fractions of PM2.5
# Both factor workbooks give BC and OC as a fraction of PM2.5 times the PM2.5 factor, and scale BC and OC down
# together when their fractions add to more than 1 (D2 high case). The unscaled fractions are recovered here and
# the scaling is repeated in every draw. Each recovered triplet must reproduce the master BC and OC factors.
LITV = {}
for r in lwb["Lit_Values"].iter_rows(min_row=4, values_only=True):
    if r[0] and r[1] in TECHS and r[2] in ("BC", "OC") and str(r[20]).upper() == "Y" and r[19] == "fraction of PM2.5":
        LITV.setdefault((r[1], r[2]), []).append((float(r[17]), float(r[18])))

FRAC, SCALED = {}, set()
for s in SETS:
    for t in TECHS:
        pm = EFM[(s, t, "PM2.5")]
        if EFM[(s, t, "BC")]["c"] == 0 and EFM[(s, t, "OC")]["c"] == 0:
            continue
        f = {}
        for sp in ("BC", "OC"):
            e = EFM[(s, t, sp)]
            if e["hi"] == 0:                     # not applicable / not estimated (gas boilers and turbines, General BC)
                flo_, fc_, fhi_ = 0.0, 0.0, 0.0
            elif s == "Gen":
                assert GEN_RT[(t, sp)] in FRACTION_TYPES, (t, sp, GEN_RT[(t, sp)])
                fc_, flo_, fhi_ = GEN_FR[(t, sp)]
            else:
                flo_, fc_, fhi_ = e["lo"] / pm["lo"], e["c"] / pm["c"], e["hi"] / pm["hi"]
            f[sp] = [flo_, fc_, fhi_]
        if s == "Lit" and close(f["BC"][2] + f["OC"][2], 1.0, 1e-6):
            # high case was scaled in the Literature workbook: unscaled BC high = largest included literature fraction
            bc_hi = max(v[1] for v in LITV[(t, "BC")])
            ratio = f["OC"][2] / f["BC"][2]
            f["BC"][2], f["OC"][2] = bc_hi, bc_hi * ratio
            assert any(close(f["OC"][2], v[1], 1e-6) for v in LITV[(t, "OC")]), (t, f)
        for k in range(3):
            if f["BC"][k] + f["OC"][k] > 1 + 1e-9:
                SCALED.add((s, t))
        for k, key in enumerate(("lo", "c", "hi")):
            tot = f["BC"][k] + f["OC"][k]
            sc = 1.0 / tot if tot > 1 else 1.0
            for sp in ("BC", "OC"):
                assert close(f[sp][k] * sc * pm[key], EFM[(s, t, sp)][key], 1e-6), (s, t, sp, key)
        for sp in ("BC", "OC"):
            assert f[sp][0] <= f[sp][1] + 1e-12 <= f[sp][2] + 2e-12, (s, t, sp, f[sp])
            FRAC[(s, t, sp)] = tuple(f[sp])
print("BC/OC fractions reproduce the master factors; scaled high cases:", sorted(SCALED))

# =================================================================== distributions
DIST = {}   # (set, tech, species) -> dict(dist, basis, sl, sh, frac(lo,c,hi), note)


def ci_shape(c, lo, hi):
    """Hybrid rule (D2) for a 95 % interval: split normal if near-symmetric, else two-piece lognormal."""
    if c > lo and hi > c:
        ratio = (hi - c) / (c - lo)
        if SYM_LO <= ratio <= SYM_HI:
            return "Normal (split)", (c - lo) / Z, (hi - c) / Z
    if lo <= 0:
        return "Triangular", None, None
    return "Lognormal (two-piece)", np.log(c / lo) / Z, np.log(hi / c) / Z


for s in SETS:
    for t in TECHS:
        for sp in SPECIES:
            e = EFM[(s, t, sp)]
            c, lo, hi = e["c"], e["lo"], e["hi"]
            assert lo <= c <= hi, (s, t, sp)
            d = dict(dist=None, basis="", sl=None, sh=None, frac=None, note="")
            # range basis
            if s == "Gen":
                basis = GEN_RT[(t, sp)]
            else:
                st = LIT_ST[(t, sp)]
                gv = EFM[("Gen", t, sp)]
                if st == "Fallback" and all(close(a, b) for a, b in zip((c, lo, hi), (gv["c"], gv["lo"], gv["hi"]))):
                    basis = GEN_RT[(t, sp)]
                    d["note"] = "Fallback equal to the General value: General range type used"
                else:
                    basis = "Literature range (%s)" % st
            d["basis"] = basis
            if sp in ("BC", "OC") and c > 0:
                d["frac"] = FRAC[(s, t, sp)]
                flo_, fc_, fhi_ = d["frac"]
                d["dist"] = "Fraction of PM2.5 (constant)" if close(flo_, fhi_) else "Fraction of PM2.5 (triangular)"
                if (s, t) in SCALED:
                    d["note"] = ("High fraction %.4f before scaling: BC and OC are scaled together when BC + OC > PM2.5, "
                                 "as in the factor workbook" % fhi_)
            elif close(lo, hi) and close(lo, c):
                d["dist"] = "Constant"
            elif basis in CI_TYPES:
                d["dist"], d["sl"], d["sh"] = ci_shape(c, lo, hi)
            elif basis.startswith("EMEP 95% CI (low set to 0)") or basis in ("Scenario bounds", "Technology span") \
                    or basis.startswith("Literature range"):
                d["dist"] = "Triangular"
            else:
                raise SystemExit("No distribution rule for %s %s %s: %s" % (s, t, sp, basis))
            DIST[(s, t, sp)] = d

count = {}
for d in DIST.values():
    count[d["dist"]] = count.get(d["dist"], 0) + 1
print("distributions:", count)

# Sensitivity S1: every triangular factor (min-max span) read instead as a 95 % interval under the hybrid rule,
# so the chosen central is the median. BC/OC fractions are unchanged.
DIST_S1 = {}
for k, d in DIST.items():
    d1 = dict(d)
    if d["dist"] == "Triangular":
        e = EFM[k]
        d1["dist"], d1["sl"], d1["sh"] = ci_shape(e["c"], e["lo"], e["hi"])
    DIST_S1[k] = d1
print("S1 changes", sum(DIST_S1[k]["dist"] != DIST[k]["dist"] for k in DIST), "factors")


def tri_ppf(u, a, c, b):
    if b <= a:
        return np.full_like(u, c)
    fc = (c - a) / (b - a)
    lo_branch = a + np.sqrt(np.clip(u, 0, fc) * (b - a) * (c - a))
    hi_branch = b - np.sqrt(np.clip(1 - u, 0, 1 - fc) * (b - a) * (b - c))
    return np.where(u < fc, lo_branch, hi_branch)


def draw_value(d, e, u):
    """Inverse CDF of one factor; returns (values, n_clipped_at_zero)."""
    c, lo, hi = e["c"], e["lo"], e["hi"]
    if d["dist"] == "Constant":
        return np.full_like(u, c), 0
    if d["dist"] == "Triangular":
        return tri_ppf(u, lo, c, hi), 0
    z = norm.ppf(u)
    if d["dist"] == "Normal (split)":
        x = c + np.where(z < 0, d["sl"], d["sh"]) * z
        n0 = int((x < 0).sum())
        return np.maximum(x, 0.0), n0
    if d["dist"] == "Lognormal (two-piece)":
        return c * np.exp(np.where(z < 0, d["sl"], d["sh"]) * z), 0
    raise ValueError(d["dist"])


# activity structure
GJ = np.array([a["gj"] for a in ACT])
TIDX = np.array([TECHS.index(a["tech"]) for a in ACT])
MET = np.array([a["cls"] == "Metered" for a in ACT])
EST = np.array([a["cls"] == "Estimated" for a in ACT])
IND = np.zeros((len(ACT), len(TECHS)))
IND[np.arange(len(ACT)), TIDX] = 1.0
GJ_T = GJ @ IND
GJ_MET_T = (GJ * MET) @ IND
GJ_EST_T = (GJ * EST) @ IND
met_rows = np.where(MET)[0]
print("fuel energy PJ: total %.1f, metered %.1f, estimated %.1f" % (GJ.sum() / 1e6, GJ[MET].sum() / 1e6, GJ[EST].sum() / 1e6))


def run(seed, dist=DIST, n=N_DRAWS, keep=False):
    rng = np.random.default_rng(seed)
    # activity: metered rows independent; estimated rows share one draw (D1)
    m_met = 1.0 + (U_MET / 100.0 / Z) * rng.standard_normal((n, met_rows.size))
    m_est = 1.0 + (U_EST / 100.0 / Z) * rng.standard_normal(n)
    a_met_t = (m_met * GJ[met_rows]) @ IND[met_rows]           # (n, 9)
    a_t = a_met_t + m_est[:, None] * GJ_EST_T[None, :]
    a_met_dev = a_met_t - GJ_MET_T[None, :]
    out = {"cap_pm": {}, "cap_bcoc": {}, "clip0": {}}
    X = {}
    for s in SETS:
        clip = 0
        for t in TECHS:
            u_pm = rng.random(n)                                   # PM10 and PM2.5 share one quantile
            for sp in SPECIES:
                if sp in ("BC", "OC"):
                    continue
                u = u_pm if sp in ("PM10", "PM2.5") else rng.random(n)
                x, n0 = draw_value(dist[(s, t, sp)], EFM[(s, t, sp)], u)
                X[(s, t, sp)] = x
                clip += n0
            pm10, pm25 = X[(s, t, "PM10")], X[(s, t, "PM2.5")]
            over = pm25 > pm10
            out["cap_pm"][(s, t)] = int(over.sum())
            X[(s, t, "PM2.5")] = np.minimum(pm25, pm10)
            fr = {}
            for sp in ("BC", "OC"):
                d = dist[(s, t, sp)]
                fr[sp] = None if d["frac"] is None else tri_ppf(rng.random(n), *d["frac"])
            if fr["BC"] is not None and fr["OC"] is not None:
                ftot = fr["BC"] + fr["OC"]
                sc = np.where(ftot > 1.0, 1.0 / ftot, 1.0)      # same rule as the factor workbooks
                out["cap_bcoc"][(s, t)] = int((ftot > 1.0).sum())
            else:
                sc = 1.0
                out["cap_bcoc"][(s, t)] = 0
            for sp in ("BC", "OC"):
                if fr[sp] is None:
                    X[(s, t, sp)] = np.full(n, EFM[(s, t, sp)]["c"])
                else:
                    X[(s, t, sp)] = fr[sp] * sc * X[(s, t, "PM2.5")]
        out["clip0"][s] = clip
    tot, bytech, contrib = {}, {}, {}
    for s in SETS:
        for sp in SPECIES:
            ef = np.column_stack([X[(s, t, sp)] for t in TECHS])   # (n, 9)
            e_t = ef * a_t / 1e6
            tot[(s, sp)] = e_t.sum(axis=1)
            if keep:
                bytech[(s, sp)] = np.percentile(e_t, (2.5, 50.0, 97.5), axis=0)
                y = rankdata(tot[(s, sp)])
                inputs = [ef[:, i] for i in range(len(TECHS))]
                inputs.append((ef * a_met_dev).sum(axis=1))
                inputs.append(m_est)
                r2 = []
                for v in inputs:
                    if np.ptp(v) == 0:
                        r2.append(0.0)
                    else:
                        r = np.corrcoef(y, rankdata(v))[0, 1]
                        r2.append(r * r)
                ssum = sum(r2)
                contrib[(s, sp)] = [100.0 * v / ssum if ssum > 0 else 0.0 for v in r2]
    out.update(tot=tot, bytech=bytech, contrib=contrib)
    return out


# central run: every input at its central value must reproduce the master best totals
central_dev = 0.0
for s in SETS:
    for sp in SPECIES:
        e = sum(EFM[(s, t, sp)]["c"] * GJ_T[i] for i, t in enumerate(TECHS)) / 1e6
        best = SUMMARY[(s, sp)][0]
        central_dev = max(central_dev, abs(e / best - 1))
assert central_dev < 1e-9, central_dev
print("central run reproduces the master best totals (max rel. diff %.1e)" % central_dev)

R1 = run(SEED_MAIN, keep=True)
R2 = run(SEED_CHECK)
RS = run(SEED_MAIN, dist=DIST_S1)
PCT = (2.5, 50.0, 97.5)
STATS = {}
for s in SETS:
    for sp in SPECIES:
        x = R1["tot"][(s, sp)]
        p = np.percentile(x, PCT)
        p2 = np.percentile(R2["tot"][(s, sp)], PCT)
        STATS[(s, sp)] = dict(mean=float(x.mean()), p025=float(p[0]), p50=float(p[1]), p975=float(p[2]),
                              p025_2=float(p2[0]), p975_2=float(p2[2]),
                              s1=tuple(float(v) for v in np.percentile(RS["tot"][(s, sp)], PCT)), s1_mean=float(RS["tot"][(s, sp)].mean()),
                              cap_pm=sum(v for (ss, t), v in R1["cap_pm"].items() if ss == s) if sp in ("PM2.5",) else 0,
                              cap_bcoc=sum(v for (ss, t), v in R1["cap_bcoc"].items() if ss == s) if sp in ("OC",) else 0)
worst_shift = 0.0
for s in SETS:
    for sp in SPECIES:
        st = STATS[(s, sp)]
        best = SUMMARY[(s, sp)][0]
        shift = max(abs(st["p025_2"] - st["p025"]), abs(st["p975_2"] - st["p975"])) / (st["p975"] - st["p025"]) * 100
        worst_shift = max(worst_shift, shift)
        print("%-3s %-6s best %14.1f  95%%: %+7.1f%% / %+8.1f%%  mean/best %.3f  shift %.2f %% of width | S1 %+7.1f%% / %+8.1f%%" % (
            s, sp, best, (st["p025"] / best - 1) * 100, (st["p975"] / best - 1) * 100, st["mean"] / best, shift,
            (st["s1"][0] / best - 1) * 100, (st["s1"][2] / best - 1) * 100))
print("largest seed-to-seed shift of a 95 %% bound: %.2f %% of the interval width" % worst_shift)
print("capped draws: PM2.5>PM10 %s; BC+OC scaled %s; normal clipped at 0 %s" % (
    {k: v for k, v in R1["cap_pm"].items() if v}, {k: v for k, v in R1["cap_bcoc"].items() if v}, R1["clip0"]))

BYTECH = {}
for s in SETS:
    for sp in SPECIES:
        p = R1["bytech"][(s, sp)]
        for i, t in enumerate(TECHS):
            BYTECH[(s, sp, t)] = (float(p[0, i]), float(p[1, i]), float(p[2, i]))

# =================================================================== workbook
F_IN = Font(name="Arial", size=10, color="0000FF")
F_FX = Font(name="Arial", size=10, color="000000")
F_LK = Font(name="Arial", size=10, color="008000")
F_TX = Font(name="Arial", size=10)
F_HD = Font(name="Arial", size=10, bold=True)
F_TI = Font(name="Arial", size=12, bold=True)
FILL = PatternFill("solid", fgColor="D9D9D9")
WRAP = Alignment(wrap_text=True, vertical="top")

wb = openpyxl.Workbook()
wb.properties.creator = "Yeamin Rabbany"   # file author shown in Excel (16 Dec 2026)


def sheet(name, title, note=""):
    ws = wb.create_sheet(name)
    ws["A1"] = title
    ws["A1"].font = F_TI
    if note:
        ws["A2"] = note
        ws["A2"].font = F_TX
    return ws


def header(ws, row, names, widths=None):
    for i, h in enumerate(names, 1):
        c = ws.cell(row=row, column=i, value=h)
        c.font = F_HD
        c.fill = FILL
        c.alignment = WRAP
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = ws.cell(row=row + 1, column=1)


def put(ws, row, col, value, font=F_TX, fmt=None):
    c = ws.cell(row=row, column=col, value=value)
    c.font = font
    if fmt:
        c.number_format = fmt
    return c


wb.remove(wb.active)
now = datetime.datetime.now().strftime("%d %b %Y %H:%M")
m_saved = datetime.datetime.fromtimestamp(os.path.getmtime(MASTER)).strftime("%d %b %Y %H:%M")

# ---------------- README
ws = sheet("README", "Uncertainty of the Bangladesh power-sector inventory, FY2021-22 (v2.1)")
lines = [
    "Purpose: 95 % confidence intervals for the national emissions of 12 species under both emission factor sets, "
    "with activity and emission factor uncertainty combined. No emission factor, activity value or best estimate is changed.",
    "Method: IPCC 2006 Vol. 1 Ch. 3 Approach 2 (Monte Carlo, %d draws, seed %d) as the main result; Approach 1 "
    "(error propagation, Eq. 3.1-3.7 with the Frey correction for U > 100 %%) as live formulas for comparison. "
    "EMEP/EEA Guidebook 2023 Part A Ch. 5 is followed for the expression (2.5th to 97.5th percentile) and the default shapes." % (N_DRAWS, SEED_MAIN),
    "Activity (project decision D1): metered fuel +/-2 % per plant row, independent; estimated fuel (private plants, REB, "
    "tech-median rows) +/-10 %, one shared draw. Source: IPCC 2006 Vol. 2 Table 2.15, upper ends for less developed statistical systems.",
    "Emission factors (D2): 95 % intervals as printed (EMEP 95 % CI, IPCC default range, factor of 3) are a split normal when "
    "near-symmetric (upper/lower half-range ratio 0.8-1.25) and a two-piece lognormal otherwise, so the 2.5th and 97.5th "
    "percentiles equal the printed low and high. Min-max spans (Literature set, scenario bounds, technology span, CI with "
    "the low set to 0) are triangular (low, central, high).",
    "Correlation: one draw per set, technology and species, shared by every plant row of that technology. PM10 and PM2.5 "
    "of a technology share one quantile (PM2.5 capped at PM10); BC and OC are drawn fractions of the drawn PM2.5, scaled together "
    "when they add to more than 1, the rule both factor workbooks use for the D2 high case. "
    "The same activity draws feed both sets.",
    "Sensitivity S1 (sheet Sensitivity): every min-max span is read instead as a 95 % interval under the same hybrid rule, "
    "so the chosen central becomes the median. Same seed and draws. It shows how much the Literature-set intervals depend on "
    "reading a literature span as triangular when the chosen central sits near one end of it.",
    "Sheets: Inputs (settings and decisions), EF_Dist (factor distributions), Rows (plant rows and best emissions as formulas), "
    "Approach1 (formulas), MC_Results and MC_byTech (Monte Carlo output, typed), Contribution (share of variance), "
    "Compare (old low/high cases, Monte Carlo, Approach 1), Sensitivity (S1), QC (Overall must read ALL OK).",
    "Colour code: blue = typed input or value computed in Python; black = formula; green = formula reading another sheet.",
    "Built %s from %s (saved %s, SHA-256 %s). Rebuild: python -I 07_Uncertainty\\build_uncertainty_FY2021-22.py, "
    "recalculate in Excel, then python -I 07_Uncertainty\\check_uncertainty_FY2021-22.py." % (
        now, os.path.relpath(MASTER, ROOT), m_saved, sha16(MASTER)),
]
for i, t in enumerate(lines, 3):
    c = put(ws, i, 1, t)
    c.alignment = WRAP
    ws.row_dimensions[i].height = 42
ws.column_dimensions["A"].width = 150

# ---------------- Inputs
ws = sheet("Inputs", "Inputs: settings, sources and project decisions")
header(ws, 3, ["Key", "Parameter", "Central", "Low", "High", "Unit", "Source / note"], [16, 52, 14, 10, 10, 10, 110])
INP = [
    ("n_draws", "Monte Carlo draws", N_DRAWS, None, None, "draws", "IPCC 2006 Vol. 1 Ch. 3, 3.2.3.2; convergence checked with a second seed (QC)"),
    ("seed_main", "Random seed, main run", SEED_MAIN, None, None, "-", "numpy default_rng"),
    ("seed_check", "Random seed, convergence run", SEED_CHECK, None, None, "-", "numpy default_rng"),
    ("u_met", "Activity uncertainty, metered fuel (95 % half-range)", U_MET, 1, 2, "%", "IPCC 2006 Vol. 2 Ch. 2 Table 2.15, main activity electricity, less developed statistical systems, surveys 1-2 %; upper end (D1)"),
    ("u_est", "Activity uncertainty, estimated fuel (95 % half-range)", U_EST, 5, 10, "%", "Table 2.15, extrapolation 5-10 %; upper end; one draw shared by all estimated rows (D1)"),
    ("sym_lo", "Near-symmetric band, lower ratio", SYM_LO, None, None, "ratio", "Upper half-range / lower half-range (D2)"),
    ("sym_hi", "Near-symmetric band, upper ratio", SYM_HI, None, None, "ratio", "(D2)"),
    ("z", "Standard normal 97.5th percentile", Z, None, None, "-", "IPCC 2006 Vol. 1 Eq. 3.7"),
    ("master", "Master workbook read (cached values)", os.path.relpath(MASTER, ROOT), None, None, "file", "Saved %s; SHA-256 %s" % (m_saved, sha16(MASTER))),
    ("ef_gen", "General EF workbook (range types)", os.path.relpath(GEN, ROOT), None, None, "file", "SHA-256 %s" % sha16(GEN)),
    ("ef_lit", "Literature EF workbook (status)", os.path.relpath(LIT, ROOT), None, None, "file", "SHA-256 %s" % sha16(LIT)),
    ("central_dev", "Python central run vs master best, max relative difference", central_dev, None, None, "-", "Must be below 1e-9 (QC)"),
]
for i, row in enumerate(INP, 4):
    for j, v in enumerate(row, 1):
        put(ws, i, j, v, F_IN if j in (3, 4, 5) and v is not None else F_TX)
DEC_ROW = 4 + len(INP) + 1
put(ws, DEC_ROW, 1, "Project decisions", F_HD)
DECS = [
    ("D1", "Activity: metered +/-2 %, estimated +/-10 % (IPCC Table 2.15 upper ends); estimated-fuel error shared by all estimated rows"),
    ("D2", "Factor shapes by range type; hybrid rule for 95 % intervals (split normal if ratio 0.8-1.25, else two-piece lognormal), triangular for min-max spans"),
    ("D3", "Literature and General sets reported separately; the gap between them is discussed as method uncertainty"),
    ("D4", "Outputs: this workbook, report Section 9.1, the corrected Chapter 9 line and one Executive Summary sentence"),
]
for i, (k, t) in enumerate(DECS, DEC_ROW + 1):
    put(ws, i, 1, k)
    put(ws, i, 2, t)
    put(ws, i, 7, "Project decision, 15 Dec 2026")
IN = {row[0]: "Inputs!$C$%d" % (4 + i) for i, row in enumerate(INP)}

# ---------------- EF_Dist
ws = sheet("EF_Dist", "Emission factor distributions (central, low and high as used in the master, g/GJ NCV; Pb mg/GJ)")
header(ws, 3, ["key", "Set", "Tech ID", "Pollutant", "Central", "Low", "High", "Unit", "Range basis", "Distribution",
               "Upper/lower half-range ratio", "Sigma below", "Sigma above", "Fraction of PM2.5, central", "Fraction low",
               "Fraction high", "Check", "Note", "Distribution in sensitivity S1"],
       [14, 6, 7, 9, 12, 12, 12, 11, 30, 26, 12, 11, 11, 12, 11, 11, 8, 50, 26])
EFROW = {}
r = 4
for s in SETS:
    for t in TECHS:
        for sp in SPECIES:
            e, d = EFM[(s, t, sp)], DIST[(s, t, sp)]
            EFROW[(s, t, sp)] = r
            put(ws, r, 1, "%s|%s|%s" % (s, t, sp))
            put(ws, r, 2, s)
            put(ws, r, 3, t)
            put(ws, r, 4, sp)
            put(ws, r, 5, e["c"], F_IN, "0.0000")
            put(ws, r, 6, e["lo"], F_IN, "0.0000")
            put(ws, r, 7, e["hi"], F_IN, "0.0000")
            put(ws, r, 8, e["unit"])
            put(ws, r, 9, d["basis"], F_IN)
            put(ws, r, 10, d["dist"], F_IN)
            put(ws, r, 11, "=IF(AND(E{0}>F{0},G{0}>E{0}),(G{0}-E{0})/(E{0}-F{0}),\"\")".format(r), F_FX, "0.000")
            put(ws, r, 12, "=IF(J{0}=\"Lognormal (two-piece)\",IF(F{0}>0,LN(E{0}/F{0})/{1},\"\"),IF(J{0}=\"Normal (split)\",(E{0}-F{0})/{1},\"\"))".format(r, IN["z"]), F_LK, "0.0000")
            put(ws, r, 13, "=IF(J{0}=\"Lognormal (two-piece)\",LN(G{0}/E{0})/{1},IF(J{0}=\"Normal (split)\",(G{0}-E{0})/{1},\"\"))".format(r, IN["z"]), F_LK, "0.0000")
            if d["frac"] is not None:
                put(ws, r, 14, d["frac"][1], F_IN, "0.0000")
                put(ws, r, 15, d["frac"][0], F_IN, "0.0000")
                put(ws, r, 16, d["frac"][2], F_IN, "0.0000")
            put(ws, r, 17, ("=IF(AND(F{0}<=E{0},E{0}<=G{0}),IF(OR(J{0}=\"Normal (split)\",J{0}=\"Lognormal (two-piece)\"),"
                            "IF(K{0}=\"\",IF(J{0}=\"Lognormal (two-piece)\",\"OK\",\"CHECK\"),"
                            "IF(AND(K{0}>={1},K{0}<={2})=(J{0}=\"Normal (split)\"),\"OK\",\"CHECK\")),\"OK\"),\"CHECK\")").format(
                r, IN["sym_lo"], IN["sym_hi"]), F_LK)
            put(ws, r, 18, d["note"])
            put(ws, r, 19, DIST_S1[(s, t, sp)]["dist"], F_IN)
            r += 1
EF_LAST = r - 1
assert EF_LAST == 219

# ---------------- Rows
ws = sheet("Rows", "Plant rows: fuel energy (from the master Activity sheet) and best emissions as formulas (t; Pb kg)")
cols = ["calc_id", "Plant", "Tech ID", "Fuel source (master)", "Activity class", "Fuel energy (GJ, NCV)"]
EMCOL = {}
for s in SETS:
    for sp in SPECIES:
        EMCOL[(s, sp)] = len(cols) + 1
        cols.append("%s %s (%s)" % (s, sp, UNIT[sp]))
header(ws, 3, cols, [8, 40, 7, 30, 11, 14] + [12] * 24)
R0, R1_ = 4, 4 + len(ACT) - 1
for i, a in enumerate(ACT):
    rr = R0 + i
    put(ws, rr, 1, a["cid"])
    put(ws, rr, 2, a["plant"])
    put(ws, rr, 3, a["tech"])
    put(ws, rr, 4, a["src"], F_IN)
    put(ws, rr, 5, "=IF(F{0}<=0,\"None\",IF(LEFT(D{0},7)=\"Metered\",\"Metered\",\"Estimated\"))".format(rr), F_FX)
    put(ws, rr, 6, a["gj"], F_IN, "#,##0")
    for (s, sp), cc in EMCOL.items():
        put(ws, rr, cc, "=$F{0}*INDEX(EF_Dist!$E$4:$E${1},MATCH(\"{2}|\"&$C{0}&\"|{3}\",EF_Dist!$A$4:$A${1},0))/1000000".format(
            rr, EF_LAST, s, sp), F_LK, "#,##0.000")
TOT_ROW = R1_ + 2
put(ws, TOT_ROW, 2, "Total", F_HD)
put(ws, TOT_ROW, 6, "=SUM(F{0}:F{1})".format(R0, R1_), F_FX, "#,##0")
for (s, sp), cc in EMCOL.items():
    L = get_column_letter(cc)
    put(ws, TOT_ROW, cc, "=SUM({0}{1}:{0}{2})".format(L, R0, R1_), F_FX, "#,##0.0")
EM_FIRST, EM_LAST = get_column_letter(min(EMCOL.values())), get_column_letter(max(EMCOL.values()))
EMR = "Rows!${0}${1}:${2}${3}".format(EM_FIRST, R0, EM_LAST, R1_)
TECHR = "Rows!$C${0}:$C${1}".format(R0, R1_)
CLSR = "Rows!$E${0}:$E${1}".format(R0, R1_)


def emidx(s, sp):
    return EMCOL[(s, sp)] - min(EMCOL.values()) + 1


# ---------------- Approach1
ws = sheet("Approach1", "Approach 1 (IPCC 2006 Vol. 1 Eq. 3.1-3.7): error propagation as a cross-check of the Monte Carlo",
           "U = 95 % half-range in % of the total. Factor terms are summed within a technology before squaring (one factor per technology); "
           "metered rows are independent; estimated rows share one error. Asymmetric factor ranges: the larger difference (IPCC p. 3.29).")
header(ws, 4, ["Set", "Species", "Unit", "Total (best)", "Factor term", "Metered activity term", "Estimated activity term",
               "U (%)", "Correction factor Fc (Eq. 3.3)", "U corrected (%)", "Note", "Geometric mean / mean (Eq. 3.5)",
               "Geometric SD (Eq. 3.6)", "Lower (%) (Eq. 3.7)", "Upper (%) (Eq. 3.7)", "Lower", "Upper"],
       [6, 8, 6, 14, 14, 14, 14, 9, 11, 11, 26, 12, 11, 10, 10, 14, 14])
A_DET0 = 33
A_DET1 = A_DET0 + len(SETS) * len(SPECIES) * len(TECHS) - 1
A_SUM = {}
r = 5
for s in SETS:
    for sp in SPECIES:
        A_SUM[(s, sp)] = r
        put(ws, r, 1, s)
        put(ws, r, 2, sp)
        put(ws, r, 3, UNIT[sp])
        rng_ = lambda col: "${0}${1}:${0}${2}".format(col, A_DET0, A_DET1)
        put(ws, r, 4, "=SUMIFS({0},{1},A{3},{2},B{3})".format(rng_("J"), rng_("A"), rng_("B"), r), F_FX, "#,##0.0")
        put(ws, r, 5, "=SUMIFS({0},{1},A{3},{2},B{3})".format(rng_("N"), rng_("A"), rng_("B"), r), F_FX, "0.000E+00")
        put(ws, r, 6, "={4}^2*SUMIFS({0},{1},A{3},{2},B{3})".format(rng_("M"), rng_("A"), rng_("B"), r, IN["u_met"]), F_LK, "0.000E+00")
        put(ws, r, 7, "=({4}*SUMIFS({0},{1},A{3},{2},B{3}))^2".format(rng_("L"), rng_("A"), rng_("B"), r, IN["u_est"]), F_LK, "0.000E+00")
        put(ws, r, 8, "=IF(D{0}=0,0,SQRT(E{0}+F{0}+G{0})/D{0})".format(r), F_FX, "0.0")
        put(ws, r, 9, "=IF(H{0}>100,((-0.72+1.0921*H{0}-0.00163*H{0}^2+0.0000111*H{0}^3)/H{0})^2,1)".format(r), F_FX, "0.000")
        put(ws, r, 10, "=H{0}*I{0}".format(r), F_FX, "0.0")
        put(ws, r, 11, "=IF(H{0}>230,\"U > 230 %: Approach 1 not applicable (IPCC Eq. 3.3)\",\"\")".format(r), F_FX)
        put(ws, r, 12, "=EXP(-0.5*LN(1+(J{0}/200)^2))".format(r), F_FX, "0.0000")
        put(ws, r, 13, "=EXP(SQRT(LN(1+(J{0}/200)^2)))".format(r), F_FX, "0.0000")
        put(ws, r, 14, "=IF(H{0}>230,\"\",(L{0}*EXP(-1.96*LN(M{0}))-1)*100)".format(r), F_FX, "0.0")
        put(ws, r, 15, "=IF(H{0}>230,\"\",(L{0}*EXP(1.96*LN(M{0}))-1)*100)".format(r), F_FX, "0.0")
        put(ws, r, 16, "=IF(H{0}>230,\"\",D{0}*(1+N{0}/100))".format(r), F_FX, "#,##0.0")
        put(ws, r, 17, "=IF(H{0}>230,\"\",D{0}*(1+O{0}/100))".format(r), F_FX, "#,##0.0")
        r += 1
put(ws, A_DET0 - 3, 1, "Detail by technology", F_HD)
header(ws, A_DET0 - 1, ["Set", "Species", "Tech ID", "Rows column", "key", "Central", "Low", "High", "U factor (%)",
                        "Emissions", "of which metered", "of which estimated", "Sum of squares, metered rows", "(U factor x emissions)^2"])
ws.freeze_panes = "A5"
r = A_DET0
for s in SETS:
    for sp in SPECIES:
        for t in TECHS:
            put(ws, r, 1, s)
            put(ws, r, 2, sp)
            put(ws, r, 3, t)
            put(ws, r, 4, emidx(s, sp), F_IN)
            put(ws, r, 5, "=A{0}&\"|\"&C{0}&\"|\"&B{0}".format(r), F_FX)
            for j, col in ((6, "E"), (7, "F"), (8, "G")):
                put(ws, r, j, "=INDEX(EF_Dist!${0}$4:${0}${1},MATCH($E{2},EF_Dist!$A$4:$A${1},0))".format(col, EF_LAST, r), F_LK, "0.0000")
            put(ws, r, 9, "=IF(F{0}=0,0,100*MAX(F{0}-G{0},H{0}-F{0})/F{0})".format(r), F_FX, "0.0")
            put(ws, r, 10, "=SUMIFS(INDEX({0},0,$D{1}),{2},$C{1})".format(EMR, r, TECHR), F_LK, "#,##0.0")
            put(ws, r, 11, "=SUMIFS(INDEX({0},0,$D{1}),{2},$C{1},{3},\"Metered\")".format(EMR, r, TECHR, CLSR), F_LK, "#,##0.0")
            put(ws, r, 12, "=SUMIFS(INDEX({0},0,$D{1}),{2},$C{1},{3},\"Estimated\")".format(EMR, r, TECHR, CLSR), F_LK, "#,##0.0")
            put(ws, r, 13, "=SUMPRODUCT(({2}=$C{1})*({3}=\"Metered\")*INDEX({0},0,$D{1})^2)".format(EMR, r, TECHR, CLSR), F_LK, "0.000E+00")
            put(ws, r, 14, "=(I{0}*J{0})^2".format(r), F_FX, "0.000E+00")
            r += 1
assert r - 1 == A_DET1

# ---------------- MC_Results
ws = sheet("MC_Results", "Monte Carlo results (IPCC Approach 2): national totals, %d draws, seed %d (t; Pb kg)" % (N_DRAWS, SEED_MAIN),
           "Blue = values written by build_uncertainty_FY2021-22.py; black/green = formulas. Percent columns are relative to the v2.1 best estimate.")
header(ws, 3, ["Set", "Species", "Unit", "Best (v2.1)", "MC mean", "MC median", "MC 2.5th percentile", "MC 97.5th percentile",
               "Lower (%)", "Upper (%)", "Mean / best", "Median / best", "Seed 2: 2.5th", "Seed 2: 97.5th",
               "Seed shift, lower (pp)", "Seed shift, upper (pp)", "Draws capped PM2.5 > PM10", "Draws with BC + OC scaled to PM2.5",
               "Master best (Summary sheet, typed)", "Rows total / master - 1", "Largest seed shift / interval width (%)"],
       [6, 8, 6, 14, 14, 14, 14, 14, 9, 9, 9, 9, 14, 14, 10, 10, 11, 11, 14, 12, 12])
MCROW = {}
r = 4
for s in SETS:
    for sp in SPECIES:
        MCROW[(s, sp)] = r
        st = STATS[(s, sp)]
        put(ws, r, 1, s)
        put(ws, r, 2, sp)
        put(ws, r, 3, UNIT[sp])
        put(ws, r, 4, "=Rows!{0}{1}".format(get_column_letter(EMCOL[(s, sp)]), TOT_ROW), F_LK, "#,##0.0")
        for j, k in ((5, "mean"), (6, "p50"), (7, "p025"), (8, "p975"), (13, "p025_2"), (14, "p975_2")):
            put(ws, r, j, st[k], F_IN, "#,##0.0")
        put(ws, r, 9, "=(G{0}/D{0}-1)*100".format(r), F_FX, "+0.0;-0.0")
        put(ws, r, 10, "=(H{0}/D{0}-1)*100".format(r), F_FX, "+0.0;-0.0")
        put(ws, r, 11, "=E{0}/D{0}".format(r), F_FX, "0.000")
        put(ws, r, 12, "=F{0}/D{0}".format(r), F_FX, "0.000")
        put(ws, r, 15, "=ABS(M{0}-G{0})/D{0}*100".format(r), F_FX, "0.00")
        put(ws, r, 16, "=ABS(N{0}-H{0})/D{0}*100".format(r), F_FX, "0.00")
        put(ws, r, 17, st["cap_pm"], F_IN, "#,##0")
        put(ws, r, 18, st["cap_bcoc"], F_IN, "#,##0")
        put(ws, r, 19, SUMMARY[(s, sp)][0], F_IN, "#,##0.0")
        put(ws, r, 20, "=D{0}/S{0}-1".format(r), F_FX, "0.0E+00")
        put(ws, r, 21, "=MAX(ABS(M{0}-G{0}),ABS(N{0}-H{0}))/(H{0}-G{0})*100".format(r), F_FX, "0.00")
        r += 1
MC_LAST = r - 1

# ---------------- MC_byTech
ws = sheet("MC_byTech", "Monte Carlo results by technology (t; Pb kg)")
header(ws, 3, ["Set", "Species", "Tech ID", "Best (v2.1)", "MC 2.5th percentile", "MC median", "MC 97.5th percentile",
               "Lower (%)", "Upper (%)", "Rows column"], [6, 8, 7, 14, 14, 14, 14, 9, 9, 8])
r = 4
for s in SETS:
    for sp in SPECIES:
        for t in TECHS:
            p = BYTECH[(s, sp, t)]
            put(ws, r, 1, s)
            put(ws, r, 2, sp)
            put(ws, r, 3, t)
            put(ws, r, 10, emidx(s, sp), F_IN)
            put(ws, r, 4, "=SUMIFS(INDEX({0},0,$J{1}),{2},$C{1})".format(EMR, r, TECHR), F_LK, "#,##0.0")
            for j, v in ((5, p[0]), (6, p[1]), (7, p[2])):
                put(ws, r, j, v, F_IN, "#,##0.0")
            put(ws, r, 8, "=IF(D{0}=0,\"\",(E{0}/D{0}-1)*100)".format(r), F_FX, "+0.0;-0.0")
            put(ws, r, 9, "=IF(D{0}=0,\"\",(G{0}/D{0}-1)*100)".format(r), F_FX, "+0.0;-0.0")
            r += 1

# ---------------- Contribution
ws = sheet("Contribution", "Contribution to variance of the national total (squared Spearman rank correlation, normalised to 100 %)",
           "Approximate, as IPCC 2006 Vol. 1 section 3.7.4 notes for Monte Carlo. 'Metered activity' groups the independent errors of all metered rows.")
names = ["EF " + t for t in TECHS] + ["Metered activity", "Estimated activity (shared)"]
header(ws, 3, ["Set", "Species"] + names + ["Largest", "Its share (%)"], [6, 8] + [9] * 9 + [11, 13, 24, 10])
r = 4
for s in SETS:
    for sp in SPECIES:
        put(ws, r, 1, s)
        put(ws, r, 2, sp)
        for j, v in enumerate(R1["contrib"][(s, sp)], 3):
            put(ws, r, j, v, F_IN, "0.0")
        put(ws, r, 14, "=INDEX($C$3:$M$3,MATCH(MAX(C{0}:M{0}),C{0}:M{0},0))".format(r), F_FX)
        put(ws, r, 15, "=MAX(C{0}:M{0})".format(r), F_FX, "0.0")
        r += 1

# ---------------- Compare
ws = sheet("Compare", "Old low/high cases (all factors at their low or high together, master Summary) against the 95 % intervals")
header(ws, 3, ["Set", "Species", "Best (v2.1)", "Old low case", "Old high case", "Old low (%)", "Old high (%)",
               "Monte Carlo lower (%)", "Monte Carlo upper (%)", "Approach 1 lower (%)", "Approach 1 upper (%)",
               "Monte Carlo width / old width"], [6, 8, 14, 14, 14, 9, 9, 11, 11, 11, 11, 12])
r = 4
for s in SETS:
    for sp in SPECIES:
        m, a = MCROW[(s, sp)], A_SUM[(s, sp)]
        put(ws, r, 1, s)
        put(ws, r, 2, sp)
        put(ws, r, 3, "=MC_Results!D{0}".format(m), F_LK, "#,##0.0")
        put(ws, r, 4, SUMMARY[(s, sp)][1], F_IN, "#,##0.0")
        put(ws, r, 5, SUMMARY[(s, sp)][2], F_IN, "#,##0.0")
        put(ws, r, 6, "=(D{0}/C{0}-1)*100".format(r), F_FX, "+0.0;-0.0")
        put(ws, r, 7, "=(E{0}/C{0}-1)*100".format(r), F_FX, "+0.0;-0.0")
        put(ws, r, 8, "=MC_Results!I{0}".format(m), F_LK, "+0.0;-0.0")
        put(ws, r, 9, "=MC_Results!J{0}".format(m), F_LK, "+0.0;-0.0")
        put(ws, r, 10, "=IF(Approach1!N{0}=\"\",\"n/a\",Approach1!N{0})".format(a), F_LK, "+0.0;-0.0")
        put(ws, r, 11, "=IF(Approach1!O{0}=\"\",\"n/a\",Approach1!O{0})".format(a), F_LK, "+0.0;-0.0")
        put(ws, r, 12, "=(MC_Results!H{0}-MC_Results!G{0})/(E{1}-D{1})".format(m, r), F_LK, "0.00")
        r += 1

# ---------------- Sensitivity
ws = sheet("Sensitivity", "Sensitivity S1: min-max spans read as 95 % intervals (hybrid rule) instead of triangular",
           "Same seed (%d) and %d draws as the main run. Blue = values computed in Python." % (SEED_MAIN, N_DRAWS))
header(ws, 3, ["Set", "Species", "Best (v2.1)", "Main lower (%)", "Main upper (%)", "Main mean / best", "S1 2.5th percentile",
               "S1 97.5th percentile", "S1 mean", "S1 lower (%)", "S1 upper (%)", "S1 mean / best"],
       [6, 8, 14, 10, 10, 10, 14, 14, 14, 10, 10, 10])
r = 4
for s in SETS:
    for sp in SPECIES:
        m, st = MCROW[(s, sp)], STATS[(s, sp)]
        put(ws, r, 1, s)
        put(ws, r, 2, sp)
        put(ws, r, 3, "=MC_Results!D{0}".format(m), F_LK, "#,##0.0")
        put(ws, r, 4, "=MC_Results!I{0}".format(m), F_LK, "+0.0;-0.0")
        put(ws, r, 5, "=MC_Results!J{0}".format(m), F_LK, "+0.0;-0.0")
        put(ws, r, 6, "=MC_Results!K{0}".format(m), F_LK, "0.000")
        put(ws, r, 7, st["s1"][0], F_IN, "#,##0.0")
        put(ws, r, 8, st["s1"][2], F_IN, "#,##0.0")
        put(ws, r, 9, st["s1_mean"], F_IN, "#,##0.0")
        put(ws, r, 10, "=(G{0}/C{0}-1)*100".format(r), F_FX, "+0.0;-0.0")
        put(ws, r, 11, "=(H{0}/C{0}-1)*100".format(r), F_FX, "+0.0;-0.0")
        put(ws, r, 12, "=I{0}/C{0}".format(r), F_FX, "0.000")
        r += 1
SENS_LAST = r - 1

# ---------------- QC
ws = sheet("QC", "Quality checks")
header(ws, 3, ["Check", "Value", "Target", "Result"], [70, 14, 14, 10])
QC = [
    ("Plant rows read from the master", "=COUNTA(Rows!A{0}:A{1})".format(R0, R1_), 169, "=IF(B{r}=C{r},\"OK\",\"CHECK\")"),
    ("Factor rows (2 sets x 9 technologies x 12 species)", "=COUNTA(EF_Dist!A4:A{0})".format(EF_LAST), 216, "=IF(B{r}=C{r},\"OK\",\"CHECK\")"),
    ("Distribution rule or range order violations (EF_Dist column Q)", "=COUNTIF(EF_Dist!Q4:Q{0},\"CHECK\")".format(EF_LAST), 0, "=IF(B{r}=C{r},\"OK\",\"CHECK\")"),
    ("Rows totals against the master best totals, largest relative difference", "=MAX(MAX(MC_Results!T4:T{0}),-MIN(MC_Results!T4:T{0}))".format(MC_LAST), 1e-6, "=IF(B{r}<=C{r},\"OK\",\"CHECK\")"),
    ("Python central run against the master best, largest relative difference", "=%s" % IN["central_dev"], 1e-9, "=IF(B{r}<=C{r},\"OK\",\"CHECK\")"),
    ("Percentiles out of order (2.5th > median or median > 97.5th)",
     "=SUMPRODUCT(--(MC_Results!G4:G{0}>MC_Results!F4:F{0}))+SUMPRODUCT(--(MC_Results!F4:F{0}>MC_Results!H4:H{0}))".format(MC_LAST), 0, "=IF(B{r}=C{r},\"OK\",\"CHECK\")"),
    ("Convergence: largest seed-to-seed shift of a 95 % bound, % of the interval width", "=MAX(MC_Results!U4:U{0})".format(MC_LAST), 1, "=IF(B{r}<=C{r},\"OK\",\"CHECK\")"),
    ("Sensitivity rows written", "=COUNT(Sensitivity!G4:G{0})".format(SENS_LAST), 24, "=IF(B{r}=C{r},\"OK\",\"CHECK\")"),
]
INFO = [
    ("Information: draws with PM2.5 capped at PM10 (Literature D2 only), share of draws", "=MAX(MC_Results!Q4:Q{0})/{1}".format(MC_LAST, IN["n_draws"])),
    ("Information: draws with BC + OC scaled to PM2.5 (D2, both sets), largest share", "=MAX(MC_Results!R4:R{0})/{1}".format(MC_LAST, IN["n_draws"])),
    ("Information: split-normal draws clipped at zero, Literature set (all factors)", R1["clip0"]["Lit"]),
    ("Information: split-normal draws clipped at zero, General set (all factors)", R1["clip0"]["Gen"]),
]
for i, (name, val, target, res) in enumerate(QC, 4):
    put(ws, i, 1, name)
    put(ws, i, 2, val, F_LK, "0.000E+00")
    put(ws, i, 3, target, F_IN, "0.000E+00")
    put(ws, i, 4, res.format(r=i), F_FX)
QC_LAST = 4 + len(QC) - 1
put(ws, QC_LAST + 2, 1, "Overall", F_HD)
put(ws, QC_LAST + 2, 4, "=IF(COUNTIF(D4:D{0},\"OK\")={1},\"ALL OK\",\"CHECK\")".format(QC_LAST, len(QC)), F_HD)
for i, (name, val) in enumerate(INFO, QC_LAST + 4):
    put(ws, i, 1, name)
    put(ws, i, 2, val, F_LK if isinstance(val, str) else F_IN, "0.000" if isinstance(val, str) else "#,##0")
    put(ws, i, 4, "info")

for w in wb.worksheets:
    w.sheet_view.zoomScale = 90
wb.save(OUT)
print("saved", OUT)
