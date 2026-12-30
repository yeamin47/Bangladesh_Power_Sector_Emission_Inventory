"""
Back-calculation of what other inventories did for Bangladesh power (v2, 8 Nov 2026).

Writes Bangladesh_power_inventory_backcalc_FY2021-22.xlsx with:
  README, Inputs, CEDS_by_fuel (implied emission factors from CO2-normalised activity),
  Sector_ratios (X/CO2 of ours, CEDS, EDGAR), Tier1_reconstruction (EMEP/EEA 2023 Tier 1 x our activity
  against EDGAR), Fuel_compare (our HFO and gas factors vs CEDS implied), REAS_ratios, Inventory_methods,
  Diagnosis.

Run: python -I build_backcalc_FY2021-22.py <master.xlsx> <data dir> <out.xlsx>
Data files (data dir): ceds_fuel_bgd.json, inv_bgd.json, edgar_ghg_bgd.json, htap_bgd.json
"""
import os
import sys
import json
import warnings
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

warnings.filterwarnings("ignore")
HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)  # project root (folder layout of 9 Nov 2026)
if len(sys.argv) >= 4:
    MASTER, DL, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
else:  # defaults: the live files
    MASTER = os.path.join(ROOT, "02_Emission_Master", "Bangladesh_power_emission_master_FY2021-22.xlsx")
    DL = os.path.join(HERE, "data")
    OUT = os.path.join(HERE, "Bangladesh_power_inventory_backcalc_FY2021-22.xlsx")

F_TI = Font(name="Arial", size=12, bold=True)
F_HD = Font(name="Arial", size=10, bold=True, color="FFFFFFFF")
F_B = Font(name="Arial", size=10, bold=True)
F_IN = Font(name="Arial", size=10, color="FF0000FF")
F_FX = Font(name="Arial", size=10, color="FF000000")
F_LK = Font(name="Arial", size=10, color="FF008000")
F_TX = Font(name="Arial", size=10)
FILL = PatternFill("solid", fgColor="FF1F3864")
WRAP = Alignment(wrap_text=True, vertical="top")

ceds = json.load(open(DL + "/ceds_fuel_bgd.json", encoding="utf-8"))
inv = json.load(open(DL + "/inv_bgd.json", encoding="utf-8"))
eg = json.load(open(DL + "/edgar_ghg_bgd.json", encoding="utf-8"))
htap = json.load(open(DL + "/htap_bgd.json", encoding="utf-8"))

SP = ["CO2", "CH4", "N2O", "NOx", "CO", "NMVOC", "SO2", "PM10", "PM2.5", "BC", "OC"]
m = openpyxl.load_workbook(MASTER, data_only=True)
# our totals by fuel key and set (t), and fuel energy (GJ)
act = [r for r in m["Activity"].iter_rows(min_row=4, values_only=True) if r[0]]
GJ = {}
for a in act:
    GJ[a[3]] = GJ.get(a[3], 0) + (a[13] or 0)
OURS = {}   # (sp, fuel) -> [lit, gen]
TOT = {}
for sp in SP:
    for r in m[sp].iter_rows(min_row=4, values_only=True):
        if not r[0] or not str(r[0]).startswith("R"):
            continue
        k = (sp, r[5])
        v = OURS.setdefault(k, [0.0, 0.0])
        v[0] += r[14] or 0
        v[1] += r[17] or 0
    TOT[sp] = [sum(OURS.get((sp, f), [0, 0])[i] for f in GJ) for i in (0, 1)]
# our O1 / gas factors (central) from EF sheets
EFL = {(r[1], r[2]): r[3] for r in m["EF_Lit"].iter_rows(min_row=4, values_only=True) if r[1]}
EFG = {(r[1], r[2]): r[3] for r in m["EF_Gen"].iter_rows(min_row=4, values_only=True) if r[1]}

wb = Workbook()


def header(ws, row, names, widths=None):
    for j, h in enumerate(names, 1):
        c = ws.cell(row=row, column=j, value=h)
        c.font = F_HD
        c.fill = FILL
        c.alignment = WRAP
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w


# ---------------------------------------------------------------- README
ws = wb.active
ws.title = "README"
lines = [
    ("Back-calculation of other inventories, Bangladesh power sector (v2, 8 Nov 2026)", F_TI),
    ("", None),
    ("Purpose: work out which emission factors CEDS, EDGAR and REAS (via HTAP v3) must have used for Bangladesh power, so each remaining gap with this inventory can be traced to a cause (error, superseded edition, technology, fuel sulphur, tier choice or scope).", F_TX),
    ("Method 1 (CEDS_by_fuel): CEDS publishes emissions by country and fuel. Fuel energy is recovered from CEDS CO2 with the IPCC 2006 default CO2 factors (residual oil 77.4, natural gas 56.1, gas/diesel oil 74.1, other bituminous coal 94.6 t CO2/TJ). Implied EF (g/GJ) = emission (kt) / energy (PJ) x 1000. Heavy oil in Bangladesh is mostly burnt in power plants, so its implied EF is close to CEDS's power-sector factor for furnace oil; gas, diesel and coal mix several sectors.", F_TX),
    ("Method 2 (Sector_ratios): emissions per unit CO2 (g per kg CO2) remove activity differences between inventories.", F_TX),
    ("Method 3 (Tier1_reconstruction): EMEP/EEA 2023 Tier 1 factors x this inventory's fuel energy, scaled by EDGAR CO2 / our CO2, compared with EDGAR. Where the reconstruction matches EDGAR, EDGAR is consistent with Tier 1 boiler factors.", F_TX),
    ("Units: kt; CO2 Mt in Sector_ratios; CEDS BC and OC are kt of carbon.", F_TX),
    ("Sources: CEDS v_2025_03_18 (Zenodo 15059443); EDGAR v8.1 air pollutants and v8.0 GHG (JRC); HTAP v3 (REAS for Bangladesh); master workbook v2 for our values. Colour code: blue = typed input, black = formula, green = link to another sheet.", F_TX),
    ("Rebuild: python -I 03_Validation\\build_backcalc_FY2021-22.py (defaults: master in 02_Emission_Master, data in 03_Validation\\data, output in 03_Validation)", F_TX),
]
for i, (t, f) in enumerate(lines, 1):
    c = ws.cell(row=i, column=1, value=t)
    c.font = f or F_TX
    c.alignment = WRAP
ws.column_dimensions["A"].width = 150

# ---------------------------------------------------------------- Inputs
wi = wb.create_sheet("Inputs")
wi["A1"] = "Inputs"
wi["A1"].font = F_TI
header(wi, 3, ["Key", "Parameter", "Value", "Unit", "Source"], [16, 50, 12, 14, 70])
INP = [
    ("ef_co2_heavy_oil", "CO2 factor, residual fuel oil", 77.4, "t CO2/TJ", "IPCC 2006 Vol.2 Table 2.2"),
    ("ef_co2_natural_gas", "CO2 factor, natural gas", 56.1, "t CO2/TJ", "IPCC 2006 Vol.2 Table 2.2"),
    ("ef_co2_diesel_oil", "CO2 factor, gas/diesel oil", 74.1, "t CO2/TJ", "IPCC 2006 Vol.2 Table 2.2"),
    ("ef_co2_hard_coal", "CO2 factor, other bituminous coal", 94.6, "t CO2/TJ", "IPCC 2006 Vol.2 Table 2.2"),
    ("ncv_hfo", "Furnace oil NCV", 40.4, "MJ/kg", "IPCC 2006 Table 1.2"),
]
IK = {}
for i, (k, n, v, u, s) in enumerate(INP, 4):
    IK[k] = "Inputs!$C$%d" % i
    for j, x in enumerate((k, n, v, u, s), 1):
        wi.cell(row=i, column=j, value=x).font = F_IN if j == 3 else F_TX

# ---------------------------------------------------------------- CEDS_by_fuel
wc = wb.create_sheet("CEDS_by_fuel")
wc["A1"] = "CEDS v_2025_03_18, Bangladesh, all sectors, by fuel: emissions (kt) and implied emission factors (g/GJ) from CO2-normalised energy"
wc["A1"].font = F_TI
FUELS = ["heavy_oil", "natural_gas", "diesel_oil", "hard_coal"]
EM = ["CO2", "CH4", "N2O", "NOx", "CO", "NMVOC", "SO2", "BC", "OC", "NH3"]
cols = ["Fuel", "Year", "Implied energy (PJ)"] + ["%s (kt)" % e for e in EM] + ["%s EF (g/GJ)" % e for e in EM[1:]]
header(wc, 3, cols, [12, 7, 12] + [10] * len(EM) + [11] * (len(EM) - 1))
r = 4
CROW = {}
for f in FUELS:
    for yi, y in enumerate((2021, 2022)):
        CROW[(f, y)] = r
        wc.cell(row=r, column=1, value=f).font = F_TX
        wc.cell(row=r, column=2, value=y).font = F_TX
        for j, e in enumerate(EM):
            v = ceds[f].get(e, [None, None, ""])[yi]
            wc.cell(row=r, column=4 + j, value=v).font = F_IN
        # energy PJ = CO2 kt / (t/TJ) ; kt/(t/TJ) = kTJ = PJ
        wc.cell(row=r, column=3, value="=D%d/%s" % (r, IK["ef_co2_" + f])).font = F_LK
        for j, e in enumerate(EM[1:]):
            col = get_column_letter(5 + j)
            wc.cell(row=r, column=4 + len(EM) + j, value='=IF($C{0}>0,{1}{0}/$C{0}*1000,"")'.format(r, col)).font = F_FX
        r += 1
    # mean row
    CROW[(f, "mean")] = r
    wc.cell(row=r, column=1, value=f).font = F_B
    wc.cell(row=r, column=2, value="mean").font = F_B
    for j in range(3, 3 + 2 * len(EM)):   # C to V: energy, 10 emissions, 9 EFs (was one column too far: #DIV/0! in W)
        cl = get_column_letter(j)
        wc.cell(row=r, column=j, value="=AVERAGE(%s%d:%s%d)" % (cl, r - 2, cl, r - 1)).font = F_FX
    r += 2
wc.cell(row=r, column=1, value="Notes: heavy oil in Bangladesh is used mainly for power, so its implied EF approximates CEDS's power factor for furnace oil. Natural gas mixes power, captive, industry, fertilizer and households; hard coal is dominated by brick kilns; diesel by transport. CEDS SO2 for heavy oil implies a fuel sulphur of about SO2 EF x NCV / 2 / 1e6.").font = F_TX
r += 1
hr = CROW[("heavy_oil", "mean")]
so2col = get_column_letter(4 + len(EM) + EM[1:].index("SO2"))
wc.cell(row=r, column=1, value="Implied heavy-oil sulphur (mass fraction)").font = F_TX
wc.cell(row=r, column=3, value="=%s%d*%s/2/1000000" % (so2col, hr, IK["ncv_hfo"])).font = F_LK
S_ROW = r

# ---------------------------------------------------------------- Fuel_compare
wf = wb.create_sheet("Fuel_compare")
wf["A1"] = "Our central factors for HFO engines (O1) and gas against the CEDS implied factors for Bangladesh heavy oil and natural gas (g/GJ)"
wf["A1"].font = F_TI
header(wf, 3, ["Species", "CEDS heavy oil (mean)", "Ours O1 Lit v2", "Ours O1 Gen v2", "Lit / CEDS", "Gen / CEDS",
               "CEDS natural gas (all sectors)", "Ours gas-weighted Lit v2", "Ours gas-weighted Gen v2", "Note"],
       [9, 13, 12, 12, 9, 9, 14, 13, 13, 80])
gr = CROW[("natural_gas", "mean")]
NOTEF = {
    "NOx": "CEDS heavy oil (about 570) sits between EMEP boilers (142) and CI engines (942); GAINS-based defaults scaled to EDGAR.",
    "N2O": "CEDS N2O for heavy oil (0.11) is below the IPCC Tier 1 range (0.2-2).",
    "BC": "CEDS BC/OC come from SPEW (Bond et al. 2007), boiler-type residual oil shares; not scaled to any inventory.",
    "OC": "Marine HFO-engine OC (15-25% of PM) is far above SPEW boiler shares; the Lit set keeps the engine share.",
    "CO": "EMEP CI-engine CO (130) is close to CEDS heavy oil (125).",
    "SO2": "CEDS implies about 2.5% S; ours assumes the 3.5% specification maximum.",
}
gas_gj = GJ.get("gas", 0)
for i, sp in enumerate(["CH4", "N2O", "NOx", "CO", "NMVOC", "SO2", "BC", "OC"], 4):
    j = EM[1:].index(sp)
    col = get_column_letter(4 + len(EM) + j)
    wf.cell(row=i, column=1, value=sp).font = F_TX
    wf.cell(row=i, column=2, value="=CEDS_by_fuel!%s%d" % (col, hr)).font = F_LK
    wf.cell(row=i, column=3, value=EFL.get(("O1", sp))).font = F_IN
    wf.cell(row=i, column=4, value=EFG.get(("O1", sp))).font = F_IN
    wf.cell(row=i, column=5, value='=IF(B{0}>0,C{0}/B{0},"")'.format(i)).font = F_FX
    wf.cell(row=i, column=6, value='=IF(B{0}>0,D{0}/B{0},"")'.format(i)).font = F_FX
    wf.cell(row=i, column=7, value="=CEDS_by_fuel!%s%d" % (col, gr)).font = F_LK
    o = OURS.get((sp, "gas"), [0, 0])
    wf.cell(row=i, column=8, value=round(o[0] * 1e6 / gas_gj, 4) if gas_gj else None).font = F_IN
    wf.cell(row=i, column=9, value=round(o[1] * 1e6 / gas_gj, 4) if gas_gj else None).font = F_IN
    c = wf.cell(row=i, column=10, value=NOTEF.get(sp, ""))
    c.font = F_TX
    c.alignment = WRAP

# ---------------------------------------------------------------- Sector_ratios
wsr = wb.create_sheet("Sector_ratios")
wsr["A1"] = "Power-sector emissions per unit CO2 (g X per kg CO2): ours (FY2021-22, v2) vs CEDS public electricity and EDGAR 1.A.1.a (mean of 2021 and 2022)"
wsr["A1"].font = F_TI
header(wsr, 3, ["Species", "Ours Lit (kt)", "Ours Gen (kt)", "CEDS public (kt)", "EDGAR (kt)", "Ours Lit g/kg CO2", "Ours Gen g/kg CO2",
                "CEDS g/kg CO2", "EDGAR g/kg CO2", "Lit / CEDS", "Gen / CEDS", "Lit / EDGAR", "Gen / EDGAR"],
       [9, 11, 11, 11, 11, 12, 12, 12, 12, 9, 9, 9, 9])


def ceds_pub(sp):
    d = inv["ceds"].get(sp)
    if not d:
        return None
    a, b = d["1A1a_Electricity-public"][:2]
    return (float(a) + float(b)) / 2


def edgar(sp):
    if sp in eg and isinstance(eg[sp], dict) and "1.A.1.a fossil" in eg[sp]:
        a, b = eg[sp]["1.A.1.a fossil"]
        return (a + b) / 2
    d = inv["edgar"].get(sp)
    if not d:
        return None
    k = [k for k in d if k.startswith("1.A.1.a")][0]
    return sum(d[k]) / 2


for i, sp in enumerate(SP, 4):
    wsr.cell(row=i, column=1, value=sp).font = F_TX
    wsr.cell(row=i, column=2, value=round(TOT[sp][0] / 1000, 4)).font = F_IN
    wsr.cell(row=i, column=3, value=round(TOT[sp][1] / 1000, 4)).font = F_IN
    wsr.cell(row=i, column=4, value=ceds_pub(sp)).font = F_IN
    wsr.cell(row=i, column=5, value=edgar(sp)).font = F_IN
    for j, src in enumerate("BCDE"):
        wsr.cell(row=i, column=6 + j, value='=IF(OR({0}{1}="",{0}$4=""),"",{0}{1}/{0}$4*1000)'.format(src, i)).font = F_FX
    for j, (a, b) in enumerate((("F", "H"), ("G", "H"), ("F", "I"), ("G", "I"))):
        wsr.cell(row=i, column=10 + j, value='=IF(OR({1}{0}="",{1}{0}=0),"",{2}{0}/{1}{0})'.format(i, b, a)).font = F_FX
rr = 4 + len(SP) + 1
wsr.cell(row=rr, column=1, value="CO2 row: kt; ratios per kg CO2 remove the activity difference (CEDS and EDGAR CO2 are about 20% above ours, see the validation file). EDGAR CO2, CH4, N2O: v8.0 GHG; others v8.1 AP. CEDS BC/OC in kt C.").font = F_TX

# ---------------------------------------------------------------- Tier1_reconstruction
wt = wb.create_sheet("Tier1_reconstruction")
wt["A1"] = "EMEP/EEA 2023 Tier 1 factors (boilers) applied to our fuel energy, scaled to EDGAR's activity (EDGAR CO2 / our CO2), against EDGAR v8.1"
wt["A1"].font = F_TI
T1 = {  # g/GJ: gas Table 3-4, HFO Table 3-6, gas oil Table 3-7, hard coal Table 3-2; BC as share of PM2.5
    "gas": {"NOx": 89, "CO": 39, "NMVOC": 2.6, "PM10": 0.14, "PM2.5": 0.14, "BCf": 0},
    "fo": {"NOx": 142, "CO": 15.1, "NMVOC": 2.3, "PM10": 25.2, "PM2.5": 19.3, "BCf": 0.056},
    "hsd": {"NOx": 65, "CO": 16.2, "NMVOC": 0.8, "PM10": 3.2, "PM2.5": 0.8, "BCf": 0.335},
    "coal": {"NOx": 209, "CO": 8.7, "NMVOC": 1.0, "PM10": 7.7, "PM2.5": 3.4, "BCf": 0.022},
}
fuel_pj = {"gas": GJ.get("gas", 0) / 1e6, "fo": GJ.get("fo", 0) / 1e6, "hsd": GJ.get("hsd", 0) / 1e6,
           "coal": (GJ.get("coal_bp", 0) + GJ.get("coal_py", 0)) / 1e6}
header(wt, 3, ["Fuel", "Our fuel energy (PJ)", "NOx", "CO", "NMVOC", "PM10", "PM2.5", "BC share of PM2.5", "Table"], [10, 14, 9, 9, 9, 9, 9, 12, 26])
TAB = {"gas": "3-4 (natural gas)", "fo": "3-6 (heavy fuel oil, 1% S)", "hsd": "3-7 (gas oil)", "coal": "3-2 (hard coal)"}
for i, f in enumerate(["gas", "fo", "hsd", "coal"], 4):
    wt.cell(row=i, column=1, value=f).font = F_TX
    wt.cell(row=i, column=2, value=round(fuel_pj[f], 3)).font = F_IN
    for j, k in enumerate(["NOx", "CO", "NMVOC", "PM10", "PM2.5", "BCf"], 3):
        wt.cell(row=i, column=j, value=T1[f][k]).font = F_IN
    wt.cell(row=i, column=9, value=TAB[f]).font = F_TX
r0 = 9
header(wt, r0, ["Species", "Tier 1 x our energy (kt)", "Scaled to EDGAR activity (kt)", "EDGAR mean (kt)", "EDGAR / scaled Tier 1", "Ours Lit v2 (kt)", "Ours Gen v2 (kt)", "Reading"])
wt.cell(row=r0 - 1, column=1, value="Activity scale = EDGAR CO2 / our Lit CO2").font = F_TX
co2_ed = edgar("CO2") / 1000
co2_ours = TOT["CO2"][0] / 1e6
wt.cell(row=r0 - 1, column=3, value=round(co2_ed / co2_ours, 4)).font = F_IN
READ = {"NOx": "EDGAR far above Tier 1 boilers: EDGAR's oil factor must be well above 142 (CEDS heavy oil implies about 570).",
        "CO": "EDGAR far above any boiler or engine reconstruction; EDGAR's CO is an outlier.",
        "PM2.5": "EDGAR close to the Tier 1 reconstruction: EDGAR is consistent with the 1%-S boiler factor for oil, not scaled to the 3.5% S fuel.",
        "PM10": "As PM2.5.",
        "BC": "EDGAR close to Tier 1 BC shares."}
for i, sp in enumerate(["NOx", "CO", "NMVOC", "PM10", "PM2.5", "BC"], r0 + 1):
    wt.cell(row=i, column=1, value=sp).font = F_TX
    if sp == "BC":
        f = "=" + "+".join("B%d*G%d*H%d/1000" % (k, k, k) for k in range(4, 8))
    else:
        cl = get_column_letter(3 + ["NOx", "CO", "NMVOC", "PM10", "PM2.5"].index(sp))
        f = "=SUMPRODUCT($B$4:$B$7,%s4:%s7)/1000" % (cl, cl)
    wt.cell(row=i, column=2, value=f).font = F_FX
    wt.cell(row=i, column=3, value="=B%d*$C$%d" % (i, r0 - 1)).font = F_FX
    wt.cell(row=i, column=4, value=edgar(sp)).font = F_IN
    wt.cell(row=i, column=5, value='=IF(C{0}>0,D{0}/C{0},"")'.format(i)).font = F_FX
    wt.cell(row=i, column=6, value=round(TOT[sp][0] / 1000, 4)).font = F_IN
    wt.cell(row=i, column=7, value=round(TOT[sp][1] / 1000, 4)).font = F_IN
    c = wt.cell(row=i, column=8, value=READ.get(sp, ""))
    c.font = F_TX
    c.alignment = WRAP
wt.column_dimensions["H"].width = 90

# ---------------------------------------------------------------- REAS_ratios
wr = wb.create_sheet("REAS_ratios")
wr["A1"] = "REAS (via HTAP v3, energy sector, Bangladesh, 2018): composition ratios vs ours (v2)"
wr["A1"].font = F_TI
header(wr, 3, ["Ratio", "REAS 2018", "Ours Lit v2", "Ours Gen v2", "Note"], [22, 12, 12, 12, 80])
rv = {k: htap[k]["2018"][1] for k in ("BC", "OC", "PM2.5", "PM10", "NOx", "SO2", "CO")}
RAT = [("BC / PM2.5", "BC", "PM2.5", "REAS treats Bangladesh oil-fired power as boilers"),
       ("OC / PM2.5", "OC", "PM2.5", "REAS OC is very small; marine and stationary HFO engine studies find 15-25% of PM as OC"),
       ("OC / BC", "OC", "BC", ""),
       ("PM2.5 / PM10", "PM2.5", "PM10", ""),
       ("NOx / SO2", "NOx", "SO2", "REAS 2018 predates Payra and the 2019-2022 HFO additions")]
for i, (lab, a, b, note) in enumerate(RAT, 4):
    wr.cell(row=i, column=1, value=lab).font = F_TX
    wr.cell(row=i, column=2, value=round(rv[a] / rv[b], 4)).font = F_IN
    wr.cell(row=i, column=3, value=round(TOT[a][0] / TOT[b][0], 4)).font = F_IN
    wr.cell(row=i, column=4, value=round(TOT[a][1] / TOT[b][1], 4)).font = F_IN
    wr.cell(row=i, column=5, value=note).font = F_TX

# ---------------------------------------------------------------- Inventory_methods
wm = wb.create_sheet("Inventory_methods")
wm["A1"] = "How each inventory sets its emission factors (from the inventory papers)"
wm["A1"].font = F_TI
header(wm, 3, ["Inventory", "Species", "Factor source and treatment", "Consequence for Bangladesh power", "Reference"], [16, 18, 70, 60, 50])
MET = [
    ("CEDS v_2025_03_18", "NOx, CO, NMVOC, CH4", "Default factors from the GAINS model (ECLIPSE/EMF30 implementation), then scaled first to EDGAR and then to national inventories where available (Hoesly et al. 2018, Sect. 2.3-2.4, Table 2).", "Bangladesh has no national inventory, so CEDS follows GAINS defaults scaled to EDGAR. Implied heavy-oil NOx about 570 g/GJ.", "Hoesly et al. (2018) GMD 11, 369-408"),
    ("CEDS v_2025_03_18", "BC, OC", "From SPEW (Bond et al. 2007); BC and OC are not scaled to any inventory.", "Boiler-type residual-oil shares: implied heavy-oil BC 2.2 and OC 0.84 g/GJ.", "Hoesly et al. (2018), Sect. 2.4"),
    ("CEDS v_2025_03_18", "SO2", "From fuel sulphur content and ash retention, with control percentages.", "Implied heavy-oil sulphur about 2.5%.", "Hoesly et al. (2018), Table 2"),
    ("CEDS v_2025_03_18", "Activity", "IEA energy balances by country, sector and fuel; power split into public electricity and autoproducers.", "CEDS public-electricity CO2 (50.5 Mt) is about 24% above ours (40.7 Mt).", "Hoesly et al. (2018), Sect. 2.2"),
    ("EDGAR v8", "All air pollutants", "Technology-specific factors mainly from the EMEP/EEA guidebook (2013, partly 2016) with end-of-pipe abatement; technology mixes from IEA Clean Coal Centre and similar data, neighbouring regions as proxies where data are short; IEA activity.", "EDGAR PM for oil is consistent with the EMEP Tier 1 heavy-fuel-oil boiler factor at 1% S; NOx for oil must be well above the boiler value.", "Crippa et al. (2018) ESSD 10, 1987-2013"),
    ("EDGAR v8.0 GHG", "CO2, CH4, N2O", "IEA-EDGAR CO2 from IEA balances; CH4 and N2O with IPCC default (Tier 1) factors.", "N2O 0.18 kt and CH4 1.7 kt: Tier 1, no gas-engine methane slip.", "JRC EDGAR v8.0 documentation"),
    ("REAS v3", "SO2, NOx", "Unabated default factors from Kato and Akimoto (1992), with removal efficiencies per country where information exists (default zero).", "No engine-specific treatment for Bangladesh oil plants is described.", "Kurokawa and Ohara (2020) ACP 20, 12761-12793, Sect. 2.2.3"),
    ("REAS v3", "PM, BC, OC", "Bond et al. (2004), Kupiainen and Klimont (2004), Klimont et al. (2002, 2017).", "Small OC and BC shares (OC/PM2.5 1.5% in 2018).", "Kurokawa and Ohara (2020)"),
    ("REAS v3", "Others", "AP-42, GAPF manual, Shrestha et al. (2013), EMEP/EEA 2016.", "", "Kurokawa and Ohara (2020)"),
]
for i, row in enumerate(MET, 4):
    for j, v in enumerate(row, 1):
        c = wm.cell(row=i, column=j, value=v)
        c.font = F_TX
        c.alignment = WRAP

# ---------------------------------------------------------------- Diagnosis
wd = wb.create_sheet("Diagnosis")
wd["A1"] = "Diagnosis of each remaining gap (v2). Ratios link to Sector_ratios (per kg CO2) and to the validation file for absolute totals."
wd["A1"].font = F_TI
header(wd, 3, ["Species", "Lit / CEDS per kg CO2", "Gen / CEDS per kg CO2", "Lit / EDGAR per kg CO2", "Gen / EDGAR per kg CO2", "Cause class", "Explanation"],
       [9, 13, 13, 13, 13, 24, 100])
DG = {
    "CO2": ("Scope / activity", "Absolute CO2 is about 0.8 of CEDS and EDGAR v8.0: IEA-based fuel use is higher than BPDB's, and private-plant fuel here rests on FY2020-21 efficiencies (fleet efficiency 43.7% vs NEB 40.1%)."),
    "CH4": ("Technology (kept)", "Gas engines (G4) emit unburnt methane; IPCC Table 2.7 and Danish measurements give about 500-600 g/GJ. EDGAR applies Tier 1. Not changed."),
    "N2O": ("Tier choice (decided)", "General now uses IPCC Tier 1 like CEDS and EDGAR. Literature keeps measured stationary factors (gas turbines 1.6, engines 2.1 g/GJ), which are above Tier 1."),
    "NOx": ("Technology", "HFO engines (31% of fuel) emit far more NOx than boilers. General uses the EMEP/EEA 2023 CI-engine factor (942); Literature the Bangladesh design value (1,251). CEDS implies about 570 g/GJ for heavy oil; global inventories mix boiler and engine assumptions."),
    "CO": ("Inventory disagreement", "General v2 and Literature sit near CEDS; EDGAR's 237 kt cannot be reproduced by any boiler or engine factor set."),
    "NMVOC": ("Technology", "Gas engines (EMEP Table 3-22: 89 g/GJ) and HFO engines."),
    "SO2": ("Agrees", "Fuel sulphur: ours 3.5% (specification maximum) against about 2.5% implied by CEDS; totals agree within 10%."),
    "PM10": ("Fuel sulphur", "EMEP's HFO PM factor is stated for 1% S; scaled to the 3.5% S fuel (AP-42 1.3) it is about 2.9 times larger. EDGAR matches the unscaled value."),
    "PM2.5": ("Fuel sulphur", "As PM10. Literature ties HFO-engine PM2.5 to the Bangladesh design PM10 (about 79 g/GJ), close to the sulphur-scaled guidebook value (55)."),
    "BC": ("Technology", "General uses EMEP BC shares; Literature uses the IMO measured BC for HFO engines (about 7.7 g/GJ). CEDS/SPEW boiler shares are lower."),
    "OC": ("Technology / speciation", "Marine and stationary HFO engines emit 15-25% of PM as OC (Agrawal et al. 2008); SPEW and REAS use boiler shares. General v2 uses the CARB residual-oil profile (7.2%)."),
}
for i, sp in enumerate(SP, 4):
    sr = 4 + SP.index(sp)
    wd.cell(row=i, column=1, value=sp).font = F_TX
    for j, cl in enumerate("JKLM", 2):
        wd.cell(row=i, column=j, value="=Sector_ratios!%s%d" % (cl, sr)).font = F_LK
    wd.cell(row=i, column=6, value=DG[sp][0]).font = F_TX
    c = wd.cell(row=i, column=7, value=DG[sp][1])
    c.font = F_TX
    c.alignment = WRAP
for wsx in wb.worksheets:
    wsx.freeze_panes = wsx.freeze_panes or None
wb.save(OUT)
print("saved", OUT)
print("fuel PJ:", {k: round(v / 1e6, 2) for k, v in GJ.items()})
