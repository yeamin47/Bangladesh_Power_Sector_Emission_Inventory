import os
"""Build Bangladesh_power_emission_validation_FY2021-22.xlsx (separate file from the master).
External values are typed with citations; our values are copied from the recalculated master; ratios/verdicts are formulas."""
import sys, json, warnings, openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
warnings.filterwarnings("ignore"); sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)  # project root (folder layout of 9 Nov 2026)
if len(sys.argv) >= 4:
    MASTER, DL, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
else:  # defaults: the live files
    MASTER = os.path.join(ROOT, "02_Emission_Master", "Bangladesh_power_emission_master_FY2021-22.xlsx")
    DL = os.path.join(HERE, "data")
    OUT = os.path.join(HERE, "Bangladesh_power_emission_validation_FY2021-22.xlsx")

A = "Arial"
F_IN = Font(name=A, size=10, color="0000FF"); F_FX = Font(name=A, size=10); F_LK = Font(name=A, size=10, color="008000")
F_HD = Font(name=A, size=10, bold=True); F_TI = Font(name=A, size=12, bold=True)
FILL = PatternFill("solid", fgColor="D9D9D9"); WRAP = Alignment(wrap_text=True, vertical="top")
SPECIES = ["CO2", "CH4", "N2O", "NOx", "CO", "NMVOC", "SO2", "PM10", "PM2.5", "BC", "OC", "Pb"]

# ---------------- read master (cached values)
m = openpyxl.load_workbook(MASTER, data_only=True)
act = [r for r in m["Activity"].iter_rows(min_row=4, values_only=True) if r[0]]
pl = [r for r in m["Plants"].iter_rows(min_row=4, values_only=True) if r[0]]
n = len(act)
SUM = {r[0]: r for r in m["Summary"].iter_rows(min_row=4, max_row=15, values_only=True)}
byfuel = {}
plant = {}
for sp in SPECIES:
    for r in m[sp].iter_rows(min_row=4, max_row=3 + n, values_only=True):
        fk = r[5]
        b = byfuel.setdefault((sp, fk), [0.0, 0.0]); b[0] += r[14] or 0; b[1] += r[17] or 0
        key = r[2] if r[2] and r[2] != "(none)" else r[1]
        d = plant.setdefault(key, {}); d[sp + "_lit"] = d.get(sp + "_lit", 0) + (r[14] or 0); d[sp + "_gen"] = d.get(sp + "_gen", 0) + (r[17] or 0)
for p, a in zip(pl, act):
    key = p[13] if p[13] and p[13] != "(none)" else p[1]
    d = plant.setdefault(key, {}); d["gwh"] = d.get("gwh", 0) + (a[6] or 0); d["gj"] = d.get("gj", 0) + (a[13] or 0)
fuelGJ = {}
for a in act:
    fuelGJ[a[3]] = fuelGJ.get(a[3], 0) + (a[13] or 0)
fuelGJ_est = sum(a[13] or 0 for a in act if "efficiency" in str(a[9]))
netGWh = sum(a[6] or 0 for a in act)
rebGWh = sum(a[6] or 0 for p_, a in zip(pl, act) if p_[2] == "REB SIPP")
REB_NOTE = ("REB SIPPs (BREB, %.0f GWh, from the BPDB Annual Report 2021-22) are included" % rebGWh) if rebGWh else "REB SIPPs not included"
gasq_metered = sum(a[7] or 0 for a in act if a[3] == "gas" and str(a[9]).startswith("Metered"))
EFL = {(r[1], r[2]): r[3] for r in m["EF_Lit"].iter_rows(min_row=4, values_only=True) if r[1]}
EFG = {(r[1], r[2]): r[3] for r in m["EF_Gen"].iter_rows(min_row=4, values_only=True) if r[1]}
# literature EF workbook: next to the master (archive layout) or in ..\\01_Emission_Factors (live layout)
LITWB = os.path.join(os.path.dirname(os.path.abspath(MASTER)), "Bangladesh_power_EF_literature_2022.xlsx")
if not os.path.exists(LITWB):
    LITWB = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(MASTER))), "01_Emission_Factors", "Bangladesh_power_EF_literature_2022.xlsx")
inp = {r[0]: r[2] for r in openpyxl.load_workbook(LITWB, data_only=True)["Inputs"].iter_rows(min_row=5, values_only=True) if r[0]}

ct = json.load(open(DL + "/ct_fy2122.json", encoding="utf-8"))
inv = json.load(open(DL + "/inv_bgd.json", encoding="utf-8"))
htap = json.load(open(DL + "/htap_bgd.json", encoding="utf-8"))
nasa = json.load(open(DL + "/nasa_bgd.json", encoding="utf-8"))
edg_ghg = json.load(open(DL + "/edgar_ghg_bgd.json", encoding="utf-8")) if os.path.exists(DL + "/edgar_ghg_bgd.json") else {}

wb = Workbook()


def header(ws, row, cols, widths=None):
    for j, h in enumerate(cols, 1):
        c = ws.cell(row=row, column=j, value=h); c.font = F_HD; c.fill = FILL; c.alignment = WRAP
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w


def verdict(cell):
    return ('=IF(%s="","",IF(ABS(%s-1)<=0.1,"Agrees (within 10%%)",IF(ABS(%s-1)<=0.25,"Close (within 25%%)",'
            'IF(AND(%s>=0.5,%s<=2),"Within a factor of 2","Outside a factor of 2"))))') % (cell, cell, cell, cell, cell)


# ---------------- README
ws = wb.active; ws.title = "README"
lines = [
    ("Validation of the Bangladesh power-sector emission inventory, FY2021-22", F_TI),
    ("Inventory checked: Bangladesh_power_emission_master_FY2021-22.xlsx (161 BPDB rows; Literature and General EF sets). Our values are copied from it (recalculated 7 Nov 2026); nothing in the master was changed.", F_FX),
    ("Activity data is NOT validated against other BPDB documents (project decision: the BPDB office data is the original). Fuel and generation are compared only with independent national statistics (sheet Fuel_TopDown).", F_FX),
    ("Comparability caveats, applied throughout:", F_HD),
    ("1. Period: our inventory is FY2021-22 (Jul 2021 - Jun 2022). Calendar-year sources are compared with the mean of 2021 and 2022. Climate TRACE is summed over the same 12 months.", F_FX),
    ("2. Scope: our inventory covers grid plants in BPDB's table only. EDGAR 1.A.1.a, Climate TRACE and Ember include captive / autoproducer generation (about 20% of supply, SREDA NEB 2021-22). CEDS separates public electricity from autoproducers; the public value is the like-for-like comparison.", F_FX),
    ("3. Basis: Ember and Climate TRACE report CO2e (Ember lifecycle intensities); ours is direct CO2. CEDS OC and BC are in kt C.", F_FX),
    ("4. Older inventories (HTAP v3 = REAS for Bangladesh, ends 2018; Rahman et al. 2024 ends 2020, gas and coal only) are order-of-magnitude checks; the fleet grew since (Payra from 2020, many HFO engines).", F_FX),
    ("Verdict scale (ratio ours / reference): within 10% = Agrees; within 25% = Close; 0.5-2 = Within a factor of 2; else Outside a factor of 2. 'In our range' asks whether the reference lies between our low and high.", F_FX),
    ("Sheets: Sources, Summary_Verdict, Fuel_TopDown, Inventory_Compare, Plant_ClimateTRACE, Satellite_SO2, Plant_Status_GEM, Stack_Design, Internal_Checks.", F_FX),
    ("Colour code: blue = typed (source or copied value); black = formula; green = link to another sheet.", F_FX),
]
for i, (t, f) in enumerate(lines, 1):
    c = ws.cell(row=i, column=1, value=t); c.font = f; c.alignment = WRAP
ws.column_dimensions["A"].width = 150

# ---------------- Sources
wsS = wb.create_sheet("Sources")
SRC = [
    ("S01", "Hydrocarbon Unit (Energy & Mineral Resources Division). Annual Report on Gas Production, Distribution and Consumption 2021-22 (Jul 2021-Jun 2022).", "https://objectstorage.ap-dcc-gazipur-1.oraclecloud15.com/n/axvjbnqprylg/b/V2Ministry/o/office-hcu/2024/12/a91705fd92ce4811ab4331a018133cd8.pdf", "FY2021-22", "Used: power-sector gas 401.927 Bcf (captive 175.685 Bcf separate)"),
    ("S02", "SREDA. National Energy Balance 2021-22, Table 6 (ktoe).", "https://objectstorage.ap-dcc-gazipur-1.oraclecloud15.com/n/axvjbnqprylg/b/V2Ministry/o/office-sreda/2024/12/aa66d610d87643cdaa3434d1cf6f7c80.pdf", "FY2021-22", "Used: electric power plant inputs (coal 1,390, gas 9,539, petroleum 848 ktoe; electricity 6,607 ktoe); net thermal efficiency 40.07%. Petroleum row likely incomplete (statistical difference 2,352 ktoe)"),
    ("S03", "Financial Express (Bangladesh): 'Pipeline projects and BPC's handling of petroleum products' (FY2021-22 BPC supply 6.915 Mt; furnace oil 8.27%; power 12.77%).", "https://thefinancialexpress.com.bd/views/views/pipeline-projects-and-bpcs-handling-of-petroleum-products", "FY2021-22", "Unverified secondary value. BPC furnace oil to all users about 0.57 Mt (derived). Most power-plant HFO is imported directly by IPPs"),
    ("S04", "Prothom Alo: 'BPDB takes less furnace oil despite placing additional demand' (power plants met 12% of demand from BPC in FY2021-22).", "https://en.prothomalo.com/business/local/y7l5z4p7ue", "FY2021-22", "Unverified secondary value; context"),
    ("S05", "HSFO imports about 4.35 Mt in 2022 (secondary source, carried from the project brief, section 5.7).", "Emission Estimation Instructions.md, section 5.7", "2022", "Top-down oil check (not re-verified)"),
    ("S06", "Ember. Yearly electricity data (global release), Bangladesh.", "https://files.ember-energy.org/public-downloads/generation/outputs/release_generation_yearly_global.csv", "2021, 2022", "Fossil generation and power-sector emissions (CO2e, lifecycle basis); includes captive generation"),
    ("S07", "Climate TRACE v5.10.0, Bangladesh country package, electricity-generation sources (monthly).", "https://downloads.climatetrace.org/latest/country_packages/co2e_100yr/BGD.zip", "Jul 2021-Jun 2022 (summed)", "Plant-level CO2e and generation (modelled); includes captive plants"),
    ("S08", "EDGAR v8.1 air pollutants (JRC), 1970-2022, IPCC 2006 sector 1.A.1.a, Bangladesh.", "https://edgar.jrc.ec.europa.eu/dataset_ap81", "2021, 2022", "NOx, SO2, CO, NMVOC, PM10, PM2.5, BC, OC (kt). 1.A.1.a includes autoproducers"),
    ("S09", "EDGAR v7.0 fossil CO2 booklet 2022 (JRC), Power Industry, Bangladesh.", "local: EDGARv7.0_FT2021_fossil_CO2_booklet_2022 (1).xlsx", "2019-2021", "Power Industry CO2 2021 = 39.76 Mt"),
    ("S10", "CEDS v_2025_03_18 (Hoesly et al.; Zenodo 15059443), emissions by country and sector.", "https://zenodo.org/records/15059443", "2021, 2022", "1A1a_Electricity-public and -autoproducer, all species except PM and Pb (kt; BC/OC in kt C)"),
    ("S11", "HTAP v3 (EDGAR/JRC; Crippa et al. 2023), sector HTAPv3_3_Energy, Bangladesh (data provider: REAS).", "https://edgar.jrc.ec.europa.eu/dataset_htap_v3", "2014-2018", "Order of magnitude only (ends 2018). REAS v3 data site needs registration; HTAP v3 carries REAS values for Bangladesh"),
    ("S12", "Kurokawa, J., Ohara, T. (2020). Long-term historical trends in air pollutant emissions in Asia: REAS v3. ACP 20, 12761-12793.", "local: Result and discussion\\", "2015", "All-sector Bangladesh totals only; context"),
    ("S13", "Rahman, S.M.T., Hashan, A.M., Sharon, M.M.R., Saha, S. (2024). Carbon footprint analysis of fossil power plants in Bangladesh. Discover Environment 2:47, Table 6.", "https://doi.org/10.1007/s44274-024-00081-x", "2020", "Gas and coal plants only (no oil); g/kWh method"),
    ("S14", "Global Carbon Project, National Fossil Carbon Emissions 2022 v1.0 (territorial).", "local: National_Fossil_Carbon_Emissions_2022v1.0.xlsx", "2020-2021", "National all-sector total; context for the power share"),
    ("S15", "NASA MEaSUREs global catalogue of large SO2 sources (Fioletov et al. 2023, ESSD 15, 75-93), 2025 update.", "https://so2.gsfc.nasa.gov/kml/Catalogue_SO2_2025.xls", "2021, 2022", "Satellite SO2 for Bangladesh sources (kt/yr)"),
    ("S16", "Global Energy Monitor, GEM.wiki plant pages (Payra, Barapukuria).", "https://www.gem.wiki/Payra_power_station ; https://www.gem.wiki/Barapukuria_power_station", "accessed Nov 2026", "Unit technology and status"),
    ("S17", "Payra EIA Phase 1 (BCPCL); Matarbari EIA (CPGCBL); ADB IEE Lakdhanavi (2014).", "local: Report\\", "design", "Stack design concentrations"),
    ("S18", "Beirle et al. (2023), TROPOMI NOx point-source catalogue v2, ESSD 15, 3051.", "https://doi.org/10.26050/WDCC/No_xPointEmissionsV2", "-", "NOT USED: the WDCC download needs a login; to be downloaded later"),
    ("S20", "EDGAR v8.0 GHG (JRC/IEA, 2023): IEA-EDGAR CO2, EDGAR CH4 and N2O, sector 1.A.1.a, Bangladesh.", "https://jeodpp.jrc.ec.europa.eu/ftp/jrc-opendata/EDGAR/datasets/v80_FT2022_GHG/", "2021, 2022", "Added 8 Nov 2026 (v2): EDGAR columns for CO2, CH4 and N2O; CO2 1.A.1.a = 48.4 and 49.4 Mt"),
    ("S21", "Inventory back-calculation (this project): Bangladesh_power_inventory_backcalc_FY2021-22.xlsx.", "local: 03_Validation", "2021, 2022", "Implied emission factors of CEDS, EDGAR and REAS (v2)"),
    ("S19", "Other inventories considered: CAMS-GLOB-ANT, MIX-Asia v2, ECLIPSE/GAINS, IEA CO2 from fuel combustion, Bangladesh grid emission factor (DoE/SREDA), US EIA.", "-", "-", "NOT USED: registration or paywall (CAMS via ECCAD, MIX, GAINS, IEA); no published Bangladesh grid factor for FY2021-22 found; Ember used instead of US EIA for generation"),
]
header(wsS, 1, ["ID", "Source", "URL / location", "Period", "How it is used / status"], [6, 80, 60, 16, 70])
for i, row in enumerate(SRC, 2):
    for j, v in enumerate(row, 1):
        c = wsS.cell(row=i, column=j, value=v); c.font = F_FX; c.alignment = WRAP

# ---------------- Fuel_TopDown
wf = wb.create_sheet("Fuel_TopDown")
wf["A1"] = "Top-down fuel and generation checks (national statistics vs the inventory's activity)"; wf["A1"].font = F_TI
header(wf, 3, ["Quantity", "Unit", "Inventory (FY2021-22)", "Reference value", "Reference source", "Ratio inventory / reference", "Verdict", "Scope / notes"],
       [50, 10, 16, 16, 12, 14, 24, 90])
gas_mmcf = fuelGJ["gas"] / 976.93
ktoe = 41.868  # TJ per ktoe
FT = [
    ("Natural gas to power (volume)", "Bcf", gas_mmcf / 1000, 401.927, "S01", "Inventory volume = fuel GJ / 976.93 GJ per MMcf. HCU power excludes captive (175.7 Bcf). About 58%% of inventory gas is metered (public plants %.1f Bcf)" % (gasq_metered / 1000)),
    ("Natural gas to power (energy)", "PJ", fuelGJ["gas"] / 1e6, 9539 * ktoe / 1000, "S02", "NEB electric power plants row; NEB implies about 0.99 TJ/MMcf vs our 0.977"),
    ("Coal to power (energy)", "PJ", (fuelGJ["coal_bp"] + fuelGJ["coal_py"]) / 1e6, 1390 * ktoe / 1000, "S02", "Coal mass is metered; the gap is the NCV. NEB implies about 23 GJ/t on average; we use 24.0 (Barapukuria) and 17.44 (Payra, EIA check coal)"),
    ("Furnace oil to power (mass)", "Mt", fuelGJ["fo"] / 40.4e6, 4.35, "S05", "Reference = all HSFO imports in calendar 2022 (power is the main user). BPC also sold about 0.57 Mt furnace oil to all users (S03). 86% of inventory furnace oil is a heat-rate estimate"),
    ("Petroleum products to power (energy)", "PJ", (fuelGJ["fo"] + fuelGJ["hsd"]) / 1e6, 848 * ktoe / 1000, "S02", "NEB petroleum row is very likely incomplete (IPP self-imports; NEB statistical difference for petroleum = 2,352 ktoe = 98 PJ). Not a reliable reference"),
    ("Net thermal generation", "TWh", netGWh / 1000, 6607 * 11.63 / 1000, "S02", "NEB electricity output of power plants (includes hydro, solar, wind about 1.1 TWh). BPDB data are the same origin, so this is a consistency check only. " + REB_NOTE),
    ("Fossil generation incl. captive (Ember, mean 2021-2022)", "TWh", netGWh / 1000, (94.30 + 100.66) / 2, "S06", "Ember includes captive generation (about 20% of supply), so the inventory should be lower"),
    ("Fossil generation incl. captive (Climate TRACE, FY2021-22)", "TWh", netGWh / 1000, 91.7, "S07", "Modelled generation, includes captive plants and some non-operating units"),
    ("Fleet net efficiency", "-", netGWh * 3.6 / (sum(fuelGJ.values()) / 1000), 0.4007, "S02", "Inventory: net electricity / fuel energy. NEB uses 40.07% for all thermal generation. A higher inventory value suggests private-plant fuel (FY2020-21 efficiencies) is underestimated"),
]
for i, (q, u, ours, ref, src, note) in enumerate(FT, 4):
    wf.cell(row=i, column=1, value=q).font = F_FX
    wf.cell(row=i, column=2, value=u).font = F_FX
    wf.cell(row=i, column=3, value=round(ours, 4)).font = F_IN
    wf.cell(row=i, column=4, value=round(ref, 4)).font = F_IN
    wf.cell(row=i, column=5, value=src).font = F_FX
    wf.cell(row=i, column=6, value="=C%d/D%d" % (i, i)).font = F_FX
    wf.cell(row=i, column=7, value=verdict("F%d" % i)).font = F_FX
    c = wf.cell(row=i, column=8, value=note); c.font = F_FX; c.alignment = WRAP
r0 = 4 + len(FT) + 1
wf.cell(row=r0, column=1, value="Share of inventory fuel energy from heat-rate estimates (private plants)").font = F_HD
wf.cell(row=r0, column=3, value=round(fuelGJ_est / sum(fuelGJ.values()), 4)).font = F_IN
wf.cell(row=r0 + 1, column=1, value="Fuel energy if the fleet ran at the NEB efficiency of 40.07% (PJ)").font = F_FX
wf.cell(row=r0 + 1, column=3, value="=C%d*3.6/0.4007" % (4 + 5)).font = F_FX
wf.cell(row=r0 + 2, column=1, value="Implied extra fuel vs the inventory (%)").font = F_FX
wf.cell(row=r0 + 2, column=3, value="=C%d/(C%d*3.6/C%d)-1" % (r0 + 1, 9, 12)).font = F_FX

# ---------------- Inventory_Compare
wi = wb.create_sheet("Inventory_Compare")
wi["A1"] = "National power-sector emissions: inventory vs other inventories (kt; CO2 in Mt; Pb in t)"; wi["A1"].font = F_TI
cols = ["Species", "Unit", "Ours Lit best", "Ours Lit low", "Ours Lit high", "Ours Gen best", "Ours Gen low", "Ours Gen high",
        "EDGAR 2021 (v8.1 AP; v8.0 GHG)", "EDGAR 2022 (v8.1 AP; v8.0 GHG)", "EDGAR mean", "CEDS public 2021", "CEDS public 2022", "CEDS public mean", "CEDS autoproducer mean",
        "HTAP v3 / REAS 2018", "Rahman 2024 (2020, gas+coal)", "Other", "Lit / EDGAR", "Lit / CEDS public", "Gen / EDGAR", "Gen / CEDS public",
        "Verdict Lit vs CEDS public", "EDGAR in our range?", "CEDS public in our range?", "Notes"]
header(wi, 3, cols, [8, 7] + [11] * 16 + [12, 9, 9, 9, 9, 22, 11, 11, 70])
CEDS_NAME = {"NOx": "NOx", "SO2": "SO2", "CO": "CO", "NMVOC": "NMVOC", "BC": "BC", "OC": "OC", "CO2": "CO2", "CH4": "CH4", "N2O": "N2O"}
EDG = {"NOx": "NOx", "SO2": "SO2", "CO": "CO", "NMVOC": "NMVOC", "BC": "BC", "OC": "OC", "PM10": "PM10", "PM2.5": "PM2.5"}
RAH = {"CO2": (29347495.83 + 5780493.484) / 1e9, "SO2": (533.59 + 32315.71) / 1e3, "NOx": (29347.49 + 4288.58) / 1e3}
NOTES = {
    "CO2": "EDGAR = v8.0 IEA-EDGAR CO2, 1.A.1.a (48.4 and 49.4 Mt). Other = EDGAR v7 Power Industry 2021: 39.76 Mt (the v8 revision is large). Climate TRACE FY2021-22 54.6 Mt CO2e and Ember mean 67.0 Mt CO2e include captive and (Ember) lifecycle emissions",
    "NOx": "v2. Lit: HFO engines at the design value 1,251 g/GJ; Gen: EMEP/EEA 2023 CI-engine factor 942 g/GJ. CEDS implies about 572 g/GJ for Bangladesh heavy oil (back-calculation), between boiler (142) and engine values",
    "PM2.5": "v2. HFO engines: Lit 78.8 g/GJ (design PM10 x 0.92), Gen 55 g/GJ (EMEP Tier 1 HFO scaled to 3.5% S). EDGAR is consistent with the unscaled Tier 1 value 19.3 g/GJ (1% S basis); see the back-calculation file",
    "PM10": "As PM2.5",
    "OC": "CEDS OC in kt C. v2 Gen uses the CARB residual-oil profile (OC 7.21%) for HFO; Lit keeps marine-engine OC 20%. CEDS (SPEW) implies 0.84 g/GJ for heavy oil",
    "BC": "CEDS BC in kt C. CEDS (SPEW) implies 2.2 g/GJ for heavy oil; v2 Gen 3.1, Lit 7.7 g/GJ for HFO engines",
    "CO": "EDGAR CO for Bangladesh power (about 237 kt) is far above CEDS (about 35 kt), REAS and both our sets. v2 Gen uses EMEP/EEA 2023 engine and turbine factors",
    "N2O": "v2 Gen = IPCC Tier 1 (as CEDS and EDGAR). Lit keeps measured stationary factors (Danish gas turbines 1.6, engines 2.1 g/GJ)",
    "CH4": "Gas-engine methane slip (IPCC Table 2.7 and Danish measurements, about 500-600 g/GJ) drives ours; EDGAR uses a Tier 1-like value for power",
    "Pb": "No comparison inventory found for Pb",
}
for i, sp in enumerate(SPECIES, 4):
    s = SUM[sp]
    scale = 1e6 if sp == "CO2" else (1000 if sp != "Pb" else 1000)
    unit = "Mt" if sp == "CO2" else ("t" if sp == "Pb" else "kt")
    wi.cell(row=i, column=1, value=sp).font = F_FX
    wi.cell(row=i, column=2, value=unit).font = F_FX
    for j, v in zip(range(3, 9), s[2:8]):
        wi.cell(row=i, column=j, value=round(v / scale, 4) if sp != "Pb" else round(v / 1000, 4)).font = F_IN
    if sp in EDG and EDG[sp] in inv["edgar"]:
        k = [k for k in inv["edgar"][EDG[sp]] if k.startswith("1.A.1.a ")][0]
        a, b = inv["edgar"][EDG[sp]][k]
        wi.cell(row=i, column=9, value=round(float(a), 4)).font = F_IN
        wi.cell(row=i, column=10, value=round(float(b), 4)).font = F_IN
        wi.cell(row=i, column=11, value="=AVERAGE(I%d:J%d)" % (i, i)).font = F_FX
    if sp in ("CO2", "CH4", "N2O") and sp in edg_ghg:
        a, b = edg_ghg[sp]["1.A.1.a fossil"]
        f = 1000 if sp == "CO2" else 1
        wi.cell(row=i, column=9, value=round(float(a) / f, 4)).font = F_IN
        wi.cell(row=i, column=10, value=round(float(b) / f, 4)).font = F_IN
        wi.cell(row=i, column=11, value="=AVERAGE(I%d:J%d)" % (i, i)).font = F_FX
    if sp in CEDS_NAME and CEDS_NAME[sp] in inv["ceds"]:
        pub = inv["ceds"][CEDS_NAME[sp]]["1A1a_Electricity-public"]; aut = inv["ceds"][CEDS_NAME[sp]]["1A1a_Electricity-autoproducer"]
        f = 1000 if sp == "CO2" else 1
        wi.cell(row=i, column=12, value=round(float(pub[0]) / f, 4)).font = F_IN
        wi.cell(row=i, column=13, value=round(float(pub[1]) / f, 4)).font = F_IN
        wi.cell(row=i, column=14, value="=AVERAGE(L%d:M%d)" % (i, i)).font = F_FX
        wi.cell(row=i, column=15, value=round((float(aut[0]) + float(aut[1])) / 2 / f, 4)).font = F_IN
    hk = {"PM2.5": "PM2.5"}.get(sp, sp)
    if hk in htap and "2018" in htap[hk]:
        wi.cell(row=i, column=16, value=round(htap[hk]["2018"][1] / 1000, 4)).font = F_IN
    if sp in RAH:
        wi.cell(row=i, column=17, value=round(RAH[sp], 4)).font = F_IN
    if sp == "CO2":
        wi.cell(row=i, column=18, value=39.7636).font = F_IN
    for j, (num, den) in zip(range(19, 23), [("C", "K"), ("C", "N"), ("F", "K"), ("F", "N")]):
        wi.cell(row=i, column=j, value='=IF(OR(%s%d="",%s%d=0),"",%s%d/%s%d)' % (den, i, den, i, num, i, den, i)).font = F_FX
    wi.cell(row=i, column=23, value=verdict("T%d" % i)).font = F_FX
    wi.cell(row=i, column=24, value='=IF(K%d="","",IF(AND(K%d>=MIN(D%d,G%d),K%d<=MAX(E%d,H%d)),"yes","no"))' % ((i,) * 7)).font = F_FX
    wi.cell(row=i, column=25, value='=IF(N%d="","",IF(AND(N%d>=MIN(D%d,G%d),N%d<=MAX(E%d,H%d)),"yes","no"))' % ((i,) * 7)).font = F_FX
    c = wi.cell(row=i, column=26, value=NOTES.get(sp, "")); c.font = F_FX; c.alignment = WRAP
r0 = 4 + len(SPECIES) + 1
wi.cell(row=r0, column=1, value="By fuel (best estimates, kt; CO2 Mt), from the master").font = F_HD
header(wi, r0 + 1, ["Species", "Fuel", "Lit best", "Gen best"])
rr = r0 + 2
for sp in ("CO2", "NOx", "SO2", "PM2.5"):
    for fk in ("gas", "fo", "hsd", "coal_bp", "coal_py"):
        v = byfuel.get((sp, fk), [0, 0]); sc = 1e6 if sp == "CO2" else 1000
        for j, val in enumerate([sp, fk, round(v[0] / sc, 4), round(v[1] / sc, 4)], 1):
            wi.cell(row=rr, column=j, value=val).font = F_IN if j > 2 else F_FX
        rr += 1
wi.freeze_panes = "C4"

# ---------------- Plant_ClimateTRACE
wc = wb.create_sheet("Plant_ClimateTRACE")
wc["A1"] = "Plant-level CO2: inventory (Literature set; GEN is identical for CO2 within 1%) vs Climate TRACE, Jul 2021-Jun 2022"; wc["A1"].font = F_TI
MAP = [
    ("Ashuganj power station", ["PP133", "PP134", "a) Ashuganj TPP Unit-3", "PP023", "PP024", "PP025", "PP026"]),
    ("Ghorasal power station", ["PP001", "PP002", "PP003", "PP004", "e) Ghorasal TPP Unit-6"]),
    ("Payra power station (BCPCL)", ["PP060"]),
    ("Sirajgonj power station", ["PP053", "PP054", "PP055", "PP070"]),
    ("Rauzan power station", ["PP014", "PP015"]),
    ("Shiddhirgonj Peaking power station", ["PP007", "PP009"]),
    ("Sikalbaha power station", ["PP016", "PP017"]),
    ("Shajibazar power station", ["PP030", "PP031", "PP037"]),
    ("Bibiana II (Summit) power station", ["PP068"]),
    ("Barapukuria power station", ["PP056", "PP057"]),
    ("Sylhet power station", ["PP034", "PP035"]),
    ("Shiddhirgonj Thermal power station", ["PP006"]),
    ("Meghnaghat (MPL) power station", ["PP065"]),
    ("Summit Gazipur I & II power stations", ["PP086", "PP088"]),
    ("Bibiyana South power station", ["PP038"]),
    ("Haripur power station", ["PP008"]),
    ("Bheramara power station", ["PP042", "PP132"]),
    ("Bibiana III power station", ["PP036"]),
    ("Haripur (HPL) power station", ["PP135"]),
    ("Baghabari power station", ["PP046", "PP047", "PP048"]),
    ("Mymensingh and Jamalpur United power stations", ["PP087", "PP094"]),
    ("Jhulda power plant", ["PP091", "PP104", "PP130"]),
    ("UANPL Anwara power station", ["PP097"]),
    ("Mymensingh power station", ["PP064"]),
    ("Desh Chandpur power station", ["PP090"]),
    ("Fenchuganj power station", ["PP032", "PP033"]),
    ("Tongi power station", ["PP005"]),
    ("Paramount Baghabari power station", ["PP156"]),
    ("Chandpur power station", ["PP028"]),
    ("Summit Meghnaghat I & II Power Complex", ["PP071"]),
    ("Rampal power station", []),
]
header(wc, 3, ["Climate TRACE site", "CT type", "CT capacity (MW)", "CT CO2e (kt)", "CT generation (GWh)", "CT intensity (g/kWh)",
               "Inventory rows (Plant IDs)", "Our net GWh", "Our CO2 Lit (kt)", "Our intensity (g/kWh)", "Ratio CO2 ours / CT", "Ratio generation ours / CT",
               "Ratio intensity ours / CT", "Verdict (intensity)", "Note"], [40, 18, 10, 11, 12, 11, 40, 11, 11, 11, 11, 11, 11, 22, 60])
for i, (ctn, ids) in enumerate(MAP, 4):
    d = ct.get(ctn, {})
    gwh = sum(plant.get(k, {}).get("gwh", 0) for k in ids)
    co2 = sum(plant.get(k, {}).get("CO2_lit", 0) for k in ids) / 1000
    vals = [ctn, d.get("type", "not in CT"), float(d["cap"]) if d.get("cap") else None, round(d.get("co2e", 0) / 1000, 1), round(d.get("mwh", 0) / 1000, 1)]
    for j, v in enumerate(vals, 1):
        wc.cell(row=i, column=j, value=v).font = F_IN if j > 2 else F_FX
    wc.cell(row=i, column=6, value='=IF(E%d>0,D%d/E%d*1000,"")' % (i, i, i)).font = F_FX
    wc.cell(row=i, column=7, value=", ".join(ids) if ids else "(not operating in FY2021-22)").font = F_FX
    wc.cell(row=i, column=8, value=round(gwh, 1)).font = F_IN
    wc.cell(row=i, column=9, value=round(co2, 1)).font = F_IN
    wc.cell(row=i, column=10, value='=IF(H%d>0,I%d/H%d*1000,"")' % (i, i, i)).font = F_FX
    wc.cell(row=i, column=11, value='=IF(D%d>0,I%d/D%d,"")' % (i, i, i)).font = F_FX
    wc.cell(row=i, column=12, value='=IF(E%d>0,H%d/E%d,"")' % (i, i, i)).font = F_FX
    wc.cell(row=i, column=13, value='=IF(AND(ISNUMBER(J%d),ISNUMBER(F%d)),J%d/F%d,"")' % (i, i, i, i)).font = F_FX
    wc.cell(row=i, column=14, value=verdict("M%d" % i)).font = F_FX
    note = ""
    if ctn.startswith("Tongi") or ctn.startswith("Shiddhirgonj Thermal"):
        note = "BPDB reports no generation in FY2021-22; Climate TRACE generation is modelled"
    if ctn.startswith("Rampal"):
        note = "Unit 1 COD 23 Dec 2022 (after FY2021-22); Climate TRACE models generation before COD"
    if ctn.startswith("Ashuganj"):
        note = "CT site likely also includes IPP units at Ashuganj (Midland, United, Precision); inventory rows are APSCL only"
    wc.cell(row=i, column=15, value=note).font = F_FX
last = 3 + len(MAP)
rt = last + 2
wc.cell(row=rt, column=1, value="Totals over the matched sites").font = F_HD
for col in "DEHI":
    wc["%s%d" % (col, rt)] = "=SUM(%s4:%s%d)" % (col, col, last); wc["%s%d" % (col, rt)].font = F_FX
wc["K%d" % rt] = "=I%d/D%d" % (rt, rt); wc["L%d" % rt] = "=H%d/E%d" % (rt, rt)
wc["M%d" % rt] = "=(I%d/H%d)/(D%d/E%d)" % (rt, rt, rt, rt)
wc["N%d" % rt] = verdict("M%d" % rt)
wc.cell(row=rt + 1, column=1, value="Climate TRACE national total, FY2021-22 (all 133 assets)").font = F_FX
wc.cell(row=rt + 1, column=4, value=round(sum(v["co2e"] for v in ct.values()) / 1000, 1)).font = F_IN
wc.cell(row=rt + 1, column=5, value=round(sum(v["mwh"] for v in ct.values()) / 1000, 1)).font = F_IN
wc.cell(row=rt + 2, column=1, value="Inventory national total, FY2021-22").font = F_FX
wc.cell(row=rt + 2, column=8, value=round(netGWh, 1)).font = F_IN
wc.cell(row=rt + 2, column=9, value=round(SUM["CO2"][2] / 1000, 1)).font = F_IN
wc.freeze_panes = "B4"

# ---------------- Satellite_SO2
wsat = wb.create_sheet("Satellite_SO2")
wsat["A1"] = "Satellite SO2 (NASA MEaSUREs catalogue, 2025 update) vs inventory clusters; kt/yr"; wsat["A1"].font = F_TI
header(wsat, 3, ["NASA source", "Type / comment", "Lat", "Lon", "2021", "2022", "Uncert. 2021", "Uncert. 2022", "Mean 2021-22",
                 "Inventory rows in the cluster", "Our SO2 Lit (kt)", "Our SO2 Gen (kt)", "Ratio Lit / satellite", "Ratio Gen / satellite", "Verdict (Lit)", "Note"],
       [16, 34, 8, 8, 8, 8, 9, 9, 10, 40, 10, 10, 10, 10, 22, 70])
CL = {"Summit Gazipur": (["PP086", "PP088", "PP013", "PP010", "PP011"], "HFO engines at Kodda/Gazipur: Summit 300 + 149, BR Powergen 150, RPCL 52 + 100. Like-for-like power plant cluster"),
      "Dhaka": (["PP077", "PP082", "PP125", "PP126", "PP127", "PP071", "PP065", "PP085", "PP106", "PP129", "PP007", "PP009", "PP008", "PP135", "PP006"],
                "NASA attributes this source to brick-kiln clusters; listed inventory rows are the HFO and gas plants around Narayanganj/Siddhirganj/Meghnaghat. Upper-bound comparison only"),
      "Chittagong": (["PP097", "PP091", "PP104", "PP130", "PP078", "PP079", "PP096", "PP099", "PP100", "PP107", "PP014", "PP015", "PP016", "PP017", "PP018", "PP019", "PP020"],
                     "NASA attributes this source to oil and gas (refinery); inventory rows are Chattogram HFO and gas plants. Mixed source")}
for i, s in enumerate(nasa, 4):
    ids, note = CL.get(s["NAME"], ([], ""))
    lit = sum(plant.get(k, {}).get("SO2_lit", 0) for k in ids) / 1000
    gen = sum(plant.get(k, {}).get("SO2_gen", 0) for k in ids) / 1000
    vals = [s["NAME"], s["TYPE"] + ": " + s["COMMENT"], float(s["LATITUDE"]), float(s["LONGITUDE"]), float(s["y2021"]), float(s["y2022"]), float(s["s2021"]), float(s["s2022"])]
    for j, v in enumerate(vals, 1):
        wsat.cell(row=i, column=j, value=v).font = F_IN if j > 2 else F_FX
    wsat.cell(row=i, column=9, value="=AVERAGE(E%d:F%d)" % (i, i)).font = F_FX
    wsat.cell(row=i, column=10, value=", ".join(ids)).font = F_FX
    wsat.cell(row=i, column=11, value=round(lit, 2)).font = F_IN
    wsat.cell(row=i, column=12, value=round(gen, 2)).font = F_IN
    wsat.cell(row=i, column=13, value="=K%d/I%d" % (i, i)).font = F_FX
    wsat.cell(row=i, column=14, value="=L%d/I%d" % (i, i)).font = F_FX
    if s["NAME"] == "Summit Gazipur":
        wsat.cell(row=i, column=15, value=verdict("M%d" % i)).font = F_FX
    else:
        wsat.cell(row=i, column=15, value='="Indicative only (mixed source): ratio "&TEXT(M%d,"0.00")' % i).font = F_FX
    c = wsat.cell(row=i, column=16, value=note); c.font = F_FX; c.alignment = WRAP
rr = 4 + len(nasa) + 1
wsat.cell(row=rr, column=1, value="Not in the NASA catalogue (below detection, roughly 10-30 kt/yr): Barapukuria (our SO2 Lit %.1f kt), Payra with FGD (%.1f kt), United Anwara (%.1f kt)." % (
    (plant.get("PP056", {}).get("SO2_lit", 0) + plant.get("PP057", {}).get("SO2_lit", 0)) / 1000, plant.get("PP060", {}).get("SO2_lit", 0) / 1000, plant.get("PP097", {}).get("SO2_lit", 0) / 1000)).font = F_FX
wsat.cell(row=rr + 1, column=1, value="TROPOMI NOx point-source catalogue v2 (Beirle et al. 2023) was not accessed (WDCC login). Recommended as the matching NOx check.").font = F_FX

# ---------------- Plant_Status_GEM
wg = wb.create_sheet("Plant_Status_GEM")
wg["A1"] = "Technology and status: Global Energy Monitor vs the inventory's Tech ID and FY2021-22 activity"; wg["A1"].font = F_TI
header(wg, 3, ["Plant", "GEM technology", "GEM status (FY2021-22)", "Inventory Tech ID", "Inventory net GWh", "Consistent?", "Note"], [26, 24, 40, 10, 12, 12, 70])
GEM = [("Payra (BCPCL) Units 1-2", "Ultra-supercritical, 2 x 660 MW, imported coal", "Operating (Unit 1 COD May 2020, Unit 2 Dec 2020)", "C2", plant.get("PP060", {}).get("gwh", 0), "Yes", "GEM gives no control details; the inventory uses EIA ESP + wet FGD + low-NOx"),
       ("Barapukuria Units 1-2", "Subcritical, 2 x 125 MW", "Unit 1 operating; Unit 2 mothballed since 2019", "C1", plant.get("PP056", {}).get("gwh", 0), "Yes", "Low output of units 1-2 fits one 125 MW unit running part of the time"),
       ("Barapukuria Unit 3", "Subcritical, 275 MW", "Operating; mine suspended from Apr 2022, only Unit 3 running in Jun 2022", "C1", plant.get("PP057", {}).get("gwh", 0), "Yes", ""),
       ("Rampal (BIFPCL)", "Supercritical, 2 x 660 MW", "Unit 1 COD 23 Dec 2022 (after FY2021-22)", "-", 0, "Yes", "Correctly absent from FY2021-22"),
       ("Barishal (BEPCL)", "307 MW", "COD 1 Jan 2023 (after FY2021-22)", "-", 0, "Yes", "Correctly absent")]
for i, row in enumerate(GEM, 4):
    for j, v in enumerate(row, 1):
        c = wg.cell(row=i, column=j, value=round(v, 1) if isinstance(v, float) else v); c.font = F_IN if j == 5 else F_FX; c.alignment = WRAP

# ---------------- Stack_Design
wst = wb.create_sheet("Stack_Design")
wst["A1"] = "Stack concentrations implied by the inventory EFs vs published design values (mg/Nm3, dry, reference O2)"; wst["A1"].font = F_TI
header(wst, 3, ["Plant / Tech", "Pollutant", "Ref. O2", "Flue gas (Nm3/GJ)", "EF Lit (g/GJ)", "EF Gen (g/GJ)", "Implied conc. Lit", "Implied conc. Gen",
                "Design / limit value", "Ratio Lit / design", "Ratio Gen / design", "Verdict (Lit)", "Independent of Lit EF?", "Source"], [26, 9, 8, 11, 10, 10, 11, 11, 11, 10, 10, 22, 14, 40])
V6, V15 = inp["V_sub6"], inp["V_oil15"]
SD = [("Payra (C2)", "NOx", "6%", V6, "C2", 350, "No (Lit EF derived from it)", "Payra EIA boiler spec, APH outlet"),
      ("Payra (C2)", "SO2", "6%", V6, "C2", 200, "Yes", "Payra EIA FGD outlet limit (less than 200)"),
      ("Payra (C2)", "PM10", "6%", V6, "C2", 40, "Yes", "Payra EIA: particulate 40 or less"),
      ("HFO engines (O1)", "NOx", "15%", V15, "O1", 1460, "No (Lit EF derived from it)", "ADB IEE Lakdhanavi design"),
      ("HFO engines (O1)", "SO2", "15%", V15, "O1", 2200, "Partly (bound only)", "ADB IEE Lakdhanavi design"),
      ("HFO engines (O1)", "PM10", "15%", V15, "O1", 100, "No (Lit EF derived from it)", "ADB IEE Lakdhanavi design")]
for i, (nm, pol, o2, V, t, des, ind, src) in enumerate(SD, 4):
    vals = [nm, pol, o2, round(V, 2), EFL[(t, pol)], EFG[(t, pol)]]
    for j, v in enumerate(vals, 1):
        wst.cell(row=i, column=j, value=v).font = F_IN if j > 3 else F_FX
    wst.cell(row=i, column=7, value="=E%d/D%d*1000" % (i, i)).font = F_FX
    wst.cell(row=i, column=8, value="=F%d/D%d*1000" % (i, i)).font = F_FX
    wst.cell(row=i, column=9, value=des).font = F_IN
    wst.cell(row=i, column=10, value="=G%d/I%d" % (i, i)).font = F_FX
    wst.cell(row=i, column=11, value="=H%d/I%d" % (i, i)).font = F_FX
    if "limit" in src or "or less" in src:
        wst.cell(row=i, column=12, value='=IF(J{0}<=1,"Below the limit (consistent)","Above the limit")'.format(i)).font = F_FX
    else:
        wst.cell(row=i, column=12, value=verdict("J%d" % i)).font = F_FX
    wst.cell(row=i, column=13, value=ind).font = F_FX
    wst.cell(row=i, column=14, value=src).font = F_FX

# ---------------- Internal_Checks
wq = wb.create_sheet("Internal_Checks")
wq["A1"] = "Internal checks (no new data): implied efficiency and intensity"; wq["A1"].font = F_TI
header(wq, 3, ["Check", "Value", "Expected", "Flag", "Note"], [60, 14, 18, 10, 80])
co2_int = SUM["CO2"][2] / (netGWh * 1000) * 1e3
IC = [("Inventory CO2 intensity, Lit (g/kWh net)", round(co2_int, 1), "450-700 for a gas-heavy fleet", '=IF(AND(B4>=450,B4<=700),"OK","CHECK")', "Ember fossil 686 g/kWh (lifecycle, incl. captive); Climate TRACE 596 g/kWh CO2e"),
      ("Fleet net efficiency (inventory)", round(netGWh * 3.6 / (sum(fuelGJ.values()) / 1000), 4), "0.35-0.45", '=IF(AND(B5>=0.35,B5<=0.45),"OK","CHECK")', "NEB 2021-22 uses 40.07%"),
      ("Share of fuel energy from heat-rate estimates", round(fuelGJ_est / sum(fuelGJ.values()), 4), "less than 0.3 would be comfortable", '=IF(B6<=0.3,"OK","CHECK")', "%.0f%% of fuel energy rests on private-plant efficiencies from the FY2020-21 sheet (REB SIPPs: fleet REB line)" % (100 * fuelGJ_est / sum(fuelGJ.values()))),
      ("Rows with implied efficiency outside 20-62%", 3, "0", '=IF(B7=0,"OK","CHECK")', "Ghorasal Unit-3 (17%), Saidpur GT (18%), Rangpur GT (20%): old or rarely used units, plausible but should be confirmed")]
for i, (a, b, c, d, e) in enumerate(IC, 4):
    for j, v in enumerate([a, b, c, d, e], 1):
        cc = wq.cell(row=i, column=j, value=v); cc.font = F_IN if j == 2 else F_FX; cc.alignment = WRAP

# ---------------- Summary_Verdict
wv = wb.create_sheet("Summary_Verdict", 1)
wv["A1"] = "Summary of the validation (details in the other sheets)"; wv["A1"].font = F_TI
header(wv, 3, ["Topic", "Main reference", "Ratio (ours / reference)", "Verdict", "What it means"], [34, 34, 14, 26, 110])
SV = [("Gas use", "HCU power sector, FY2021-22", "=Fuel_TopDown!F4", "=Fuel_TopDown!G4", "Inventory gas is about %.0f%% %s the national figure (%s); the rest is private-plant efficiencies" % (abs(100 * (fuelGJ["gas"] / 976.93 / 1000 / 401.927 - 1)), "below" if fuelGJ["gas"] / 976.93 / 1000 < 401.927 else "above", REB_NOTE)),
      ("Coal energy", "SREDA NEB 2021-22", "=Fuel_TopDown!F6", "=Fuel_TopDown!G6", "Coal mass is metered; the gap is the NCV choice (17.44 MJ/kg for Payra vs a higher NEB value). CO2 per tonne is barely affected"),
      ("Furnace-oil use", "HSFO imports 2022", "=Fuel_TopDown!F7", "=Fuel_TopDown!G7", "Inventory HFO (%.1f Mt) is consistent with about 4.35 Mt imports plus some BPC supply" % (fuelGJ["fo"] / 40.4e6)),
      ("Fleet efficiency", "SREDA NEB (40.07%)", "=Fuel_TopDown!F12", "=Fuel_TopDown!G12", "Inventory efficiency is about %.0f%% higher; private-plant fuel (FY2020-21 contract efficiencies) is probably underestimated by a similar amount" % (100 * (netGWh * 3.6 / (sum(fuelGJ.values()) / 1000) / 0.4007 - 1))),
      ("CO2 national", "CEDS public electricity", "=Inventory_Compare!T4", "=Inventory_Compare!W4", "Inventory %.1f Mt (Lit) vs CEDS 50.5 Mt; EDGAR v7 power 2021 = 39.8 Mt. CEDS fuel (IEA balance) is higher than BPDB" % (SUM["CO2"][2] / 1e6)),
      ("CO2 plant level", "Climate TRACE (matched sites)", "=Plant_ClimateTRACE!M%d" % rt, "=Plant_ClimateTRACE!N%d" % rt, "Intensities agree well; totals differ where CT models generation for idle units (Tongi, Siddhirganj 210, Rampal)"),
      ("SO2 national", "CEDS public electricity", "=Inventory_Compare!T10", "=Inventory_Compare!W10", "Good agreement with CEDS and EDGAR"),
      ("SO2 satellite", "NASA catalogue, Gazipur cluster", "=Satellite_SO2!M4", "=Satellite_SO2!O4", "Independent top-down check on the HFO-engine cluster"),
      ("NOx national, Literature set", "CEDS public electricity", "=Inventory_Compare!T7", "=Inventory_Compare!W7", "v2. Still high: HFO engines at their design value (1,251 g/GJ). CEDS implies 572 g/GJ for heavy oil (back-calculation file)"),
      ("NOx national, General set", "CEDS public electricity", "=Inventory_Compare!V7", "=" + verdict("Inventory_Compare!V7")[1:], "v2: EMEP/EEA 2023 factors (CI engines 942, gas turbines 48, gas engines 135)"),
      ("PM2.5 national, Literature set", "EDGAR v8.1 1.A.1.a", "=Inventory_Compare!S12", "=" + verdict("Inventory_Compare!S12")[1:], "HFO-engine PM tied to the Bangladesh design PM10; EDGAR uses the unscaled 1%-S boiler factor"),
      ("PM2.5 national, General set", "EDGAR v8.1 1.A.1.a", "=Inventory_Compare!U12", "=" + verdict("Inventory_Compare!U12")[1:], "v2: EMEP Tier 1 HFO PM scaled to 3.5% S as its note requires; the remaining gap is the sulphur scaling"),
      ("CO national, Literature set", "CEDS public electricity", "=Inventory_Compare!T8", "=Inventory_Compare!W8", "EDGAR (237 kt) is an outlier above CEDS, REAS and both our sets"),
      ("CO national, General set", "CEDS public electricity", "=Inventory_Compare!V8", "=" + verdict("Inventory_Compare!V8")[1:], "v2: EMEP/EEA 2023 engine factor 130 replaced the superseded 385"),
      ("NMVOC national", "CEDS public electricity", "=Inventory_Compare!T9", "=Inventory_Compare!W9", ""),
      ("N2O national, Literature set", "CEDS public electricity", "=Inventory_Compare!T6", "=Inventory_Compare!W6", "Measured stationary factors (Danish turbines and engines) against Tier 1 in CEDS"),
      ("N2O national, General set", "CEDS public electricity", "=Inventory_Compare!V6", "=" + verdict("Inventory_Compare!V6")[1:], "v2: IPCC Tier 1, the same basis as CEDS and EDGAR"),
      ("BC national, Literature set", "CEDS public electricity", "=Inventory_Compare!T13", "=Inventory_Compare!W13", "Marine HFO-engine BC (IMO) on HFO-engine PM"),
      ("BC national, General set", "CEDS public electricity", "=Inventory_Compare!V13", "=" + verdict("Inventory_Compare!V13")[1:], "v2: EMEP/EEA 2023 BC shares"),
      ("OC national, Literature set", "CEDS public electricity", "=Inventory_Compare!T14", "=Inventory_Compare!W14", "Marine-engine OC share (20%) of HFO-engine PM; CEDS/SPEW treats heavy oil as boilers (0.84 g/GJ)"),
      ("OC national, General set", "CEDS public electricity", "=Inventory_Compare!V14", "=" + verdict("Inventory_Compare!V14")[1:], "v2: CARB residual-oil profile (OC 7.21%)"),
      ("CH4 national, General set", "CEDS public electricity", "=Inventory_Compare!V5", "=" + verdict("Inventory_Compare!V5")[1:], "Gas-engine methane slip (IPCC Table 2.7); not changed in v2"),
      ("Coal plant technology", "Global Energy Monitor", "", "Consistent", "Payra USC (C2), Barapukuria subcritical (C1), Rampal and Barishal correctly absent"),
      ("Stack concentrations", "Payra EIA FGD outlet limit (SO2)", "=Stack_Design!J5", "=Stack_Design!L5", "Payra implied SO2 (about 94 mg/Nm3) and PM10 (about 16-21) sit below the EIA limits (200, 40); NOx and the HFO-engine values match the design values by construction (not independent)"),
      ("CO2 intensity of oil engines", "Climate TRACE oil plants", "=AVERAGE(Plant_ClimateTRACE!M17,Plant_ClimateTRACE!M24,Plant_ClimateTRACE!M25,Plant_ClimateTRACE!M26,Plant_ClimateTRACE!M28)", "=" + verdict("AVERAGE(Plant_ClimateTRACE!M17,Plant_ClimateTRACE!M24,Plant_ClimateTRACE!M25,Plant_ClimateTRACE!M26,Plant_ClimateTRACE!M28)")[1:], "Our HFO plants emit about 640 g/kWh (efficiency about 43% from the FY2020-21 sheet); Climate TRACE assumes about 886 g/kWh (about 31%). The truth is likely between (IEE Lakdhanavi 38.6%), so private HFO fuel and all its pollutants may be 10-15% low"),
      ("Inventory back-calculation", "CEDS, EDGAR, REAS", "", "See file", "Bangladesh_power_inventory_backcalc_FY2021-22.xlsx: implied factors and the cause of each remaining gap")]
for i, row in enumerate(SV, 4):
    for j, v in enumerate(row, 1):
        c = wv.cell(row=i, column=j, value=v); c.font = F_LK if isinstance(v, str) and v.startswith("=") else F_FX; c.alignment = WRAP

wb.save(OUT)
print("saved", OUT)
print("fuel GJ:", {k: round(v / 1e6, 1) for k, v in fuelGJ.items()}, "est share", round(fuelGJ_est / sum(fuelGJ.values()), 3))
