"""
Revise the General (guidebook) emission factor set to v2.

Edits Bangladesh_power_EF_table_2022.xlsx in place (formulas kept, same EF_table layout the
master builder reads) and writes a Revision_log sheet. v1 values for the log are read from
99_Archive\\archive_v1_2026-11-07\\Bangladesh_power_EF_table_2022.xlsx.

Rules (project decisions of 8 Nov 2026):
  * EMEP/EEA 2023 Tier 2 tables wherever the 2023 guidebook has a table for the technology
    (3-14 gas boilers, 3-19 gas turbines, 3-20 GT on gas oil, 3-21 CI engines on gas oil,
     3-22 gas engines, 3-2 / 3-11 hard coal).
  * O1 (HFO engines, no guidebook table): engine-driven species (NOx, CO, NMVOC) from
    Table 3-21; fuel-driven species (PM10, PM2.5, BC) from Table 3-6 (HFO), with PM scaled
    from the table's 1% S basis to the fuel S with the AP-42 1.3 No. 6 oil relation.
  * N2O: IPCC 2006 Table 2.2 Tier 1 for every technology.
  * CH4: IPCC 2006 Table 2.6 / 2.7 by technology and configuration, Tier 1 otherwise.
  * BC: EMEP 2023 fraction of PM2.5 where listed; 0 where EMEP says not applicable or not
    estimated (stated in the notes).
  * OC: CARB (2015) stationary-combustion PM2.5 profiles PM1101 to PM1105 (dilution sampling),
    closest match by fuel and combustion type; coal keeps the v1 judgement (flagged).

Run:  python revise_EF_general_2022_v2.py
Then recalculate in Excel (COM) before the master is rebuilt.
"""
import os
import shutil
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

HERE = os.path.dirname(os.path.abspath(__file__))
FILE = os.path.join(HERE, "Bangladesh_power_EF_table_2022.xlsx")
ROOT = os.path.dirname(HERE)  # project root (folder layout of 9 Nov 2026)
V1 = os.path.join(ROOT, "99_Archive", "archive_v1_2026-11-07", "Bangladesh_power_EF_table_2022.xlsx")
assert os.path.exists(V1), "archive v1 copy missing"

BLUE = "FF0000FF"
BLACK = "FF000000"
GREEN = "FF008000"
F_IN = Font(name="Arial", size=10, color=BLUE)
F_FX = Font(name="Arial", size=10, color=BLACK)
F_LK = Font(name="Arial", size=10, color=GREEN)
F_TX = Font(name="Arial", size=10)
F_B = Font(name="Arial", size=10, bold=True)
F_HD = Font(name="Arial", size=10, bold=True, color="FFFFFFFF")
FILL_HD = PatternFill("solid", fgColor="FF1F3864")
FILL_V2 = PatternFill("solid", fgColor="FFFFF2CC")
WRAP = Alignment(wrap_text=True, vertical="top")

wb = openpyxl.load_workbook(FILE)
v1 = openpyxl.load_workbook(V1, data_only=True)
wi = wb["Inputs"]
we = wb["EF_table"]

# ------------------------------------------------------------------ Inputs: section v2
KEY = {}
for r in range(1, wi.max_row + 1):
    k = wi.cell(r, 1).value
    if isinstance(k, str) and wi.cell(r, 3).value is not None:
        KEY[k] = r
assert "v2_s_a" not in KEY, "Inputs already carry the v2 section; restore v1 before re-running"
for k in ("s_hfo", "s_hfo_lo"):
    assert k in KEY, k

r0 = wi.max_row + 2
wi.cell(r0, 1, "H. v2 additions (8 Nov 2026): HFO PM sulphur scaling and PM2.5 speciation fractions").font = F_B
rows = [
    ("v2_s_a", "AP-42 1.3 filterable PM, No. 6 oil: coefficient on sulphur", 9.19, "lb/10^3 gal per wt% S",
     "US EPA AP-42 Section 1.3, Table 1.3-1: PM = 9.19(S) + 3.22 lb/10^3 gal for No. 6 oil"),
    ("v2_s_b", "AP-42 1.3 filterable PM, No. 6 oil: constant", 3.22, "lb/10^3 gal", "Same table"),
    ("v2_s_basis", "Sulphur basis of the EMEP/EEA 2023 Table 3-6 PM factors", 1, "wt% S",
     "EMEP/EEA 2023 Table 3-6 note: PM factors are based on a sulphur content of 1%"),
    ("v2_f_s_c", "PM scaling factor at the central furnace-oil S", "=({a}*{s}*100+{b})/({a}*{basis}+{b})", "-", "Derived"),
    ("v2_f_s_lo", "PM scaling factor at the low furnace-oil S", "=({a}*{slo}*100+{b})/({a}*{basis}+{b})", "-", "Derived"),
    ("v2_e36_pm10", "EMEP/EEA 2023 Table 3-6 (HFO, Tier 1) PM10", 25.2, "g/GJ (NCV)", "EMEP/EEA 2023 Table 3-6 (US EPA 2010, chapter 1.3)"),
    ("v2_e36_pm25", "EMEP/EEA 2023 Table 3-6 (HFO, Tier 1) PM2.5", 19.3, "g/GJ (NCV)", "Same table"),
    ("v2_e36_pm10_hi", "Table 3-6 PM10, upper 95% limit (kept as printed)", 150, "g/GJ (NCV)", "Same table"),
    ("v2_e36_pm25_hi", "Table 3-6 PM2.5, upper 95% limit (kept as printed)", 90, "g/GJ (NCV)", "Same table"),
    ("v2_o1_pm10", "O1 PM10, Table 3-6 scaled to the central S", "={e10}*{fc}", "g/GJ (NCV)", "Derived"),
    ("v2_o1_pm10_lo", "O1 PM10, Table 3-6 scaled to the low S", "={e10}*{flo}", "g/GJ (NCV)", "Derived"),
    ("v2_o1_pm25", "O1 PM2.5, Table 3-6 scaled to the central S", "={e25}*{fc}", "g/GJ (NCV)", "Derived"),
    ("v2_o1_pm25_lo", "O1 PM2.5, Table 3-6 scaled to the low S", "={e25}*{flo}", "g/GJ (NCV)", "Derived"),
    ("v2_oc_1101", "CARB PM1101 gas-fired boilers: OC share of PM2.5", 0.5284, "fraction",
     "CARB (2015) PM speciation profiles PM1101-PM1105, Table 2 (dilution sampling); EC 11.26%"),
    ("v2_oc_1103", "CARB PM1103 gas-fired combined cycle and cogeneration: OC share", 0.6310, "fraction", "Same report; EC 2.32%"),
    ("v2_oc_1104", "CARB PM1104 oil-fired boilers (No. 6 oil): OC share", 0.0721, "fraction", "Same report; EC 6.48%, sulfate 54.80%"),
    ("v2_oc_1105", "CARB PM1105 backup generator diesel engines: OC share", 0.2162, "fraction", "Same report; EC 76.65%"),
]
rr = r0 + 1
for k, name, val, unit, src in rows:
    KEY[k] = rr
    rr += 1


def C(k):
    return "$C$%d" % KEY[k]


for i, (k, name, val, unit, src) in enumerate(rows):
    r = KEY[k]
    wi.cell(r, 1, k).font = F_TX
    wi.cell(r, 2, name).font = F_TX
    if isinstance(val, str):
        f = val.format(a=C("v2_s_a"), b=C("v2_s_b"), s=C("s_hfo"), slo=C("s_hfo_lo"), basis=C("v2_s_basis"),
                       e10=C("v2_e36_pm10"), e25=C("v2_e36_pm25"), fc=C("v2_f_s_c"), flo=C("v2_f_s_lo"))
        wi.cell(r, 3, f).font = F_FX
    else:
        wi.cell(r, 3, val).font = F_IN
    wi.cell(r, 4, unit).font = F_TX
    wi.cell(r, 5, src).font = F_TX


def I(k):
    return "Inputs!$C$%d" % KEY[k]


# ------------------------------------------------------------------ EF_table rows
ROW = {}
for r in range(4, we.max_row + 1):
    t, p = we.cell(r, 2).value, we.cell(r, 6).value
    if t and p:
        ROW[(t, p)] = r
assert len(ROW) == 99, len(ROW)

LOG = []   # (tech, pol, what changed, reason)


def num(v):
    return F_IN if not isinstance(v, str) else (F_LK if "Inputs!" in v else F_FX)


def setrow(t, p, c=None, lo=None, hi=None, rtype=None, src=None, srclh=None, status=None, note=None,
           frac=None, why=""):
    r = ROW[(t, p)]
    for col, v in ((7, c), (8, lo), (9, hi)):
        if v is not None:
            we.cell(r, col, v).font = num(v)
    if frac is not None:
        for col, v in zip((11, 12, 13), frac):
            we.cell(r, col, v).font = num(v)
    for col, v in ((14, rtype), (15, src), (16, srclh), (17, status), (18, note)):
        if v is not None:
            we.cell(r, col, v).font = F_TX
            we.cell(r, col).alignment = WRAP
    for col in range(7, 19):
        we.cell(r, col).fill = FILL_V2
    LOG.append((t, p, why))


def pm25row(t):
    return ROW[(t, "PM2.5")]


def frac_formulas(t, p, cap_by_bc=False):
    """BC/OC central/low/high = fraction x PM2.5 (same row layout as v1)."""
    r, q = ROW[(t, p)], pm25row(t)
    if not cap_by_bc:
        return ("=K{r}*G{q}".format(r=r, q=q), "=L{r}*H{q}".format(r=r, q=q), "=M{r}*I{q}".format(r=r, q=q))
    b = ROW[(t, "BC")]
    return ("=MIN(K{r}*G{q},G{q}-G{b})".format(r=r, q=q, b=b),
            "=MIN(L{r}*H{q},H{q}-H{b})".format(r=r, q=q, b=b),
            "=MIN(M{r}*I{q},I{q}-I{b})".format(r=r, q=q, b=b))


E23 = "EMEP/EEA 2023, 1.A.1 Table "
CI = "EMEP 95% CI"
N2O_T1 = {"G": (0.1, 0.03, 0.3, "natural gas"), "O": (0.6, 0.2, 2, "residual fuel oil"), "D": (0.6, 0.2, 2, "gas/diesel oil"),
          "C": (1.5, 0.5, 5, "coal")}

# --- N2O: IPCC Tier 1 everywhere (Q1)
for t in ("G1", "G2", "G3", "G4", "O1", "D1", "D2", "C1", "C2"):
    c, lo, hi, fuel = N2O_T1[t[0]]
    setrow(t, "N2O", c, lo, hi, "IPCC default range",
           "IPCC 2006 Vol.2 Ch.2 Table 2.2, %s, energy industries (Tier 1)" % fuel, "Same", "Verified",
           "v2: Tier 1 for all technologies (project decision 8 Nov 2026). N2O from power is not a key category in Bangladesh, "
           "and IPCC Table 2.6 gives no N2O for engines",
           why="N2O set to IPCC Tier 1 (decision Q1)")

# --- CH4: IPCC Table 2.6 by configuration
setrow("G2", "CH4", 1, 0.33, 3, "Factor of 3", "IPCC 2006 Table 2.6, natural gas combined cycle", "IPCC: CH4 uncertain by about a factor of 3",
       "Verified", "v2: mapped by cycle, not by combustor type. 96% of G2/G3 fuel is burnt in combined-cycle units; the simple-cycle "
       "units (3.9%, 11.8 PJ) would take 4 g/GJ, adding about 0.035 kt",
       why="CH4 mapped to the IPCC combined-cycle row (was the simple-cycle GT row)")
setrow("G3", "CH4", 1, 0.33, 3, "Factor of 3", "IPCC 2006 Table 2.6, natural gas combined cycle", "Same", "Verified",
       "v2: unchanged value, source text checked against IPCC Table 2.6", why="Source checked (value unchanged)")
for t in ("O1", "D2"):
    setrow(t, "CH4", 4, 1.33, 12, "Factor of 3", "IPCC 2006 Table 2.6, large diesel oil engines > 600 hp (447 kW)",
           "IPCC: CH4 uncertain by about a factor of 3", "Verified",
           "v2: technology-specific row replaces the Tier 1 value 3" + ("; applied to furnace-oil engines" if t == "O1" else ""),
           why="CH4 from IPCC Table 2.6 large diesel engines (was Tier 1)")

# --- G1: Table 3-14
for p in ("NOx", "CO", "NMVOC"):
    setrow("G1", p, rtype=CI, src=E23 + "3-14 (boilers, natural gas)", srclh="Same", status="Verified",
           note="v2: value identical to the 2019 edition (Table 3-12)", why="Source moved to the 2023 edition (value unchanged)")
setrow("G1", "SO2", 0.244, 0, 0.458, "EMEP 95% CI (low set to 0)", E23 + "3-14 (DBI 2014, Fluxys 2009-2011)",
       "Low 0: Bangladesh gas has about zero H2S", "Verified", "v2: 2023 Tier 2 value replaces the 2019 Tier 1 US-region value 0.281",
       why="SO2 from Table 3-14")
for p in ("PM10", "PM2.5"):
    setrow("G1", p, 0.14, 0.09, 0.19, CI, E23 + "3-14 (UBA 2019), printed as < 0.14", "Same", "Verified",
           "v2: replaces the superseded 2019 value 0.89", why="PM from the 2023 table (was 0.89)")
setrow("G1", "BC", frac=(0, 0, 0), rtype="Not applicable", src=E23 + "3-14 lists BC as not applicable for gas boilers", srclh="Same",
       status="Verified", note="v2: BC = 0 as the guidebook states (CARB PM1101 shows EC 11.26% of a very small PM2.5)",
       why="BC set to 0 (Table 3-14: not applicable)")
setrow("G1", "OC", frac=("=" + I("v2_oc_1101"),) * 3, rtype="Profile share", src="CARB (2015) profile PM1101, gas-fired boilers: OC 52.84% of PM2.5",
       srclh="Fixed share x PM2.5 low/high", status="Verified", note="v2: replaces the England et al. (2004) judgement of 50%",
       why="OC share from CARB PM1101")

# --- G2 and G3: Table 3-19
for t in ("G2", "G3"):
    setrow(t, "NOx", 48, 28, 68, CI, E23 + "3-19 (gas turbines, gaseous fuels; Nielsen et al. 2010)", "Same", "Verified",
           "v2: the guidebook gives one factor for all gas turbines. No G2 unit is documented as a conventional (diffusion-flame) "
           "combustor, so AP-42 uncontrolled (153) is no longer used. The Literature set keeps a separate G2 factor"
           if t == "G2" else "v2: source moved to the 2023 edition (value unchanged)",
           why="NOx from Table 3-19 (was AP-42 uncontrolled 153)" if t == "G2" else "Source moved to 2023 edition")
    setrow(t, "CO", 4.8, 1, 70, CI, E23 + "3-19 (Nielsen et al. 2010)", "Same", "Verified",
           "v2: replaces the 2009 Table 3-20 value 39.2" if t == "G2" else "v2: unchanged value",
           why="CO from Table 3-19 (was 39.2)" if t == "G2" else "Source moved to 2023 edition")
    setrow(t, "NMVOC", 1.6, 0.5, 7.6, CI, E23 + "3-19 (Nielsen et al. 2010)", "Same", "Verified",
           "v2: replaces the 2009 value 1.0" if t == "G2" else "v2: unchanged value",
           why="NMVOC from Table 3-19" if t == "G2" else "Source moved to 2023 edition")
    setrow(t, "SO2", 0.244, 0, 0.458, "EMEP 95% CI (low set to 0)", E23 + "3-19 (DBI 2014, Fluxys 2009-2011)",
           "Low 0: Bangladesh gas has about zero H2S", "Verified", "v2: 2023 value", why="SO2 from Table 3-19")
    for p in ("PM10", "PM2.5"):
        setrow(t, p, 0.2, 0.05, 0.8, CI, E23 + "3-19 (BUWAL 2001), printed as < 0.2", "Same", "Verified",
               "v2: replaces the 2009 value 0.908" if t == "G2" else "v2: unchanged value",
               why="PM from Table 3-19" + (" (was 0.908)" if t == "G2" else ""))
    setrow(t, "BC", frac=(0, 0, 0), rtype="Not estimated", src=E23 + "3-19 lists BC as not estimated for gas turbines",
           srclh="Same", status="Verified", note="v2: BC = 0 under the agreed rule (CARB PM1103 shows EC 2.32% of a very small PM2.5)",
           why="BC set to 0 (Table 3-19: not estimated)")
    setrow(t, "OC", frac=("=" + I("v2_oc_1103"),) * 3, rtype="Profile share",
           src="CARB (2015) profile PM1103, gas-fired combined cycle and cogeneration: OC 63.10% of PM2.5",
           srclh="Fixed share x PM2.5 low/high", status="Verified", note="v2: replaces the England et al. (2004) judgement of 50%",
           why="OC share from CARB PM1103")

# --- G4: Table 3-22
setrow("G4", "NOx", 135, 65, 200, CI, E23 + "3-22 (stationary engines, natural gas; Nielsen et al. 2010)", "Same", "Verified",
       "v2: replaces the v1 judgement 343 (IFC dual-fuel limit); the Bangladesh gas engines are spark-ignition, lean-burn",
       why="NOx from Table 3-22 (was judgement 343)")
setrow("G4", "CO", 56, 20, 135, CI, E23 + "3-22 (Nielsen et al. 2010)", "Same", "Verified",
       "v2: replaces AP-42 3.2 full-load 151", why="CO from Table 3-22 (was 151)")
setrow("G4", "NMVOC", 89, 45, 135, CI, E23 + "3-22 (Nielsen et al. 2010)", "Same", "Verified",
       "v2: replaces AP-42 3.2 VOC 56. Mostly from lubricant use, per the table note", why="NMVOC from Table 3-22 (was 56)")
setrow("G4", "SO2", 0.5, 0.1, 1, CI, E23 + "3-22 (BUWAL 2001)", "Same", "Verified", "v2: 2023 value", why="SO2 from Table 3-22")
for p in ("PM10", "PM2.5"):
    setrow("G4", p, 2, 1, 3, CI, E23 + "3-22 (BUWAL 2001)", "Same", "Verified", "v2: replaces 1.5 (2009) and the AP-42 bounds",
           why="PM from Table 3-22 (was 1.5)")
setrow("G4", "BC", frac=(0.025, 0.01, 0.063), rtype="Fraction of PM2.5", src=E23 + "3-22: BC 2.5% of PM2.5 (1 to 6.3%)", srclh="Same",
       status="Verified", note="v2: same share, now from the gas-engine table itself", why="BC share from Table 3-22")
setrow("G4", "OC", frac=("=" + I("v2_oc_1103"),) * 3, rtype="Profile share",
       src="CARB (2015) profile PM1103 (gas-fired internal combustion; closest available proxy for gas engines): OC 63.10%",
       srclh="Fixed share x PM2.5 low/high", status="Verified", note="v2: replaces the 50% judgement. No CARB gas-engine profile exists",
       why="OC share from CARB PM1103 (proxy)")

# --- O1: hybrid engine + fuel rule (Q2)
FLAG = "applied outside its fuel (HFO engines; the 2023 guidebook has no HFO engine table)"
setrow("O1", "NOx", 942, 500, 1380, CI, E23 + "3-21 (stationary CI engines, gas oil; Nielsen et al. 2010), " + FLAG, "Same", "Verified",
       "v2 hybrid rule (decision Q2): engine-driven species from the engine table. Replaces the IFC limit / Lakdhanavi design "
       "value 1,251, which now sits only in the Literature set",
       why="NOx from Table 3-21 (was 1,251 design value)")
setrow("O1", "CO", 130, 30, 230, CI, E23 + "3-21 (Nielsen et al. 2010), " + FLAG, "Same", "Verified",
       "v2: replaces the superseded 2009 value 385", why="CO from Table 3-21 (was 385)")
setrow("O1", "NMVOC", 37.1, 18.5, 55.6, CI, E23 + "3-21 (US EPA 1996, chapter 3.4), " + FLAG, "Same", "Verified",
       "v2: 2023 value (2009 value was 37)", why="NMVOC from Table 3-21")
setrow("O1", "PM10", "=" + I("v2_o1_pm10"), "=" + I("v2_o1_pm10_lo"), "=" + I("v2_e36_pm10_hi"), "Scenario bounds",
       E23 + "3-6 (HFO, Tier 1) PM10 25.2 scaled from 1% S to the fuel S (3.5%) with AP-42 1.3: x (9.19 S + 3.22)/(9.19 + 3.22)",
       "Low: same scaling at 2.5% S; high: Table 3-6 upper 95% limit as printed (150)", "Derived",
       "v2 hybrid rule: fuel-driven species from the HFO table. Filterable PM, as in EMEP. Replaces PM2.5/0.97",
       why="PM10 from Table 3-6 with S scaling (was 76.3)")
setrow("O1", "PM2.5", "=" + I("v2_o1_pm25"), "=" + I("v2_o1_pm25_lo"), "=" + I("v2_e36_pm25_hi"), "Scenario bounds",
       E23 + "3-6 (HFO, Tier 1) PM2.5 19.3 scaled from 1% S to the fuel S (3.5%) with AP-42 1.3",
       "Low: same scaling at 2.5% S; high: Table 3-6 upper 95% limit as printed (90)", "Derived",
       "v2 hybrid rule. Replaces Winnes & Fridell (2009) 0.69 g/kWh, a journal value that now sits only in the Literature set",
       why="PM2.5 from Table 3-6 with S scaling (was 73.9)")
setrow("O1", "BC", frac=(0.056, 0.0022, 0.0869), rtype="Fraction of PM2.5", src=E23 + "3-6 (HFO): BC 5.6% of PM2.5 (0.22 to 8.69%)",
       srclh="Same", status="Verified", note="v2: replaces 7.2% (Swedish shipping review / Winnes & Fridell)",
       why="BC share from Table 3-6 (was 7.2%)")
setrow("O1", "OC", frac=("=" + I("v2_oc_1104"),) * 3, rtype="Profile share",
       src="CARB (2015) profile PM1104, oil-fired boilers (No. 6 oil): OC 7.21% of PM2.5",
       srclh="Fixed share x PM2.5 low/high", status="Verified",
       note="v2: replaces Agrawal et al. (2008) 20%. Neither SPECIATE nor CARB has a residual-oil engine or marine HFO PM profile, "
            "so the residual-oil profile is used; marine engine OC (15-25%) stays in the Literature set",
       why="OC share from CARB PM1104 (was 20%)")

# --- D1: Table 3-20
setrow("D1", "NOx", 398, 239, 557, CI, E23 + "3-20 (gas turbines, gas oil; US EPA 2000 ch. 3.1)", "Same", "Verified",
       "v2: source moved to the 2023 edition (value unchanged)", why="Source moved to 2023 edition")
setrow("D1", "CO", 1.49, 0.89, 2.09, CI, E23 + "3-20", "Same", "Verified", "v2: printed value 1.49 (v1 rounded to 1.5)", why="CO 2023 value")
setrow("D1", "NMVOC", 0.19, 0.11, 0.26, CI, E23 + "3-20", "Same", "Verified", "v2: printed value 0.19", why="NMVOC 2023 value")
for p in ("PM10", "PM2.5"):
    setrow("D1", p, 1.95, 0.65, 5.85, CI, E23 + "3-20 (US EPA 2000 ch. 3.1), filterable", "Same", "Verified",
           "v2: replaces the 2009 value 3", why="PM from Table 3-20 (was 3)")
setrow("D1", "BC", frac=(0.335, 0.289, 0.38), rtype="Fraction of PM2.5", src=E23 + "3-20: BC 33.5% of PM2.5 (28.9 to 38%)", srclh="Same",
       status="Verified", note="v2: same share, now from the GT table itself", why="BC share from Table 3-20")
setrow("D1", "OC", frac=("=" + I("v2_oc_1105"),) * 3, rtype="Profile share",
       src="CARB (2015) profile PM1105, diesel engines (distillate; closest available proxy for GTs on HSD): OC 21.62%",
       srclh="Fixed share x PM2.5 low/high", status="Verified", note="v2: replaces the 45% judgement", why="OC share from CARB PM1105 (proxy)")

# --- D2: Table 3-21
setrow("D2", "NOx", 942, 500, 1380, CI, E23 + "3-21 (stationary CI engines, gas oil; Nielsen et al. 2010)", "Same", "Verified",
       "v2: replaces the superseded 2009 value 1,450", why="NOx from Table 3-21 (was 1,450)")
setrow("D2", "CO", 130, 30, 230, CI, E23 + "3-21 (Nielsen et al. 2010)", "Same", "Verified", "v2: replaces the 2009 value 385",
       why="CO from Table 3-21 (was 385)")
setrow("D2", "NMVOC", 37.1, 18.5, 55.6, CI, E23 + "3-21 (US EPA 1996, chapter 3.4)", "Same", "Verified", "v2: 2023 value", why="NMVOC 2023 value")
setrow("D2", "PM10", 22.4, 11.2, 44.8, CI, E23 + "3-21 (US EPA 1996, chapter 3.4), filterable", "Same", "Verified", "v2: same value, 2023 edition",
       why="Source moved to 2023 edition")
setrow("D2", "PM2.5", 21.7, 10.8, 43.4, CI, E23 + "3-21 (US EPA 1996, chapter 3.4), filterable", "Same", "Verified",
       "v2: printed range 10.8-43.4 (v1 had 10.9-43)", why="PM2.5 range from the 2023 table")
# High case: when the high BC share plus the OC share exceed 1, both are scaled down in proportion
# (same rule as the Literature workbook), so BC + OC never exceeds PM2.5 and high >= central.
_b, _o, _q = ROW[("D2", "BC")], ROW[("D2", "OC")], pm25row("D2")
_scale = "MIN(1,1/($M${b}+$M${o}))".format(b=_b, o=_o)
setrow("D2", "BC", hi="=M{b}*I{q}*{s}".format(b=_b, q=_q, s=_scale), frac=(0.78, 0.63, 0.93), rtype="Fraction of PM2.5",
       src=E23 + "3-21: BC 78% of PM2.5 (63 to 93%; Hernandez et al. 2004)",
       srclh="Same; high case scaled with OC so BC + OC stays within PM2.5", status="Verified",
       note="v2: replaces 33.5% (Tier 1 gas-oil boilers). This raises D2 BC",
       why="BC share from the engine table (was 33.5%)")
c, lo, hi = frac_formulas("D2", "OC", cap_by_bc=True)
hi = "=M{o}*I{q}*{s}".format(o=_o, q=_q, s=_scale)
setrow("D2", "OC", c, lo, hi, frac=("=" + I("v2_oc_1105"),) * 3, rtype="Profile share, capped",
       src="CARB (2015) profile PM1105, backup generator diesel engines: OC 21.62% of PM2.5",
       srclh="Fixed share x PM2.5 low/high; central and low capped at PM2.5 - BC; high scaled with BC", status="Verified",
       note="v2: replaces the 45% judgement", why="OC share from CARB PM1105 (capped by PM2.5 - BC)")

# --- coal: 2023 edition check; C2 NOx back to the guidebook
for t in ("C1", "C2"):
    for p in ("CO", "NMVOC"):
        setrow(t, p, rtype=CI, src=E23 + "3-2 / 3-11 (hard coal, dry bottom boilers)", srclh="Same", status="Verified",
               note="v2: value identical in the 2023 edition", why="Source moved to 2023 edition")
setrow("C1", "NOx", rtype="EMEP 95% CI", src=E23 + "3-2 / 3-11 (hard coal; dry bottom boilers)", srclh="Same", status="Verified",
       note="v2: value identical in the 2023 edition", why="Source moved to 2023 edition")
setrow("C2", "NOx", 209, 200, 350, CI, E23 + "3-11 (dry bottom boilers, coking/steam/sub-bituminous coal; abatement assumed except SO2)",
       "Same", "Verified", "v2: replaces CREA (2020) 127, a non-guidebook value. The Payra design value (127) stays in the Literature set. "
       "This raises C2 NOx", why="NOx from Table 3-11 (was CREA 127)")
for t in ("C1", "C2"):
    setrow(t, "OC", rtype=None, status="Judgement",
           note="v2 check: no guidebook or CARB/SPECIATE coal profile verified; 4% kept and flagged. Coal OC is below 0.01 kt",
           why="Checked; kept as flagged judgement")

# ------------------------------------------------------------------ README and references
wr = wb["README"]
n = wr.max_row + 2
for line in [
    "VERSION 2 (8 Nov 2026). Revised with revise_EF_general_2022_v2.py; v1 kept in 99_Archive\\archive_v1_2026-11-07. Changed cells are shaded yellow; see Revision_log.",
    "v2 rules: EMEP/EEA 2023 Tier 2 tables wherever the 2023 guidebook has one (3-14, 3-19, 3-20, 3-21, 3-22, 3-2/3-11); "
    "HFO engines (O1) use Table 3-21 for NOx, CO, NMVOC and Table 3-6 (S-scaled) for PM and BC; N2O at IPCC Tier 1; "
    "CH4 from IPCC Table 2.6/2.7 by technology; OC from CARB (2015) PM2.5 profiles PM1101-PM1105.",
    "Item 3 above is out of date: the EMEP/EEA 2023 tables were read from page images on 7-8 Nov 2026.",
    "The note about Inputs C113:C114 in earlier working notes was re-checked on 8 Nov 2026: the formulas divide by C97 (Barapukuria NCV) and are correct.",
]:
    wr.cell(n, 1, line).font = F_TX
    n += 1

wf = wb["References"]
n = wf.max_row + 1
nxt = (wf.cell(wf.max_row, 1).value or 0) + 1
for ref, url, chk in [
    ("EMEP/EEA (2023). Air pollutant emission inventory guidebook 2023, 1.A.1 Energy industries. Tables 3-2, 3-4, 3-6, 3-7, 3-11, 3-14, 3-19, "
     "3-20, 3-21, 3-22.", "https://www.eea.europa.eu/publications/emep-eea-guidebook-2023/part-b-sectoral-guidance-chapters/1-energy/1-a-combustion/1-a-1-energy-industries-2023",
     "Opened 7-8 Nov 2026; tables read from page images"),
    ("CARB (2015). Yang, W. PM speciation profiles for gas- and oil-fired stationary combustion: PM1101, PM1102, PM1103, PM1104 and PM1105. "
     "California Air Resources Board, Air Quality Planning and Science Division, 14 Oct 2015.",
     "https://www.arb.ca.gov/ei/speciate/profilereference/combustionpm1101-05.pdf", "Opened 8 Nov 2026; Table 2 OC and EC shares checked"),
    ("IPCC (2006). 2006 IPCC Guidelines for National Greenhouse Gas Inventories, Vol. 2, Ch. 2, Tables 2.2 and 2.6.",
     "https://www.ipcc-nggip.iges.or.jp/public/2006gl/vol2.html", "Tables 2.2 and 2.6 checked in the project copy, 8 Nov 2026"),
    ("US EPA (1998/2010). AP-42 Section 1.3 Fuel oil combustion, Table 1.3-1: filterable PM for No. 6 oil = 9.19(S) + 3.22 lb/10^3 gal.",
     "https://www.epa.gov/air-emissions-factors-and-quantification/ap-42-compilation-air-emissions-factors-stationary-sources",
     "Relation cited by the EMEP Table 3-6 note (1% S basis); standard AP-42 value"),
]:
    wf.cell(n, 1, nxt).font = F_TX
    wf.cell(n, 2, ref).font = F_TX
    wf.cell(n, 3, url).font = F_TX
    wf.cell(n, 4, chk).font = F_TX
    n += 1
    nxt += 1

# ------------------------------------------------------------------ Revision_log
if "Revision_log" in wb.sheetnames:
    del wb["Revision_log"]
wl = wb.create_sheet("Revision_log")
wl["A1"] = "Revision log, General EF set v1 (7 Nov 2026) to v2 (8 Nov 2026). v1 values typed from the archived file; v2 values link to EF_table."
wl["A1"].font = F_B
hdr = ["Tech ID", "Pollutant", "v1 central", "v1 low", "v1 high", "v2 central", "v2 low", "v2 high", "v2 / v1 (central)", "Change", "EF_table row"]
for j, h in enumerate(hdr, start=1):
    c = wl.cell(3, j, h)
    c.font = F_HD
    c.fill = FILL_HD
    c.alignment = WRAP
v1t = v1["EF_table"]
V1ROW = {}
for r in range(4, v1t.max_row + 1):
    t, p = v1t.cell(r, 2).value, v1t.cell(r, 6).value
    if t and p:
        V1ROW[(t, p)] = r
seen = {}
for t, p, why in LOG:
    seen.setdefault((t, p), []).append(why)
rr = 4
order = sorted(seen, key=lambda k: ROW[k])
for (t, p) in order:
    r1, r2 = V1ROW[(t, p)], ROW[(t, p)]
    wl.cell(rr, 1, t).font = F_TX
    wl.cell(rr, 2, p).font = F_TX
    for j, col in enumerate((7, 8, 9)):
        wl.cell(rr, 3 + j, v1t.cell(r1, col).value).font = F_IN
        wl.cell(rr, 6 + j, "=EF_table!%s%d" % ("GHI"[j], r2)).font = F_LK
    wl.cell(rr, 9, '=IF(C{0}=0,"",F{0}/C{0})'.format(rr)).font = F_FX
    wl.cell(rr, 10, "; ".join(dict.fromkeys(seen[(t, p)]))).font = F_TX
    wl.cell(rr, 11, r2).font = F_TX
    rr += 1
for j, w in enumerate([7, 9, 11, 11, 11, 11, 11, 11, 10, 70, 8], start=1):
    wl.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
wl.freeze_panes = "C4"

wb.save(FILE)
print("saved", FILE, "| rows logged:", rr - 4, "| inputs added:", len(rows))
