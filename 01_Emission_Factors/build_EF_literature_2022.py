"""
Build Bangladesh_power_EF_literature_2022.xlsx

Literature-based emission factor set for the Bangladesh grid power sector,
calendar year 2022. 9 Tech IDs x 12 species (11 + Pb). Every reported value
is stored as published and converted by formula. Central / low / high are
formulas, so changing an include flag or a selected val_id updates the set.

Run:  python -I build_EF_literature_2022.py
Then recalculate in Excel or LibreOffice before reading values.
"""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "Bangladesh_power_EF_literature_2022.xlsx")

ARIAL = "Arial"
F_IN = Font(name=ARIAL, size=10, color="0000FF")      # typed input
F_FX = Font(name=ARIAL, size=10, color="000000")      # formula, same sheet
F_LK = Font(name=ARIAL, size=10, color="008000")      # cross-sheet link
F_TX = Font(name=ARIAL, size=10, color="000000")      # plain text
F_HD = Font(name=ARIAL, size=10, bold=True)
F_TI = Font(name=ARIAL, size=12, bold=True)
FILL_HD = PatternFill("solid", fgColor="D9D9D9")
FILL_SEC = PatternFill("solid", fgColor="F2F2F2")
WRAP = Alignment(wrap_text=True, vertical="top")

TECHS = [
    ("G1", "Natural gas", "Boiler / steam turbine"),
    ("G2", "Natural gas", "Gas turbine or combined cycle, conventional combustor (no DLN)"),
    ("G3", "Natural gas", "Gas turbine or combined cycle, dry low-NOx (lean premix)"),
    ("G4", "Natural gas", "Lean-burn spark-ignition reciprocating engine"),
    ("O1", "Furnace oil (HFO)", "Medium-speed reciprocating engine"),
    ("D1", "HSD", "Gas turbine (simple or combined cycle)"),
    ("D2", "HSD", "Reciprocating engine"),
    ("C1", "Domestic bituminous coal (Barapukuria)", "Subcritical PC boiler, ESP, no FGD"),
    ("C2", "Imported coal (Indonesian sub-bituminous)", "USC/SC PC boiler, ESP + wet FGD + low-NOx burners"),
]
POLS = ["CO2", "CH4", "N2O", "NOx", "CO", "NMVOC", "SO2", "PM10", "PM2.5", "BC", "OC", "Pb"]
FRAC_POLS = ("BC", "OC")


def unit_of(pol):
    return "mg/GJ (NCV)" if pol == "Pb" else "g/GJ (NCV)"


# ---------------------------------------------------------------- Inputs
# (key, parameter, value or formula with {key} placeholders, unit, source)
INPUTS = [
    ("A. Unit conversions", [
        ("lb_g", "Grams per pound", 453.59237, "g/lb", "Exact definition"),
        ("mmbtu_gj", "GJ per MMBtu", 1.055056, "GJ/MMBtu", "Exact definition"),
        ("conv", "lb/MMBtu to g/GJ, same heating-value basis", "={lb_g}/{mmbtu_gj}", "g/GJ per lb/MMBtu", "Derived (AP-42 rounds to 430)"),
        ("r_gas", "NCV/GCV ratio, natural gas", 0.9, "-", "IPCC 2006 Vol.2 Ch.1; EMEP/EEA 2023 Table 3-14 note uses 0.90"),
        ("r_oil", "NCV/GCV ratio, oil", 0.95, "-", "IPCC 2006; EMEP/EEA 2023 Table 3-21 note uses 0.95"),
        ("r_coal", "NCV/GCV ratio, coal", 0.95, "-", "EMEP/EEA 2023 Table 3-11 note uses 0.95"),
        ("kcal_mj", "MJ per kcal", 0.0041868, "MJ/kcal", "Exact (International Table calorie)"),
        ("hv_water", "Latent heat of water for GCV to NCV", 2.442, "MJ/kg water", "ISO 1928 practice at 25 C: NCV = GCV - 2.442 x (9H + M)"),
    ]),
    ("B. Flue-gas volume (mg/Nm3 dry at reference O2 to g/GJ)", [
        ("ft3_m3", "m3 per ft3", 0.0283168, "m3/ft3", "Exact"),
        ("t_corr", "Correction 20 C to 0 C", "=273.15/293.15", "-", "EPA F-factors are at 20 C; Nm3 here is 0 C, 101.325 kPa"),
        ("Fd_gas", "Dry F-factor, natural gas", 8710, "dscf/MMBtu (HHV)", "US EPA Method 19, Table 19-2 (carried from guidebook workbook)"),
        ("Fd_oil", "Dry F-factor, oil", 9190, "dscf/MMBtu (HHV)", "Same table"),
        ("Fd_sub", "Dry F-factor, sub-bituminous coal", 9820, "dscf/MMBtu (HHV)", "Same table"),
        ("o2_15", "O2 correction to 15% O2", "=20.9/(20.9-15)", "-", "Engines and turbines referenced to 15% O2 dry"),
        ("o2_6", "O2 correction to 6% O2", "=20.9/(20.9-6)", "-", "Solid-fuel boilers referenced to 6% O2 dry"),
        ("V_gas15", "Dry flue gas, natural gas, 15% O2", "={Fd_gas}*{ft3_m3}*{t_corr}/{mmbtu_gj}*{o2_15}/{r_gas}", "Nm3/GJ (NCV)", "Derived"),
        ("V_oil15", "Dry flue gas, oil, 15% O2", "={Fd_oil}*{ft3_m3}*{t_corr}/{mmbtu_gj}*{o2_15}/{r_oil}", "Nm3/GJ (NCV)", "Derived"),
        ("V_sub6", "Dry flue gas, sub-bituminous coal, 6% O2", "={Fd_sub}*{ft3_m3}*{t_corr}/{mmbtu_gj}*{o2_6}/{r_coal}", "Nm3/GJ (NCV)", "Derived"),
    ]),
    ("C. Heat input per kWh (g/kWh to g/GJ)", [
        ("sfc_hfo", "IMO SFCbase, medium-speed diesel, HFO, built 2001+", 185, "g/kWh", "Fourth IMO GHG Study 2020, Table 19"),
        ("lcv_hfo_imo", "HFO energy density used by IMO", 40.2, "MJ/kg", "Fourth IMO GHG Study 2020, Table 19 footnote"),
        ("sfc_mdo", "IMO SFCbase, medium-speed diesel, MDO/MGO, built 2001+", 175, "g/kWh", "Fourth IMO GHG Study 2020, Table 19"),
        ("lcv_mdo_imo", "MDO energy density used by IMO", 42.7, "MJ/kg", "Fourth IMO GHG Study 2020, Table 19 footnote"),
        ("sfc_lng", "IMO SFCbase, lean-burn spark-ignited (LBSI) gas engine", 156, "g/kWh", "Fourth IMO GHG Study 2020, Table 19"),
        ("lcv_lng_imo", "LNG energy density used by IMO", 48.0, "MJ/kg", "Fourth IMO GHG Study 2020, Table 19 footnote"),
        ("hr_hfo_imo", "Heat input, HFO medium-speed engine (IMO basis)", "={sfc_hfo}*{lcv_hfo_imo}/1000", "MJ/kWh", "Derived"),
        ("hr_mdo_imo", "Heat input, MDO medium-speed engine (IMO basis)", "={sfc_mdo}*{lcv_mdo_imo}/1000", "MJ/kWh", "Derived"),
        ("hr_lng_imo", "Heat input, LBSI gas engine (IMO basis)", "={sfc_lng}*{lcv_lng_imo}/1000", "MJ/kWh", "Derived"),
        ("hr_lak_btu", "Heat rate, Wartsila 20V32 HFO engines (Lakdhanavi)", 8850.58, "Btu/kWh", "ADB IEE Lakdhanavi (2014); carried from guidebook workbook"),
        ("hr_lak", "Heat rate, Lakdhanavi, MJ/kWh", "={hr_lak_btu}*{mmbtu_gj}/1000", "MJ/kWh", "Derived (about 38.6% efficiency)"),
    ]),
    ("D. Fuel properties", [
        ("ncv_hfo", "Furnace oil NCV", 40.4, "MJ/kg", "IPCC 2006 Vol.2 Table 1.2 (residual fuel oil)"),
        ("s_hfo", "Furnace oil S, central", 0.035, "mass fraction", "BPC spec max 3.5% (ADB IEE Table 3.3); imports are 3.5% S HSFO"),
        ("s_hfo_lo", "Furnace oil S, low", 0.025, "mass fraction", "Judgement: delivered oil may sit below the spec maximum"),
        ("ncv_hsd", "HSD NCV", 43.0, "MJ/kg", "IPCC 2006 Table 1.2 (gas/diesel oil)"),
        ("s_hsd", "HSD S, central", 0.00005, "mass fraction", "50 ppm (secondary source, carried from guidebook workbook)"),
        ("s_hsd_hi", "HSD S, high", 0.0005, "mass fraction", "Judgement: 500 ppm if an older grade was supplied"),
        ("ncv_bp", "Barapukuria NCV (keep equal to activity-data NCV)", 24.0, "MJ/kg", "Guidebook workbook value; published 25.3 to 28.4 MJ/kg"),
        ("s_bp", "Barapukuria S, central", 0.0075, "mass fraction", "Bhuiyan & Islam (2014) Table 1: BP-1 to BP-4 = 0.59, 0.99, 0.73, 0.69% (mean 0.75%)"),
        ("s_bp_lo", "Barapukuria S, low", 0.0041, "mass fraction", "MedCrave Barapukuria proximate analysis (carried from guidebook workbook)"),
        ("s_bp_hi", "Barapukuria S, high", 0.0099, "mass fraction", "Bhuiyan & Islam (2014) Table 1, BP-2"),
        ("r_bp", "S retained in ash, Barapukuria, central", 0.10, "fraction", "Zhao et al. (2010): PC boilers on bituminous coal retain about 10% of S"),
        ("r_bp_lo", "S retained in ash, low", 0.05, "fraction", "Guidebook workbook default"),
        ("r_bp_hi", "S retained in ash, high", 0.15, "fraction", "Zhao et al. (2010): value used in earlier Chinese official estimates"),
        ("ash_bp", "Barapukuria ash, as fired", 0.12, "mass fraction", "Barapukuria fly-ash paper 10.19-14.01%, MedCrave 11.93%; Bhuiyan & Islam core samples 5.5-14.3% (mean 9.53%)"),
        ("ncv_py", "Payra coal NCV (keep equal to activity-data NCV)", "={ncv_ar_py_eia}", "MJ/kg", "Linked to the Payra EIA check coal NCV as received (project decision 7 Nov 2026; was 19.5). Matches the 17,255 kJ/kg of the earlier 2022 estimate and gives about 44% net efficiency for Payra in FY2021-22"),
        ("s_py", "Payra coal S, central", 0.0047, "mass fraction", "Payra EIA Table 3-1 and 3-2 (0.47% as received)"),
        ("s_py_lo", "Payra coal S, low", 0.0011, "mass fraction", "JORC (2021) value in the earlier 2022 workbook"),
        ("s_py_hi", "Payra coal S, high", 0.007, "mass fraction", "Payra EIA: coal with S below 0.7% will be used"),
        ("r_py", "S retained in ash, Payra", 0.10, "fraction", "Zhao et al. (2010), PC boilers"),
        ("fgd_py", "Payra wet FGD SO2 removal, central", 0.93, "fraction", "Plant claim 93% (secondary, carried from guidebook workbook)"),
        ("fgd_py_best", "Payra wet FGD removal, best", 0.95, "fraction", "Payra EIA FGD technical index 95%; Zhao et al. (2010) wet-FGD 95%"),
        ("fgd_py_worst", "Payra wet FGD removal, worst", 0.90, "fraction", "Rampal EIA design assumption 90%; Matarbari EIA 'at least 90%'"),
        ("ash_py", "Payra coal ash, as received", 0.0468, "mass fraction", "Payra EIA Table 3-2 check coal (Indo 6)"),
    ]),
    ("E. Payra EIA check coal (Table 3-2) and design data (Table 3-1)", [
        ("gcv_ar_py", "GCV as received", 4523, "kcal/kg", "Payra EIA Table 3-2"),
        ("h_ar_py", "Hydrogen as received", 0.0349, "mass fraction", "Payra EIA Table 3-2"),
        ("m_ar_py", "Total moisture as received", 0.295, "mass fraction", "Payra EIA Table 3-2"),
        ("c_ar_py", "Carbon as received", 0.4659, "mass fraction", "Payra EIA Table 3-2"),
        ("ncv_ar_py_eia", "NCV as received, from the EIA check coal", "={gcv_ar_py}*{kcal_mj}-{hv_water}*(9*{h_ar_py}+{m_ar_py})", "MJ/kg", "Derived"),
        ("co2_py", "CO2 factor from Payra check-coal carbon (100% oxidation)", "={c_ar_py}*44.0095/12.011/{ncv_ar_py_eia}*1000000", "g/GJ (NCV)", "Derived (IPCC 2006 assumes 100% oxidation)"),
        ("coal_flow_py", "Coal flow at 100% load, 2 x 660 MW", 15197, "t/day", "Payra EIA Table 3-1"),
        ("fuel_rate_py", "Fuel energy input at 100% load", "={coal_flow_py}*{ncv_ar_py_eia}/86400", "GJ/s", "Derived"),
    ]),
    ("F. Titas natural gas composition and CO2 factor", [
        ("x_ch4", "CH4", 0.9733, "mol fraction", "Titas composition (peer-reviewed review, via the literature summary of 31 Oct 2026)"),
        ("x_c2h6", "C2H6", 0.0172, "mol fraction", "Same"),
        ("x_c3h8", "C3H8", 0.0035, "mol fraction", "Same"),
        ("x_ic4", "i-C4H10", 0.0008, "mol fraction", "Same"),
        ("x_nc4", "n-C4H10", 0.0005, "mol fraction", "Same"),
        ("x_n2", "N2", 0.0030, "mol fraction", "Same"),
        ("x_co2", "CO2", 0.0011, "mol fraction", "Same"),
        ("x_sum", "Sum of mole fractions (QC 0.98-1.02)", "={x_ch4}+{x_c2h6}+{x_c3h8}+{x_ic4}+{x_nc4}+{x_n2}+{x_co2}", "-", "Derived"),
        ("lhv_ch4", "Net heat of combustion, CH4", 802.69, "kJ/mol", "ISO 6976 (25 C); standard value, not re-checked"),
        ("lhv_c2h6", "Net heat of combustion, C2H6", 1428.84, "kJ/mol", "Same"),
        ("lhv_c3h8", "Net heat of combustion, C3H8", 2043.37, "kJ/mol", "Same"),
        ("lhv_ic4", "Net heat of combustion, i-C4H10", 2648.42, "kJ/mol", "Same"),
        ("lhv_nc4", "Net heat of combustion, n-C4H10", 2657.60, "kJ/mol", "Same"),
        ("c_mol", "Carbon atoms per mol of gas", "={x_ch4}+2*{x_c2h6}+3*{x_c3h8}+4*({x_ic4}+{x_nc4})+{x_co2}", "mol C/mol", "Derived"),
        ("lhv_mix", "Net heat of combustion of the mixture", "={x_ch4}*{lhv_ch4}+{x_c2h6}*{lhv_c2h6}+{x_c3h8}*{lhv_c3h8}+{x_ic4}*{lhv_ic4}+{x_nc4}*{lhv_nc4}", "kJ/mol", "Derived"),
        ("co2_gas", "CO2 factor, Titas gas (100% oxidation)", "={c_mol}*44.0095/{lhv_mix}*1000000", "g/GJ (NCV)", "Derived; RLNG in the 2022 supply would raise it slightly"),
    ]),
    ("G. SO2 by mass balance: EF = 2 x S x (1 - r) x (1 - FGD) x 1e6 / NCV", [
        ("so2_o1", "HFO engines, central", "=2*{s_hfo}*1000000/{ncv_hfo}", "g/GJ", "Derived"),
        ("so2_o1_lo", "HFO engines, low", "=2*{s_hfo_lo}*1000000/{ncv_hfo}", "g/GJ", "Derived"),
        ("so2_hsd", "HSD, central and low", "=2*{s_hsd}*1000000/{ncv_hsd}", "g/GJ", "Derived"),
        ("so2_hsd_hi", "HSD, high", "=2*{s_hsd_hi}*1000000/{ncv_hsd}", "g/GJ", "Derived"),
        ("so2_c1", "Barapukuria, central", "=2*{s_bp}*(1-{r_bp})*1000000/{ncv_bp}", "g/GJ", "Derived"),
        ("so2_c1_lo", "Barapukuria, low (low S, high retention)", "=2*{s_bp_lo}*(1-{r_bp_hi})*1000000/{ncv_bp}", "g/GJ", "Derived"),
        ("so2_c1_hi", "Barapukuria, high (high S, low retention)", "=2*{s_bp_hi}*(1-{r_bp_lo})*1000000/{ncv_bp}", "g/GJ", "Derived"),
        ("so2_c2", "Payra, central", "=2*{s_py}*(1-{r_py})*(1-{fgd_py})*1000000/{ncv_py}", "g/GJ", "Derived"),
        ("so2_c2_lo", "Payra, low (low S, best FGD)", "=2*{s_py_lo}*(1-{r_py})*(1-{fgd_py_best})*1000000/{ncv_py}", "g/GJ", "Derived"),
        ("so2_c2_hi", "Payra, high (high S, worst FGD)", "=2*{s_py_hi}*(1-{r_py})*(1-{fgd_py_worst})*1000000/{ncv_py}", "g/GJ", "Derived"),
    ]),
    ("H. Lead (Pb): inputs and mass-balance factors (mg/GJ = Pb mg/kg x emission ratio / NCV MJ/kg x 1000)", [
        ("pb_coal_bp", "Pb in Barapukuria coal, central (PROXY)", 11, "mg/kg", "No Barapukuria feed-coal Pb found. Proxy: U.S. coal mean 11 ppm (Belkin et al. 2009, Table 5)"),
        ("pb_coal_bp_lo", "Pb in coal, low", 2, "mg/kg", "World coal range 2-80 ppm, low end (Swaine, via Belkin et al. 2009 Table 5)"),
        ("pb_coal_bp_hi", "Pb in coal, high", 30, "mg/kg", "Judgement: the 80 ppm world maximum is too wide for one coal field"),
        ("pb_fa_bp", "Pb in Barapukuria fly ash", 6, "mg/kg", "Barapukuria TPP coal-ash paper (Springer, doi 10.1007/s40974-016-0022-y): about 6 ppm. unverified secondary value only, not read"),
        ("zhao_pm10_esp", "Zhao et al. (2010) PM10 coefficient, PC + ESP", 0.065, "kg/t per % ash", "Zhao et al. (2010) Table 2(c)"),
        ("pb_coal_py", "Pb in Indonesian coal, central", 3, "mg/kg", "Belkin et al. (2009) Table 5: 8 Indonesian samples, mean 3 ppm (dry whole coal)"),
        ("pb_coal_py_lo", "Pb in Indonesian coal, low", 0.4, "mg/kg", "Same table, range 0.4-10"),
        ("pb_coal_py_hi", "Pb in Indonesian coal, high", 10, "mg/kg", "Same table"),
        ("er_c", "Share of coal Pb emitted to air, PC with ESP, central", 0.014, "fraction", "Chinese field study, 37 plants, direct measurement, weighted mean 1.4% (unverified secondary value; paper not read)"),
        ("er_lo", "Share emitted, low", 0.001, "fraction", "Same study: 0.10%"),
        ("er_hi", "Share emitted, high", 0.0579, "fraction", "Same study: 5.79%"),
        ("fgd_pb", "Extra Pb removal in wet FGD, central", 0.567, "fraction", "Midpoint of 35.67-77.81% (same Chinese study, unverified secondary value)"),
        ("fgd_pb_lo", "Extra Pb removal in wet FGD, low", 0.3567, "fraction", "Same"),
        ("fgd_pb_hi", "Extra Pb removal in wet FGD, high", 0.7781, "fraction", "Same"),
        ("pb_hfo", "Pb in residual (No. 6) fuel oil", 0.191, "mg/kg", "NESCAUM/NYSERDA (2010) Table ES-1: 191 ppb measured (column alignment from text extraction)"),
        ("pb_hsd_ap42", "Pb in distillate oil implied by AP-42", 0.179, "mg/kg", "NESCAUM/NYSERDA (2010) Table ES-1: AP-42 basis 179 ppb; NESCAUM measured below detection"),
        ("pb_c1", "C1 Pb, mass balance, central", "={pb_coal_bp}*{er_c}/{ncv_bp}*1000", "mg/GJ", "Derived"),
        ("pb_c1_lo", "C1 Pb, low", "={pb_coal_bp_lo}*{er_lo}/{ncv_bp}*1000", "mg/GJ", "Derived"),
        ("pb_c1_hi", "C1 Pb, high", "={pb_coal_bp_hi}*{er_hi}/{ncv_bp}*1000", "mg/GJ", "Derived"),
        ("pb_c1_fa", "C1 Pb, fly-ash route (Pb in fly ash x PM10)", "={pb_fa_bp}*{zhao_pm10_esp}*{k_zA_c1}/1000", "mg/GJ", "Derived; ignores Pb enrichment in fine particles, so it is a low estimate"),
        ("pb_c2", "C2 Pb, mass balance, central", "={pb_coal_py}*{er_c}*(1-{fgd_pb})/{ncv_py}*1000", "mg/GJ", "Derived"),
        ("pb_c2_lo", "C2 Pb, low", "={pb_coal_py_lo}*{er_lo}*(1-{fgd_pb_hi})/{ncv_py}*1000", "mg/GJ", "Derived"),
        ("pb_c2_hi", "C2 Pb, high", "={pb_coal_py_hi}*{er_hi}*(1-{fgd_pb_lo})/{ncv_py}*1000", "mg/GJ", "Derived"),
        ("pb_o1", "O1 Pb, all fuel Pb emitted", "={pb_hfo}/{ncv_hfo}*1000", "mg/GJ", "Derived"),
        ("pb_d_ap42", "HSD Pb, all fuel Pb emitted (AP-42 basis)", "={pb_hsd_ap42}/{ncv_hsd}*1000", "mg/GJ", "Derived"),
    ]),
    ("I. Reference PM2.5 for turning absolute BC values (g/GJ) into fractions", [
        ("ref_pm25_O1", "O1 PM2.5 central (typed copy of EF_selected)", 78.84, "g/GJ", "Must equal EF_selected O1 PM2.5 central; QC sheet checks it (v2: 78.84, was 76.15)"),
        ("pm10_o1_des", "O1 PM10 from the Lakdhanavi design value (100 mg/Nm3 at 15% O2)", "=100*{k_mg_oil15}", "g/GJ", "Derived; same number as the tier-1 PM10 row in Lit_Values"),
        ("f25_imo", "PM2.5 share of PM10 for marine diesel engines", 0.92, "-",
         "Fourth IMO GHG Study 2020, Annex: the PM2.5 factors are the PM10 factors multiplied by 92% (checked 8 Nov 2026)"),
        ("pm25_o1_des", "O1 PM2.5 tied to the design PM10", "={pm10_o1_des}*{f25_imo}", "g/GJ", "Derived (v2)"),
        ("ref_pm25_D2", "D2 PM2.5 central (typed copy of EF_selected)", 21.7, "g/GJ", "Must equal EF_selected D2 PM2.5 central; QC sheet checks it"),
    ]),
    ("J. Conversion keys used in Lit_Values column O (factor that turns the reported unit into the EF unit)", [
        ("k_1", "Already g/GJ, mg/GJ or fraction of PM2.5", 1, "-", "No conversion"),
        ("k_lb_gas", "lb/MMBtu (HHV), gas", "={conv}/{r_gas}", "g/GJ per lb/MMBtu", "Derived"),
        ("k_lb_oil", "lb/MMBtu (HHV), oil", "={conv}/{r_oil}", "g/GJ per lb/MMBtu", "Derived"),
        ("k_kwh_hfo", "g/kWh, HFO medium-speed engine (IMO heat input)", "=1000/{hr_hfo_imo}", "g/GJ per g/kWh", "Derived"),
        ("k_kwh_mdo", "g/kWh, MDO medium-speed engine (IMO heat input)", "=1000/{hr_mdo_imo}", "g/GJ per g/kWh", "Derived"),
        ("k_kwh_lng", "g/kWh, LBSI gas engine (IMO heat input)", "=1000/{hr_lng_imo}", "g/GJ per g/kWh", "Derived"),
        ("k_kwh_lak", "g/kWh, HFO engine at Lakdhanavi heat rate", "=1000/{hr_lak}", "g/GJ per g/kWh", "Derived"),
        ("k_gg_hfo", "g per g of HFO", "=1000000/{lcv_hfo_imo}", "g/GJ per g/g", "Derived"),
        ("k_gg_mdo", "g per g of MDO", "=1000000/{lcv_mdo_imo}", "g/GJ per g/g", "Derived"),
        ("k_gkg_hfo", "g per kg of HFO", "=1000/{lcv_hfo_imo}", "g/GJ per g/kg", "Derived"),
        ("k_gg_hfo_frO1", "g BC per g HFO to fraction of O1 PM2.5", "={k_gg_hfo}/{ref_pm25_O1}", "fraction per g/g", "Derived"),
        ("k_gg_mdo_frD2", "g BC per g MDO to fraction of D2 PM2.5", "={k_gg_mdo}/{ref_pm25_D2}", "fraction per g/g", "Derived"),
        ("k_mg_gas15", "mg/Nm3 at 15% O2, gas", "={V_gas15}/1000", "g/GJ per mg/Nm3", "Derived"),
        ("k_mg_oil15", "mg/Nm3 at 15% O2, oil", "={V_oil15}/1000", "g/GJ per mg/Nm3", "Derived"),
        ("k_mg_coal6", "mg/Nm3 at 6% O2, coal", "={V_sub6}/1000", "g/GJ per mg/Nm3", "Derived"),
        ("k_zA_c1", "Zhao et al. kg/t per % ash, Barapukuria", "={ash_bp}*100*1000/{ncv_bp}", "g/GJ per (kg/t per %A)", "Derived"),
        ("k_zA_c2", "Zhao et al. kg/t per % ash, Payra", "={ash_py}*100*1000/{ncv_py}", "g/GJ per (kg/t per %A)", "Derived"),
        ("k_zt_c1", "kg per t of coal, Barapukuria", "=1000/{ncv_bp}", "g/GJ per kg/t", "Derived (per-tonne factors carry the source coal's heating value; approximate)"),
        ("k_zt_c2", "kg per t of coal, Payra", "=1000/{ncv_py}", "g/GJ per kg/t", "Derived (approximate, as above)"),
        ("k_zS_c1", "Zhao et al. kg/t per % S, Barapukuria", "={s_bp}*100*1000/{ncv_bp}", "g/GJ per (kg/t per %S)", "Derived"),
        ("k_zS_c2", "Zhao et al. kg/t per % S, Payra", "={s_py}*100*1000/{ncv_py}", "g/GJ per (kg/t per %S)", "Derived"),
        ("k_gps_py", "g/s at Payra full load", "=1/{fuel_rate_py}", "g/GJ per g/s", "Derived"),
    ]),
]

# ---------------------------------------------------------------- References
REFS = [
    ("R01", "EMEP/EEA (2023). Air pollutant emission inventory guidebook 2023, Part B, 1.A.1 Energy industries. Tables 3-2, 3-4, 3-6, 3-7, 3-11, 3-14, 3-19, 3-20, 3-21, 3-22.",
     "https://www.eea.europa.eu/en/analysis/publications/emep-eea-guidebook-2023", "Full text opened; the listed tables were read from page images"),
    ("R02", "IPCC (2006). 2006 IPCC Guidelines for National Greenhouse Gas Inventories, Vol. 2 Energy, Ch. 1 and 2 (Tables 1.4, 2.2, 2.6, 2.7).",
     "https://www.ipcc-nggip.iges.or.jp/public/2006gl/pdf/2_Volume2/V2_2_Ch2_Stationary_Combustion.pdf",
     "Tables 2.2 and 2.6 checked in the project copy on 8 Nov 2026 (other values carried from the guidebook EF workbook)"),
    ("R03", "IMO (2020). Fourth IMO GHG Study 2020, full report and annexes. International Maritime Organization, London. Table 19 (SFC), Table 21 (CO2), Annex M Tables 49, 52, 55, 57, 59, 61, 63, 64.",
     "https://wwwcdn.imo.org/localresources/en/OurWork/Environment/Documents/Fourth%20IMO%20GHG%20Study%202020%20-%20Full%20report%20and%20annexes.pdf", "Full PDF downloaded; tables read from extracted text"),
    ("R04", "Kristensen, P.G., Jensen, J.K. (Danish Gas Technology Centre), Nielsen, M., Illerup, J.B. (NERI) (c. 2004). Emission factors for gas fired CHP units < 25 MW. About 500 field measurements. Appendix A.",
     "https://www2.dmu.dk/1_viden/2_Miljoe-tilstand/3_luft/4_adaei/doc/EmissionfactorsforgasfiredCHPunits.pdf", "Full PDF read; year taken from PDF metadata (confirm)"),
    ("R05", "Nielsen, M., Nielsen, O.-K., Plejdrup, M.S. (2018). Danish emission inventories for stationary combustion plants. Inventories until 2015. DCE Scientific Report No. 279, Aarhus University. Tables 48, 49, 51, 62, 78 (several values from Nielsen et al. 2010a measurements).",
     "https://dce2.au.dk/pub/SR279.pdf", "Full PDF read (tables from extracted text)"),
    ("R06", "Zhao, Y., Wang, S., Nielsen, C.P., Li, X., Hao, J. (2010). Establishment of a database of emission factors for atmospheric pollutants from Chinese coal-fired power plants. Atmospheric Environment 44. Table 2.",
     "https://doi.org/10.1016/j.atmosenv.2010.01.017", "Full text read from the project library; volume and pages are in the PDF, DOI to confirm"),
    ("R07", "Kupiainen, K., Klimont, Z. (2004). Primary emissions of submicron and carbonaceous particles in Europe and the potential for their control. IIASA Interim Report IR-04-079. Tables 4.29, 4.47, 4.53 (includes Engelbrecht et al. 2002 in-stack data).",
     "https://pure.iiasa.ac.at/7400", "Full text read from the project library (Report\\APEG)"),
    ("R08", "BCPCL (Bangladesh-China Power Company). Environmental Impact Assessment of Payra 2 x 660 MW ultra-supercritical coal-fired power plant, Phase 1. Tables 3-1, 3-2; boiler and FGD technical specifications.",
     "local: Report\\EIA report of payra TTP Phase 1.pdf", "Full text read"),
    ("R09", "CPGCBL / JICA. Environmental Impact Assessment of Matarbari 2 x 600 MW ultra-supercritical coal-fired power plant. Table 3.7.1, Section 3.15.",
     "local: Report\\Matarbari Coal power Plant EIA report.pdf", "Full text read (plant not operating in 2022; used for technology only)"),
    ("R10", "Belkin, H.E., Tewalt, S.J., Hower, J.C., Stucker, J.D., O'Keefe, J.M.K. (2009). Geochemistry and petrology of selected coal samples from Sumatra, Kalimantan, Sulawesi, and Papua, Indonesia. International Journal of Coal Geology 77, 260-268. Table 5.",
     "https://doi.org/10.1016/j.coal.2008.08.001", "Full text read from the project library"),
    ("R11", "Bhuiyan, M.M.H., Islam, M.A. (2014). Analysis and comparison of different coal fields and imported coal in Bangladesh. Tables 1-2.",
     "https://www.researchgate.net/publication/260249768", "Full text read from the project library; journal details to confirm"),
    ("R12", "NESCAUM for NYSERDA (2010). Determination of sulfur and toxic metals content of distillates and residual oil in the State of New York. Table ES-1.",
     "https://www.nescaum.org/documents/nyserda-determination_sulfur_toxic_metals-201012-final.pdf", "PDF downloaded; Table ES-1 read from extracted text (column alignment should be checked)"),
    ("R13", "CEPEI / PTAC (Ramboll). PM2.5 emission factor development for natural gas-fired reciprocating and gas turbine engines (dilution sampling).",
     "https://ptac.org/?p=3077", "Unverified secondary value: GT and CCGT average 0.000101 kg/GJ"),
    ("R14", "Roy, S., Lam, Y.F., Hung, N.T., Chan, J.C.L., Fu, J.S. (2021). Development of 2015 Vietnam emission inventory for power generation units. Atmospheric Environment 247, 118042. Table 2.",
     "https://doi.org/10.1016/j.atmosenv.2020.118042", "Full text read from the project library. Secondary compilation (IPCC, EMEP, Kato & Akimoto, Bond); not counted as independent"),
    ("R15", "Winnes, H., Fridell, E. (2009). Particle emissions from ships: dependence on fuel type. JAWMA 59, 1391-1398.",
     "https://doi.org/10.3155/1047-3289.59.12.1391",
     "v2 (8 Nov 2026): abstract read on the Chalmers repository page (research.chalmers.se/publication/114907): HFO EF 1.34 g/kWh, "
     "+/- 1 SD 0.56-2.12; 4500 kW four-stroke main engine on a product tanker. The earlier 0.69 g/kWh was not found there"),
    ("R16", "Lead emission and speciation of coal-fired power plants in China (journal article; authors and year to confirm). 37 plants measured directly.",
     "https://www.researchgate.net/publication/286375777", "Unverified secondary value; full text not available (ResearchGate)"),
    ("R17", "Barapukuria coal-fired thermal power plant coal ash physico-chemical properties. Energy, Ecology and Environment (Springer).",
     "https://doi.org/10.1007/s40974-016-0022-y", "Unverified secondary value (fly-ash Pb about 6 ppm); full text behind a login"),
    ("R18", "ADB / BCAS (2014). Initial Environmental Examination, Lakdhanavi Bangla 52 MW HFO power plant. Design emissions and heat rate.",
     "https://www.adb.org/sites/default/files/project-documents//42180-013-iee-02.pdf", "Carried from the guidebook EF workbook"),
    ("R19", "Titas gas composition (mol%): CH4 97.33, C2H6 1.72, C3H8 0.35, i-C4 0.08, n-C4 0.05, N2 0.30, CO2 0.11. Peer-reviewed review, as given in the literature summary of 31 Oct 2026.",
     "see the literature summary of 31 Oct 2026, section on natural gas", "Carried from the literature summary; original paper not re-opened"),
    ("R20", "Marine 4-stroke engine on HFO: PM2.5 about 3.15 g/kg fuel and OC 22-43% of PM2.5 (container-ship and research-engine studies).",
     "https://aos.fudan.edu.cn/_upload/article/files/de/00/ac0f97ef4cd487f80d097be45bb9/c92a39fa-7984-4d8a-b08b-4cd77a16735a.pdf", "Unverified secondary value; values to confirm"),
    ("R21", "IFC / World Bank Group (2008). EHS Guidelines for Thermal Power Plants. Tables 6(A)-(C) emission limits.",
     "https://www.ifc.org/content/dam/ifc/doc/2000/2008-thermal-power-ehs-guidelines-en.pdf", "Carried from the guidebook EF workbook; used only as bounds"),
    ("R22", "US EPA AP-42, Sections 3.1 (2000), 3.2 (2024) and 3.4 (2025).",
     "https://www.epa.gov/air-emissions-factors-and-quantification/ap-42-compilation-air-emissions-factors-stationary-sources", "Carried from the guidebook EF workbook"),
    ("R23", "Guidebook-based EF set: Bangladesh_power_EF_table_2022.xlsx (31 Oct 2026), including judgement-based BC/OC fractions from Agrawal et al. (2008), Moldanova et al. (2013), Sippula et al. (2014).",
     "local: 01_Emission_Factors\\Bangladesh_power_EF_table_2022.xlsx", "Carried as fallback"),
    ("R24", "CREA (2020). Payra (Bangladesh) case study. PM10 9.8 and PM2.5 4.4 g/GJ assumed from the EIA.",
     "https://energyandcleanair.org/wp/wp-content/uploads/2020/05/Payra-Bangladesh-case-study.pdf", "Carried from the guidebook EF workbook; used as a bound"),
]

# ---------------------------------------------------------------- Literature values
# Fields: tech, pol, ref, tier, study type, role, region, source technology,
#         central, low, high, reported unit, conv key, basis/note, include, status, checked
# central/low/high may be a number, None, or "@key" (link to an Inputs row).
L = []


def lit(tech, pol, ref, tier, stype, role, region, srctech, c, lo, hi, unit, key,
        note="", inc="Y", status=None, checked=""):
    if status is None:
        status = "Fallback" if tier == 5 else "Literature"
    L.append(dict(tech=tech, pol=pol, ref=ref, tier=tier, stype=stype, role=role, region=region,
                  srctech=srctech, c=c, lo=lo, hi=hi, unit=unit, key=key, note=note, inc=inc,
                  status=status, checked=checked))


GAS = ("G1", "G2", "G3", "G4")
# CO2
for t in GAS:
    lit(t, "CO2", "R19", 1, "Fuel analysis (derived)", "Estimate", "Bangladesh", "Titas pipeline gas composition",
        "@co2_gas", None, None, "g/GJ", "k_1", "Carbon balance from the Titas composition", status="Derived", checked="Formula")
    lit(t, "CO2", "R02", 5, "Guidebook", "Estimate", "Global", "Natural gas default", 56100, 54300, 58300, "kg/TJ", "k_1")
lit("O1", "CO2", "R03", 4, "Fuel carbon content", "Estimate", "Global marine fuel", "HFO, carbon 84.93%", 3.114, None, None, "g CO2/g fuel", "k_gg_hfo", "IMO Table 21")
lit("O1", "CO2", "R02", 5, "Guidebook", "Estimate", "Global", "Residual fuel oil default", 77400, 75500, 78800, "kg/TJ", "k_1")
for t in ("D1", "D2"):
    lit(t, "CO2", "R03", 4, "Fuel carbon content", "Estimate", "Global marine fuel", "MDO/MGO, carbon 87.44%", 3.206, None, None, "g CO2/g fuel", "k_gg_mdo", "IMO Table 21")
    lit(t, "CO2", "R02", 5, "Guidebook", "Estimate", "Global", "Gas/diesel oil default", 74100, 72600, 74800, "kg/TJ", "k_1")
lit("C1", "CO2", "R02", 5, "Guidebook", "Estimate", "Global", "Other bituminous coal default", 94600, 89500, 99700, "kg/TJ", "k_1",
    "No Barapukuria ultimate analysis found in the literature reviewed")
lit("C2", "CO2", "R08", 1, "Fuel analysis (derived)", "Estimate", "Bangladesh", "Payra EIA check coal, ultimate analysis as received",
    "@co2_py", None, None, "g/GJ", "k_1", "C 46.59% ar over NCV 17.4 MJ/kg ar (derived)", status="Derived", checked="Formula")
lit("C2", "CO2", "R02", 5, "Guidebook", "Estimate", "Global", "Sub-bituminous coal default", 96100, 92800, 100000, "kg/TJ", "k_1")

# CH4
lit("G1", "CH4", "R02", 5, "Guidebook", "Estimate", "Global", "Gas boilers", 1, 0.33, 3, "kg/TJ", "k_1")
for t in ("G2", "G3"):
    lit(t, "CH4", "R04", 4, "Measured (field)", "Estimate", "Denmark", "Gas turbines < 25 MWe", 1.5, None, None, "g/GJ", "k_1",
        "Reported as < 1.5 (below detection); entered at the limit")
lit("G2", "CH4", "R02", 5, "Guidebook", "Estimate", "Global", "Gas turbines", 4, 1.33, 12, "kg/TJ", "k_1")
lit("G3", "CH4", "R02", 5, "Guidebook", "Estimate", "Global", "Gas turbines (guidebook workbook choice)", 1, 0.33, 3, "kg/TJ", "k_1")
lit("G4", "CH4", "R04", 4, "Measured (field)", "Estimate", "Denmark", "Natural gas lean-burn engines (aggregated)", 520, None, None, "g/GJ", "k_1")
lit("G4", "CH4", "R05", 4, "Measured (field)", "Estimate", "Denmark", "Natural gas engines, 2007-2015 factor (Nielsen et al. 2010a, 10 engines)", 481, 465, 537, "g/GJ", "k_1",
    "Low/high = 2005 and 2000 values of the Danish time series (Table 49)")
lit("G4", "CH4", "R03", 4, "Compilation of measurements", "Estimate", "Global marine", "LBSI gas engine", 4.1, None, None, "g/kWh", "k_kwh_lng", "IMO Table 56")
lit("G4", "CH4", "R03", 4, "Compilation of measurements", "Estimate", "Global marine", "LNG-Otto medium-speed (dual-fuel) engine", 5.5, None, None, "g/kWh", "k_kwh_lng",
    "Dual-fuel engines; include only if Bangladesh plants run dual-fuel units on gas", inc="N")
lit("G4", "CH4", "R02", 5, "Guidebook", "Estimate", "Global", "Gas engines", 597, 110, 693, "kg/TJ", "k_1")
lit("O1", "CH4", "R03", 4, "Compilation of measurements", "Estimate", "Global marine", "Medium-speed engine, HFO", 0.010, None, None, "g/kWh", "k_kwh_hfo", "IMO Table 55")
lit("O1", "CH4", "R02", 5, "Guidebook", "Estimate", "Global", "Large diesel engines", 3, 1, 10, "kg/TJ", "k_1")
lit("D1", "CH4", "R02", 5, "Guidebook", "Estimate", "Global", "Gas/diesel oil turbines", 3, 1, 10, "kg/TJ", "k_1")
lit("D2", "CH4", "R03", 4, "Compilation of measurements", "Estimate", "Global marine", "Medium-speed engine, MDO", 0.010, None, None, "g/kWh", "k_kwh_mdo", "IMO Table 55")
lit("D2", "CH4", "R02", 5, "Guidebook", "Estimate", "Global", "Large diesel engines", 3, 1, 10, "kg/TJ", "k_1")
for t in ("C1", "C2"):
    lit(t, "CH4", "R02", 5, "Guidebook", "Estimate", "Global", "Pulverised coal boilers", 1, 0.3, 3, "kg/TJ", "k_1")

# N2O
lit("G1", "N2O", "R02", 5, "Guidebook", "Estimate", "Global", "Gas boilers", 1, 0.33, 3, "kg/TJ", "k_1")
for t in ("G2", "G3"):
    lit(t, "N2O", "R04", 4, "Measured (field)", "Estimate", "Denmark", "Gas turbines < 25 MWe", 2.2, None, None, "g/GJ", "k_1")
    lit(t, "N2O", "R05", 4, "Measured (field)", "Estimate", "Denmark", "Gas turbines (Nielsen et al. 2010a)", 1, None, None, "g/GJ", "k_1", "Table 51")
lit("G2", "N2O", "R02", 5, "Guidebook", "Estimate", "Global", "Gas turbines", 1, 0.33, 3, "kg/TJ", "k_1")
lit("G3", "N2O", "R02", 5, "Guidebook", "Estimate", "Global", "Gas turbines, lean premix (guidebook workbook choice)", 3, 1, 9, "kg/TJ", "k_1")
lit("G4", "N2O", "R04", 4, "Measured (field)", "Estimate", "Denmark", "Natural gas lean-burn engines", 1.3, None, None, "g/GJ", "k_1")
lit("G4", "N2O", "R05", 4, "Measured (field)", "Estimate", "Denmark", "Natural gas engines (Nielsen et al. 2010a)", 0.58, None, None, "g/GJ", "k_1", "Table 51")
lit("G4", "N2O", "R03", 4, "Compilation of measurements", "Estimate", "Global marine", "LBSI gas engine", 0.020, None, None, "g/kWh", "k_kwh_lng", "IMO Table 60")
lit("G4", "N2O", "R02", 5, "Guidebook", "Estimate", "Global", "Gas engines", 0.1, 0.03, 0.3, "kg/TJ", "k_1")
lit("O1", "N2O", "R03", 4, "Compilation of measurements", "Bound", "Global marine", "Medium-speed engine, HFO", 0.034, None, None, "g/kWh", "k_kwh_hfo",
    "IMO Table 59 (carried over from the Third IMO study). v2: high bound only; a shipping-inventory convention (category 1.A.3.d), "
    "not a stationary measurement (project decision 8 Nov 2026)")
lit("O1", "N2O", "R05", 4, "Measured (field)", "Estimate", "Denmark", "Gas oil engines (Nielsen et al. 2010a), technology analogue for HFO engines",
    2.1, None, None, "g/GJ", "k_1",
    "Table 51. v2 central. No measured residual-oil engine N2O exists in DCE SR279; the Danish inventory itself applies IPCC Tier 1 (0.6) "
    "to residual-oil engines, so 2.1 may be on the high side")
lit("O1", "N2O", "R02", 5, "Guidebook", "Estimate", "Global", "Residual oil", 0.6, 0.2, 2, "kg/TJ", "k_1")
lit("D1", "N2O", "R02", 5, "Guidebook", "Estimate", "Global", "Gas/diesel oil", 0.6, 0.2, 2, "kg/TJ", "k_1")
lit("D2", "N2O", "R03", 4, "Compilation of measurements", "Bound", "Global marine", "Medium-speed engine, MDO", 0.030, None, None, "g/kWh", "k_kwh_mdo",
    "IMO Table 59. v2: high bound only (shipping-inventory convention, project decision 8 Nov 2026)")
lit("D2", "N2O", "R05", 4, "Measured (field)", "Estimate", "Denmark", "Gas oil engines (Nielsen et al. 2010a)", 2.1, None, None, "g/GJ", "k_1", "Table 51")
lit("D2", "N2O", "R02", 5, "Guidebook", "Estimate", "Global", "Gas/diesel oil", 0.6, 0.2, 2, "kg/TJ", "k_1")
for t in ("C1", "C2"):
    lit(t, "N2O", "R02", 5, "Guidebook", "Estimate", "Global", "Pulverised coal boilers", 1.5, 0.5, 5, "kg/TJ", "k_1")

# NOx
lit("G1", "NOx", "R01", 5, "Guidebook", "Estimate", "Global", "Gas boilers, Table 3-14", 89, 15, 185, "g/GJ", "k_1")
lit("G1", "NOx", "R05", 4, "Plant data", "Estimate", "Denmark", "Utility gas boilers (DEPA plant data)", 55, None, None, "g/GJ", "k_1",
    "Excluded: Danish boilers carry low-NOx retrofits; Bangladesh gas steam units are 1970s-90s designs", inc="N")
lit("G1", "NOx", "R14", 3, "Secondary compilation", "Estimate", "Vietnam", "Gas TPP (Kato & Akimoto 1992)", 105, None, None, "kg/TJ", "k_1",
    "Excluded: secondary value, not independent", inc="N")
lit("G2", "NOx", "R04", 4, "Measured (field)", "Estimate", "Denmark", "Gas turbines < 25 MWe, mixed fleet c. 2000", 124, None, None, "g/GJ", "k_1")
lit("G2", "NOx", "R22", 5, "Guidebook", "Estimate", "USA", "AP-42 3.1 uncontrolled gas turbine", 0.32, None, None, "lb/MMBtu (HHV)", "k_lb_gas")
lit("G2", "NOx", "R23", 5, "Guidebook", "Estimate", "Europe", "EMEP/EEA 2009 Table 3-20 (guidebook workbook)", 153, 92, 245, "g/GJ", "k_1")
lit("G3", "NOx", "R05", 4, "Measured (field)", "Estimate", "Denmark", "Gas turbines, modern fleet (Nielsen et al. 2010a)", 48, None, None, "g/GJ", "k_1", "Table 62")
lit("G3", "NOx", "R01", 5, "Guidebook", "Estimate", "Europe", "Gas turbines, Table 3-19", 48, 28, 68, "g/GJ", "k_1")
lit("G3", "NOx", "R22", 5, "Guidebook", "Estimate", "USA", "AP-42 3.1 lean premix", 0.099, None, None, "lb/MMBtu (HHV)", "k_lb_gas")
lit("G3", "NOx", "R21", 5, "Emission limit", "Bound", "Global", "IFC limit, gas turbine > 50 MWth", 51, None, None, "mg/Nm3 @15% O2", "k_mg_gas15", "Limit, used only as a bound")
lit("G4", "NOx", "R04", 4, "Measured (field)", "Estimate", "Denmark", "Natural gas lean-burn engines", 168, None, None, "g/GJ", "k_1")
lit("G4", "NOx", "R05", 4, "Measured (field)", "Estimate", "Denmark", "Natural gas engines (Nielsen et al. 2010a)", 135, None, None, "g/GJ", "k_1", "Table 62")
lit("G4", "NOx", "R03", 4, "Compilation of measurements", "Estimate", "Global marine", "LBSI gas engine", 1.3, None, None, "g/kWh", "k_kwh_lng", "IMO Table 50")
lit("G4", "NOx", "R01", 5, "Guidebook", "Estimate", "Europe", "Gas engines, Table 3-22", 135, 65, 200, "g/GJ", "k_1")
lit("G4", "NOx", "R21", 5, "Emission limit", "Bound", "Global", "IFC limit, spark-ignition gas engine", 200, None, None, "mg/Nm3 @15% O2", "k_mg_gas15", "Limit, used only as a bound")
lit("G4", "NOx", "R21", 5, "Emission limit", "Bound", "Global", "IFC limit, dual-fuel engine", 400, None, None, "mg/Nm3 @15% O2", "k_mg_gas15", "Limit, used only as a bound")
lit("G4", "NOx", "R22", 5, "Guidebook", "Estimate", "USA", "AP-42 3.2 4-stroke lean-burn, 90-105% load (older US engines)", 4.08, None, None, "lb/MMBtu (HHV)", "k_lb_gas")
lit("O1", "NOx", "R18", 1, "Design value (EIA/IEE)", "Estimate", "Bangladesh", "Lakdhanavi 6 x Wartsila 20V32, design NOx", 1460, None, None, "mg/Nm3 @15% O2", "k_mg_oil15",
    "Same number as the IFC 2008 limit for CI engines with bore < 400 mm")
lit("O1", "NOx", "R03", 4, "Compilation of measurements", "Estimate", "Global marine", "Medium-speed engine, Tier I", 13.0, 10.5, 14.0, "g/kWh", "k_kwh_hfo",
    "IMO Table 49: low = Tier II, high = Tier 0")
lit("O1", "NOx", "R23", 5, "Guidebook", "Estimate", "Europe", "EMEP/EEA 2009 Table 3-22 (guidebook workbook)", 1450, 680, 2050, "g/GJ", "k_1")
lit("D1", "NOx", "R01", 5, "Guidebook", "Estimate", "USA/Europe", "Gas turbines on gas oil, Table 3-20", 398, 239, 557, "g/GJ", "k_1")
lit("D2", "NOx", "R03", 4, "Compilation of measurements", "Estimate", "Global marine", "Medium-speed engine on MDO, Tier I", 13.0, 10.5, 14.0, "g/kWh", "k_kwh_mdo",
    "IMO Table 49: low = Tier II, high = Tier 0")
lit("D2", "NOx", "R01", 5, "Guidebook", "Estimate", "Europe", "Gas oil engines, Table 3-21 (Nielsen et al. 2010)", 942, 500, 1380, "g/GJ", "k_1")
lit("D2", "NOx", "R22", 5, "Guidebook", "Estimate", "USA", "AP-42 3.4 large diesel, uncontrolled", 3.2, None, None, "lb/MMBtu (HHV)", "k_lb_oil")
lit("C1", "NOx", "R06", 3, "Measured + survey", "Estimate", "China", "PC < 300 MW, bituminous, no low-NOx burner", 6.1, 5.3, 7.1, "kg/t coal", "k_zt_c1")
lit("C1", "NOx", "R06", 3, "Measured + survey", "Estimate", "China", "PC < 300 MW, bituminous, low-NOx burner", 4.0, 3.5, 4.6, "kg/t coal", "k_zt_c1")
lit("C1", "NOx", "R01", 5, "Guidebook", "Estimate", "Global", "Hard coal, Table 3-2", 209, 200, 350, "g/GJ", "k_1")
lit("C1", "NOx", "R14", 3, "Secondary compilation", "Estimate", "Vietnam", "Bituminous TPP, uncontrolled (IPCC 1996)", 300, None, None, "kg/TJ", "k_1", "Excluded: secondary", inc="N")
lit("C2", "NOx", "R08", 1, "Design value (EIA/IEE)", "Estimate", "Bangladesh", "Payra boiler spec: low-NOx combustion, APH outlet", 350, None, None, "mg/Nm3 @6% O2", "k_mg_coal6",
    "Boiler performance specification, treated as the expected value")
lit("C2", "NOx", "R08", 1, "Design maximum", "Bound", "Bangladesh", "Payra maximum NOx emission rate, 2 x 660 MW", 630.8, None, None, "g/s", "k_gps_py",
    "Maximum at 100% load over the fuel input from the check coal; bound only")
lit("C2", "NOx", "R09", 1, "Design maximum", "Bound", "Bangladesh", "Matarbari USC, LNB + OFA: less than 460", 460, None, None, "mg/Nm3 @6% O2", "k_mg_coal6",
    "Not operating in 2022; same technology; bound only")
lit("C2", "NOx", "R06", 3, "Measured + survey", "Estimate", "China", "PC >= 300 MW, wall-fired, low-NOx burner", 5.2, 4.4, 6.1, "kg/t coal", "k_zt_c2")
lit("C2", "NOx", "R01", 5, "Guidebook", "Estimate", "Global", "Hard coal, Table 3-2", 209, 200, 350, "g/GJ", "k_1")
lit("C2", "NOx", "R21", 5, "Emission limit", "Bound", "Global", "IFC degraded-airshed limit", 200, None, None, "mg/Nm3 @6% O2", "k_mg_coal6", "Limit, used only as a bound")

# CO
lit("G1", "CO", "R01", 5, "Guidebook", "Estimate", "USA", "Gas boilers, Table 3-14", 39, 20, 60, "g/GJ", "k_1")
for t in ("G2", "G3"):
    lit(t, "CO", "R04", 4, "Measured (field)", "Estimate", "Denmark", "Gas turbines < 25 MWe", 6, None, None, "g/GJ", "k_1")
    lit(t, "CO", "R01", 5, "Guidebook", "Estimate", "Europe", "Gas turbines, Table 3-19", 4.8, 1, 70, "g/GJ", "k_1")
lit("G2", "CO", "R23", 5, "Guidebook", "Estimate", "Europe", "EMEP/EEA 2009 Table 3-20 (guidebook workbook)", 39.2, 24, 63, "g/GJ", "k_1")
lit("G3", "CO", "R22", 5, "Guidebook", "Estimate", "USA", "AP-42 3.1 lean premix", 0.015, None, None, "lb/MMBtu (HHV)", "k_lb_gas")
lit("G4", "CO", "R04", 4, "Measured (field)", "Estimate", "Denmark", "Natural gas lean-burn engines", 175, None, None, "g/GJ", "k_1")
lit("G4", "CO", "R03", 4, "Compilation of measurements", "Estimate", "Global marine", "LBSI gas engine", 1.3, None, None, "g/kWh", "k_kwh_lng", "IMO Table 58")
lit("G4", "CO", "R01", 5, "Guidebook", "Estimate", "Europe", "Gas engines, Table 3-22", 56, 20, 135, "g/GJ", "k_1")
lit("G4", "CO", "R22", 5, "Guidebook", "Estimate", "USA", "AP-42 3.2 4SLB, 90-105% load", 0.317, None, None, "lb/MMBtu (HHV)", "k_lb_gas")
lit("O1", "CO", "R03", 4, "Compilation of measurements", "Estimate", "Global marine", "Medium-speed engine, HFO", 0.540, None, None, "g/kWh", "k_kwh_hfo", "IMO Table 57")
lit("O1", "CO", "R01", 5, "Guidebook", "Estimate", "Europe", "Gas oil engines, Table 3-21 (applied to HFO)", 130, 30, 230, "g/GJ", "k_1")
lit("O1", "CO", "R23", 5, "Guidebook", "Estimate", "Europe", "EMEP/EEA 2009 gas-oil engines (guidebook workbook)", 385, 193, 578, "g/GJ", "k_1")
lit("D1", "CO", "R01", 5, "Guidebook", "Estimate", "USA", "Gas turbines on gas oil, Table 3-20", 1.49, 0.89, 2.09, "g/GJ", "k_1")
lit("D2", "CO", "R03", 4, "Compilation of measurements", "Estimate", "Global marine", "Medium-speed engine, MDO", 0.046, None, None, "g/kWh", "k_kwh_mdo", "IMO Table 57")
lit("D2", "CO", "R01", 5, "Guidebook", "Estimate", "Europe", "Gas oil engines, Table 3-21 (Nielsen et al. 2010)", 130, 30, 230, "g/GJ", "k_1")
for t in ("C1", "C2"):
    lit(t, "CO", "R01", 5, "Guidebook", "Estimate", "Global", "Hard coal, Table 3-2", 8.7, 6.15, 15, "g/GJ", "k_1")

# NMVOC
lit("G1", "NMVOC", "R01", 5, "Guidebook", "Estimate", "USA", "Gas boilers, Table 3-14", 2.6, 0.65, 10.4, "g/GJ", "k_1")
for t in ("G2", "G3"):
    lit(t, "NMVOC", "R04", 4, "Measured (field)", "Estimate", "Denmark", "Gas turbines < 25 MWe", 1.4, None, None, "g/GJ", "k_1",
        "Reported as < 1.4 (below detection); entered at the limit")
    lit(t, "NMVOC", "R01", 5, "Guidebook", "Estimate", "Europe", "Gas turbines, Table 3-19", 1.6, 0.5, 7.6, "g/GJ", "k_1")
lit("G2", "NMVOC", "R23", 5, "Guidebook", "Estimate", "Europe", "EMEP/EEA 2009 Table 3-20 (guidebook workbook)", 1, 0.3, 3, "g/GJ", "k_1")
lit("G4", "NMVOC", "R04", 4, "Measured (field)", "Estimate", "Denmark", "Natural gas lean-burn engines", 117, None, None, "g/GJ", "k_1")
lit("G4", "NMVOC", "R03", 4, "Compilation of measurements", "Estimate", "Global marine", "LBSI gas engine", 0.500, None, None, "g/kWh", "k_kwh_lng", "IMO Table 62")
lit("G4", "NMVOC", "R01", 5, "Guidebook", "Estimate", "Europe", "Gas engines, Table 3-22", 89, 45, 135, "g/GJ", "k_1")
lit("G4", "NMVOC", "R22", 5, "Guidebook", "Estimate", "USA", "AP-42 3.2 4SLB VOC", 0.118, None, None, "lb/MMBtu (HHV)", "k_lb_gas")
lit("O1", "NMVOC", "R03", 4, "Compilation of measurements", "Estimate", "Global marine", "Medium-speed engine, HFO", 0.527, None, None, "g/kWh", "k_kwh_hfo", "IMO Table 61")
lit("O1", "NMVOC", "R01", 5, "Guidebook", "Estimate", "USA", "Gas oil engines, Table 3-21 (applied to HFO)", 37.1, 18.5, 55.6, "g/GJ", "k_1")
lit("D1", "NMVOC", "R01", 5, "Guidebook", "Estimate", "USA", "Gas turbines on gas oil, Table 3-20", 0.19, 0.11, 0.26, "g/GJ", "k_1")
lit("D2", "NMVOC", "R03", 4, "Compilation of measurements", "Estimate", "Global marine", "Medium-speed engine, MDO", 0.527, None, None, "g/kWh", "k_kwh_mdo", "IMO Table 61")
lit("D2", "NMVOC", "R01", 5, "Guidebook", "Estimate", "USA", "Gas oil engines, Table 3-21", 37.1, 18.5, 55.6, "g/GJ", "k_1")
for t in ("C1", "C2"):
    lit(t, "NMVOC", "R01", 5, "Guidebook", "Estimate", "Global", "Hard coal, Table 3-2", 1.0, 0.6, 2.4, "g/GJ", "k_1")

# SO2
for t in ("G1", "G2", "G3"):
    lit(t, "SO2", "R01", 5, "Guidebook", "Estimate", "USA", "Natural gas, Table 3-4 (US region)", 0.281, 0.169, 0.393, "g/GJ", "k_1",
        "Titas gas has H2S = 0 (R19); residual SO2 comes from odorant and trace sulphur")
lit("G4", "SO2", "R01", 5, "Guidebook", "Estimate", "Europe", "Gas engines, Table 3-22", 0.5, 0.1, 1, "g/GJ", "k_1")
lit("O1", "SO2", "R18", 1, "Fuel analysis (derived)", "Estimate", "Bangladesh", "Mass balance, BPC furnace oil S", "@so2_o1", "@so2_o1_lo", None, "g/GJ", "k_1",
    "Low = 2.5% S", status="Derived", checked="Formula")
lit("O1", "SO2", "R18", 1, "Design value (EIA/IEE)", "Bound", "Bangladesh", "Lakdhanavi design SO2", 2200, None, None, "mg/Nm3 @15% O2", "k_mg_oil15",
    "Reference O2 not stated in the IEE (15% assumed); bound only")
for t in ("D1", "D2"):
    lit(t, "SO2", "R23", 1, "Fuel analysis (derived)", "Estimate", "Bangladesh", "Mass balance, 50 ppm S HSD", "@so2_hsd", None, "@so2_hsd_hi", "g/GJ", "k_1",
        "High = 500 ppm S", status="Derived", checked="Formula")
lit("C1", "SO2", "R11", 1, "Fuel analysis (derived)", "Estimate", "Bangladesh", "Mass balance, Barapukuria S, 10% retention", "@so2_c1", "@so2_c1_lo", "@so2_c1_hi", "g/GJ", "k_1",
    status="Derived", checked="Formula")
lit("C1", "SO2", "R06", 3, "Measured + survey", "Estimate", "China", "PC, bituminous, uncontrolled: 18.0 x S(%) kg/t", 18.0, 17.2, 18.5, "kg/t per % S", "k_zS_c1",
    "Applied to Barapukuria S")
lit("C1", "SO2", "R01", 5, "Guidebook", "Estimate", "Global", "Hard coal, Table 3-2 (1% S assumed)", 820, 330, 5000, "g/GJ", "k_1",
    "Excluded: assumes 1% S, Barapukuria S is known", inc="N")
lit("C2", "SO2", "R08", 1, "Fuel analysis (derived)", "Estimate", "Bangladesh", "Mass balance, Payra S, wet FGD", "@so2_c2", "@so2_c2_lo", "@so2_c2_hi", "g/GJ", "k_1",
    status="Derived", checked="Formula")
lit("C2", "SO2", "R06", 3, "Measured + survey", "Estimate", "China", "PC with wet FGD: 0.9 x S(%) kg/t", 0.9, None, None, "kg/t per % S", "k_zS_c2")
lit("C2", "SO2", "R08", 1, "Design maximum", "Bound", "Bangladesh", "Payra FGD outlet below 200", 200, None, None, "mg/Nm3 @6% O2", "k_mg_coal6", "Bound only")
lit("C2", "SO2", "R08", 1, "Design maximum", "Bound", "Bangladesh", "Payra maximum SOx emission rate", 827, None, None, "g/s", "k_gps_py", "Bound only")
lit("C2", "SO2", "R09", 1, "Design maximum", "Bound", "Bangladesh", "Matarbari, seawater FGD: below 820", 820, None, None, "mg/Nm3 @6% O2", "k_mg_coal6", "Not operating in 2022; bound only")

# PM10 and PM2.5
for pol in ("PM10", "PM2.5"):
    lit("G1", pol, "R01", 5, "Guidebook", "Estimate", "Europe", "Gas boilers, Table 3-14 (UBA 2019)", 0.14, 0.09, 0.19, "g/GJ", "k_1", "Reported as < 0.14")
    lit("G1", pol, "R23", 5, "Guidebook", "Estimate", "Europe", "EMEP/EEA 2019 Table 3-12 (guidebook workbook)", 0.89, 0.445, 1.34, "g/GJ", "k_1",
        "Excluded: superseded by the 2023 edition", inc="N")
    for t in ("G2", "G3"):
        lit(t, pol, "R01", 5, "Guidebook", "Estimate", "Europe", "Gas turbines, Table 3-19", 0.2, 0.05, 0.8, "g/GJ", "k_1", "Reported as < 0.2")
    lit("G4", pol, "R01", 5, "Guidebook", "Estimate", "Europe", "Gas engines, Table 3-22 (BUWAL 2001)", 2, 1, 3, "g/GJ", "k_1")
    lit("D1", pol, "R01", 5, "Guidebook", "Estimate", "USA", "Gas turbines on gas oil, Table 3-20", 1.95, 0.65, 5.85, "g/GJ", "k_1")
for t in ("G2", "G3"):
    lit(t, "PM10", "R04", 4, "Measured (field)", "Estimate", "Denmark", "Gas turbines < 25 MWe", 61, None, None, "mg/GJ", "k_1", "Converted: mg/GJ / 1000", )
    lit(t, "PM2.5", "R04", 4, "Measured (field)", "Estimate", "Denmark", "Gas turbines < 25 MWe", 51, None, None, "mg/GJ", "k_1", "Converted: mg/GJ / 1000")
    lit(t, "PM2.5", "R13", 4, "Measured (dilution)", "Estimate", "Canada", "Gas turbines and CCGT, dilution sampling", 0.101, None, None, "g/GJ", "k_1",
        "Unverified secondary value; kept for the range, not selected (PM10 from the same source is not available)")
lit("G4", "PM10", "R04", 4, "Measured (field)", "Estimate", "Denmark", "Natural gas lean-burn engines", 189, None, None, "mg/GJ", "k_1")
lit("G4", "PM2.5", "R04", 4, "Measured (field)", "Estimate", "Denmark", "Natural gas lean-burn engines", 161, None, None, "mg/GJ", "k_1")
lit("G4", "PM2.5", "R22", 5, "Guidebook", "Estimate", "USA", "AP-42 3.2 4SLB filterable", 7.71e-05, None, None, "lb/MMBtu (HHV)", "k_lb_gas")
lit("O1", "PM10", "R18", 1, "Design value (EIA/IEE)", "Estimate", "Bangladesh", "Lakdhanavi design PM10", 100, None, None, "mg/Nm3 @15% O2", "k_mg_oil15",
    "Reference O2 not stated (15% assumed)")
lit("O1", "PM10", "R03", 4, "Compilation of measurements", "Estimate", "Global marine", "Medium-speed engine, HFO, 2018 fleet sulphur", 1.39, 1.34, 1.40, "g/kWh", "k_kwh_hfo",
    "IMO Table 52; PM rises with fuel S, Bangladesh HSFO (3.5%) is above the fleet average")
lit("O1", "PM10", "R21", 5, "Emission limit", "Bound", "Global", "IFC limit, liquid-fuel engines", 50, None, None, "mg/Nm3 @15% O2", "k_mg_oil15", "Bound only")
lit("O1", "PM10", "R15", 4, "Measured (on board)", "Estimate", "Europe marine", "4500 kW four-stroke engine on HFO, total PM (used for PM10)",
    1.34, 0.56, 2.12, "g/kWh", "k_kwh_hfo",
    "v2: abstract EF for HFO (average of this and earlier on-board data), range = +/- 1 SD. Ship PM is almost all fine, so total PM is "
    "used for PM10 as well; keeps the PM10 range at or above the PM2.5 range")
lit("O1", "PM2.5", "R18", 1, "Design value (EIA/IEE), derived", "Estimate", "Bangladesh", "Lakdhanavi design PM10 x 0.92 (IMO PM2.5 share of PM10)",
    "@pm25_o1_des", None, None, "g/GJ", "k_1",
    "v2 central: PM2.5 tied to the tier-1 design PM10 with the Fourth IMO GHG Study 92% share, so PM2.5 stays below PM10",
    status="Derived", checked="Formula")
lit("O1", "PM2.5", "R15", 4, "Measured (on board)", "Estimate", "Europe marine", "4500 kW four-stroke engine on HFO", 1.34, 0.56, 2.12, "g/kWh", "k_kwh_hfo",
    "v2: abstract EF 1.34 g/kWh (+/- 1 SD 0.56-2.12) on the IMO SFC basis used by all other marine rows. Replaces 0.69 g/kWh at the "
    "Lakdhanavi heat rate: 0.69 could not be found in the abstract and the heat-rate basis differed from the other rows")
lit("O1", "PM2.5", "R20", 4, "Measured (on board)", "Bound", "Asia marine", "Medium-speed 4-stroke main engine on HFO", 3.15, None, None, "g/kg fuel", "k_gkg_hfo",
    "Unverified secondary value. v2: range only, never central")
for pol, c, lo, hi in (("PM10", 25.2, 1.5, 150), ("PM2.5", 19.3, 0.9, 90)):
    lit("O1", pol, "R01", 5, "Guidebook", "Estimate", "USA", "HFO boilers, Table 3-6", c, lo, hi, "g/GJ", "k_1", "Excluded: boiler data, not engines", inc="N")
lit("D2", "PM10", "R03", 4, "Compilation of measurements", "Estimate", "Global marine", "Medium-speed engine, MDO", 0.18, 0.18, 0.20, "g/kWh", "k_kwh_mdo", "IMO Table 52")
lit("D2", "PM10", "R01", 5, "Guidebook", "Estimate", "USA", "Gas oil engines, Table 3-21", 22.4, 11.2, 44.8, "g/GJ", "k_1")
lit("D2", "PM2.5", "R01", 5, "Guidebook", "Estimate", "USA", "Gas oil engines, Table 3-21", 21.7, 10.8, 43.4, "g/GJ", "k_1")
lit("C1", "PM10", "R06", 3, "Measured + survey", "Estimate", "China", "PC with ESP: 0.065 x A(%) kg/t", 0.065, 0.039, 0.092, "kg/t per % ash", "k_zA_c1")
lit("C1", "PM2.5", "R06", 3, "Measured + survey", "Estimate", "China", "PC with ESP: 0.032 x A(%) kg/t", 0.032, 0.021, 0.046, "kg/t per % ash", "k_zA_c1")
lit("C1", "PM10", "R23", 5, "Ash balance (judgement)", "Estimate", "Bangladesh", "Ash balance, ESP 99% (guidebook workbook high case)", 15, None, None, "g/GJ", "k_1", status="Judgement")
lit("C1", "PM2.5", "R23", 5, "Ash balance (judgement)", "Estimate", "Bangladesh", "Ash balance, ESP 99% (guidebook workbook high case)", 12, None, None, "g/GJ", "k_1", status="Judgement")
lit("C2", "PM10", "R06", 3, "Measured + survey", "Estimate", "China", "PC with ESP + wet FGD: 0.0210 x A(%) kg/t", 0.0210, 0.0129, 0.0317, "kg/t per % ash", "k_zA_c2")
lit("C2", "PM2.5", "R06", 3, "Measured + survey", "Estimate", "China", "PC with ESP + wet FGD: 0.0147 x A(%) kg/t", 0.0147, 0.0092, 0.0225, "kg/t per % ash", "k_zA_c2")
lit("C2", "PM10", "R08", 1, "Design maximum", "Bound", "Bangladesh", "Payra particulate matter, 40 or less", 40, None, None, "mg/Nm3 @6% O2", "k_mg_coal6",
    "Total PM; reference O2 assumed 6%; bound only")
lit("C2", "PM10", "R24", 1, "Model assumption", "Bound", "Bangladesh", "CREA Payra model", 9.8, None, None, "g/GJ", "k_1", "Bound only")
lit("C2", "PM2.5", "R24", 1, "Model assumption", "Bound", "Bangladesh", "CREA Payra model", 4.4, None, None, "g/GJ", "k_1", "Bound only")
for t in ("C1", "C2"):
    for pol, c, lo, hi in (("PM10", 7.7, 2, 200), ("PM2.5", 3.4, 0.9, 90)):
        lit(t, pol, "R01", 5, "Guidebook", "Estimate", "Global", "Hard coal, Table 3-2", c, lo, hi, "g/GJ", "k_1",
            "Excluded from the range: the 95% CI spans uncontrolled to well-controlled plants; kept for comparison", inc="N")

# BC (fraction of PM2.5)
for t in GAS:
    lit(t, "BC", "R07", 4, "Compilation of measurements", "Estimate", "Europe/USA", "Natural gas, large combustion (Hildemann et al. 1991)", 0.07, 0.067, None, "fraction of PM2.5", "k_1")
    lit(t, "BC", "R01", 5, "Guidebook", "Estimate", "Global", "Gas engines Table 3-22 (England 2004, Wien 2004, SPECIATE)", 0.025, 0.01, 0.063, "fraction of PM2.5", "k_1")
lit("O1", "BC", "R03", 4, "Compilation of measurements", "Estimate", "Global marine", "4-stroke engine on HFO, 80% load", 3.1e-4, 2.5e-4, 4.9e-4, "g BC/g fuel", "k_gg_hfo_frO1",
    "IMO Table 63: low = 100% load, high = 50% load; turned into a fraction with ref_pm25_O1")
lit("O1", "BC", "R15", 4, "Measured (on board)", "Bound", "Europe marine", "Medium-speed engines, 0.05 g/kWh BC over 0.69 g/kWh PM", 0.0725, 0.02, 0.38, "fraction of PM2.5", "k_1",
    "Range 2-38% from Sippula (2014) and Moldanova (2013), via the guidebook workbook. v2: range only, because the share rests on the "
    "0.69 g/kWh PM value that could not be verified")
lit("O1", "BC", "R07", 4, "Compilation of measurements", "Estimate", "Europe/USA", "HFO power plant boilers", 0.043, 0.002, 0.10, "fraction of PM2.5", "k_1", "Excluded: boilers", inc="N")
lit("O1", "BC", "R01", 5, "Guidebook", "Estimate", "Global", "HFO, Table 3-6", 0.056, 0.0022, 0.0869, "fraction of PM2.5", "k_1", "Excluded: boilers", inc="N")
lit("D1", "BC", "R01", 5, "Guidebook", "Estimate", "Global", "Gas turbines on gas oil, Table 3-20", 0.335, 0.289, 0.38, "fraction of PM2.5", "k_1")
lit("D2", "BC", "R03", 4, "Compilation of measurements", "Estimate", "Global marine", "4-stroke engine on MDO, 80% load", 1.5e-4, 1.2e-4, 2.6e-4, "g BC/g fuel", "k_gg_mdo_frD2",
    "IMO Table 63: low = 100% load, high = 50% load; turned into a fraction with ref_pm25_D2")
lit("D2", "BC", "R01", 5, "Guidebook", "Estimate", "Global", "Gas oil engines, Table 3-21", 0.78, 0.63, 0.93, "fraction of PM2.5", "k_1")
for t in ("C1", "C2"):
    lit(t, "BC", "R07", 4, "Measured (in stack)", "Estimate", "South Africa", "PC power plants, in-stack (Engelbrecht et al. 2002)", 0.004, None, None, "fraction of PM2.5", "k_1")
    lit(t, "BC", "R01", 5, "Guidebook", "Estimate", "Global", "Hard coal, Table 3-2", 0.022, 0.0027, 0.0808, "fraction of PM2.5", "k_1")

# OC (fraction of PM2.5)
for t in GAS:
    lit(t, "OC", "R07", 4, "Compilation of measurements", "Estimate", "Europe/USA", "Natural gas, RAINS share (Hildemann 84.9% scaled)", 0.75, None, 0.849, "fraction of PM2.5", "k_1")
    lit(t, "OC", "R23", 5, "Judgement", "Estimate", "-", "Guidebook workbook: 50% (England et al. 2004)", 0.5, 0.2, 0.8, "fraction of PM2.5", "k_1", status="Judgement")
lit("O1", "OC", "R23", 4, "Compilation of measurements", "Estimate", "Global marine", "Agrawal et al. (2008), Moldanova et al. (2013)", 0.20, 0.15, 0.60, "fraction of PM2.5", "k_1",
    "v2 check: Agrawal et al. (2008, ES&T) abstract gives OC 15-25% of main-engine PM on HFO (2.85% S); high 60% (Moldanova) carried")
lit("O1", "OC", "R20", 4, "Measured (test bed)", "Bound", "Marine engine", "Marine engine on HFO, OC 22-43% of PM2.5", 0.325, 0.22, 0.43, "fraction of PM2.5", "k_1",
    "Unverified secondary value. v2: range only, never central")
for t in ("D1", "D2"):
    lit(t, "OC", "R23", 5, "Judgement", "Estimate", "-", "Guidebook workbook (OC about 45% of PM2.5)", 0.45, 0.2, 0.6, "fraction of PM2.5", "k_1", status="Judgement")
for t in ("C1", "C2"):
    lit(t, "OC", "R07", 4, "Measured (in stack)", "Estimate", "South Africa", "PC power plants, in-stack (Engelbrecht et al. 2002)", 0.087, None, None, "fraction of PM2.5", "k_1")
    lit(t, "OC", "R23", 5, "Judgement", "Estimate", "-", "Guidebook workbook: 4% (2-21%)", 0.04, 0.02, 0.21, "fraction of PM2.5", "k_1", status="Judgement")

# Pb (mg/GJ)
for t in ("G1", "G2", "G3"):
    lit(t, "Pb", "R01", 5, "Guidebook", "Estimate", "Europe", "Natural gas, Table 3-4 (Nielsen et al. 2012)", 0.0015, 0.0005, 0.0045, "mg/GJ", "k_1", "Reported as < 0.0015")
lit("G4", "Pb", "R01", 5, "Guidebook", "Estimate", "Europe", "Gas engines, Table 3-22 (Nielsen et al. 2010)", 0.04, 0.008, 0.2, "mg/GJ", "k_1", "Reported as < 0.04")
lit("O1", "Pb", "R12", 4, "Fuel analysis (derived)", "Estimate", "USA", "Pb in No. 6 residual oil, all emitted", "@pb_o1", None, None, "mg/GJ", "k_1", status="Derived", checked="Formula")
lit("O1", "Pb", "R05", 4, "Plant data", "Estimate", "Denmark", "Residual oil power plants, implied 2008 factor", 2.6, None, None, "mg/GJ", "k_1", "Table 78; mostly boilers")
lit("O1", "Pb", "R01", 5, "Guidebook", "Estimate", "USA", "HFO, Table 3-6", 4.56, 2.28, 9.11, "mg/GJ", "k_1")
lit("D1", "Pb", "R01", 5, "Guidebook", "Estimate", "Global", "Gas turbines on gas oil, Table 3-20 (Pulles et al. 2012)", 0.0069, 0.0007, 0.069, "mg/GJ", "k_1")
lit("D2", "Pb", "R05", 4, "Measured (field)", "Estimate", "Denmark", "Gas oil engines (Nielsen et al. 2010a)", 0.15, None, None, "mg/GJ", "k_1", "Table 78")
lit("D2", "Pb", "R12", 5, "Fuel analysis (derived)", "Estimate", "USA", "Distillate Pb implied by AP-42, all emitted", "@pb_d_ap42", None, None, "mg/GJ", "k_1",
    "NESCAUM measured distillate Pb below detection, so this is an upper value", status="Fallback", checked="Formula")
lit("D2", "Pb", "R01", 5, "Guidebook", "Estimate", "USA", "Gas oil Tier 1, Table 3-7 (boilers)", 4.07, 0.41, 40, "mg/GJ", "k_1", "Excluded: boiler-based Tier 1 range", inc="N")
lit("C1", "Pb", "R10", 3, "Mass balance (derived)", "Estimate", "Proxy coal + China", "Coal Pb (proxy 11 ppm) x 1.4% emitted, ESP only", "@pb_c1", "@pb_c1_lo", "@pb_c1_hi", "mg/GJ", "k_1",
    "Inputs section H", status="Derived", checked="Formula")
lit("C1", "Pb", "R17", 1, "Mass balance (derived)", "Estimate", "Bangladesh", "Barapukuria fly-ash Pb (6 ppm) x PM10 (Zhao ESP)", "@pb_c1_fa", None, None, "mg/GJ", "k_1",
    "Unverified secondary input and no fine-particle enrichment: kept in the range, not selected", status="Derived", checked="Formula")
lit("C1", "Pb", "R01", 5, "Guidebook", "Estimate", "Global", "Hard coal, Table 3-2", 7.3, 5.16, 12, "mg/GJ", "k_1")
lit("C1", "Pb", "R05", 4, "Plant data", "Estimate", "Denmark", "Coal power plants with ESP + FGD, implied 2008 factor", 0.62, None, None, "mg/GJ", "k_1",
    "Excluded for C1: Danish plants have FGD", inc="N")
lit("C2", "Pb", "R10", 3, "Mass balance (derived)", "Estimate", "Indonesia + China", "Coal Pb 3 ppm x 1.4% x (1 - wet FGD Pb removal)", "@pb_c2", "@pb_c2_lo", "@pb_c2_hi", "mg/GJ", "k_1",
    "Inputs section H", status="Derived", checked="Formula")
lit("C2", "Pb", "R05", 4, "Plant data", "Estimate", "Denmark", "Coal power plants with ESP + FGD, implied 2008 factor", 0.62, None, None, "mg/GJ", "k_1", "Table 78")
lit("C2", "Pb", "R01", 5, "Guidebook", "Estimate", "Global", "Hard coal, Table 3-2", 7.3, 5.16, 12, "mg/GJ", "k_1", "Excluded: no FGD credit", inc="N")

# Units that need dividing by 1000 to reach g/GJ (Danish mg/GJ PM rows): handled with a key
for r in L:
    if r["unit"] == "mg/GJ" and r["pol"] != "Pb":
        r["key"] = "k_mg_to_g"

# Manual central choices that depart from the automatic rule (with the reason)
OVERRIDES = {
    ("G2", "PM2.5"): (["R04"], "PM2.5 from the same source as PM10 (Kristensen et al.), so PM2.5 stays below PM10"),
    ("G3", "PM2.5"): (["R04"], "PM2.5 from the same source as PM10 (Kristensen et al.), so PM2.5 stays below PM10"),
    ("C1", "Pb"): (["R10"], "Departs from the tier rule: the tier-1 fly-ash route rests on an unverified secondary value and ignores Pb enrichment in fine particles. Mass balance chosen; to be reviewed"),
}


# ---------------------------------------------------------------- write workbook
wb = Workbook()

# README
ws = wb.active
ws.title = "README"
readme = [
    ("Literature-based emission factors, Bangladesh power sector, base year 2022", F_TI),
    ("", None),
    ("VERSION 2 (8 Nov 2026). v1 is kept in 99_Archive\\archive_v1_2026-11-07. v2 changes, all by the workbook's own rules: (1) unverified secondary values "
     "(O1 PM2.5 3.15 g/kg, O1 OC 0.325) are range only, never central; (2) Winnes & Fridell (2009) corrected to the abstract value 1.34 g/kWh "
     "on the IMO SFC basis used by every other marine row (0.69 g/kWh could not be verified); (3) O1 PM2.5 central tied to the tier-1 "
     "design PM10 x 0.92 (IMO PM2.5 share), so PM2.5 stays below PM10; (4) the BC share resting on the unverified 0.69 is range only; "
     "(5) IMO marine N2O factors for O1 and D2 are high bounds only, and the stationary gas-oil engine measurement (2.1 g/GJ, Nielsen et al. 2010a) "
     "is the central (project decision 8 Nov 2026); (6) QC adds a check that no central rests on an unverified secondary value. The guidebook set was also revised "
     "to v2 (see its Revision_log), so 'left untouched' below refers to v1.", F_TX),
    ("", None),
    ("Purpose. A second EF set built from measured, plant-specific and regional literature first, with guidebooks (EMEP/EEA 2023, IPCC 2006, AP-42) used only where the literature has nothing. The guidebook set in Bangladesh_power_EF_table_2022.xlsx is left untouched; Compare_existing sets the two side by side.", F_TX),
    ("Scope. 9 Tech IDs (G1-G4, O1, D1, D2, C1, C2) x 12 species (CO2, CH4, N2O, NOx, CO, NMVOC, SO2, PM10, PM2.5, BC, OC, Pb) = 108 rows in EF_selected.", F_TX),
    ("Units. g per GJ of fuel, NCV basis (g/GJ = kg/TJ). Pb is in mg/GJ; EF_selected column J gives every row in g/GJ for the inventory equation.", F_TX),
    ("", None),
    ("Selection rule", F_HD),
    ("Source tiers: 1 = Bangladesh plant or fuel data; 2 = South Asia; 3 = other Asia; 4 = international measurement for the same technology; 5 = guidebook fallback.", F_TX),
    ("Central = the best-tier Estimate row(s) with include = Y; if several sit in that tier, their median (up to 3, chosen in EF_selected columns N-P). Departures from the rule are written in column T.", F_TX),
    ("Rows with role = Bound (emission limits, design maxima) never set the central value or the low value. They can only raise the high value.", F_TX),
    ("Low = minimum over included Estimate rows; high = maximum over all included rows (Estimate and Bound), using each row's own reported range. Computed with MINIFS/MAXIFS, so flipping an include flag updates them.", F_TX),
    ("BC and OC are entered as fractions of PM2.5 and multiplied by the PM2.5 of the same Tech ID: low fraction x low PM2.5, high fraction x high PM2.5. Central OC is capped at PM2.5 minus BC. In the high case, if BC + OC would exceed PM2.5, both are scaled down in proportion (the highest BC and OC fractions often come from different studies). Column X shows when either adjustment acts.", F_TX),
    ("Absolute BC values (IMO, g BC per g fuel) are turned into fractions with the reference PM2.5 in Inputs section I. Keep those two cells equal to EF_selected; the QC sheet checks them.", F_TX),
    ("Status: Literature (tier 1-4 value as published) / Derived (mass balance or conversion from a published analysis) / Fallback (tier 5) / Judgement.", F_TX),
    ("", None),
    ("Sheets", F_HD),
    ("Inputs: conversions, fuel properties, Payra EIA data, Titas gas composition, SO2 and Pb mass balances, conversion keys. Blue cells are typed inputs.", F_TX),
    ("Lit_Values: one row per value found. Reported value, unit and basis as published; converted values by formula; include flag (blue).", F_TX),
    ("EF_selected: 108 rows with central/low/high, number of literature values, best tier, status and the reason for each choice.", F_TX),
    ("EF_summary: technology x species grids (central, low, high). Coverage: how many tier 1-4 values exist per cell, and the best tier.", F_TX),
    ("Compare_existing: new central against the guidebook set. QC: physical and consistency checks. References: citation, link and how each was checked.", F_TX),
    ("", None),
    ("Colour code: blue = typed input; black = formula on the same sheet; green = formula that reads another sheet.", F_TX),
    ("", None),
    ("Caveats", F_HD),
    ("1. Several values come from unverified secondary values or carried text, not full papers (see References column D). They are flagged in Lit_Values column W.", F_TX),
    ("2. No Barapukuria feed-coal Pb value was found. C1 Pb uses a proxy coal Pb (U.S. mean 11 ppm) and a Chinese emission ratio. Treat it as indicative.", F_TX),
    ("3. Per-tonne coal factors (Zhao et al. 2010) are converted with the Bangladesh coal NCV. For NOx this carries the heating value of the Chinese source coal, so it is approximate.", F_TX),
    ("4. Payra NCV is linked to the Payra EIA check coal (about 17.4 MJ/kg as received), replacing the earlier 19.5 MJ/kg. The activity data uses the same value.", F_TX),
    ("5. Standard CMAQ aerosol modules likely lump Pb into 'other PM'. Modelling Pb explicitly would need CMAQ's multipollutant/toxics setup (to be confirmed in the CMAQ user guide). Pb stays in the inventory either way.", F_TX),
    ("6. Marine engine data (IMO 2020) stand in for stationary HFO and HSD engines in Bangladesh, which run at steadier, higher loads. The 80% load BC value was used for that reason.", F_TX),
    ("", None),
    ("Rebuild: python -I build_EF_literature_2022.py, then recalculate in Excel or LibreOffice.", F_TX),
]
for i, (txt, f) in enumerate(readme, start=1):
    c = ws.cell(row=i, column=1, value=txt)
    c.font = f or F_TX
    c.alignment = Alignment(wrap_text=True, vertical="top")
ws.column_dimensions["A"].width = 150

# Inputs
wi = wb.create_sheet("Inputs")
wi["A1"] = "Inputs, conversions and mass balances (blue = typed input, black = formula)"
wi["A1"].font = F_TI
for j, h in enumerate(["Key", "Parameter", "Value", "Unit", "Source / note"], start=1):
    c = wi.cell(row=3, column=j, value=h)
    c.font = F_HD
    c.fill = FILL_HD
row = 5
KEYROW = {}
pending = []
for sec, items in INPUTS:
    c = wi.cell(row=row, column=1, value=sec)
    c.font = F_HD
    c.fill = FILL_SEC
    row += 1
    for key, label, val, unit, src in items:
        KEYROW[key] = row
        pending.append((row, key, label, val, unit, src))
        row += 1
    row += 1
# mg->g key appended at end of section J
KEYROW["k_mg_to_g"] = row
pending.append((row, "k_mg_to_g", "mg/GJ reported, g/GJ needed", "=1/1000", "-", "Derived"))


def resolve(expr):
    out = expr
    for k in sorted(KEYROW, key=len, reverse=True):
        out = out.replace("{" + k + "}", "$C$%d" % KEYROW[k])
    assert "{" not in out, out
    return out


for r_, key, label, val, unit, src in pending:
    wi.cell(row=r_, column=1, value=key).font = F_TX
    wi.cell(row=r_, column=2, value=label).font = F_TX
    if isinstance(val, str) and val.startswith("="):
        c = wi.cell(row=r_, column=3, value=resolve(val))
        c.font = F_FX
    else:
        c = wi.cell(row=r_, column=3, value=val)
        c.font = F_IN
    wi.cell(row=r_, column=4, value=unit).font = F_TX
    wi.cell(row=r_, column=5, value=src).font = F_TX
for col, w in zip("ABCDE", (16, 58, 14, 22, 110)):
    wi.column_dimensions[col].width = w
wi.freeze_panes = "A4"


def inp(key):
    return "Inputs!$C$%d" % KEYROW[key]


# Lit_Values
wl = wb.create_sheet("Lit_Values")
LH = ["val_id", "Tech ID", "Pollutant", "ref_id", "Tier", "Study type", "Role", "Country / region",
      "Technology and control in the source", "Reported central", "Reported low", "Reported high",
      "Reported unit", "Basis / note", "Conversion key", "Conversion factor",
      "EF central", "EF low", "EF high", "EF unit", "Include (Y/N)", "Status", "How checked", "Ref found?"]
wl["A1"] = "Literature and fallback values (one row per value). Reported values as published; EF columns are formulas. BC and OC are fractions of PM2.5."
wl["A1"].font = F_TI
for j, h in enumerate(LH, start=1):
    c = wl.cell(row=3, column=j, value=h)
    c.font = F_HD
    c.fill = FILL_HD
    c.alignment = WRAP
REFIDS = {r[0] for r in REFS}
CHECKED = {r[0]: r[3] for r in REFS}
LIT_FIRST = 4
for i, r in enumerate(L):
    rr = LIT_FIRST + i
    r["val_id"] = "L%03d" % (i + 1)
    r["row"] = rr
    assert r["ref"] in REFIDS, r
    vals = [r["val_id"], r["tech"], r["pol"], r["ref"], r["tier"], r["stype"], r["role"], r["region"], r["srctech"]]
    for j, v in enumerate(vals, start=1):
        wl.cell(row=rr, column=j, value=v).font = F_IN if j in (5, 7) else F_TX
    for j, v in zip((10, 11, 12), (r["c"], r["lo"], r["hi"])):
        if v is None:
            continue
        if isinstance(v, str) and v.startswith("@"):
            c = wl.cell(row=rr, column=j, value="=" + inp(v[1:]))
            c.font = F_LK
        else:
            c = wl.cell(row=rr, column=j, value=v)
            c.font = F_IN
    wl.cell(row=rr, column=13, value=r["unit"]).font = F_TX
    wl.cell(row=rr, column=14, value=r["note"]).font = F_TX
    wl.cell(row=rr, column=15, value=r["key"]).font = F_IN
    c = wl.cell(row=rr, column=16, value="=INDEX(Inputs!$C:$C,MATCH(O%d,Inputs!$A:$A,0))" % rr)
    c.font = F_LK
    wl.cell(row=rr, column=17, value='=IF(J{0}="","",J{0}*P{0})'.format(rr)).font = F_FX
    wl.cell(row=rr, column=18, value='=IF(K{0}="",Q{0},K{0}*P{0})'.format(rr)).font = F_FX
    wl.cell(row=rr, column=19, value='=IF(L{0}="",Q{0},L{0}*P{0})'.format(rr)).font = F_FX
    eu = "fraction of PM2.5" if r["pol"] in FRAC_POLS else unit_of(r["pol"])
    wl.cell(row=rr, column=20, value=eu).font = F_TX
    wl.cell(row=rr, column=21, value=r["inc"]).font = F_IN
    wl.cell(row=rr, column=22, value=r["status"]).font = F_TX
    wl.cell(row=rr, column=23, value=r["checked"] or CHECKED[r["ref"]]).font = F_TX
    wl.cell(row=rr, column=24, value='=IF(COUNTIF(References!$A:$A,D{0})>0,"OK","MISSING")'.format(rr)).font = F_LK
LIT_LAST = LIT_FIRST + len(L) - 1
for j, w in enumerate([7, 7, 8, 7, 5, 22, 9, 15, 46, 11, 10, 10, 18, 50, 14, 11, 11, 11, 11, 16, 8, 10, 40, 9], start=1):
    wl.column_dimensions[get_column_letter(j)].width = w
wl.freeze_panes = "D4"

LR = "Lit_Values!${c}${a}:${c}${b}"


def lr(col):
    return LR.format(c=col, a=LIT_FIRST, b=LIT_LAST)


# automatic central selection
def choose(tech, pol):
    rows = [r for r in L if r["tech"] == tech and r["pol"] == pol and r["inc"] == "Y" and r["role"] == "Estimate"]
    if (tech, pol) in OVERRIDES:
        refs, why = OVERRIDES[(tech, pol)]
        pick = [r for r in rows if r["ref"] in refs][:3]
        assert pick, (tech, pol)
        return pick, why
    best = min(r["tier"] for r in rows)
    pick = [r for r in rows if r["tier"] == best]
    why = "Best tier = %d; %s" % (best, "median of %d values" % len(pick) if len(pick) > 1 else "single value")
    if len(pick) > 3:
        pick = pick[:3]
        why += " (first 3 used)"
    return pick, why


# EF_selected
we = wb.create_sheet("EF_selected")
EH = ["key", "Tech ID", "Fuel", "Technology and control", "Pollutant", "Unit", "Central", "Low", "High",
      "Central in g/GJ", "n literature values (tier 1-4)", "Best tier", "Status", "Selected val_id 1",
      "Selected val_id 2", "Selected val_id 3", "Value 1", "Value 2", "Value 3", "Reason for the central choice",
      "BC/OC fraction (central)", "Range check", "Central is a number", "BC/OC adjustment",
      "Raw high (highest fraction x high PM2.5)"]
we["A1"] = "Selected emission factors: 108 rows. Central from the selected val_ids (blue); low/high over all included rows."
we["A1"].font = F_TI
for j, h in enumerate(EH, start=1):
    c = we.cell(row=3, column=j, value=h)
    c.font = F_HD
    c.fill = FILL_HD
    c.alignment = WRAP
EROW = {}
er = 4
for tech, fuel, techname in TECHS:
    for pol in POLS:
        EROW[(tech, pol)] = er
        er += 1
for tech, fuel, techname in TECHS:
    for pol in POLS:
        rr = EROW[(tech, pol)]
        pick, why = choose(tech, pol)
        we.cell(row=rr, column=1, value='=B{0}&"|"&E{0}'.format(rr)).font = F_FX
        we.cell(row=rr, column=2, value=tech).font = F_TX
        we.cell(row=rr, column=3, value=fuel).font = F_TX
        we.cell(row=rr, column=4, value=techname).font = F_TX
        we.cell(row=rr, column=5, value=pol).font = F_TX
        we.cell(row=rr, column=6, value=unit_of(pol)).font = F_TX
        for k in range(3):
            if k < len(pick):
                we.cell(row=rr, column=14 + k, value=pick[k]["val_id"]).font = F_IN
            we.cell(row=rr, column=17 + k,
                    value='=IF({c}{r}="","",INDEX({q},MATCH({c}{r},{a},0)))'.format(
                        c=get_column_letter(14 + k), r=rr, q=lr("Q"), a=lr("A"))).font = F_LK
        crit = '{b},$B{r},{c},$E{r},{u},"Y"'.format(b=lr("B"), c=lr("C"), u=lr("U"), r=rr)
        crit_est = crit + ',{g},"Estimate"'.format(g=lr("G"))
        mn = "_xlfn.MINIFS({0},{1})".format(lr("R"), crit_est)
        mx = "_xlfn.MAXIFS({0},{1})".format(lr("S"), crit)
        if pol in FRAC_POLS:
            p = EROW[(tech, "PM2.5")]
            b = EROW[(tech, "BC")]
            o = EROW[(tech, "OC")]
            we.cell(row=rr, column=21, value="=MEDIAN(Q{0}:S{0})".format(rr)).font = F_FX
            # column Y: raw high = highest fraction x high PM2.5
            we.cell(row=rr, column=25, value="={0}*$I${1}".format(mx, p)).font = F_LK
            # high case: if BC_high + OC_high > PM2.5_high, scale both down in proportion
            i_ = "=Y{0}*MIN(1,$I${1}/($Y${2}+$Y${3}))".format(rr, p, b, o)
            if pol == "BC":
                g = "=U{0}*$G${1}".format(rr, p)
                h = "={0}*$H${1}".format(mn, p)
                we.cell(row=rr, column=24,
                        value='=IF($Y${0}+$Y${1}>$I${2},"high scaled","no")'.format(b, o, p)).font = F_FX
            else:
                g = "=MIN(U{0}*$G${1},$G${1}-$G${2})".format(rr, p, b)
                h = "=MIN({0}*$H${1},$H${1}-$H${2})".format(mn, p, b)
                we.cell(row=rr, column=24,
                        value='=IF(U{0}*$G${1}>$G${1}-$G${2},"central capped",IF($Y${3}+$Y${4}>$I${1},"high scaled","no"))'.format(rr, p, b, b, o)).font = F_FX
            we.cell(row=rr, column=7, value=g).font = F_FX
            we.cell(row=rr, column=8, value=h).font = F_LK
            we.cell(row=rr, column=9, value=i_).font = F_LK
        else:
            we.cell(row=rr, column=7, value="=MEDIAN(Q{0}:S{0})".format(rr)).font = F_FX
            we.cell(row=rr, column=8, value="=" + mn).font = F_LK
            we.cell(row=rr, column=9, value="=" + mx).font = F_LK
        we.cell(row=rr, column=10, value='=IF(E{0}="Pb",G{0}/1000,G{0})'.format(rr)).font = F_FX
        we.cell(row=rr, column=11, value='=COUNTIFS({b},B{r},{c},E{r},{u},"Y",{e},"<=4")'.format(
            b=lr("B"), c=lr("C"), u=lr("U"), e=lr("E"), r=rr)).font = F_LK
        we.cell(row=rr, column=12, value="=_xlfn.MINIFS({0},{1})".format(lr("E"), crit_est)).font = F_LK
        we.cell(row=rr, column=13, value="=INDEX({0},MATCH(N{1},{2},0))".format(lr("V"), rr, lr("A"))).font = F_LK
        we.cell(row=rr, column=20, value=why).font = F_TX
        we.cell(row=rr, column=22, value='=IF(AND(H{0}<=G{0}*1.0000001,G{0}<=I{0}*1.0000001),"OK","FAIL")'.format(rr)).font = F_FX
        we.cell(row=rr, column=23, value='=IF(ISNUMBER(G{0}),"OK","FAIL")'.format(rr)).font = F_FX
        for k, pr in enumerate(pick):
            pr.setdefault("selected_in", []).append(rr)
for j, w in enumerate([10, 7, 22, 40, 8, 11, 11, 11, 11, 11, 10, 7, 10, 9, 9, 9, 10, 10, 10, 70, 10, 8, 8, 14, 14], start=1):
    we.column_dimensions[get_column_letter(j)].width = w
we.freeze_panes = "G4"
E_FIRST, E_LAST = 4, er - 1
ER = "EF_selected!${c}${a}:${c}${b}"


def erng(col):
    return ER.format(c=col, a=E_FIRST, b=E_LAST)


# guard: every selected value is an included Estimate row
for r in L:
    if r.get("selected_in"):
        assert r["inc"] == "Y" and r["role"] == "Estimate", r

# EF_summary
wsu = wb.create_sheet("EF_summary")
wsu["A1"] = "Summary grids (formulas read EF_selected). g/GJ NCV; Pb in mg/GJ."
wsu["A1"].font = F_TI
top = 3
for block, col in (("Central", "G"), ("Low", "H"), ("High", "I")):
    wsu.cell(row=top, column=1, value=block).font = F_HD
    hdr = ["Tech ID", "Fuel", "Technology"] + [p + (" (mg/GJ)" if p == "Pb" else "") for p in POLS]
    for j, h in enumerate(hdr, start=1):
        c = wsu.cell(row=top + 1, column=j, value=h)
        c.font = F_HD
        c.fill = FILL_HD
    for i, (tech, fuel, techname) in enumerate(TECHS):
        rr = top + 2 + i
        wsu.cell(row=rr, column=1, value=tech).font = F_TX
        wsu.cell(row=rr, column=2, value=fuel).font = F_TX
        wsu.cell(row=rr, column=3, value=techname).font = F_TX
        for j, pol in enumerate(POLS, start=4):
            wsu.cell(row=rr, column=j, value="=SUMIFS({v},{b},$A{r},{e},\"{p}\")".format(
                v=erng(col), b=erng("B"), e=erng("E"), r=rr, p=pol)).font = F_LK
            wsu.cell(row=rr, column=j).number_format = "0.000E+00" if False else "General"
    top += len(TECHS) + 4
for j, w in enumerate([8, 28, 44] + [11] * 12, start=1):
    wsu.column_dimensions[get_column_letter(j)].width = w

# Coverage
wc = wb.create_sheet("Coverage")
wc["A1"] = "Coverage: included literature values (tiers 1-4) per cell, and the best tier available (5 = guidebook only)"
wc["A1"].font = F_TI
for blk, (title, kind) in enumerate((("Number of tier 1-4 values (include = Y)", "n"), ("Best tier among included rows", "t"))):
    top = 3 + blk * (len(TECHS) + 4)
    wc.cell(row=top, column=1, value=title).font = F_HD
    for j, h in enumerate(["Tech ID"] + POLS, start=1):
        c = wc.cell(row=top + 1, column=j, value=h)
        c.font = F_HD
        c.fill = FILL_HD
    for i, (tech, fuel, techname) in enumerate(TECHS):
        rr = top + 2 + i
        wc.cell(row=rr, column=1, value=tech).font = F_TX
        for j, pol in enumerate(POLS, start=2):
            if kind == "n":
                f = '=COUNTIFS({b},$A{r},{c},"{p}",{u},"Y",{e},"<=4")'.format(b=lr("B"), c=lr("C"), u=lr("U"), e=lr("E"), r=rr, p=pol)
            else:
                f = '=_xlfn.MINIFS({e},{b},$A{r},{c},"{p}",{u},"Y")'.format(b=lr("B"), c=lr("C"), u=lr("U"), e=lr("E"), r=rr, p=pol)
            wc.cell(row=rr, column=j, value=f).font = F_LK
for j in range(1, 14):
    wc.column_dimensions[get_column_letter(j)].width = 9

# Compare_existing
EXIST = {
    "G1": [56100, 1, 1, 89, 39, 2.6, 0.281, 0.89, 0.89, 0.0222, 0.445],
    "G2": [56100, 4, 1, 153, 39.2, 1, 0.281, 0.908, 0.908, 0.0227, 0.454],
    "G3": [56100, 1, 3, 48, 4.8, 1.6, 0.281, 0.2, 0.2, 0.005, 0.1],
    "G4": [56100, 597, 0.1, 343, 151, 56.4, 0.3, 1.5, 1.5, 0.0375, 0.75],
    "O1": [77400, 3, 0.6, 1251, 385, 37, 1733, 76.3, 73.9, 5.35, 14.8],
    "D1": [74100, 3, 0.6, 398, 1.5, 0.2, 2.33, 3, 3, 1, 1.35],
    "D2": [74100, 3, 0.6, 1450, 385, 37, 2.33, 22.4, 21.7, 7.27, 9.77],
    "C1": [94600, 1, 1.5, 209, 8.7, 1, 594, 7.7, 3.4, 0.0748, 0.136],
    "C2": [96100, 1, 1.5, 127, 8.7, 1, 30.4, 7.7, 3.4, 0.0748, 0.136],
}
PB_EMEP = {"G1": 0.0015, "G2": 0.0015, "G3": 0.0015, "G4": 0.04, "O1": 4.56, "D1": 0.0069, "D2": 4.07, "C1": 7.3, "C2": 7.3}
wx = wb.create_sheet("Compare_existing")
wx["A1"] = ("New central (this workbook) against the guidebook set (central values typed from Bangladesh_power_EF_table_2022.xlsx, "
            "as listed in section 6 of the project brief). Pb is compared with EMEP/EEA 2023. Flag when the ratio is above 2 or below 0.5.")
wx["A1"].font = F_HD
for j, h in enumerate(["Tech ID", "Pollutant", "Guidebook central (typed)", "New central", "Ratio new / guidebook", "Flag", "Status of new value"], start=1):
    c = wx.cell(row=3, column=j, value=h)
    c.font = F_HD
    c.fill = FILL_HD
rr = 4
for tech, fuel, techname in TECHS:
    for k, pol in enumerate(POLS):
        old = PB_EMEP[tech] if pol == "Pb" else EXIST[tech][k]
        e = EROW[(tech, pol)]
        wx.cell(row=rr, column=1, value=tech).font = F_TX
        wx.cell(row=rr, column=2, value=pol).font = F_TX
        wx.cell(row=rr, column=3, value=old).font = F_IN
        wx.cell(row=rr, column=4, value="=EF_selected!$G$%d" % e).font = F_LK
        wx.cell(row=rr, column=5, value="=IF(C{0}=0,\"\",D{0}/C{0})".format(rr)).font = F_FX
        wx.cell(row=rr, column=6, value='=IF(E{0}="","",IF(OR(E{0}>2,E{0}<0.5),"CHECK",""))'.format(rr)).font = F_FX
        wx.cell(row=rr, column=7, value="=EF_selected!$M$%d" % e).font = F_LK
        rr += 1
for j, w in enumerate([8, 10, 22, 14, 18, 8, 16], start=1):
    wx.column_dimensions[get_column_letter(j)].width = w
wx.freeze_panes = "A4"

# QC
wq = wb.create_sheet("QC")
wq["A1"] = "QC checks (all should read OK)"
wq["A1"].font = F_TI
for j, h in enumerate(["Tech ID", "PM2.5 <= PM10 (central)", "PM2.5 <= PM10 (low)", "PM2.5 <= PM10 (high)",
                       "BC + OC <= PM2.5 (central)", "BC + OC <= PM2.5 (high)", "Pb <= PM10 (central, in g)"], start=1):
    c = wq.cell(row=3, column=j, value=h)
    c.font = F_HD
    c.fill = FILL_HD
    c.alignment = WRAP
qr = 4
QCCELLS = []
for tech, fuel, techname in TECHS:
    p10, p25, bc, oc, pb = (EROW[(tech, x)] for x in ("PM10", "PM2.5", "BC", "OC", "Pb"))
    wq.cell(row=qr, column=1, value=tech).font = F_TX
    fs = [
        '=IF(EF_selected!$G${a}<=EF_selected!$G${b}*1.0000001,"OK","FAIL")'.format(a=p25, b=p10),
        '=IF(EF_selected!$H${a}<=EF_selected!$H${b}*1.0000001,"OK","FAIL")'.format(a=p25, b=p10),
        '=IF(EF_selected!$I${a}<=EF_selected!$I${b}*1.0000001,"OK","FAIL")'.format(a=p25, b=p10),
        '=IF(EF_selected!$G${a}+EF_selected!$G${b}<=EF_selected!$G${c}*1.0000001,"OK","FAIL")'.format(a=bc, b=oc, c=p25),
        '=IF(EF_selected!$I${a}+EF_selected!$I${b}<=EF_selected!$I${c}*1.0000001,"OK","FAIL")'.format(a=bc, b=oc, c=p25),
        '=IF(EF_selected!$G${a}/1000<=EF_selected!$G${b},"OK","FAIL")'.format(a=pb, b=p10),
    ]
    for j, f in enumerate(fs, start=2):
        wq.cell(row=qr, column=j, value=f).font = F_LK
        QCCELLS.append("%s%d" % (get_column_letter(j), qr))
    qr += 1
qr += 1
checks = [
    ("EF_selected rows failing low <= central <= high", '=COUNTIF({0},"FAIL")'.format(erng("V")), 0),
    ("EF_selected rows without a numeric central", '=COUNTIF({0},"FAIL")'.format(erng("W")), 0),
    ("Lit_Values rows whose ref_id is missing from References", '=COUNTIF({0},"MISSING")'.format(lr("X")), 0),
    ("Selected val_ids that are not included (include = N)", None, 0),
    ("Inputs ref_pm25_O1 equals EF_selected O1 PM2.5 central (within 1%)",
     '=IF(ABS({0}/EF_selected!$G${1}-1)<0.01,0,1)'.format(inp("ref_pm25_O1"), EROW[("O1", "PM2.5")]), 0),
    ("Inputs ref_pm25_D2 equals EF_selected D2 PM2.5 central (within 1%)",
     '=IF(ABS({0}/EF_selected!$G${1}-1)<0.01,0,1)'.format(inp("ref_pm25_D2"), EROW[("D2", "PM2.5")]), 0),
    ("Selected central values that rest on an unverified secondary value (v2 rule)", None, 0),
    ("Titas gas mole fractions sum to 0.98-1.02", '=IF(AND({0}>=0.98,{0}<=1.02),0,1)'.format(inp("x_sum")), 0),
]
# selected-but-excluded check via SUMPRODUCT over selected val_id columns
sel_cols = [erng(c) for c in ("N", "O", "P")]
checks[3] = (checks[3][0], "=" + "+".join(
    'SUMPRODUCT(--({s}<>""),COUNTIFS({a},{s},{u},"N"))'.format(s=s, a=lr("A"), u=lr("U")) for s in sel_cols), 0)
_i = [k for k, c in enumerate(checks) if c[0].startswith("Selected central values that rest on an unverified secondary value")][0]
checks[_i] = (checks[_i][0], "=" + "+".join(
    'SUMPRODUCT(--({s}<>""),COUNTIFS({a},{s},{w},"*nippet*"))'.format(s=s, a=lr("A"), w=lr("W")) for s in sel_cols), 0)
# python-side guard for the same rule
for r in L:
    if r.get("selected_in"):
        assert "nippet" not in (r["checked"] or CHECKED[r["ref"]]), r
wq.cell(row=qr, column=1, value="Check").font = F_HD
wq.cell(row=qr, column=2, value="Count of problems").font = F_HD
wq.cell(row=qr, column=3, value="Result").font = F_HD
qr += 1
for label, f, target in checks:
    wq.cell(row=qr, column=1, value=label).font = F_TX
    wq.cell(row=qr, column=2, value=f).font = F_LK
    wq.cell(row=qr, column=3, value='=IF(B{0}={1},"OK","FAIL")'.format(qr, target)).font = F_FX
    QCCELLS.append("C%d" % qr)
    qr += 1
qr += 1
wq.cell(row=qr, column=1, value="Overall").font = F_HD
wq.cell(row=qr, column=2, value='=IF(COUNTIF(B4:G13,"FAIL")+COUNTIF(C{0}:C{1},"FAIL")=0,"ALL OK","SEE FAILS")'.format(qr - len(checks) - 1, qr - 2)).font = F_FX
wq.column_dimensions["A"].width = 62
for col in "BCDEFG":
    wq.column_dimensions[col].width = 16

# References
wr = wb.create_sheet("References")
for j, h in enumerate(["ref_id", "Reference", "URL / DOI / location", "How it was checked"], start=1):
    c = wr.cell(row=1, column=j, value=h)
    c.font = F_HD
    c.fill = FILL_HD
for i, (rid, cit, url, how) in enumerate(REFS, start=2):
    for j, v in enumerate((rid, cit, url, how), start=1):
        c = wr.cell(row=i, column=j, value=v)
        c.font = F_TX
        c.alignment = WRAP
for col, w in zip("ABCD", (7, 90, 60, 50)):
    wr.column_dimensions[col].width = w

wb.save(OUT)
print("Saved", OUT)
print("Lit_Values rows:", len(L), " EF_selected rows:", E_LAST - E_FIRST + 1)
