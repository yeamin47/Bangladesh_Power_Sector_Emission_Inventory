"""
Build Bangladesh_power_emission_master_FY2021-22.xlsx

Plant-by-plant emissions for the Bangladesh grid power sector, FY2021-22
(1 Jul 2021 - 30 Jun 2022; NOT calendar 2022), with two EF sets:
  Literature : Bangladesh_power_EF_literature_2022.xlsx (EF_selected)
  General    : Bangladesh_power_EF_table_2022.xlsx (EF_table) + EMEP/EEA 2023 Pb
Activity   : BPDB "Summary (2022)" sheet (FY2021-22) in BPDB Acitivity Data\\Energy & Fuel 2009-21.xlsx
             Private-plant efficiencies from the "2021" sheet (FY2020-21) of the same file.

Run:  python -I build_emission_master_FY2021-22.py   (then recalculate in Excel)
Both EF workbooks must have been recalculated (cached values are read).
"""
import os, re, statistics, warnings
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

warnings.filterwarnings("ignore")
HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)  # project root (folder layout of 9 Nov 2026)
SRC = os.path.join(ROOT, "00_Inputs", "BPDB Acitivity Data", "Energy & Fuel 2009-21.xlsx")
LIT = os.path.join(ROOT, "01_Emission_Factors", "Bangladesh_power_EF_literature_2022.xlsx")
GEN = os.path.join(ROOT, "01_Emission_Factors", "Bangladesh_power_EF_table_2022.xlsx")
TPL = os.path.join(ROOT, "00_Inputs", "Power_plant_data_request_2022.xlsx")
OUT = os.path.join(HERE, "Bangladesh_power_emission_master_FY2021-22.xlsx")
PERIOD = "FY2021-22"

A = "Arial"
F_IN = Font(name=A, size=10, color="0000FF")
F_FX = Font(name=A, size=10, color="000000")
F_LK = Font(name=A, size=10, color="008000")
F_TX = Font(name=A, size=10)
F_HD = Font(name=A, size=10, bold=True)
F_TI = Font(name=A, size=12, bold=True)
FILL = PatternFill("solid", fgColor="D9D9D9")
FILL_T = PatternFill("solid", fgColor="F2F2F2")
WRAP = Alignment(wrap_text=True, vertical="top")

SPECIES = ["CO2", "CH4", "N2O", "NOx", "CO", "NMVOC", "SO2", "PM10", "PM2.5", "BC", "OC", "Pb"]
TECHS = ["G1", "G2", "G3", "G4", "O1", "D1", "D2", "C1", "C2"]
FUELNAME = {"gas": "Natural gas", "fo": "Furnace oil", "hsd": "HSD", "coal_bp": "Coal (Barapukuria)", "coal_py": "Imported coal"}

# ------------------------------------------------------------------ crosswalk
# (section, keyword in BPDB name (lower case), occurrence index or None, Plant ID, 2021-sheet row for efficiency (private), Tech override, note)
# Section: PUB, JV, IPP, REN.  Tech override None = use the BPDB type rule.
XW = [
    ("PUB", "ghorasal repowered ccpp unit-3", None, "PP001", None, "G2", "Repowered unit-3 carries a gas turbine (template: '(GT)'); BPDB types it ST"),
    ("PUB", "ghorasal repowered ccpp unit-4", None, "PP002", None, None, "Kept as steam (BPDB ST); implied efficiency about 33%"),
    ("PUB", "ghorasal tpp unit-5", None, "PP003", None, None, ""),
    ("PUB", "ghorasal tpp unit-6", None, "", None, None, "Not in the 162-plant list"),
    ("PUB", "ghorasal 365 mw ccpp", None, "PP004", None, "G2", "Combined cycle; BPDB types it ST"),
    ("PUB", "tongi 80", None, "PP005", None, None, ""),
    ("PUB", "haripur gtpp", None, "PP131", None, None, ""),
    ("PUB", "210 mw shiddirganj tpp", None, "PP006", None, None, ""),
    ("PUB", "siddhirganj 2x120", None, "PP007", None, None, ""),
    ("PUB", "haripur 412", None, "PP008", None, None, ""),
    ("PUB", "gazipur 52", None, "PP010", None, None, ""),
    ("PUB", "kodda 150", None, "PP013", None, None, ""),
    ("PUB", "siddhirganj 335", None, "PP009", None, "G3", "v2 DLN evidence: World Bank P154127 project document p.24, low-NOx burners specified in the bid documents (25 guarantee); https://ewsdata.rightsindevelopment.org/files/documents/27/WB-P154127.pdf"),
    ("PUB", "gazipur 100", None, "PP011", None, None, ""),
    ("PUB", "rauzan 210 mw /st (1st)", None, "PP014", None, None, ""),
    ("PUB", "rauzan 210 mw /st (2nd)", None, "PP015", None, None, ""),
    ("PUB", "shikalbaha 150", None, "PP016", None, None, ""),
    ("PUB", "hathazari", None, "PP018", None, None, ""),
    ("PUB", "dohazari", None, "PP019", None, None, ""),
    ("PUB", "rpcl raozan", None, "PP020", None, None, ""),
    ("PUB", "shikalbaha 225", None, "PP017", None, None, ""),
    ("PUB", "mirsarai", None, "PP021", None, None, ""),
    ("PUB", "ashuganj tpp unit-3", None, "", None, None, "Not in the 162-plant list"),
    ("PUB", "ashuganj tpp unit-4", None, "PP133", None, None, ""),
    ("PUB", "ashuganj tpp unit-5", None, "PP134", None, "G1", "Steam unit (template: 150 MW steam); BPDB types it RE"),
    ("PUB", "ashuganj 50 mw", None, "PP023", None, None, "BPDB types it GT; implied efficiency about 40% suggests gas engines (would be G4)"),
    ("PUB", "ashuganj 225", None, "PP024", None, None, ""),
    ("PUB", "ashuganj 450 mw ccpp (south)", None, "PP025", None, "G3", "v2 DLN evidence: EIA for Ashuganj 450 MW CCPP (South), Atlanta Enterprise, June 2011, p.4: dry low NOx (DLN) burner with premix system; https://miga.org/sites/default/files/archive/Documents/Ashuganj_EIA.pdf"),
    ("PUB", "ashuganj 450 mw ccpp (north)", None, "PP026", None, "G3", "DLN documented (BBS sheet); BPDB types it GT"),
    ("PUB", "chandpur 150", None, "PP028", None, None, ""),
    ("PUB", "titas 50", None, "PP029", None, None, ""),
    ("PUB", "shahjibazar 70", None, "PP030", None, None, ""),
    ("PUB", "shahjibazar 330", None, "PP031", None, None, "Combined cycle typed GT by BPDB; G2 either way"),
    ("PUB", "fenchuganj c.c. (unit #1)", None, "PP032", None, None, ""),
    ("PUB", "fenchuganj c.c. (unit #2)", None, "PP033", None, None, ""),
    ("PUB", "sylhet 1x20", None, "PP034", None, None, ""),
    ("PUB", "sylhet 225", None, "PP035", None, None, ""),
    ("PUB", "bibiana iii", None, "PP036", None, None, ""),
    ("PUB", "shahazibazar 100", None, "PP037", None, None, ""),
    ("PUB", "bibiyana - south", None, "PP038", None, None, ""),
    ("PUB", "khulna 225", None, "PP043", None, None, "Dual-fuel combined cycle run on HSD"),
    ("PUB", "bheramara 3x20", None, "PP132", None, None, "Template lists GT unit-3 only"),
    ("PUB", "bheramara 360", None, "PP042", None, "G3", "v2 DLN evidence: JICA preparatory survey (11925351_05) p.37: GT (M701F4) to meet NOx below 40 ppm at 15% O2 on gas on a dry basis (no water injection); https://openjicareport.jica.go.jp/pdf/11925351_05.pdf"),
    ("PUB", "faridpur 50", None, "PP040", None, None, ""),
    ("PUB", "gopalganj 100", None, "PP041", None, None, ""),
    ("PUB", "modhumoti 105", None, "PP044", None, None, ""),
    ("PUB", "barishal 2x20", None, "", None, None, "Not in the 162-plant list"),
    ("PUB", "bhola 225", None, "PP045", None, None, ""),
    ("PUB", "barishal diesel", None, "", None, None, "Not in the 162-plant list"),
    ("PUB", "baghabari 71", None, "PP046", None, None, ""),
    ("PUB", "baghabari 100", None, "PP047", None, None, ""),
    ("PUB", "sirajgonj 210 mw cc (nwpgcl) unit-", 0, "PP053", None, None, "Unit-1 (first Sirajgonj block in the BPDB table)"),
    ("PUB", "baghabari 50", None, "PP048", None, None, ""),
    ("PUB", "bera 70", None, "PP049", None, None, ""),
    ("PUB", "santahar 50", None, "PP050", None, None, ""),
    ("PUB", "katakhali 50", None, "PP051", None, None, ""),
    ("PUB", "chapainobabgonj", None, "PP052", None, None, ""),
    ("PUB", "sirajgonj 210 mw cc (nwpgcl) unit-", 1, "PP054", None, None, "Unit-2 (second Sirajgonj block)"),
    ("PUB", "sirajgonj 210 mw cc (nwpgcl) unit-", 2, "PP055", None, "G3", "Unit-3 (third Sirajgonj block). v2 DLN evidence: final EIA, Sirajganj 225 MW CCPP 3rd unit, p.38 and p.67: built-in dry low-NOx premix burner, NOx below 25 ppmv; https://miga.org/Documents/SPGDisclosures/Final_EIA_Report_Sirajganj_U3%20Vol_I.pdf"),
    ("PUB", "barapukuria coal based s/t (unit 1", None, "PP056", None, None, ""),
    ("PUB", "barapukuria coal based s/t (unit 3", None, "PP057", None, None, ""),
    ("PUB", "saidpur 20", None, "PP058", None, None, ""),
    ("PUB", "rangpur 20", None, "PP059", None, None, ""),
    ("PUB", "isolated east", None, "", None, None, "Off-grid diesel; no fuel reported"),
    ("PUB", "isolated west", None, "", None, None, "Off-grid diesel; no generation"),
    ("JV", "payra unit 1", None, "PP060", None, None, ""),
    ("JV", "payra unit 2", None, "PP060", None, None, ""),
    ("IPP", "midland power co. ashuganj 51", None, "PP063", 95, None, ""),
    ("IPP", "rural power company", None, "PP064", 97, None, ""),
    ("IPP", "haripur power ltd", None, "PP135", 98, None, ""),
    ("IPP", "meghnaghat power ltd", None, "PP065", 99, "G3", "v2 DLN evidence: ADB extended annual review report, Loan 1793, p.16: NOx performance very good due to dry low-NOx gas turbines (2 x Ansaldo V94.2); https://www.adb.org/sites/default/files/project-documents//31909-ban-xarr.pdf"),
    ("IPP", "regent energy", None, "PP066", 100, None, ""),
    ("IPP", "united power co. ltd.200", None, "PP067", 101, None, ""),
    ("IPP", "summit bibiyana - ii", None, "PP068", 102, "G3", "v2 evidence: ADB 44951-014 monitoring reports: main-stack NOx 3.7-12.7 mg/Nm3 against the IFC 51 mg/Nm3 limit (GE 9FA, DLN-level); https://www.adb.org/sites/default/files/project-documents/44951/44951-014-esmr-en_4.pdf"),
    ("IPP", "kushiara", None, "PP069", 103, None, ""),
    ("IPP", "sembcorp nwpgcl", None, "PP070", 104, "G3", "2021 sheet lists it as Sirajgonj 410 MW CCPP (Unit-4); BPDB types it RE. v2 DLN evidence: ESIA (ERM, 2016) p.123: NOx control by dry low NOx (DLN) burners; https://www.jica.go.jp/english/our_work/social_environmental/id/asia/south/bangladesh/c8h0vm00009t9bkl-att/c8h0vm0000ai793c.pdf"),
    ("IPP", "summit meghnaghat power co.ltd", 0, "PP071", 105, None, "Gas row"),
    ("IPP", "nutan biddyut", None, "PP072", 197, "G3", "v2 DLN evidence: AIIB ESIA, Bhola-II 225 MW (ERM, Jan 2018) p.118: GE Frame 6F.03 with dry low NOx burner assembly; https://www.aiib.org/en/projects/approved/2018/_download/Bangladesh/esia-nbbl-1.pdf"),
    ("IPP", "raj lanka", None, "PP076", 108, None, ""),
    ("IPP", "digital  power", None, "PP077", 109, None, ""),
    ("IPP", "baraka patenga", None, "PP078", 110, None, ""),
    ("IPP", "ecpv chattogram", None, "PP079", 111, None, ""),
    ("IPP", "lakdhanvi lanka- bangla jangalia", None, "PP080", 112, None, ""),
    ("IPP", "sinha peoples energy", None, "PP138", 113, None, ""),
    ("IPP", "summit   barishal", None, "PP081", 114, None, ""),
    ("IPP", "summit narayangonj power unit-2", None, "PP082", 115, None, ""),
    ("IPP", "dhaka(doreen) northern", None, "PP083", 116, None, ""),
    ("IPP", "dhaka(doreen) southern", None, "PP084", 117, None, ""),
    ("IPP", "powerpac mutiara jamalpur", None, "PP150", 118, None, ""),
    ("IPP", "clc power", None, "PP139", None, None, "No FY2020-21 efficiency (zero generation)"),
    ("IPP", "kamalaghat banco", None, "PP085", 120, None, ""),
    ("IPP", "kodda gazipur 300mw", None, "PP086", 121, None, ""),
    ("IPP", "united mymensing power", None, "PP087", 122, None, ""),
    ("IPP", "kodda gazipur 149mw", None, "PP088", 123, None, ""),
    ("IPP", "lobonchora orion power rupsha", None, "PP089", 124, None, ""),
    ("IPP", "desh energy chandpur", None, "PP090", 125, None, ""),
    ("IPP", "juldha acorn 100 mw unit-3", None, "PP091", 126, None, ""),
    ("IPP", "ashugonj 150 mw (midland east)", None, "PP092", 127, None, ""),
    ("IPP", "chandpur power generation", None, "PP093", None, None, "Not in the FY2020-21 sheet"),
    ("IPP", "united jamalpur", None, "PP094", 128, None, ""),
    ("IPP", "confidence cpbl- 2 bogura", None, "PP095", 129, None, ""),
    ("IPP", "baraka shikalbaha 105mw", None, "PP096", 130, None, ""),
    ("IPP", "united anwara", None, "PP097", 131, None, ""),
    ("IPP", "confidence power  ltd. 113mw rangp", None, "PP098", 132, None, ""),
    ("IPP", "jodiac power", None, "PP099", 133, None, ""),
    ("IPP", "karnaphuli power", None, "PP100", 134, None, ""),
    ("IPP", "feni lanka power", None, "PP101", 135, None, ""),
    ("IPP", "bogra 113 mw pp (confidence) unit-", None, "PP102", 136, None, ""),
    ("IPP", "hf 113 mw", None, "PP103", 137, None, ""),
    ("IPP", "julda 100 mw unit - 2", None, "PP104", 138, None, ""),
    ("IPP", "manikganj 162mw", None, "PP105", 198, None, ""),
    ("IPP", "orion power sonargaon", None, "PP106", 199, None, ""),
    ("IPP", "anlima chattogram", None, "PP107", 200, None, ""),
    ("IPP", "tangail polly power", None, "PP108", 201, None, ""),
    ("IPP", "bhairab power", None, "PP109", 202, None, ""),
    ("IPP", "united payra pp", None, "PP110", 203, None, ""),
    ("IPP", "kanchan purbachol", None, "PP111", None, None, "Not in the FY2020-21 sheet"),
    ("IPP", "energypac thakurgaon", None, "PP112", None, None, "Not in the FY2020-21 sheet"),
    ("IPP", "summit meghnaghat power co.ltd", 1, "PP071", 139, None, "HSD row"),
    ("IPP", "apr energy 300mw", None, "PP137", 140, None, ""),
    ("IPP", "daudkandi 200mw", None, "PP161", 141, None, ""),
    ("IPP", "noapara100mw", None, "PP160", 142, None, ""),
    ("IPP", "aggreko, aourahati", None, "PP136", 143, None, ""),
    ("IPP", "aggreko, brahmangaon", None, "PP162", 144, None, ""),
    ("IPP", "paramount baghabari", None, "PP156", 145, None, ""),
    ("REN", "bogra rpp (24mw)", None, "PP154", 153, None, ""),
    ("REN", "bogra 20 rpp", None, "PP158", 155, None, ""),
    ("REN", "ghorashal 78 mw qrpp", None, "", 156, None, "Not in the 162-plant list"),
    ("REN", "tangail sipp", None, "PP149", 157, None, ""),
    ("REN", "feni sipp", None, "PP146", 158, None, ""),
    ("REN", "jangalia 33 mw", None, "PP147", 159, None, "2021 sheet row is 'Jangalia 52 MW PP (Lakdanavi)', gas, 33 MW: matched on site, fuel and MW"),
    ("REN", "ashugonj  55 mw", None, "PP116", 160, None, ""),
    ("REN", "sylhet 50 mw pp ( energyprima", None, "PP159", None, None, "2021 sheet shows zero efficiency"),
    ("REN", "sahzibazar 86", None, "PP117", 164, None, ""),
    ("REN", "kumargao 10 mw", None, "PP151", 166, None, ""),
    ("REN", "fenchugonj 51 mw", None, "PP118", 167, None, ""),
    ("REN", "fenchugonj 50 mw", None, "PP119", 168, None, ""),
    ("REN", "barabkundu", None, "PP144", 169, None, ""),
    ("REN", "malancha", None, "PP120", None, None, "No efficiency in the 2021 sheet (captive plant)"),
    ("REN", "bhola 32 mw", None, "PP121", 171, None, ""),
    ("REN", "shahjahanullah", None, "PP122", 175, None, ""),
    ("REN", "aggreko 95 mw bhola", None, "PP157", 176, None, ""),
    ("REN", "kpcl( 115 mw)", None, "PP123", None, None, "2021 sheet reports generation but no fuel"),
    ("REN", "khanjahan ali noapara", None, "PP124", 178, None, ""),
    ("REN", "summit  power co. ltd madangonj", None, "PP125", 180, None, ""),
    ("REN", "iel, meghnaghat", None, "PP126", 181, None, ""),
    ("REN", "shiddirganj  dutchbangla", None, "PP127", 182, None, ""),
    ("REN", "amnura 50mw", None, "PP128", 184, None, ""),
    ("REN", "power pac mutiara,keranigonj", None, "PP129", 185, None, ""),
    ("REN", "julda acorn infra", None, "PP130", 186, None, ""),
    ("REN", "katakhali (northern)", None, "PP155", 187, None, ""),
    ("REN", "thakurgaon 50mw", None, "", None, None, "Zero generation"),
    ("REN", "khulna rpp 55 mw", None, "", None, None, "Zero generation"),
    ("REN", "bheramara rpp", None, "", None, None, "Zero generation"),
    ("REN", "pagla dpa", None, "", None, None, "Zero generation"),
    ("REN", "desh energy shiddirganj", None, "", None, None, "Zero generation"),
]

SKIP_TYPES = {"hydro", "wind", "solar", "pv", "import"}


def num(x):
    if isinstance(x, (int, float)):
        return float(x)
    if isinstance(x, str):
        s = x.replace("#", "").replace(",", "").strip()
        try:
            return float(s)
        except ValueError:
            return None
    return None


def fuel_key(f, section):
    f = (f or "").strip().lower()
    if f in ("gas",):
        return "gas"
    if f in ("f.oil",):
        return "fo"
    if f == "hsd":
        return "hsd"
    if f == "coal":
        return "coal_bp"
    if f == "imported coal":
        return "coal_py"
    return None


def tech_rule(ptype, fk):
    t = (ptype or "").upper()
    if fk == "gas":
        return {"ST": "G1", "GT": "G2", "CC": "G2", "RE": "G4"}.get(t)
    if fk == "fo":
        return "O1" if t in ("RE", "DE") else None
    if fk == "hsd":
        return {"GT": "D1", "CC": "D1", "RE": "D2", "DE": "D2"}.get(t, "D2")  # untyped off-grid diesel -> D2
    if fk == "coal_bp":
        return "C1"
    if fk == "coal_py":
        return "C2"
    return None


# ------------------------------------------------------------------ parse BPDB FY2021-22
src = openpyxl.load_workbook(SRC, data_only=True)
s = src["Summary (2022)"]
rows = []
section, zone, last_name = "PUB", "", None
for r in s.iter_rows(min_row=6, max_row=s.max_row):
    v = [c.value for c in r[:16]]
    a, b, c, d, e, f = v[0], v[1], v[2], v[3], v[4], v[5]
    sa, sc = str(a or ""), str(c or "")
    if sa.strip().upper() == "PUBLIC":
        section = "PUB"; continue
    if sc.strip().lower().startswith("joint ven"):
        section = "JV"; continue
    if sa.strip() == "A." and str(b).strip() == "IPP":
        section = "IPP"; continue
    if sa.strip() == "B." and "RENTAL" in str(b).upper():
        section = "REN"; continue
    if sa.strip() == "C." and "IMPORT" in str(b).upper():
        section = "IMP"; continue
    if "ZONE" in sa.upper():
        zone = sa.replace("ZONE", "").replace("Zone", "").strip().title(); continue
    if section == "IMP":
        continue
    if any(k in sc.lower() for k in ("total", "sub-total")) or d == "Ownership" or e == "Type of Plant":
        continue
    net = num(v[10])
    if net is None and num(v[9]) is None:
        continue
    if str(e or "").strip().lower() in SKIP_TYPES or str(f or "").strip().lower() in SKIP_TYPES | {"wind"}:
        continue
    cont = False
    if c is None:
        if e is None or f is None:
            continue
        name = last_name; cont = True
    else:
        name = sc.strip(); last_name = name
    fk = fuel_key(f, section)
    if fk is None:
        continue
    rec = dict(section=section, row=r[0].row, name=name, cont=cont, ptype=str(e).strip(), fuel_raw=str(f).strip(), fk=fk,
               inst=num(v[7]), der=num(v[8]), net=net or 0.0)
    if section in ("PUB", "JV"):
        rec.update(owner=str(d or "").strip(), zone=zone if section == "PUB" else "Barishal",
                   gross=num(v[9]) or 0.0, qty=num(v[11]) or 0.0, station=num(v[12]))
    else:
        rec.update(owner=section, zone=str(d or "").strip() or "", gross=None, qty=None, station=None,
                   contract=str(v[9] or "").strip() if section == "REN" else "IPP")
    rows.append(rec)

# match crosswalk
used = set()
occ = {}
for rec in rows:
    key = rec["name"].lower()
    cands = [i for i, x in enumerate(XW) if x[0] == rec["section"] and x[1] in key]
    if not cands:
        raise SystemExit("No crosswalk entry for %s row %d: %s" % (rec["section"], rec["row"], rec["name"]))
    # occurrence handling (same keyword used for several BPDB blocks)
    if any(XW[i][2] is not None for i in cands):
        if rec["cont"]:
            i = occ.get(("last", rec["section"]))
            cands = [i]
        else:
            kw = XW[cands[0]][1]
            n = occ.get(kw, 0); occ[kw] = n + 1
            cands = [i for i in cands if XW[i][2] == n]
    elif rec["cont"]:
        cands = [occ.get(("last", rec["section"]))]
    if len(cands) != 1 or cands[0] is None:
        raise SystemExit("Ambiguous crosswalk for %s row %d: %s -> %s" % (rec["section"], rec["row"], rec["name"], [XW[i][1] for i in cands if i is not None]))
    i = cands[0]
    occ[("last", rec["section"])] = i
    sec, kw, _, pp, r21, tover, note = XW[i]
    rec.update(pp=pp, r21=r21, tover=tover, xnote=note)
    used.add(i)
unused = [XW[i][1] for i in range(len(XW)) if i not in used]
if unused:
    print("WARNING crosswalk entries not used:", unused)

# private efficiencies from the 2021 sheet
w21 = src["2021"]
for rec in rows:
    rec["eff21"] = None; rec["eff21_name"] = ""
    if rec["section"] in ("IPP", "REN") and rec["r21"]:
        e = num(w21.cell(rec["r21"], 8).value)
        rec["eff21_name"] = str(w21.cell(rec["r21"], 2).value).strip()
        if e and 0.15 < e < 0.65:
            rec["eff21"] = e

# Tech IDs
for rec in rows:
    t = tech_rule(rec["ptype"], rec["fk"])
    rec["tech_rule"] = t
    rec["tech"] = rec["tover"] if (rec["tover"] and not rec["cont"]) else t
    if rec["cont"]:
        rec["tech"] = t  # second-fuel rows follow the fuel (e.g. HSD on a CC = D1)
    assert rec["tech"], rec

# conversions (GJ per reported unit) and fallback efficiencies
CONV = {"gas": 977.0, "fo": 0.93 * 40.4 * 1000, "hsd": 0.84 * 43.0 * 1000, "coal_bp": 24.0e6, "coal_py": None}
lit_wb = openpyxl.load_workbook(LIT, data_only=True)
lit_in = {r[0].value: r[2].value for r in lit_wb["Inputs"].iter_rows(min_row=5) if r[0].value}
NCV_PY = round(lit_in["ncv_ar_py_eia"], 4)
CONV["coal_py"] = NCV_PY * 1e6
eff_pub = {}
for rec in rows:
    if rec["section"] in ("PUB", "JV") and rec["qty"] and rec["net"] > 0:
        gj = rec["qty"] * CONV[rec["fk"]]
        eff = rec["net"] * 1000 * 3.6 / gj
        if 0.15 < eff < 0.65:
            eff_pub.setdefault(rec["tech"], []).append(eff)
eff_priv = {}
for rec in rows:
    if rec["eff21"]:
        eff_priv.setdefault(rec["tech"], []).append(rec["eff21"])
FALLBACK = {}
for t in TECHS:
    if eff_pub.get(t):
        FALLBACK[t] = (statistics.median(eff_pub[t]), "Median of %d metered public rows, FY2021-22" % len(eff_pub[t]))
    elif eff_priv.get(t):
        FALLBACK[t] = (statistics.median(eff_priv[t]), "No metered public rows: median of %d private efficiencies in the FY2020-21 sheet" % len(eff_priv[t]))
    else:
        FALLBACK[t] = (None, "No basis")

for rec in rows:
    if rec["section"] in ("PUB", "JV"):
        if rec["qty"] and rec["qty"] > 0:
            rec["src"] = "Metered (BPDB FY2021-22)"
        elif rec["net"] > 0:
            rec["src"] = "Tech median efficiency"
        else:
            rec["src"] = "No activity"
    else:
        if rec["net"] <= 0:
            rec["src"] = "No activity"
        elif rec["eff21"]:
            rec["src"] = "BPDB FY2020-21 efficiency"
        else:
            rec["src"] = "Tech median efficiency"

# template lat/lon and names
tpl = openpyxl.load_workbook(TPL, read_only=True, data_only=True)["A_Plant"]
PP = {}
for r in tpl.iter_rows(min_row=7, values_only=True):
    if r[0] and str(r[0]).startswith("PP"):
        PP[r[0]] = dict(name=r[1], lat=r[8], lon=r[9], zone=r[5])

# ------------------------------------------------------------------ REB SIPPs (BREB)
# Not in the FY2021-22 plant table. BPDB Annual Report 2021-22 p.61: "SIPP (BREB) 251 MW, 1675.5740 GWh" (net).
REB_GWH = 1675.574
REB_SRC = "BPDB Annual Report 2021-22, p.61: SIPP (BREB) 251 MW, 1,675.5740 GWh net"
REB_PLANTS = [  # BPDB System Planning 'May, 2023.xlsx', sheet 'Present Gen. Cap. (May,2023)', "SIPP (REB)/15 Years"
    ("PP140", "Narshingdi 22 MW PP (Doreen)", 22),
    ("PP141", "Summit Power (Madhabdi + Ashulia)", 80),
    ("PP142", "Maona 33 MW PP (Summit)", 33),
    ("PP143", "Rupganj 33 MW PP (Summit)", 33),
    ("PP145", "Cumilla 25 MW PP (Summit)", 25),
    ("PP148", "Feni 11 MW PP (Doreen)", 11),
    ("PP152", "Hobiganj 11 MW PP (Confidence)", 11),
    ("PP153", "Ullapara 11 MW PP (Summit)", 11),
]
REB_MW_NAMED = sum(x[2] for x in REB_PLANTS)
_w21 = src["2021"]
REB_ROW21 = 208
assert str(_w21.cell(REB_ROW21, 2).value).strip() == "REB Generation" and str(_w21.cell(REB_ROW21, 4).value).strip() == "Gas"
REB_EFF = num(_w21.cell(REB_ROW21, 8).value)
assert 0.3 < REB_EFF < 0.4, REB_EFF
for pp_, nm_, mw_ in REB_PLANTS:
    rows.append(dict(section="REB", row=None, name=nm_, cont=False, ptype="RE", fuel_raw="Gas", fk="gas", inst=float(mw_), der=float(mw_),
                     net=REB_GWH * mw_ / REB_MW_NAMED, owner="SIPP (REB)", contract="SIPP (REB)", zone=PP.get(pp_, {}).get("zone") or "",
                     gross=None, qty=None, station=None, pp=pp_, r21=None, tover=None, eff21=None, eff21_name="",
                     xnote="REB SIPP: BREB total (%s) split by installed capacity over the %d MW of named REB plants; BPDB lists 251 MW, so 25 MW of REB capacity is unnamed and its energy sits in these rows" % (REB_SRC, REB_MW_NAMED),
                     tech_rule="G4", tech="G4", src="BPDB REB efficiency (FY2020-21)",
                     srcref="AR 2021-22 p.61 (SIPP (BREB) total), split by capacity"))

# EF sets
EFL = {}
for r in lit_wb["EF_selected"].iter_rows(min_row=4, values_only=True):
    if r[1]:
        EFL[(r[1], r[4])] = (r[6], r[7], r[8], r[5], r[12])
gen_wb = openpyxl.load_workbook(GEN, data_only=True)
EFG = {}
for r in gen_wb["EF_table"].iter_rows(min_row=4, values_only=True):
    if r[1] and r[5]:
        EFG[(r[1], r[5])] = (r[6], r[7], r[8], r[9], r[16] if len(r) > 16 else "")
PB_GEN = {"G1": (0.0015, 0.0005, 0.0045, "Table 3-4"), "G2": (0.0015, 0.0005, 0.0045, "Table 3-4"), "G3": (0.0015, 0.0005, 0.0045, "Table 3-4"),
          "G4": (0.04, 0.008, 0.2, "Table 3-22"), "O1": (4.56, 2.28, 9.11, "Table 3-6"), "D1": (0.0069, 0.0007, 0.069, "Table 3-20"),
          "D2": (4.07, 0.41, 40, "Table 3-7"), "C1": (7.3, 5.16, 12, "Table 3-2"), "C2": (7.3, 5.16, 12, "Table 3-2")}
for t, (c, lo, hi, tab) in PB_GEN.items():
    EFG[(t, "Pb")] = (c, lo, hi, "mg/GJ (NCV)", "Added for Pb: EMEP/EEA 2023 1.A.1 %s (guidebook set has no Pb)" % tab)
for t in TECHS:
    for sp in SPECIES:
        assert (t, sp) in EFL, ("lit", t, sp)
        assert (t, sp) in EFG and EFG[(t, sp)][0] is not None, ("gen", t, sp)

# ------------------------------------------------------------------ workbook
wb = Workbook()
ws = wb.active
ws.title = "README"
nrow = len(rows)
lines = [
    ("Bangladesh power sector: plant-by-plant emissions, %s" % PERIOD, F_TI),
    ("", None),
    ("PERIOD. FY2021-22 = 1 July 2021 to 30 June 2022. This is NOT calendar 2022. Every activity row carries a period column so calendar 2022 can be swapped in when monthly or FY2022-23 data arrives.", F_HD),
    ("VERSION 2 (8 Nov 2026). Both EF sets were re-checked by the guidebook rules after the validation (see sheet Revision_v1_v2). v1 is kept in 99_Archive\\archive_v1_2026-11-07; the corrected v1.1 (v1 factors plus the REB SIPPs) in 99_Archive\\archive_v1.1_2026-11-09.", F_HD),
    ("Two EF sets are applied to the same activity: Literature (Bangladesh_power_EF_literature_2022.xlsx, EF_selected) and General (Bangladesh_power_EF_table_2022.xlsx, v2: EMEP/EEA 2023 Tier 2 tables, IPCC 2006 (N2O Tier 1, CH4 Table 2.6/2.7), CARB (2015) PM2.5 profiles for OC; Pb added from EMEP/EEA 2023 because that set has none). Both EF tables are copied into EF_Lit and EF_Gen as values.", F_TX),
    ("Emission (t) = fuel energy (GJ, NCV) x EF (g/GJ) / 1e6. Pb sheet: kg = GJ x EF (mg/GJ) / 1e6. Best, low and high vary only the EF; activity uncertainty is not yet included.", F_TX),
    ("", None),
    ("Activity source: BPDB 'POWER PLANT WISE YEARLY SUMMARY', FY2021-22 (sheet 'Summary (2022)' of BPDB Acitivity Data\\Energy & Fuel 2009-21.xlsx). %d calculation rows: public units, Payra JV, IPPs, rentals and SIPPs, including second-fuel rows. Hydro, wind, solar and imports are excluded." % nrow, F_TX),
    ("Fuel energy, public and JV rows: metered BPDB fuel x conversion (Inputs). Gas 977 GJ per MMcf (NCV 34.5 MJ/Sm3); furnace oil 0.93 t/kL x 40.4 GJ/t; HSD 0.84 t/kL x 43.0 GJ/t; Barapukuria coal 24.0 GJ/t; Payra coal %.2f GJ/t (Payra EIA check coal)." % NCV_PY, F_TX),
    ("Fuel energy, private rows (no metered fuel): net MWh x 3.6 / efficiency. Efficiency = the plant's own value in BPDB's FY2020-21 sheet ('2021'); if missing or implausible, the median for its Tech ID (Inputs section C). These are heat-rate estimates and are labelled in Activity column 'Fuel source'.", F_TX),
    ("Tech ID: BPDB plant type + fuel (ST+gas G1, GT/CC+gas G2, RE+gas G4, RE+FO O1, GT/CC+HSD D1, RE/DE+HSD D2, coal C1/C2). Overrides where BPDB's type conflicts with the plant (Plants column 'Tech note'). Rows flagged 'Confirm' still need checking.", F_TX),
    ("Plant IDs (PP001-PP162) are proposed matches to the data-request template, made from an explicit name table in the build script, not fuzzy matching. All are marked 'proposed, confirm'.", F_TX),
    ("", None),
    ("Known gaps", F_HD),
    ("1. REB SIPPs (BREB, 251 MW) are not in the FY2021-22 BPDB plant table. They are added as eight rows (Section 'REB SIPP', plant IDs PP140, PP141, PP142, PP143, PP145, PP148, PP152, PP153): the BPDB Annual Report 2021-22 total of 1,675.574 GWh (p.61) is split by installed capacity over the 226 MW of named REB plants, with the FY2020-21 REB efficiency. 25 MW of REB capacity is unnamed; plant coordinates are not yet available. (Template IDs PP144, PP146, PP147 and PP149 are BPDB SIPPs already in the table; PP150 is an IPP and PP151 a rental.)", F_TX),
    ("2. Imports (7,712 GWh in FY2021-22) are a memo item and carry no domestic emissions.", F_TX),
    ("3. Captive generation is outside BPDB data (instructions section 7.6).", F_TX),
    ("4. The private efficiencies in the FY2020-21 sheet are probably contract heat rates, not metered (several plants share identical values).", F_TX),
    ("5. Validation is in a separate file (Bangladesh_power_emission_validation_FY2021-22.xlsx), and the inventory back-calculation in Bangladesh_power_inventory_backcalc_FY2021-22.xlsx.", F_TX),
    ("", None),
    ("Sheets: Inputs, Plants, Activity, EF_Lit, EF_Gen, one sheet per pollutant (CO2 ... Pb), Summary, Compare, Revision_v1_v2.", F_TX),
    ("Colour code: blue = typed input; black = formula on the same sheet; green = formula reading another sheet.", F_TX),
    ("Rebuild: python -I build_emission_master_FY2021-22.py, then recalculate in Excel.", F_TX),
]
for i, (t, f) in enumerate(lines, 1):
    c = ws.cell(row=i, column=1, value=t); c.font = f or F_TX; c.alignment = WRAP
ws.column_dimensions["A"].width = 150

# Inputs
wi = wb.create_sheet("Inputs")
wi["A1"] = "Inputs: fuel conversions and fallback efficiencies"; wi["A1"].font = F_TI
for j, h in enumerate(["Key", "Parameter", "Value", "Unit", "Source / note"], 1):
    c = wi.cell(row=3, column=j, value=h); c.font = F_HD; c.fill = FILL
INP = [
    ("A. Fuel conversion to GJ (NCV) per reported unit", None),
    ("gas", "Natural gas, GJ per MMcf (Mill. Cft)", "=34.5*28316.8/1000", "GJ/MMcf", "NCV 34.5 MJ/Sm3 (Titas composition) x 28,316.8 Sm3/MMcf; instructions section 5.2"),
    ("fo", "Furnace oil, GJ per million litres", "=0.93*40.4*1000", "GJ/ML", "Density 0.93 t/kL (BPDB) x NCV 40.4 GJ/t (IPCC 2006)"),
    ("hsd", "HSD, GJ per million litres", "=0.84*43*1000", "GJ/ML", "Density 0.84 t/kL (BPDB) x NCV 43.0 GJ/t (IPCC 2006)"),
    ("coal_bp", "Barapukuria coal, GJ per million tonnes", "=24*1000000", "GJ/Mt", "NCV 24.0 MJ/kg (same as the EF workbooks)"),
    ("coal_py", "Payra imported coal, GJ per million tonnes", "=%.4f*1000000" % NCV_PY, "GJ/Mt", "NCV %.4f MJ/kg from the Payra EIA check coal (same as the EF workbooks)" % NCV_PY),
    ("B. Unit conversion", None),
    ("mwh_gj", "GJ per MWh of electricity", 3.6, "GJ/MWh", "Exact"),
    ("C. Fallback net efficiency by Tech ID (private rows without a FY2020-21 value; public rows with generation but no fuel)", None),
]
for t in TECHS:
    e, why = FALLBACK[t]
    INP.append(("eff_" + t, "Fallback efficiency, " + t, round(e, 4) if e else None, "fraction", why + "; computed in Python"))
INP.append(("D. REB SIPPs (BREB): not in the FY2021-22 plant table; added from the BPDB Annual Report 2021-22", None))
INP.append(("reb_gwh", "REB SIPP net generation, FY2021-22", REB_GWH, "GWh", REB_SRC + " (file: Report\\Annual report of Bangladesh electricity generation 21-22 (revised).pdf, PDF page 62)"))
INP.append(("reb_eff", "REB net efficiency (FY2020-21 REB line)", REB_EFF, "fraction", "BPDB Energy & Fuel 2009-21.xlsx, sheet '2021', row %d: REB Generation, gas" % REB_ROW21))
INP.append(("reb_mw_total", "REB SIPP capacity, BPDB total", 251, "MW", "BPDB AR 2021-22 p.12 and p.61; May 2023 capacity list 'SIPP/Marchent (REB)'"))
for pp_, nm_, mw_ in REB_PLANTS:
    INP.append(("reb_mw_" + pp_, "Installed capacity, " + nm_, mw_, "MW", "BPDB System Planning 'May, 2023.xlsx', 'Present Gen. Cap.' (SIPP (REB)/15 Years)"))
INP.append(("reb_mw_named", "Sum of the named REB plants (used for the split)", "=0", "MW", "Formula (SUM of the eight rows above); 251 minus this = unnamed REB capacity"))
KR = {}
r = 5
for item in INP:
    if item[1] is None:
        c = wi.cell(row=r, column=1, value=item[0]); c.font = F_HD; c.fill = FILL_T; r += 1; continue
    key, lab, val, unit, src_ = item
    KR[key] = r
    wi.cell(row=r, column=1, value=key).font = F_TX
    wi.cell(row=r, column=2, value=lab).font = F_TX
    c = wi.cell(row=r, column=3, value=val); c.font = F_FX if isinstance(val, str) and val.startswith("=") else F_IN
    wi.cell(row=r, column=4, value=unit).font = F_TX
    wi.cell(row=r, column=5, value=src_).font = F_TX
    r += 1
for col, wdt in zip("ABCDE", (12, 60, 14, 10, 100)):
    wi.column_dimensions[col].width = wdt
wi.cell(row=KR["reb_mw_named"], column=3, value="=SUM(C%d:C%d)" % (KR["reb_mw_" + REB_PLANTS[0][0]], KR["reb_mw_" + REB_PLANTS[-1][0]])).font = F_FX
I_KEYS = "Inputs!$A$5:$A$%d" % r
I_VALS = "Inputs!$C$5:$C$%d" % r

# Plants
wp = wb.create_sheet("Plants")
PH = ["calc_id", "BPDB name (FY2021-22 table)", "Section", "Owner / contract", "Zone", "BPDB plant type", "BPDB fuel", "Fuel key",
      "Installed MW", "Derated MW", "Tech ID", "Tech rule result", "Tech note", "Proposed Plant ID", "Template name", "Lat", "Lon",
      "Crosswalk note", "Confirm?", "BPDB source row"]
wp["A1"] = "Plants: one row per calculation unit (BPDB row). Plant IDs are proposed and must be confirmed."; wp["A1"].font = F_TI
for j, h in enumerate(PH, 1):
    c = wp.cell(row=3, column=j, value=h); c.font = F_HD; c.fill = FILL; c.alignment = WRAP
SECN = {"PUB": "Public", "JV": "Joint venture", "IPP": "IPP", "REN": "Rental / SIPP", "REB": "REB SIPP"}
for k, rec in enumerate(rows):
    rr = 4 + k
    rec["cid"] = "R%03d" % (k + 1)
    rec["prow"] = rr
    nm = rec["name"] + ((" [" + rec["fuel_raw"] + " row]") if rec["cont"] else "")
    tnote = rec["xnote"] if rec["tover"] and not rec["cont"] else ""
    confirm = "Confirm" if (rec["tover"] and not rec["cont"]) or not rec["pp"] or "suggests" in rec["xnote"] or "matched on" in rec["xnote"] else "proposed, confirm"
    owner = rec["owner"] if rec["section"] in ("PUB", "JV") else rec.get("contract", "")
    info = PP.get(rec["pp"], {})
    vals = [rec["cid"], nm, SECN[rec["section"]], owner, rec["zone"], rec["ptype"], rec["fuel_raw"], rec["fk"], rec["inst"], rec["der"],
            rec["tech"], rec["tech_rule"], tnote, rec["pp"] or "(none)", info.get("name", ""), info.get("lat"), info.get("lon"),
            rec["xnote"] if not tnote else "", confirm, rec.get("srcref") or "Summary (2022)!row %d" % rec["row"]]
    for j, v in enumerate(vals, 1):
        c = wp.cell(row=rr, column=j, value=v)
        c.font = F_IN if j in (9, 10, 11, 14) else F_TX
P_LAST = 3 + nrow
for j, wdt in enumerate([8, 44, 13, 14, 12, 9, 12, 9, 9, 9, 8, 9, 50, 11, 40, 9, 9, 50, 14, 20], 1):
    wp.column_dimensions[get_column_letter(j)].width = wdt
wp.freeze_panes = "C4"

# Activity
wa = wb.create_sheet("Activity")
AH = ["calc_id", "Plant (link)", "Tech ID (link)", "Fuel key (link)", "Period", "Gross generation (GWh)", "Net generation (GWh)",
      "Fuel quantity (reported)", "Fuel unit", "Fuel source", "Efficiency used (net)", "Efficiency source", "Conversion (GJ per unit)",
      "Fuel energy (GJ, NCV)", "Implied net efficiency", "Note"]
wa["A1"] = "Activity, %s. Blue = typed from BPDB; fuel energy and efficiency are formulas." % PERIOD; wa["A1"].font = F_TI
for j, h in enumerate(AH, 1):
    c = wa.cell(row=3, column=j, value=h); c.font = F_HD; c.fill = FILL; c.alignment = WRAP
UNIT = {"gas": "MMcf", "fo": "million litres", "hsd": "million litres", "coal_bp": "million tonnes", "coal_py": "million tonnes"}
for k, rec in enumerate(rows):
    rr = 4 + k
    rec["arow"] = rr
    p = rec["prow"]
    wa.cell(row=rr, column=1, value="=Plants!A%d" % p).font = F_LK
    wa.cell(row=rr, column=2, value="=Plants!B%d" % p).font = F_LK
    wa.cell(row=rr, column=3, value="=Plants!K%d" % p).font = F_LK
    wa.cell(row=rr, column=4, value="=Plants!H%d" % p).font = F_LK
    wa.cell(row=rr, column=5, value=PERIOD).font = F_IN
    if rec["gross"] is not None:
        wa.cell(row=rr, column=6, value=rec["gross"]).font = F_IN
    wa.cell(row=rr, column=7, value=rec["net"]).font = F_IN
    if rec["qty"] is not None:
        wa.cell(row=rr, column=8, value=rec["qty"]).font = F_IN
    wa.cell(row=rr, column=9, value=UNIT[rec["fk"]] if rec["qty"] is not None else "not reported").font = F_TX
    wa.cell(row=rr, column=10, value=rec["src"]).font = F_IN
    if rec["src"] == "BPDB FY2020-21 efficiency":
        wa.cell(row=rr, column=11, value=round(rec["eff21"], 5)).font = F_IN
        wa.cell(row=rr, column=12, value="'2021' sheet row %d: %s" % (rec["r21"], rec["eff21_name"][:40])).font = F_TX
    elif rec["src"] == "Tech median efficiency":
        wa.cell(row=rr, column=11, value='=INDEX(%s,MATCH("eff_"&C%d,%s,0))' % (I_VALS, rr, I_KEYS)).font = F_LK
        wa.cell(row=rr, column=12, value="Fallback for its Tech ID (Inputs section C)").font = F_TX
    wa.cell(row=rr, column=13, value="=INDEX(%s,MATCH(D%d,%s,0))" % (I_VALS, rr, I_KEYS)).font = F_LK
    wa.cell(row=rr, column=14, value=('=IF(LEFT(J{0},7)="Metered",H{0}*M{0},IF(AND(G{0}>0,ISNUMBER(K{0})),G{0}*1000*%s/K{0},0))' % ("INDEX(%s,MATCH(\"mwh_gj\",%s,0))" % (I_VALS, I_KEYS))).format(rr)).font = F_LK
    wa.cell(row=rr, column=15, value='=IF(AND(N{0}>0,G{0}>0),G{0}*1000*3.6/N{0},"")'.format(rr)).font = F_FX
    if rec["section"] in ("IPP", "REN") and rec["r21"] and not rec["eff21"] and rec["net"] > 0:
        wa.cell(row=rr, column=16, value="FY2020-21 efficiency missing or implausible; fallback used").font = F_TX
    if rec["section"] == "REB":
        _iv = lambda key: 'INDEX(%s,MATCH("%s",%s,0))' % (I_VALS, key, I_KEYS)
        wa.cell(row=rr, column=7, value="=%s*Plants!I%d/%s" % (_iv("reb_gwh"), p, _iv("reb_mw_named"))).font = F_LK
        wa.cell(row=rr, column=11, value="=" + _iv("reb_eff")).font = F_LK
        wa.cell(row=rr, column=12, value="'2021' sheet row %d: REB Generation (fleet value)" % REB_ROW21).font = F_TX
        wa.cell(row=rr, column=16, value="REB total split by installed capacity (Inputs section D)").font = F_TX
A_LAST = 3 + nrow
for j, wdt in enumerate([8, 44, 8, 9, 10, 11, 11, 12, 13, 24, 11, 38, 13, 15, 11, 40], 1):
    wa.column_dimensions[get_column_letter(j)].width = wdt
wa.freeze_panes = "C4"


# EF sheets
def ef_sheet(title, data, note):
    we = wb.create_sheet(title)
    we["A1"] = note; we["A1"].font = F_HD
    for j, h in enumerate(["key", "Tech ID", "Pollutant", "Central", "Low", "High", "Unit", "Status / source"], 1):
        c = we.cell(row=3, column=j, value=h); c.font = F_HD; c.fill = FILL
    rr = 4
    for t in TECHS:
        for sp in SPECIES:
            cval, lo, hi, unit, st = data[(t, sp)]
            we.cell(row=rr, column=1, value='=B{0}&"|"&C{0}'.format(rr)).font = F_FX
            we.cell(row=rr, column=2, value=t).font = F_TX
            we.cell(row=rr, column=3, value=sp).font = F_TX
            for j, v in zip((4, 5, 6), (cval, lo, hi)):
                we.cell(row=rr, column=j, value=v).font = F_IN
            we.cell(row=rr, column=7, value=unit).font = F_TX
            we.cell(row=rr, column=8, value=st).font = F_TX
            rr += 1
    for j, wdt in enumerate([10, 7, 8, 12, 12, 12, 12, 70], 1):
        we.column_dimensions[get_column_letter(j)].width = wdt
    return rr - 1


L_LAST = ef_sheet("EF_Lit", EFL, "Literature EF set: values copied from Bangladesh_power_EF_literature_2022.xlsx, EF_selected (after recalculation). g/GJ NCV; Pb mg/GJ.")
G_LAST = ef_sheet("EF_Gen", EFG, "General EF set (EMEP/EEA, IPCC 2006, AP-42): values copied from Bangladesh_power_EF_table_2022.xlsx, EF_table; Pb rows added from EMEP/EEA 2023. g/GJ NCV; Pb mg/GJ.")

# species sheets
SH = ["calc_id", "Plant", "Proposed Plant ID", "Zone", "Section", "Fuel", "Tech ID", "Fuel energy (GJ)",
      "EF Lit best", "EF Lit low", "EF Lit high", "EF Gen best", "EF Gen low", "EF Gen high",
      "Lit best", "Lit low", "Lit high", "Gen best", "Gen low", "Gen high", "Lit / Gen (best)"]
TOT = {}
FUELS = ["gas", "fo", "hsd", "coal_bp", "coal_py"]
for sp in SPECIES:
    wsx = wb.create_sheet(sp)
    eu = "mg/GJ" if sp == "Pb" else "g/GJ"
    mu = "kg" if sp == "Pb" else "t"
    wsx["A1"] = "%s emissions, %s, per plant row. EFs in %s (NCV); emissions in %s." % (sp, PERIOD, eu, mu); wsx["A1"].font = F_TI
    for j, h in enumerate(SH, 1):
        lab = h + (" (%s)" % eu if h.startswith("EF") else (" (%s)" % mu if h[:3] in ("Lit", "Gen") and "/" not in h else ""))
        c = wsx.cell(row=3, column=j, value=lab); c.font = F_HD; c.fill = FILL; c.alignment = WRAP
    for k, rec in enumerate(rows):
        rr = 4 + k
        p, a = rec["prow"], rec["arow"]
        wsx.cell(row=rr, column=1, value="=Plants!A%d" % p).font = F_LK
        wsx.cell(row=rr, column=2, value="=Plants!B%d" % p).font = F_LK
        wsx.cell(row=rr, column=3, value="=Plants!N%d" % p).font = F_LK
        wsx.cell(row=rr, column=4, value="=Plants!E%d" % p).font = F_LK
        wsx.cell(row=rr, column=5, value="=Plants!C%d" % p).font = F_LK
        wsx.cell(row=rr, column=6, value="=Plants!H%d" % p).font = F_LK
        wsx.cell(row=rr, column=7, value="=Plants!K%d" % p).font = F_LK
        wsx.cell(row=rr, column=8, value="=Activity!N%d" % a).font = F_LK
        for j, (sheet, col, last) in zip(range(9, 15), [("EF_Lit", "D", L_LAST), ("EF_Lit", "E", L_LAST), ("EF_Lit", "F", L_LAST),
                                                        ("EF_Gen", "D", G_LAST), ("EF_Gen", "E", G_LAST), ("EF_Gen", "F", G_LAST)]):
            wsx.cell(row=rr, column=j, value='=SUMIFS(%s!$%s$4:$%s$%d,%s!$A$4:$A$%d,$G%d&"|%s")' % (sheet, col, col, last, sheet, last, rr, sp)).font = F_LK
        for j in range(15, 21):
            wsx.cell(row=rr, column=j, value="=$H{0}*{1}{0}/1000000".format(rr, get_column_letter(j - 6))).font = F_FX
        wsx.cell(row=rr, column=21, value='=IF(R{0}>0,O{0}/R{0},"")'.format(rr)).font = F_FX
    last = 3 + nrow
    tr = last + 2
    wsx.cell(row=tr, column=2, value="Subtotals by fuel").font = F_HD
    for i, fk in enumerate(FUELS):
        rr = tr + 1 + i
        wsx.cell(row=rr, column=2, value=FUELNAME[fk]).font = F_TX
        wsx.cell(row=rr, column=6, value=fk).font = F_TX
        wsx.cell(row=rr, column=8, value="=SUMIFS(H$4:H$%d,$F$4:$F$%d,$F%d)" % (last, last, rr)).font = F_FX
        for j in range(15, 21):
            cl = get_column_letter(j)
            wsx.cell(row=rr, column=j, value="=SUMIFS(%s$4:%s$%d,$F$4:$F$%d,$F%d)" % (cl, cl, last, last, rr)).font = F_FX
    gr = tr + 1 + len(FUELS)
    wsx.cell(row=gr, column=2, value="TOTAL (all rows)").font = F_HD
    wsx.cell(row=gr, column=8, value="=SUM(H4:H%d)" % last).font = F_FX
    for j in range(15, 21):
        cl = get_column_letter(j)
        c = wsx.cell(row=gr, column=j, value="=SUM(%s4:%s%d)" % (cl, cl, last)); c.font = F_HD
    wsx.cell(row=gr, column=21, value='=IF(R{0}>0,O{0}/R{0},"")'.format(gr)).font = F_FX
    TOT[sp] = (gr, tr + 1)
    for j, wdt in enumerate([8, 40, 10, 11, 12, 8, 7, 14] + [10] * 6 + [12] * 6 + [10], 1):
        wsx.column_dimensions[get_column_letter(j)].width = wdt
    wsx.freeze_panes = "C4"


def q(sp):
    return "'%s'" % sp


# Summary
wsum = wb.create_sheet("Summary")
wsum["A1"] = "Summary, %s. t per year (Pb in kg). Links to the pollutant sheets." % PERIOD; wsum["A1"].font = F_TI
hdr = ["Pollutant", "Unit", "Lit best", "Lit low", "Lit high", "Gen best", "Gen low", "Gen high", "Lit / Gen (best)"]
for j, h in enumerate(hdr, 1):
    c = wsum.cell(row=3, column=j, value=h); c.font = F_HD; c.fill = FILL
for i, sp in enumerate(SPECIES):
    rr = 4 + i
    gr = TOT[sp][0]
    wsum.cell(row=rr, column=1, value=sp).font = F_TX
    wsum.cell(row=rr, column=2, value="kg" if sp == "Pb" else "t").font = F_TX
    for j, cl in zip(range(3, 9), "OPQRST"):
        wsum.cell(row=rr, column=j, value="=%s!%s%d" % (q(sp), cl, gr)).font = F_LK
    wsum.cell(row=rr, column=9, value='=IF(F{0}>0,C{0}/F{0},"")'.format(rr)).font = F_FX
top = 4 + len(SPECIES) + 2


def block(title, keycol, keys, labels, valcol):
    global top
    wsum.cell(row=top, column=1, value=title).font = F_HD
    for j, h in enumerate(["Group"] + SPECIES, 1):
        c = wsum.cell(row=top + 1, column=j, value=h); c.font = F_HD; c.fill = FILL
    for i, (k, lab) in enumerate(zip(keys, labels)):
        rr = top + 2 + i
        wsum.cell(row=rr, column=1, value=lab).font = F_TX
        for j, sp in enumerate(SPECIES, 2):
            last = 3 + nrow
            wsum.cell(row=rr, column=j, value='=SUMIFS(%s!$%s$4:$%s$%d,%s!$%s$4:$%s$%d,"%s")' % (q(sp), valcol, valcol, last, q(sp), keycol, keycol, last, k)).font = F_LK
    top = top + 2 + len(keys) + 2


zones = sorted({rec["zone"] for rec in rows if rec["zone"]})
for setname, col in (("Literature", "O"), ("General", "R")):
    block("%s EF set, best: by fuel" % setname, "F", FUELS, [FUELNAME[f] for f in FUELS], col)
    block("%s EF set, best: by Tech ID" % setname, "G", TECHS, TECHS, col)
    block("%s EF set, best: by zone (as written in the BPDB table)" % setname, "D", zones, zones, col)
    block("%s EF set, best: by section" % setname, "E", ["Public", "Joint venture", "IPP", "Rental / SIPP", "REB SIPP"], ["Public", "Joint venture", "IPP", "Rental / SIPP", "REB SIPP"], col)
wsum.cell(row=top, column=1, value="Activity totals").font = F_HD
items = [("Net generation in this workbook (GWh)", "=SUM(Activity!G4:G%d)" % A_LAST),
         ("Fuel energy (GJ)", "=SUM(Activity!N4:N%d)" % A_LAST),
         ("Fuel energy from metered fuel (GJ)", '=SUMIFS(Activity!N4:N%d,Activity!J4:J%d,"Metered*")' % (A_LAST, A_LAST)),
         ("Fuel energy from efficiency estimates (GJ)", '=SUMIFS(Activity!N4:N%d,Activity!J4:J%d,"*efficiency")' % (A_LAST, A_LAST))]
for i, (lab, f) in enumerate(items):
    wsum.cell(row=top + 1 + i, column=1, value=lab).font = F_TX
    wsum.cell(row=top + 1 + i, column=2, value=f).font = F_LK
wsum.column_dimensions["A"].width = 46
for j in range(2, 14):
    wsum.column_dimensions[get_column_letter(j)].width = 12

# Compare
wc = wb.create_sheet("Compare")
wc["A1"] = "Literature vs General EF set, best estimates (ratio Lit / Gen). Above 2 or below 0.5 is flagged."; wc["A1"].font = F_TI
for j, h in enumerate(["Tech ID"] + SPECIES, 1):
    c = wc.cell(row=3, column=j, value=h); c.font = F_HD; c.fill = FILL
last = 3 + nrow
for i, t in enumerate(TECHS + ["ALL"]):
    rr = 4 + i
    wc.cell(row=rr, column=1, value=t).font = F_TX
    for j, sp in enumerate(SPECIES, 2):
        if t == "ALL":
            f = '=IF(%s!R%d>0,%s!O%d/%s!R%d,"")' % (q(sp), TOT[sp][0], q(sp), TOT[sp][0], q(sp), TOT[sp][0])
        else:
            lit_ = 'SUMIFS(%s!$O$4:$O$%d,%s!$G$4:$G$%d,"%s")' % (q(sp), last, q(sp), last, t)
            gen_ = 'SUMIFS(%s!$R$4:$R$%d,%s!$G$4:$G$%d,"%s")' % (q(sp), last, q(sp), last, t)
            f = '=IF(%s>0,%s/%s,"")' % (gen_, lit_, gen_)
        wc.cell(row=rr, column=j, value=f).font = F_LK
rr = 4 + len(TECHS) + 2
wc.cell(row=rr, column=1, value="Cells with a ratio above 2 or below 0.5:").font = F_HD
wc.cell(row=rr, column=2, value='=COUNTIF(B4:M%d,">2")+COUNTIF(B4:M%d,"<0.5")' % (3 + len(TECHS) + 1, 3 + len(TECHS) + 1)).font = F_FX
wc.column_dimensions["A"].width = 10

# Revision_v1_v2 (8 Nov 2026): totals before and after the by-the-book EF revision
V1M = os.path.join(ROOT, "99_Archive", "archive_v1.1_2026-11-09", "Bangladesh_power_emission_master_FY2021-22.xlsx")  # corrected v1 (REB added)
if os.path.exists(V1M):
    v1m = openpyxl.load_workbook(V1M, data_only=True)
    v1sum = {r[0]: r for r in v1m["Summary"].iter_rows(min_row=4, max_row=3 + len(SPECIES), values_only=True) if r[0]}
    v1tech = {r[0]: r[10] for r in v1m["Plants"].iter_rows(min_row=4, values_only=True) if r[0]}
    wr = wb.create_sheet("Revision_v1_v2")
    wr["A1"] = ("Revision v1 (7 Nov 2026) to v2 (8 Nov 2026). v1 totals typed from 99_Archive\\archive_v1.1_2026-11-09 (v1 factors plus REB SIPPs); v2 totals link to Summary. "
                "t per year (Pb in kg).")
    wr["A1"].font = F_TI
    REASON = {
        "CO2": "No CO2 factor changed; Tech ID moves leave CO2 unchanged.",
        "CH4": "General: IPCC 2006 Table 2.6 by configuration (gas turbines mapped to the combined-cycle row 1 g/GJ; O1 and D2 to large diesel engines 4 g/GJ).",
        "N2O": "General: IPCC 2006 Table 2.2 Tier 1 for every technology (decision Q1). Literature: IMO marine N2O kept only as the high bound; stationary gas-oil engine value 2.1 g/GJ for O1 and D2.",
        "NOx": "General: EMEP/EEA 2023 tables (gas turbines 48, gas engines 135, CI engines 942 incl. O1 by the hybrid rule, Payra 209). Literature: 8 GT/CCGT units with public DLN evidence moved from G2 to G3.",
        "CO": "General: EMEP/EEA 2023 tables (gas turbines 4.8, gas engines 56, CI engines 130 incl. O1).",
        "NMVOC": "General: EMEP/EEA 2023 tables (gas turbines 1.6, gas engines 89, CI engines 37.1).",
        "SO2": "General: gas SOx 0.244 g/GJ from the 2023 Tier 2 tables. Mass balances unchanged.",
        "PM10": "General: gas PM from the 2023 tables; O1 PM from Table 3-6 scaled from 1% to 3.5% S (AP-42 1.3). Literature: O1 PM10 range now includes the Winnes & Fridell abstract value.",
        "PM2.5": "General: as PM10. Literature: O1 PM2.5 tied to the design PM10 x 0.92 (IMO share); unverified secondary value, range only.",
        "BC": "General: EMEP/EEA 2023 shares (gas boilers and turbines 0, gas engines 2.5%, O1 5.6%, D2 78%). Literature: O1 BC share from the IMO value only.",
        "OC": "General: CARB (2015) PM2.5 profiles (gas 52.8-63.1%, O1 7.21%, diesel 21.6%). Literature: O1 OC 20% (unverified secondary value of 32.5%, range only).",
        "Pb": "No Pb factor changed.",
    }
    hdr = ["Pollutant", "Unit", "v1 Lit best", "v2 Lit best", "Lit v2 / v1", "v1 Gen best", "v2 Gen best", "Gen v2 / v1",
           "v1 Lit low", "v1 Lit high", "v2 Lit low", "v2 Lit high", "v1 Gen low", "v1 Gen high", "v2 Gen low", "v2 Gen high", "Main reasons"]
    for j, h in enumerate(hdr, 1):
        c = wr.cell(row=3, column=j, value=h); c.font = F_HD; c.fill = FILL; c.alignment = WRAP
    for i, sp in enumerate(SPECIES):
        rr = 4 + i
        s1 = v1sum.get(sp)
        srow = 4 + i  # Summary row of this species
        wr.cell(row=rr, column=1, value=sp).font = F_TX
        wr.cell(row=rr, column=2, value="kg" if sp == "Pb" else "t").font = F_TX
        wr.cell(row=rr, column=3, value=s1[2] if s1 else None).font = F_IN
        wr.cell(row=rr, column=4, value="=Summary!C%d" % srow).font = F_LK
        wr.cell(row=rr, column=5, value='=IF(C{0}>0,D{0}/C{0},"")'.format(rr)).font = F_FX
        wr.cell(row=rr, column=6, value=s1[5] if s1 else None).font = F_IN
        wr.cell(row=rr, column=7, value="=Summary!F%d" % srow).font = F_LK
        wr.cell(row=rr, column=8, value='=IF(F{0}>0,G{0}/F{0},"")'.format(rr)).font = F_FX
        wr.cell(row=rr, column=9, value=s1[3] if s1 else None).font = F_IN
        wr.cell(row=rr, column=10, value=s1[4] if s1 else None).font = F_IN
        wr.cell(row=rr, column=11, value="=Summary!D%d" % srow).font = F_LK
        wr.cell(row=rr, column=12, value="=Summary!E%d" % srow).font = F_LK
        wr.cell(row=rr, column=13, value=s1[6] if s1 else None).font = F_IN
        wr.cell(row=rr, column=14, value=s1[7] if s1 else None).font = F_IN
        wr.cell(row=rr, column=15, value="=Summary!G%d" % srow).font = F_LK
        wr.cell(row=rr, column=16, value="=Summary!H%d" % srow).font = F_LK
        c = wr.cell(row=rr, column=17, value=REASON[sp]); c.font = F_TX; c.alignment = WRAP
    top2 = 4 + len(SPECIES) + 2
    wr.cell(row=top2, column=1, value="Tech ID changes (v1 to v2), with the public evidence used").font = F_HD
    for j, h in enumerate(["calc_id", "Plant", "v1 Tech ID", "v2 Tech ID", "Fuel energy (GJ)", "Evidence"], 1):
        c = wr.cell(row=top2 + 1, column=j, value=h); c.font = F_HD; c.fill = FILL
    k = top2 + 2
    for i, rec in enumerate(rows):
        old = v1tech.get(rec["cid"])
        if old and old != rec["tech"]:
            wr.cell(row=k, column=1, value=rec["cid"]).font = F_TX
            wr.cell(row=k, column=2, value=rec["name"]).font = F_TX
            wr.cell(row=k, column=3, value=old).font = F_IN
            wr.cell(row=k, column=4, value="=Plants!K%d" % (4 + i)).font = F_LK
            wr.cell(row=k, column=5, value="=Activity!N%d" % (4 + i)).font = F_LK
            c = wr.cell(row=k, column=6, value=rec["xnote"]); c.font = F_TX; c.alignment = WRAP
            k += 1
    wr.cell(row=k + 1, column=1, value="EF-level changes: see Revision_log in Bangladesh_power_EF_table_2022.xlsx (General) and the README of Bangladesh_power_EF_literature_2022.xlsx (Literature).").font = F_TX
    for j, w in enumerate([9, 34, 12, 12, 11, 12, 12, 11, 11, 11, 11, 11, 11, 11, 11, 11, 90], 1):
        wr.column_dimensions[get_column_letter(j)].width = w
    wr.freeze_panes = "C4"

wb.save(OUT)
print("Saved", OUT)
print("rows:", nrow, "| by section:", {k: sum(1 for x in rows if x["section"] == k) for k in ("PUB", "JV", "IPP", "REN")})
print("fuel sources:", {s_: sum(1 for x in rows if x["src"] == s_) for s_ in {x["src"] for x in rows}})
print("fallback efficiencies:", {t: (round(v[0], 3) if v[0] else None, v[1]) for t, v in FALLBACK.items()})
print("tech counts:", {t: sum(1 for x in rows if x["tech"] == t) for t in TECHS})
print("no Plant ID:", [x["name"] for x in rows if not x["pp"]])
