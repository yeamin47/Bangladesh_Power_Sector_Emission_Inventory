# Bangladesh Power Sector Emission Inventory, FY2021-22

Python code and emission factor workbooks for a plant-by-plant emission inventory of the Bangladesh grid power sector, July 2021 to June 2022.

**Species:** CO2, CH4, N2O, NOx, CO, NMVOC, SO2, PM10, PM2.5, BC, OC, Pb

## Method

Emission = fuel energy (GJ, net calorific value) x emission factor (g/GJ).

Each plant is given one of nine technology classes (gas G1-G4, furnace oil O1, diesel D1-D2, coal C1-C2). Two sets of emission factors are applied to the same fuel data:

| Set | Basis | Workbook |
|---|---|---|
| Literature | Measured, plant-specific and regional studies first, guidebooks as fallback | `Bangladesh_power_EF_literature_2022.xlsx` |
| General | EMEP/EEA 2023, IPCC 2006 and AP-42 | `Bangladesh_power_EF_table_2022.xlsx` |

Both workbooks give a central, low and high value for every class and species, with sources.

## Contents

| Folder | Files | Purpose |
|---|---|---|
| `01_Emission_Factors` | 2 workbooks, 2 scripts | Emission factors: build the Literature set, revise the General set |
| `02_Emission_Master` | 1 script | Plant-by-plant emissions with both sets |
| `03_Validation` | 2 scripts | Comparison with CEDS, EDGAR, HTAP/REAS, Climate TRACE and national energy statistics; back-calculation of their implied factors |
| `07_Uncertainty` | 3 scripts | Monte Carlo uncertainty, independent check, figure |

## Data not included

The plant generation and fuel data come from the Bangladesh Power Development Board (BPDB) and are not shared here. Workbooks that contain these data, or results calculated from them, are also left out.

`build_EF_literature_2022.py` runs without extra files. The other scripts need inputs that are not in this repository, so they are provided to show the method.

## Setup

```
pip install -r requirements.txt
python 01_Emission_Factors/build_EF_literature_2022.py
```

The scripts write Excel formulas. Open and recalculate each workbook in Excel before running the next script. Running the command above overwrites the Literature workbook.
