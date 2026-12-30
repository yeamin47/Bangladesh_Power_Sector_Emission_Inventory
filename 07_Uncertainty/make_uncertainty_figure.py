"""Report figure: 95 % confidence intervals of national emissions relative to the best estimate, both factor sets.

Reads the cached values of Bangladesh_power_uncertainty_FY2021-22.xlsx (recalculate it in Excel first) and writes
05_Report\\figures\\fig_uncertainty_ci.png in the style of 05_Report\\make_figures.py (same colours for the two sets).
    python -I 07_Uncertainty\\make_uncertainty_figure.py
"""
import os

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.lines import Line2D
from matplotlib.ticker import FixedLocator, NullLocator
import numpy as np
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
UNC = os.path.join(HERE, "Bangladesh_power_uncertainty_FY2021-22.xlsx")
OUT = os.path.join(ROOT, "05_Report", "figures", "fig_uncertainty_ci.png")
SPECIES = ["CO2", "CH4", "N2O", "NOx", "CO", "NMVOC", "SO2", "PM10", "PM2.5", "BC", "OC", "Pb"]
LABEL = {"CO2": "CO$_2$", "CH4": "CH$_4$", "N2O": "N$_2$O", "NOx": "NO$_x$", "SO2": "SO$_2$", "PM10": "PM$_{10}$",
         "PM2.5": "PM$_{2.5}$"}
C_LIT, C_GEN = "#2a6db0", "#d9822b"          # as in 05_Report\make_figures.py

wb = openpyxl.load_workbook(UNC, data_only=True)
mc = {(r[0], r[1]): r for r in wb["MC_Results"].iter_rows(min_row=4, values_only=True) if r[0] in ("Lit", "Gen")}
assert len(mc) == 24 and all(isinstance(r[3], float) and r[3] > 0 for r in mc.values()), "recalculate the workbook first"
n_draws = [r[2] for r in wb["Inputs"].iter_rows(min_row=4, values_only=True) if r[0] == "n_draws"][0]

plt.rcParams.update({"font.family": "Calibri", "font.size": 9, "axes.spines.top": False, "axes.spines.right": False,
                     "axes.titlesize": 10, "axes.titleweight": "bold"})
fig, ax = plt.subplots(figsize=(7.2, 4.4))
y = np.arange(len(SPECIES))
for s, col, off in (("Lit", C_LIT, -0.17), ("Gen", C_GEN, 0.17)):
    lo = np.array([mc[(s, sp)][6] / mc[(s, sp)][3] for sp in SPECIES])
    hi = np.array([mc[(s, sp)][7] / mc[(s, sp)][3] for sp in SPECIES])
    md = np.array([mc[(s, sp)][5] / mc[(s, sp)][3] for sp in SPECIES])
    ax.hlines(y + off, lo, hi, color=col, lw=2.2, capstyle="round", zorder=3)
    ax.scatter(md, y + off, s=26, color=col, edgecolor="white", linewidth=1.0, zorder=4)
ax.axvline(1, color="#666666", lw=0.9, zorder=2)
ax.text(1.04, -0.8, "best estimate", ha="left", va="center", fontsize=8, color="#444444")
ax.set_xscale("log")
ax.set_xlim(0.25, 10)
ticks = [0.25, 0.5, 1, 2, 4, 8]
ax.xaxis.set_major_locator(FixedLocator(ticks))
ax.xaxis.set_minor_locator(NullLocator())
ax.set_xticklabels(["0.25", "0.5", "1", "2", "4", "8"])
ax.grid(axis="x", color="#e6e6e6", lw=0.7, zorder=0)
ax.set_yticks(y)
ax.set_yticklabels([LABEL.get(sp, sp) for sp in SPECIES])
ax.set_ylim(len(SPECIES) - 0.4, -1.1)
ax.set_xlabel("National emission relative to the v2.1 best estimate (log scale)")
ax.set_title("95%% confidence intervals, FY2021-22 (Monte Carlo, %s draws)" % format(int(n_draws), ","), pad=10)
handles = [Line2D([], [], color=C_LIT, lw=2.2, marker="o", markersize=5, markeredgecolor="white", label="Literature set"),
           Line2D([], [], color=C_GEN, lw=2.2, marker="o", markersize=5, markeredgecolor="white", label="General set"),
           Line2D([], [], color="#888888", lw=0, marker="o", markersize=5, label="dot = median of the draws")]
ax.legend(handles=handles, loc="upper right", frameon=False, fontsize=8)
fig.tight_layout()
fig.savefig(OUT, dpi=200)
print("saved", OUT)
