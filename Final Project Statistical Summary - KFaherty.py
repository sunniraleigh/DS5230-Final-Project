# DS5230 Final Project - Summary Visuals
# Kaylee Faherty
#
# Generates summary charts from the cleaned AGC data for the final report.
# Run this from the same folder as AGC_Data_Cleaned.xlsx.
#
# Output files:
#   fig1_onet_apprenticeships.png - O*NET sectors, apprenticeship length histogram
#   fig2_education.png            - programs per college, credential types

import re
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt

EXCEL_PATH = "AGC_Data_Cleaned.xlsx"

# Load data
onet = pd.read_excel(EXCEL_PATH, sheet_name="ONet Codes")
appr = pd.read_excel(EXCEL_PATH, sheet_name="Apprenticeships")
edu  = pd.read_excel(EXCEL_PATH, sheet_name="Education Programs")

# Color palette
BLUES  = ["#1B4F72", "#2E86C1", "#5DADE2", "#A9CCE3", "#D6EAF8"]
GRAYS  = ["#2C3E50", "#566573", "#85929E", "#BDC3C7", "#ECF0F1"]
ACCENT = "#E67E22"
BG     = "#F8F9FA"


# ── Figure 1: O*NET codes and apprenticeship programs

fig1, axes = plt.subplots(1, 2, figsize=(13, 5))
fig1.patch.set_facecolor(BG)
fig1.suptitle("O*NET Occupations & Apprenticeship Programs", fontsize=16,
              fontweight="bold", color="#1B4F72", y=1.02)

# O*NET codes by sector
sector_counts = onet["sector"].value_counts()
ax = axes[0]
bars = ax.barh(sector_counts.index, sector_counts.values,
               color=BLUES[:3], edgecolor="white", height=0.5)
for bar, val in zip(bars, sector_counts.values):
    ax.text(val + 0.1, bar.get_y() + bar.get_height() / 2,
            str(val), va="center", fontsize=11, fontweight="bold", color="#2C3E50")
ax.set_title("O*NET Codes by Sector\n(22 total occupations)",
             fontweight="bold", color="#1B4F72", pad=10)
ax.set_xlabel("Number of Occupations")
ax.set_facecolor(BG)
ax.spines[["top", "right", "left"]].set_visible(False)
ax.tick_params(left=False)
ax.set_xlim(0, sector_counts.max() + 2)

# Apprenticeship length histogram - x axis in years (2000 hrs = 1 year)
def first_num(s):
    m = re.search(r"\d+", str(s))
    return int(m.group()) if m else 0

appr["hours_num"] = appr["term_length_hours"].apply(first_num)
avg_hours = appr["hours_num"].mean()

ax = axes[1]
ax.hist(appr["hours_num"] / 2000, bins=[0.5, 1, 1.5, 2, 2.5, 3, 3.5, 4, 4.5],
        color=BLUES[1], edgecolor="white", linewidth=1.5)
ax.axvline(avg_hours / 2000, color=ACCENT, linewidth=2, linestyle="--",
           label=f"Mean: {avg_hours/2000:.1f} years")
ax.set_title("Apprenticeship Length Distribution\n(19 programs)",
             fontweight="bold", color="#1B4F72", pad=10)
ax.set_xlabel("Training Years")
ax.set_ylabel("Number of Programs")
ax.set_facecolor(BG)
ax.spines[["top", "right"]].set_visible(False)
ax.legend(frameon=False, fontsize=10)

plt.tight_layout()
fig1.savefig("fig1_onet_apprenticeships.png", dpi=150, bbox_inches="tight", facecolor=BG)
print("Saved fig1_onet_apprenticeships.png")


# ── Figure 2: Education programs

fig2, axes = plt.subplots(1, 2, figsize=(13, 5))
fig2.patch.set_facecolor(BG)
fig2.suptitle("Maine Construction Education Programs", fontsize=16,
              fontweight="bold", color="#1B4F72", y=1.02)

# Programs per community college
cc = edu[edu["institution_type"] == "Community College"]
cc_counts = cc["institution"].value_counts()
ax = axes[0]
bars = ax.bar(cc_counts.index, cc_counts.values,
              color=BLUES[1], edgecolor="white", linewidth=0.5, width=0.6)
for bar, val in zip(bars, cc_counts.values):
    ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 0.05,
            str(val), ha="center", fontsize=11, fontweight="bold", color="#2C3E50")
ax.set_title("Programs per Community College\n(14 programs across 7 colleges)",
             fontweight="bold", color="#1B4F72", pad=10)
ax.set_ylabel("Number of Programs")
ax.set_facecolor(BG)
ax.spines[["top", "right", "left"]].set_visible(False)
ax.tick_params(left=False, bottom=False)
ax.set_ylim(0, cc_counts.max() + 0.8)

# Credential types stacked by institution - with count labels inside each segment
degree_order = ["B.S.", "B.Arch", "1+3 Program", "AAS Degree, Certificate",
                "AAS Degree", "Certificate", "Short-term Training"]
degree_colors = {
    "B.S.":                    BLUES[0],
    "B.Arch":                  BLUES[1],
    "1+3 Program":             BLUES[2],
    "AAS Degree, Certificate": BLUES[3],
    "AAS Degree":              GRAYS[1],
    "Certificate":             GRAYS[2],
    "Short-term Training":     GRAYS[3],
}

pivot = edu.groupby(["institution_type", "degree_type"]).size().unstack(fill_value=0)
ax = axes[1]
bottom_vals = np.zeros(len(pivot))
for dtype in degree_order:
    if dtype in pivot.columns:
        vals = pivot[dtype].values
        bars = ax.bar(pivot.index, vals, bottom=bottom_vals, label=dtype,
                      color=degree_colors[dtype], edgecolor="white", linewidth=0.5)
        for bar, val, bot in zip(bars, vals, bottom_vals):
            if val > 0:
                ax.text(bar.get_x() + bar.get_width() / 2, bot + val / 2,
                        str(val), ha="center", va="center",
                        fontsize=9, fontweight="bold", color="white")
        bottom_vals += vals

ax.set_title("Credential Types by Institution\n(24 total programs)",
             fontweight="bold", color="#1B4F72", pad=10)
ax.set_ylabel("Number of Programs")
ax.set_facecolor(BG)
ax.spines[["top", "right", "left"]].set_visible(False)
ax.tick_params(left=False, bottom=False)
ax.legend(bbox_to_anchor=(1.02, 1), loc="upper left", frameon=False, fontsize=8)

plt.tight_layout()
fig2.savefig("fig2_education.png", dpi=150, bbox_inches="tight", facecolor=BG)
print("Saved fig2_education.png")

print("\nAll figures saved.")
