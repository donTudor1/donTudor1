# -*- coding: utf-8 -*-
"""Genereaza graficele pentru prezentarea de disertatie (date din partea speciala)."""
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import os

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "grafice")
os.makedirs(OUT, exist_ok=True)

NAVY = "#1F3864"
BLUE_BASE = "#8FAADC"   # baseline
TEAL = "#17706E"        # 6 luni
GRAY = "#6B7280"

plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "font.size": 13,
    "axes.edgecolor": "#9CA3AF",
    "axes.labelcolor": NAVY,
    "text.color": NAVY,
    "xtick.color": NAVY,
    "ytick.color": NAVY,
    "axes.spines.top": False,
    "axes.spines.right": False,
    "figure.dpi": 200,
})


def save(fig, name):
    fig.savefig(os.path.join(OUT, name), bbox_inches="tight", facecolor="white")
    plt.close(fig)


# ---------------------------------------------------------------- demografie
fig, ax = plt.subplots(figsize=(7.4, 4.2))
grupe = ["40\u201349 ani", "50\u201359 ani"]
femei = [8, 4]
barbati = [3, 4]
x = np.arange(len(grupe))
w = 0.32
b1 = ax.bar(x - w / 2, femei, w, label="Femei", color="#B4536B")
b2 = ax.bar(x + w / 2, barbati, w, label="B\u0103rba\u021bi", color=NAVY)
for bars in (b1, b2):
    ax.bar_label(bars, fontweight="bold", padding=2)
ax.set_xticks(x, grupe)
ax.set_ylabel("Num\u0103r pacien\u021bi")
ax.set_ylim(0, 9.5)
ax.legend(frameon=False, loc="upper right")
save(fig, "demografie.png")

# ---------------------------------------------------------------- eozinofile
fig, ax = plt.subplots(figsize=(6.0, 4.2))
vals = [837.50, 39.47]
errs = [107.15, 40.29]
bars = ax.bar(["Ini\u021bial", "La 6 luni"], vals, 0.5,
              color=[BLUE_BASE, TEAL], yerr=errs, capsize=6,
              error_kw={"ecolor": GRAY, "lw": 1.4})
for b, v in zip(bars, vals):
    ax.annotate(f"{v:.1f}".replace(".", ","), (b.get_x() + b.get_width() / 2, v),
                xytext=(0, 14), textcoords="offset points",
                ha="center", fontweight="bold", fontsize=14)
ax.set_ylabel("Eozinofile (\u00d710\u00b3/mL)")
ax.set_ylim(0, 1050)
ax.annotate("p < 0,05", (0.5, 0.92), xycoords="axes fraction",
            ha="center", fontsize=14, fontweight="bold", color="#B4536B")
save(fig, "eozinofile.png")

# ---------------------------------------------------------------- FeNO
fig, ax = plt.subplots(figsize=(6.0, 4.2))
vals = [40.53, 19.63]
errs = [7.43, 4.31]
bars = ax.bar(["Ini\u021bial", "La 6 luni"], vals, 0.5,
              color=[BLUE_BASE, TEAL], yerr=errs, capsize=6,
              error_kw={"ecolor": GRAY, "lw": 1.4})
for b, v in zip(bars, vals):
    ax.annotate(f"{v:.1f}".replace(".", ","), (b.get_x() + b.get_width() / 2, v),
                xytext=(0, 14), textcoords="offset points",
                ha="center", fontweight="bold", fontsize=14)
ax.axhline(25, color=GRAY, ls="--", lw=1)
ax.annotate("prag 25 ppb", (1.42, 26.2), fontsize=10.5, color=GRAY, ha="right")
ax.set_ylabel("FeNO (ppb)")
ax.set_ylim(0, 56)
ax.annotate("p < 0,05", (0.5, 0.92), xycoords="axes fraction",
            ha="center", fontsize=14, fontweight="bold", color="#B4536B")
save(fig, "feno.png")

# ---------------------------------------------------------------- spirometrie
fig, ax = plt.subplots(figsize=(7.8, 4.4))
params = ["FEV\u2081 (%)", "FVC (%)", "FEV\u2081/FVC (%)"]
base = [68.42, 108.53, 63.17]
luni6 = [80.53, 110.74, 72.87]
eb = [5.16, 8.44, 3.76]
e6 = [5.04, 8.63, 3.54]
pvals = ["p < 0,05", "p = 0,242", "p < 0,05"]
x = np.arange(len(params))
w = 0.32
b1 = ax.bar(x - w / 2, base, w, label="Ini\u021bial", color=BLUE_BASE,
            yerr=eb, capsize=5, error_kw={"ecolor": GRAY, "lw": 1.2})
b2 = ax.bar(x + w / 2, luni6, w, label="La 6 luni", color=TEAL,
            yerr=e6, capsize=5, error_kw={"ecolor": GRAY, "lw": 1.2})
for bars, vals in ((b1, base), (b2, luni6)):
    for b, v in zip(bars, vals):
        ax.annotate(f"{v:.1f}".replace(".", ","), (b.get_x() + b.get_width() / 2, v),
                    xytext=(0, 10), textcoords="offset points",
                    ha="center", fontweight="bold", fontsize=11.5)
for xi, p in zip(x, pvals):
    ax.annotate(p, (xi, 130), ha="center", fontsize=12, fontweight="bold",
                color="#B4536B" if "<" in p else GRAY)
ax.set_xticks(x, params)
ax.set_ylabel("% din valoarea prezis\u0103")
ax.set_ylim(0, 142)
ax.legend(frameon=False, loc="upper center", bbox_to_anchor=(0.5, 1.13), ncol=2)
save(fig, "spirometrie.png")

# ---------------------------------------------------------------- corelatii
fig, ax = plt.subplots(figsize=(8.2, 4.0))
labels = [
    "FEV\u2081 ini\u021bial \u2013 FEV\u2081 la 6 luni",
    "FeNO la 6 luni \u2013 Eozinofile la 6 luni",
    "FeNO ini\u021bial \u2013 FeNO la 6 luni",
    "Eozinofile ini\u021biale \u2013 FEV\u2081 ini\u021bial",
]
r = [0.86, 0.55, 0.49, -0.48]
colors = [TEAL if v > 0 else "#B4536B" for v in r]
y = np.arange(len(labels))[::-1]
bars = ax.barh(y, r, 0.55, color=colors)
for b, v in zip(bars, r):
    if v > 0:
        xpos, off, ha = v, 6, "left"
    else:
        # eticheta pe partea pozitiva a axei, ca sa nu se suprapuna cu denumirea
        xpos, off, ha = 0, 6, "left"
    ax.annotate(f"r = {v:+.2f}".replace(".", ","),
                (xpos, b.get_y() + b.get_height() / 2),
                xytext=(off, 0), textcoords="offset points",
                va="center", ha=ha, fontweight="bold", fontsize=12.5)
ax.axvline(0, color=GRAY, lw=1)
ax.set_yticks(y, labels, fontsize=12)
ax.set_xlim(-0.75, 1.12)
ax.set_xlabel("Coeficient de corela\u021bie (r)")
save(fig, "corelatii.png")

print("Grafice generate in", OUT)
