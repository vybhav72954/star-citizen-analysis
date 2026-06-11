#!/usr/bin/env python
# Generates all chart PNGs for the opinion piece + appendix.
# Every value mirrors star_citizen_analysis.xlsx / data/citations.json exactly. No invented data.
import os
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

os.makedirs("output/figures", exist_ok=True)
plt.rcParams.update({"font.family": "serif", "font.size": 10, "axes.edgecolor": "#666666"})
NAVY = "#1F3864"; STEEL = "#2E5496"; AMBER = "#C55A11"; RED = "#9E2B0E"

def finish(ax):
    ax.grid(axis="y", color="#DDDDDD", linewidth=0.7); ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)

years = list(range(2012, 2027))
cum = [6.2,35,67,102,138,178,211,250,333,412,500,600,700,855,1000]  # $M year-end (2026 = 24 May)

# ---- Figure 1: cumulative crowdfunding ----
fig, ax = plt.subplots(figsize=(6.4, 3.3), dpi=150)
ax.plot(years, [c/1000 for c in cum], marker="o", color=NAVY, linewidth=2, markersize=4)
ax.axhline(1.0, color=AMBER, linestyle="--", linewidth=1)
ax.annotate("$1.0B crossed\n24 May 2026", xy=(2026, 1.0), xytext=(2021.2, 0.78),
            fontsize=8.5, color=AMBER, arrowprops=dict(arrowstyle="->", color=AMBER, lw=1))
ax.set_ylabel("Cumulative funds raised (US$ billion)"); ax.set_xlabel("Year")
ax.set_xticks(range(2012, 2027, 2)); ax.set_ylim(0, 1.1); finish(ax)
fig.tight_layout(); fig.savefig("output/figures/fig1_cumulative.png", bbox_inches="tight"); plt.close(fig)

# ---- Figure 2: annual increment (acceleration) ----
incr_years = list(range(2013, 2026))
incr = [cum[i]-cum[i-1] for i in range(1, 14)]
ann2026 = (1000-855)/4.73*12
fig, ax = plt.subplots(figsize=(6.4, 3.3), dpi=150)
ax.bar(incr_years, incr, color=STEEL, width=0.7)
ax.bar([2026], [ann2026], color=AMBER, width=0.7, hatch="//", edgecolor="white")
ax.annotate("2026\n(annualised\nrun-rate)", xy=(2026, ann2026), xytext=(2026, ann2026+18),
            ha="center", fontsize=7.5, color=AMBER)
ax.set_ylabel("Funds raised in year (US$ million)"); ax.set_xlabel("Year")
ax.set_xticks(range(2013, 2027, 2)); ax.set_ylim(0, max(ann2026, max(incr))*1.18); finish(ax)
fig.tight_layout(); fig.savefig("output/figures/fig2_annual.png", bbox_inches="tight"); plt.close(fig)

# ---- Figure 3: funding-to-baseline multiple (log) ----
labels = ["Full campaign\n($6.2M)", "Kickstarter raised\n($2.1M)", "Kickstarter goal\n($500K)"]
mult = [161.4, 471.8, 2014.0]
fig, ax = plt.subplots(figsize=(6.4, 3.3), dpi=150)
bars = ax.bar(labels, mult, color=[NAVY, STEEL, AMBER], width=0.6)
ax.set_yscale("log"); ax.set_ylabel("Times over the original baseline (log scale)")
for b, m in zip(bars, mult):
    ax.annotate(f"{m:,.0f}×", xy=(b.get_x()+b.get_width()/2, m), xytext=(0, 3),
                textcoords="offset points", ha="center", fontsize=9, fontweight="bold")
ax.set_ylim(1, 5000); finish(ax)
fig.tight_layout(); fig.savefig("output/figures/fig3_multiple.png", bbox_inches="tight"); plt.close(fig)

# ---- Figure 4: schedule slip by deliverable (horizontal) ----
items = ["Full game\n(unshipped)", "Squadron 42\n(unshipped)", "Star Marine\n(shipped late)",
         "Alpha 3.0\n(shipped late)", "Arena Commander\n(shipped late)"]
slips = [138, 113, 18, 12, 6]
colors = [AMBER, AMBER, STEEL, STEEL, STEEL]
fig, ax = plt.subplots(figsize=(6.4, 3.4), dpi=150)
ypos = range(len(items))
ax.barh(list(ypos), slips, color=colors)
ax.set_yticks(list(ypos)); ax.set_yticklabels(items, fontsize=8.5); ax.invert_yaxis()
ax.set_xlabel("Slip in months (delay vs the promised window)")
for i, s in enumerate(slips):
    ax.annotate(f"{s} mo", xy=(s, i), xytext=(4, 0), textcoords="offset points",
                va="center", fontsize=8.5)
ax.grid(axis="x", color="#DDDDDD", linewidth=0.7); ax.set_axisbelow(True)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
ax.set_xlim(0, 160)
fig.tight_layout(); fig.savefig("output/figures/fig4_slip.png", bbox_inches="tight"); plt.close(fig)

# ---- Figure 5: earned value vs actual spend (log) ----
evlabels = ["Planned value\n(BAC, $6.24M)", "Earned value\n(12.4% scope, $0.77M)", "Actual cost\n(raised, $1,007M)"]
evvals = [6.24, 0.774, 1006.99]
fig, ax = plt.subplots(figsize=(6.4, 3.3), dpi=150)
bars = ax.bar(evlabels, evvals, color=[STEEL, NAVY, RED], width=0.6)
ax.set_yscale("log"); ax.set_ylabel("US$ million (log scale)")
for b, v in zip(bars, evvals):
    ax.annotate(f"${v:,.2f}M" if v < 100 else f"${v:,.0f}M",
                xy=(b.get_x()+b.get_width()/2, v), xytext=(0, 3), textcoords="offset points",
                ha="center", fontsize=8.5, fontweight="bold")
ax.set_ylim(0.1, 5000); finish(ax)
fig.tight_layout(); fig.savefig("output/figures/fig5_eva.png", bbox_inches="tight"); plt.close(fig)

# ---- Figure 6: scope-ambition index vs funding milestone (illustrative) ----
sx = [2, 6.2, 65, 250, 500, 1000]   # cumulative funding $M
sy = [20, 28, 40, 55, 65, 75]       # illustrative ambition index
fig, ax = plt.subplots(figsize=(6.4, 3.3), dpi=150)
ax.plot(sx, sy, marker="s", color=NAVY, linewidth=1.5, markersize=5)
ax.set_xscale("log")
ax.set_xlabel("Cumulative funding, US$ million (log scale)")
ax.set_ylabel("Scope-ambition index (illustrative)")
ax.set_ylim(0, 85); finish(ax)
fig.tight_layout(); fig.savefig("output/figures/fig6_scope.png", bbox_inches="tight"); plt.close(fig)

# ---- Figure 7: CIG FY2023 income vs costs vs result ----
flabels = ["Income", "Costs (incl. capex)", "Net result"]
fvals = [143, 163, -20]
fig, ax = plt.subplots(figsize=(6.4, 3.3), dpi=150)
bars = ax.bar(flabels, fvals, color=[STEEL, NAVY, RED], width=0.55)
ax.axhline(0, color="#666666", linewidth=0.8)
ax.set_ylabel("US$ million (FY2023)")
for b, v in zip(bars, fvals):
    ax.annotate(f"${v}M", xy=(b.get_x()+b.get_width()/2, v),
                xytext=(0, 3 if v >= 0 else -12), textcoords="offset points",
                ha="center", fontsize=9, fontweight="bold")
ax.grid(axis="y", color="#DDDDDD", linewidth=0.7); ax.set_axisbelow(True)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
fig.tight_layout(); fig.savefig("output/figures/fig7_financials.png", bbox_inches="tight"); plt.close(fig)

print("Figures written:", sorted(os.listdir("output/figures")))
