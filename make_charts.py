"""Generate payoff charts for Slide 12 of the Hedgepoint business case deck."""
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager
import numpy as np
import os

# ---- Hedgepoint palette ----
ORANGE = "#E37A1F"
ORANGE_DEEP = "#B85F14"
BLACK = "#0A0A0A"
GRAY1 = "#F5F5F5"
GRAY2 = "#8C8C8C"
GREEN = "#4CB889"
RED = "#E85D4A"
BLUE = "#3D7FCC"
WHITE = "#FFFFFF"

plt.rcParams["font.family"] = "DejaVu Sans"
plt.rcParams["axes.edgecolor"] = GRAY2
plt.rcParams["axes.linewidth"] = 0.8

OUT = "/projects/sandbox/assets"
os.makedirs(OUT, exist_ok=True)

# ---------------------------------------------------------------------------
# Structure parameters (illustrative)
# ---------------------------------------------------------------------------
PUT_STRIKE = 152.0
PUT_PREMIUM = 3.0
ACC_FLOOR = 140.0
ACC_BASE = 160.0
ACC_ENH = 176.0


def leg_a(P):
    # Put on 50% notional: floor at strike when P<strike, else P - premium
    return np.where(P < PUT_STRIKE, PUT_STRIKE, P - PUT_PREMIUM)


def leg_b(P):
    # Accumulator with floor
    out = np.where(P < ACC_FLOOR, ACC_FLOOR,
                   np.where(P <= ACC_ENH, ACC_BASE, ACC_ENH))
    return out.astype(float)


def blended(P):
    return 0.5 * leg_a(P) + 0.5 * leg_b(P)


# ---------------------------------------------------------------------------
# CHART 1 - Payoff profile: Blended vs Unhedged vs Short Futures
# ---------------------------------------------------------------------------
P = np.linspace(100, 240, 400)
fig, ax = plt.subplots(figsize=(9.2, 5.4), dpi=200)

unhedged = P
futures = np.full_like(P, ACC_BASE)
bld = blended(P)

ax.plot(P, unhedged, color=GRAY2, lw=2.0, ls="--", label="Unhedged (spot)")
ax.plot(P, futures, color=RED, lw=1.8, ls=":", label="Short futures (160c fixed)")
ax.plot(P, bld, color=ORANGE, lw=3.4, label="Blended hedge (Put + Accumulator)")

# shade the protection zone (blended above unhedged)
ax.fill_between(P, bld, unhedged, where=(bld >= unhedged),
                color=GREEN, alpha=0.12, interpolate=True)
ax.fill_between(P, bld, unhedged, where=(bld < unhedged),
                color=RED, alpha=0.10, interpolate=True)

# markers / annotations
ax.axvline(PUT_STRIKE, color=BLACK, lw=0.7, alpha=0.35)
ax.annotate("Put exercised\n(floor holds)", xy=(120, blended(np.array([120]))[0]),
            xytext=(104, 178), fontsize=9, color=BLACK,
            arrowprops=dict(arrowstyle="->", color=BLACK, lw=0.8))
ax.annotate("Enhancement\nactivates", xy=(190, blended(np.array([190]))[0]),
            xytext=(196, 150), fontsize=9, color=ORANGE_DEEP,
            arrowprops=dict(arrowstyle="->", color=ORANGE_DEEP, lw=0.8))

ax.set_xlabel("Market price at settlement (c/lb)", fontsize=10, color=BLACK)
ax.set_ylabel("Client realized price (c/lb)", fontsize=10, color=BLACK)
ax.set_xlim(100, 240)
ax.set_ylim(100, 240)
ax.grid(True, color=GRAY1, lw=1)
ax.set_axisbelow(True)
ax.tick_params(colors=GRAY2, labelsize=9)
for spine in ["top", "right"]:
    ax.spines[spine].set_visible(False)
leg = ax.legend(loc="upper left", fontsize=9, frameon=False)
ax.set_title("Payoff Profile - Realized Price vs Market Price",
             fontsize=12, color=BLACK, weight="bold", loc="left", pad=10)
fig.tight_layout()
fig.savefig(f"{OUT}/payoff_profile.png", dpi=200, facecolor=WHITE)
plt.close(fig)

# ---------------------------------------------------------------------------
# CHART 2 - Expected price & variance by scenario
# ---------------------------------------------------------------------------
scenarios = ["Bearish\n(30%)", "Base\n(50%)", "Bullish\n(20%)"]
blended_vals = [149, 158, 185]
unhedged_vals = [135, 160, 200]
x = np.arange(len(scenarios))
w = 0.38

fig, ax = plt.subplots(figsize=(9.2, 5.4), dpi=200)
b1 = ax.bar(x - w/2, blended_vals, w, color=ORANGE, label="Blended hedge")
b2 = ax.bar(x + w/2, unhedged_vals, w, color=GRAY2, label="Unhedged")

for bars in (b1, b2):
    for rect in bars:
        h = rect.get_height()
        ax.annotate(f"{int(h)}c", xy=(rect.get_x() + rect.get_width()/2, h),
                    xytext=(0, 4), textcoords="offset points",
                    ha="center", fontsize=9, color=BLACK, weight="bold")

ax.set_ylabel("Realized price (c/lb)", fontsize=10, color=BLACK)
ax.set_xticks(x)
ax.set_xticklabels(scenarios, fontsize=10, color=BLACK)
ax.set_ylim(0, 230)
ax.grid(True, axis="y", color=GRAY1, lw=1)
ax.set_axisbelow(True)
ax.tick_params(colors=GRAY2, labelsize=9)
for spine in ["top", "right"]:
    ax.spines[spine].set_visible(False)
ax.legend(loc="upper left", fontsize=9, frameon=False)
ax.set_title("Realized Price by Scenario  |  E[blended]=160.7c  E[unhedged]=160.5c",
             fontsize=11.5, color=BLACK, weight="bold", loc="left", pad=10)
fig.tight_layout()
fig.savefig(f"{OUT}/scenario_bars.png", dpi=200, facecolor=WHITE)
plt.close(fig)

# ---------------------------------------------------------------------------
# CHART 3 - Market probability distribution (Slide 5)
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.2, 2.6), dpi=200)
labels = ["Sideways / mild fall (50%)", "Sharp fall (30%)", "El Nino rally (20%)"]
vals = [50, 30, 20]
colors = [GRAY2, RED, ORANGE]
y = np.arange(len(labels))
ax.barh(y, vals, color=colors, height=0.55)
for i, v in enumerate(vals):
    ax.annotate(f"{v}%", xy=(v, i), xytext=(6, 0), textcoords="offset points",
                va="center", fontsize=10, color=BLACK, weight="bold")
ax.set_yticks(y)
ax.set_yticklabels(labels, fontsize=10, color=BLACK)
ax.invert_yaxis()
ax.set_xlim(0, 60)
ax.set_xlabel("Estimated probability - 6M forward", fontsize=9, color=GRAY2)
for spine in ["top", "right", "left"]:
    ax.spines[spine].set_visible(False)
ax.tick_params(colors=GRAY2, labelsize=9, left=False)
ax.grid(True, axis="x", color=GRAY1, lw=1)
ax.set_axisbelow(True)
fig.tight_layout()
fig.savefig(f"{OUT}/prob_dist.png", dpi=200, facecolor=WHITE)
plt.close(fig)

# ---------------------------------------------------------------------------
# CHART 4 - El Nino probability (Slide 7)
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(4.6, 4.6), dpi=200)
agencies = ["NOAA", "IRI"]
probs = [97, 98]
bars = ax.bar(agencies, probs, color=[ORANGE, ORANGE_DEEP], width=0.5)
for rect, p in zip(bars, probs):
    ax.annotate(f"{p}%", xy=(rect.get_x()+rect.get_width()/2, p),
                xytext=(0, 4), textcoords="offset points", ha="center",
                fontsize=16, color=BLACK, weight="bold")
ax.set_ylim(0, 110)
ax.set_ylabel("El Nino probability (Q3 2026)", fontsize=10, color=BLACK)
for spine in ["top", "right"]:
    ax.spines[spine].set_visible(False)
ax.tick_params(colors=GRAY2, labelsize=11)
ax.grid(True, axis="y", color=GRAY1, lw=1)
ax.set_axisbelow(True)
fig.tight_layout()
fig.savefig(f"{OUT}/elnino.png", dpi=200, facecolor=WHITE)
plt.close(fig)

# ---------------------------------------------------------------------------
# CHART 5 - Implied vs realized vol (Slide 9)
# ---------------------------------------------------------------------------
months = np.arange(12)
np.random.seed(7)
implied = 30 + 6*np.sin(months/2.0) + np.array([0,1,2,4,6,5,7,6,4,3,2,1])
realized = 26 + 3*np.sin(months/2.3) + np.array([0,0.5,1,1.5,2,1.5,2,1.8,1,0.8,0.5,0.3])
median = np.full_like(months, 30.0, dtype=float)

fig, ax = plt.subplots(figsize=(6.4, 4.4), dpi=200)
ax.plot(months, implied, color=ORANGE, lw=3, label="Implied vol")
ax.plot(months, realized, color=BLUE, lw=2, label="Realized vol")
ax.plot(months, median, color=GRAY2, lw=1.4, ls="--", label="1Y median")
ax.fill_between(months, implied, median, where=(implied>=median),
                color=ORANGE, alpha=0.12)
ax.set_xlabel("Months", fontsize=10, color=BLACK)
ax.set_ylabel("Volatility (%)", fontsize=10, color=BLACK)
ax.set_ylim(20, 45)
for spine in ["top", "right"]:
    ax.spines[spine].set_visible(False)
ax.tick_params(colors=GRAY2, labelsize=9)
ax.grid(True, color=GRAY1, lw=1)
ax.set_axisbelow(True)
ax.legend(loc="upper left", fontsize=9, frameon=False)
ax.set_title("Implied vol elevated vs 1Y median", fontsize=11,
             color=BLACK, weight="bold", loc="left", pad=8)
fig.tight_layout()
fig.savefig(f"{OUT}/vol.png", dpi=200, facecolor=WHITE)
plt.close(fig)

# ---------------------------------------------------------------------------
# CHART 6 - Price / technical chart (Slide 6 & 8)
# ---------------------------------------------------------------------------
t = np.linspace(0, 12, 260)
price = 235 - 6.5*t + 12*np.sin(t*1.1) + 6*np.sin(t*2.7)
price = np.clip(price, 150, 260)
ma = np.convolve(price, np.ones(30)/30, mode="same")

fig, ax = plt.subplots(figsize=(6.6, 4.4), dpi=200)
ax.plot(t, price, color=ORANGE, lw=2.4, label="KC Arabica price")
ax.plot(t, ma, color=GRAY2, lw=1.6, ls="--", label="Moving avg")
ax.axhspan(150, 160, color=GREEN, alpha=0.12)
ax.annotate("Multi-year support\n(tested 2024-25)", xy=(9, 156),
            xytext=(5.2, 200), fontsize=9, color=BLACK,
            arrowprops=dict(arrowstyle="->", color=BLACK, lw=0.8))
ax.set_xlabel("Timeline (Q1'26 -> Q3'26)", fontsize=10, color=BLACK)
ax.set_ylabel("c/lb", fontsize=10, color=BLACK)
ax.set_ylim(140, 265)
for spine in ["top", "right"]:
    ax.spines[spine].set_visible(False)
ax.tick_params(colors=GRAY2, labelsize=9)
ax.grid(True, color=GRAY1, lw=1)
ax.set_axisbelow(True)
ax.legend(loc="upper right", fontsize=9, frameon=False)
ax.set_title("Downtrend decelerating near structural support", fontsize=10.5,
             color=BLACK, weight="bold", loc="left", pad=8)
fig.tight_layout()
fig.savefig(f"{OUT}/price_chart.png", dpi=200, facecolor=WHITE)
plt.close(fig)

# print exact payoff table for verification
print("P     LegA   LegB   Blended  Unhedged  Delta")
for p in [100,120,135,140,152,160,176,200,220,240]:
    pa = leg_a(np.array([float(p)]))[0]
    pb = leg_b(np.array([float(p)]))[0]
    bl = 0.5*pa+0.5*pb
    print(f"{p:5d} {pa:6.1f} {pb:6.1f} {bl:8.1f} {p:9d} {bl-p:+7.1f}")

print("\nCharts written to", OUT)
print(os.listdir(OUT))
