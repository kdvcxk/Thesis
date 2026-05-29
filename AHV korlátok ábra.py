import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import numpy as np

# 2025-ös AHV értékek
min_rente = 1260
max_rente = 2520
lower_bound = min_rente * 12    # 15 120
breakpoint_ = min_rente * 36   # 45 360
upper_bound  = min_rente * 72  # 90 720

# Törésponti járadék
y_break = (74/100 * min_rente) + (13/600 * breakpoint_)  # 1 915.2

def ahv_rente(einkommen):
    if einkommen <= lower_bound:
        return min_rente
    elif einkommen >= upper_bound:
        return max_rente
    elif einkommen <= breakpoint_:
        return (74/100 * min_rente) + (13/600 * einkommen)
    else:
        return (104/100 * min_rente) + (8/600 * einkommen)

fig, ax = plt.subplots(figsize=(9, 6))

# ── Kitöltött területek ──────────────────────────────────────────
gray_light = "#8BC4A9"
gray_mid   = "#8BB6C4"

# Bal alsó téglalap (74/100 × 1260 fix rész)
ax.fill_between(
    [lower_bound, breakpoint_],
    [0, 0],
    [74/100 * min_rente, 74/100 * min_rente],
    color=gray_mid, alpha=0.6, zorder=1
)

# Bal felső trapéz (13/600 × jövedelem változó rész)
ax.fill_between(
    [lower_bound, breakpoint_],
    [74/100 * min_rente, 74/100 * min_rente],
    [ahv_rente(lower_bound), y_break],
    color=gray_light, alpha=0.8, zorder=1
)

# Jobb alsó téglalap (104/100 × 1260 fix rész)
ax.fill_between(
    [breakpoint_, upper_bound],
    [0, 0],
    [104/100 * min_rente, 104/100 * min_rente],
    color=gray_mid, alpha=0.8, zorder=1
)

# Jobb felső trapéz (8/600 × jövedelem változó rész)
ax.fill_between(
    [breakpoint_, upper_bound],
    [104/100 * min_rente, 104/100 * min_rente],
    [y_break, max_rente],
    color=gray_light, alpha=0.6, zorder=1
)

# ── Vonalak ──────────────────────────────────────────────────────
x_line = np.linspace(lower_bound, upper_bound, 300)
y_line = [ahv_rente(x) for x in x_line]

# Minimum vízszintes vonal
ax.hlines(min_rente, 0, lower_bound,
          colors="#444441", linewidths=1.2, linestyles="dashed", zorder=3)

# Maximum vízszintes vonal
ax.hlines(max_rente, 0, upper_bound,
          colors="#444441", linewidths=1.2, linestyles="dashed", zorder=3)

# Fő rentenberechnung vonal
ax.plot(x_line, y_line, color="#2C2C2A", linewidth=2.2, zorder=4)

# Töréspont függőleges pontozott
ax.vlines(breakpoint_, 0, y_break,
          colors="#888780", linewidths=0.9, linestyles="dashed", zorder=3)

# Töréspont vízszintes pontozott
ax.hlines(y_break, 0, breakpoint_,
          colors="#888780", linewidths=0.9, linestyles="dashed", zorder=3)

# ── Feliratok a sávokban ─────────────────────────────────────────
box_kw = dict(boxstyle="round,pad=0.3", facecolor="white", edgecolor="#D3D1C7",
              alpha=0.9, linewidth=0.8)

# Bal felső: 13/600 × Ø-Einkommen
ax.text(30000, 1200,   # ← 1650 helyett
        "$^{13}/_{600}$ × Éves bér",
        ha="center", va="center", fontsize=12, color="#2C2C2A", bbox=box_kw)

# Bal alsó: 74/100 von CHF 1 260
ax.text(30000, 400,
        "$^{74}/_{100}$ × 1 260 CHF",
        ha="center", va="center", fontsize=12, color="#2C2C2A", bbox=box_kw)

# Jobb felső: 8/600 × Ø-Einkommen
ax.text(67000, 1700,   # ← 2100 helyett
        "$^{8}/_{600}$ × Éves bér",
        ha="center", va="center", fontsize=12, color="#2C2C2A", bbox=box_kw)

# Jobb alsó: 104/100 von CHF 1 260
ax.text(67000, 700,
        "$^{104}/_{100}$ × 1 260 CHF",
        ha="center", va="center", fontsize=12, color="#2C2C2A", bbox=box_kw)

# ── Tengelyfeliratok és értékek ───────────────────────────────────
ax.set_xlabel("Átlagos éves bér (CHF)", fontsize=11, color="#444441", labelpad=10)
ax.set_ylabel("Havi járadék (CHF)", fontsize=11, color="#444441", labelpad=10)
ax.set_xlim(0, upper_bound * 1.05)
ax.set_ylim(0, max_rente * 1.12)



# X tengely
ax.set_xticks([lower_bound, breakpoint_, upper_bound])
ax.set_xticklabels(
    [f"{lower_bound:,.0f}.–\n(12 × {min_rente:,.0f}.–)",
     f"{breakpoint_:,.0f}.–\n(36 × {min_rente:,.0f}.–)",
     f"{upper_bound:,.0f}.–"],
    fontsize=10
)

# Y tengely
ax.set_yticks([min_rente, y_break, max_rente])
ax.set_yticklabels(
    [f"{min_rente:,.0f}.–",
     f"{y_break:,.0f}.–",
     f"{max_rente:,.0f}.–"],
    fontsize=10
)

# Y értékek kiemelése
ax.yaxis.get_major_ticks()[0].label1.set_fontweight("bold")
ax.yaxis.get_major_ticks()[-1].label1.set_fontweight("bold")




# ── Tengely stílus ────────────────────────────────────────────────
ax.spines[["top", "right"]].set_visible(False)
ax.spines["left"].set_color("#888780")
ax.spines["bottom"].set_color("#888780")
ax.tick_params(colors="#444441")
ax.grid(False)

# ── Cím ───────────────────────────────────────────────────────────
ax.plot(
    [lower_bound, upper_bound],
    [min_rente, max_rente],
    color="#A6240D", linewidth=1.8, linestyle="-", zorder=3
)




plt.tight_layout()
plt.savefig("ahv_rentenberechnung_2025v2.png", dpi=150, bbox_inches="tight")
plt.show()
print("Ábra mentve: ahv_rentenberechnung_2025.png")