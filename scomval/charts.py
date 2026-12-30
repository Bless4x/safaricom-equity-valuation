"""Static PNG charts for the research note and README (matplotlib, single accent hue)."""
from __future__ import annotations

from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402

from . import data  # noqa: E402

ACCENT = "#0F5C55"
ACCENT_SOFT = "#8DBDB6"
INK = "#1B2624"
MUTED = "#56615E"
GRID = "#DDE3E1"

plt.rcParams.update({
    "font.family": "DejaVu Sans", "font.size": 9, "axes.edgecolor": GRID, "axes.labelcolor": MUTED,
    "xtick.color": MUTED, "ytick.color": MUTED, "axes.spines.top": False, "axes.spines.right": False,
    "svg.hashsalt": "scomval", "pdf.fonttype": 42,
})


def football_field(res: dict, path: Path) -> Path:
    ff = res["football_field"]
    price = res["bridge"]["share_price"]
    tp = res["bridge"]["target_price"]
    fig, ax = plt.subplots(figsize=(7.2, 3.4), dpi=200)
    labels = [r["label"] for r in ff]
    y = list(range(len(ff)))[::-1]
    for yi, r in zip(y, ff):
        ax.barh(yi, r["high"] - r["low"], left=r["low"], height=0.5, color=ACCENT, edgecolor="white", linewidth=1)
        ax.plot([r["mark"], r["mark"]], [yi - 0.3, yi + 0.3], color=INK, linewidth=2)
        ax.text(r["low"] - 0.4, yi, f"{r['low']:.1f}", va="center", ha="right", fontsize=8, color=INK)
        ax.text(r["high"] + 0.4, yi, f"{r['high']:.1f}", va="center", ha="left", fontsize=8, color=INK)
    ax.axvline(price, color=MUTED, linestyle="--", linewidth=1.2)
    ax.axvline(tp, color=INK, linestyle="-", linewidth=1.2)
    top = len(ff) - 0.45
    ax.text(price + 0.3, top, f"Price {price:.2f}", color=MUTED, fontsize=8, va="bottom", ha="left")
    ax.text(tp - 0.3, top, f"Target {tp:.2f}", color=INK, fontsize=8, va="bottom", ha="right", fontweight="bold")
    ax.set_yticks(y)
    ax.set_yticklabels(labels)
    ax.set_xlabel("KES per share (black tick = point estimate)")
    lo = min(r["low"] for r in ff)
    hi = max(r["high"] for r in ff)
    ax.set_xlim(lo - 4, hi + 4)
    ax.set_ylim(-0.6, len(ff) - 0.1)
    ax.grid(axis="x", color=GRID, linewidth=0.6)
    ax.set_axisbelow(True)
    fig.tight_layout()
    fig.savefig(path, metadata={"Software": None})
    plt.close(fig)
    return path


def kenya_profile(res: dict, path: Path) -> Path:
    """Two panels (no dual axis): Kenya revenue (actual vs forecast) and Kenya EBIT margin."""
    years = data.HIST_YEARS
    rev_a = [data.segment(y, "kenya", "total_revenue") / 1000 for y in years]
    mar_a = [data.segment(y, "kenya", "ebit") / data.segment(y, "kenya", "total_revenue") for y in years]
    rows = res["kenya_dcf"]["rows"]
    rev_f = [r["revenue"] / 1000 for r in rows]
    mar_f = [r["ebit_margin"] for r in rows]
    lab = [y.replace("FY20", "FY") for y in years] + [r["year"].replace("FY20", "FY") + "E" for r in rows]
    fig, (a1, a2) = plt.subplots(1, 2, figsize=(7.2, 2.6), dpi=200)
    x = range(len(lab))
    a1.bar(x[:5], rev_a, color=ACCENT, width=0.7)
    a1.bar(x[5:], rev_f, color=ACCENT_SOFT, width=0.7)
    a1.set_title("Kenya revenue, KES bn", fontsize=9, color=INK, loc="left")
    a1.set_xticks(list(x)); a1.set_xticklabels(lab, rotation=45, fontsize=7)
    a1.text(4.6, rev_f[-1] * 0.97, "forecast", fontsize=7, color=MUTED)
    a2.plot(list(x)[:5], [m * 100 for m in mar_a], color=ACCENT, linewidth=2, marker="o", markersize=4)
    a2.plot(list(x)[4:], [mar_a[-1] * 100] + [m * 100 for m in mar_f], color=ACCENT_SOFT, linewidth=2, linestyle="--", marker="o", markersize=4)
    a2.set_title("Kenya EBIT margin, %", fontsize=9, color=INK, loc="left")
    a2.set_xticks(list(x)); a2.set_xticklabels(lab, rotation=45, fontsize=7)
    a2.set_ylim(30, 50)
    for a in (a1, a2):
        a.grid(axis="y", color=GRID, linewidth=0.6); a.set_axisbelow(True)
    fig.tight_layout()
    fig.savefig(path, metadata={"Software": None})
    plt.close(fig)
    return path
