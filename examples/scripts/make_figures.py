"""Figures and fitted values for the example reports (simulated data, fixed seed).

    python make_figures.py      # writes ../figures/decay.png (Chinese), decay_en.png (English), fit.txt
"""
from pathlib import Path

import matplotlib
import numpy as np

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402

OUT = Path(__file__).resolve().parent.parent / "figures"
# Latin text in Arial/DejaVu, Chinese falls back to a CJK font (matplotlib >= 3.6)
plt.rcParams.update({"font.family": ["Arial", "DejaVu Sans", "SimHei", "Noto Sans CJK SC", "Microsoft YaHei"],
                     "font.size": 9, "axes.unicode_minus": False})
# name: (ΔT0 °C, L m, colour, label position)
PARKS = {"大型公园（12 ha）": (2.4, 180.0, "#1f77b4", (215, 1.05)),
         "小型公园（2 ha）": (1.1, 70.0, "#d62728", (75, 0.55))}
LABELS = {"zh": ("decay.png", "距公园边界距离 / m", "降温幅度 ΔT / °C", ["大型公园（12 ha）", "小型公园（2 ha）"]),
          "en": ("decay_en.png", "Distance from park boundary / m", "Cooling ΔT / °C",
                 ["Large park (12 ha)", "Small park (2 ha)"])}


def fit(x, y):
    """ΔT = a·exp(−x/L): grid search over L, least squares for a."""
    best = None
    for L in np.arange(10, 600, 1.0):
        e = np.exp(-x / L)
        a = e @ y / (e @ e)
        r = np.sum((y - a * e) ** 2)
        if best is None or r < best[2]:
            best = (a, L, r)
    return best[:2]


def main():
    rng = np.random.default_rng(7)
    x = np.arange(0, 501, 20.0)
    series, lines = [], []
    for name, (a0, L0, c, pos) in PARKS.items():
        y = a0 * np.exp(-x / L0) + rng.normal(0, 0.15, x.size)
        a, L = fit(x, y)
        boot = np.array([fit(x, a * np.exp(-x / L) + rng.choice(y - a * np.exp(-x / L), x.size))
                         for _ in range(300)])
        lo, hi = np.percentile(boot, [2.5, 97.5], axis=0)
        series.append((y, a, L, c, pos))
        lines.append(f"{name}\tdT0 {a:.2f} [{lo[0]:.2f}, {hi[0]:.2f}] C\tL {L:.0f} [{lo[1]:.0f}, {hi[1]:.0f}] m")
    OUT.mkdir(exist_ok=True)
    xs = np.linspace(0, 500, 200)
    for fname, xlabel, ylabel, names in LABELS.values():  # same data, labels in the report's language
        fig, ax = plt.subplots(figsize=(5.5, 3.2), dpi=300)
        for (y, a, L, c, (tx, ty)), name in zip(series, names):
            ax.plot(x, y, "o", ms=3.5, color=c, mfc="white", mew=1)
            ax.plot(xs, a * np.exp(-xs / L), color=c, lw=1.4)
            ax.text(tx, ty, name, color=c, ha="left", va="bottom")
        ax.axhline(0, color="0.6", lw=0.6)
        ax.set_xlabel(xlabel)
        ax.set_ylabel(ylabel)
        ax.set_xlim(-10, 510)
        for side in ("top", "right"):
            ax.spines[side].set_visible(False)
        fig.tight_layout()
        fig.savefig(OUT / fname)
        plt.close(fig)
    (OUT / "fit.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print("\n".join(lines))


if __name__ == "__main__":
    main()
