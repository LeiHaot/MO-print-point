"""Render the PowerPoint base directly from data and fixed tick coordinates."""

from pathlib import Path

import matplotlib as mpl
from matplotlib import font_manager
from matplotlib.figure import Figure
from matplotlib.ticker import FixedFormatter, FixedLocator


def tick_strings(ticks):
    # Use the shortest precision that faithfully distinguishes neighboring ticks.
    step = ticks[1] - ticks[0]
    extent = max(abs(ticks[0]), abs(ticks[-1]))
    if 1e-4 <= extent < 1e7:
        for decimals in range(16):
            labels = [format(t, f".{decimals}f") for t in ticks]
            if all(abs(float(s) - t) <= abs(step) * 1e-7 for s, t in zip(labels, ticks)):
                return [s.replace("-", "−") for s in labels]
    for precision in range(3, 18):
        labels = [format(t, f".{precision}g") for t in ticks]
        if len(set(labels)) == len(ticks) and all(
            abs(float(label) - t) <= abs(step) * 1e-7 for label, t in zip(labels, ticks)
        ):
            return [s.replace("-", "−") for s in labels]
    raise ValueError("The selected tick numbers need a different unit for display.")


def write_base(panel, path):
    path = Path(path)
    font = font_manager.FontProperties(family="Times New Roman", size=18)
    font_manager.findfont(font, fallback_to_default=False)
    with mpl.rc_context({"svg.fonttype": "path", "path.simplify": False,
                         "savefig.bbox": None, "axes.unicode_minus": True}):
        fig = Figure(figsize=(10, 500 / 72), facecolor="white")
        ax = fig.add_axes([.15, .19, .80, .76])
        for s in panel["series"]:
            ax.plot(panel["x"], s["y"], color=s["color"], linewidth=2.0, solid_capstyle="butt")
        for name, axis in (("x", ax.xaxis), ("y", ax.yaxis)):
            settings = panel[name + "axis"]
            ticks = settings["ticks"]
            axis.set_major_locator(FixedLocator(ticks))
            axis.set_major_formatter(FixedFormatter(tick_strings(ticks)))
        ax.set_xlim(panel["xaxis"]["limits"])
        ax.set_ylim(panel["yaxis"]["limits"])
        for spine in ax.spines.values():
            spine.set_linewidth(1.0)
        ax.tick_params(axis="both", which="major", direction="in", top=True,
                       right=True, length=5, width=1, pad=6)
        for label in [*ax.get_xticklabels(), *ax.get_yticklabels()]:
            label.set_fontproperties(font)
        fig.savefig(path, format="svg")
        # Office also accepts a preview for clients which cannot display SVG.
        fig.savefig(path.with_suffix(".png"), format="png", dpi=160)
        fig.clear()
    return path
