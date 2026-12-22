from pathlib import Path
import math
from openpyxl import load_workbook
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

root = Path(__file__).resolve().parent
with (root / "simulated-specimens.xlsx").open("rb") as src:
    book = load_workbook(src)
if len(book.worksheets) != 6:
    raise ValueError("Expected six sheets")
fig, axes = plt.subplots(3, 2, figsize=(9, 8), sharex=True, sharey=True)
styles = [("Control", "#2056AC", "o"), ("Mix A", "#00836E", "s"),
          ("Mix B", "#CB6013", "^")]
for ax, sheet in zip(axes.flat, book.worksheets):
    rows = [tuple(c.value for c in r) for r in sheet.rows][1:]
    if len(rows) != 25 or any(len(r) != 4 or not all(
            type(v) in (int, float) and math.isfinite(v) for v in r) for r in rows):
        raise ValueError(sheet.title)
    x, *curves = zip(*rows)
    if not (0 <= min(x) <= max(x) <= 12 and
            all(0 <= min(y) <= max(y) <= 920 for y in curves)):
        raise ValueError("Check units and bounds: " + sheet.title)
    for y, (label, color, marker) in zip(curves, styles):
        ax.plot(x, y, color=color, label=label, marker=marker, markevery=4,
                markersize=4, markerfacecolor="white", linewidth=1.7)
    ax.set(xlim=(0, 12), ylim=(0, 920), xticks=(0, 4, 8, 12),
           yticks=(0, 300, 600, 900), title=sheet.title[-3:])
    ax.grid(axis="y", alpha=0.25)
    peak = max(curves[2])
    print(sheet.title, peak, x[curves[2].index(peak)], curves[2][-1])
axes[0, 0].legend(ncol=3, loc="lower center", bbox_to_anchor=(1.1, 1.18))
fig.text(0.5, 0.025, "Axial strain (%)", ha="center")
fig.text(0.012, 0.5, "Deviator stress (kPa)", rotation=90, va="center")
fig.text(0.98, 0.97, "SIMULATED DATA", ha="right", color="#536975")
fig.subplots_adjust(left=0.09, right=0.98, top=0.89, bottom=0.09, hspace=0.32)
with (root / "comparison.png").open("xb") as out:
    fig.savefig(out, format="png", dpi=180)
plt.close(fig)
