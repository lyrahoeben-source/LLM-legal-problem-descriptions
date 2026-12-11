"""Box plots of Proportion Unique (final, post-discussion data) in the style of the V3 figures
(MATLAB-like: blue/green/orange boxes, light fill, black whiskers, open-circle outliers, dashed group separators).
Output: Analysis/figuren_definitief/boxplot_graph1_words_model.png, boxplot_graph2_words_detail.png,
        boxplot_graph3_domain_model.png  (1493 x 1150 px, same as the V3 images)."""
from pathlib import Path

import matplotlib
import pandas as pd
from matplotlib.patches import Patch

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]  # package root
AN = ROOT / "derived"
OUT = ROOT / "results" / "figures"
OUT.mkdir(exist_ok=True)
DV = "Proportie_uniek_definitief"
df = pd.read_csv(AN / "Feitentelling_Paper1_per_document.csv", encoding="utf-8-sig")

BLUE, GREEN, ORANGE = "#0072BD", "#77AC30", "#D95319"
plt.rcParams.update({"font.family": "Arial", "font.size": 13})


def boxfig(groups, series, colors, labels, fname, legend_labels):
    """groups: list of (group_value, group_label); series: list of series values (within group)."""
    fig, ax = plt.subplots(figsize=(1493 / 300, 1150 / 300), dpi=300)
    n = len(series)
    width = 0.8 / n
    for gi, (gval, _) in enumerate(groups):
        for si, (scol, sval) in enumerate(series):
            data = df[(df[groups_col] == gval) & (df[scol] == sval)][DV]
            pos = gi + (si - (n - 1) / 2) * (width + 0.06)
            c = colors[si]
            bp = ax.boxplot(data, positions=[pos], widths=width, patch_artist=True, whis=1.5,
                       boxprops=dict(facecolor=matplotlib.colors.to_rgba(c, 0.2), edgecolor=c, linewidth=1.3),
                       medianprops=dict(color=c, linewidth=1.3),
                       whiskerprops=dict(color="#222222", linewidth=1.3),
                       capprops=dict(color="#222222", linewidth=1.3),
                       flierprops=dict(marker="o", markerfacecolor="none", markeredgecolor=c, markersize=6,
                                       markeredgewidth=1.3))
            for art in bp["fliers"] + bp["caps"] + bp["whiskers"] + bp["boxes"]:
                art.set_clip_on(False)  # outliers/boxes exactly at 1.0 are not cut off
    for gi in range(1, len(groups)):
        ax.axvline(gi - 0.5, color="#bbbbbb", linestyle=(0, (3, 3)), linewidth=0.7)
    ax.set_xticks(range(len(groups)), [g[1] for g in groups])
    ax.set_xlim(-0.5, len(groups) - 0.5)
    ax.set_ylim(0, 1)
    ax.set_yticks([0, 0.2, 0.4, 0.6, 0.8, 1], ["0", "0.2", "0.4", "0.6", "0.8", "1"])
    ax.set_ylabel("Fraction of unique facts mentioned")
    for s in ("top", "right"):
        ax.spines[s].set_visible(False)
    ax.legend(handles=[Patch(facecolor=matplotlib.colors.to_rgba(c, 0.2), edgecolor=c, linewidth=1.5, label=l)
                       for c, l in zip(colors, legend_labels)],
              loc="lower right", frameon=True, edgecolor="#222222", fancybox=False, fontsize=12,
              framealpha=1).set_zorder(10)
    fig.tight_layout(pad=0.3)
    fig.savefig(OUT / fname, dpi=300)
    plt.close(fig)


groups_col = "Woorden"
boxfig([(50, "50 words"), (150, "150 words"), (250, "250 words")],
       [("Model", "GPT"), ("Model", "DeepSeek"), ("Model", "Gemini")], [BLUE, GREEN, ORANGE], None,
       "boxplot_graph1_words_model.png", ["ChatGPT", "Deepseek", "Gemini"])
boxfig([(50, "50 words"), (150, "150 words"), (250, "250 words")],
       [("Detail", "d1"), ("Detail", "d2")], [BLUE, GREEN], None,
       "boxplot_graph2_words_detail.png", ["d1", "d2"])
groups_col = "Rechtsgebied"
boxfig([("Arbeidsrecht", "Employment law"), ("Consumentenrecht", "Consumer law"), ("Huurrecht", "Rental law")],
       [("Model", "GPT"), ("Model", "DeepSeek"), ("Model", "Gemini")], [BLUE, GREEN, ORANGE], None,
       "boxplot_graph3_domain_model.png", ["ChatGPT", "Deepseek", "Gemini"])
print("ok")
