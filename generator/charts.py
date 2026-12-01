"""Render chart images for the documents, following the dataviz rules.

Colours come from the validated light-mode reference palette. A single series
uses slot 1 and gets no legend. Two or more series use the fixed categorical
order and get a legend. Gridlines are solid hairlines, there is one y-axis, and
text uses ink colours rather than series colours.
"""
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402

SURFACE = "#fcfcfb"
TEXT_PRIMARY = "#0b0b0b"
TEXT_SECONDARY = "#52514e"
MUTED = "#898781"
GRIDLINE = "#e1e0d9"
BASELINE = "#c3c2b7"
CATEGORICAL = ["#2a78d6", "#eb6834", "#1baf7a", "#eda100"]  # slots 1-4, validated order


def render_chart(spec, path, width_in, height_in):
    """Draw one chart described by spec and save it as a PNG at path."""
    plt.rcParams["font.family"] = ["Segoe UI", "DejaVu Sans"]
    fig, ax = plt.subplots(figsize=(width_in, height_in), dpi=150)
    fig.patch.set_facecolor(SURFACE)
    ax.set_facecolor(SURFACE)
    categories = spec["categories"]
    positions_all = list(range(len(categories)))
    names = list(spec["series"])
    for index, name in enumerate(names):
        colour = CATEGORICAL[index]
        values = spec["series"][name]
        if spec["kind"] == "line":
            ax.plot(positions_all, values, color=colour, linewidth=1.5, label=name,
                    marker="o", markersize=4, markeredgecolor=SURFACE, markeredgewidth=1.0)
            ax.annotate(f"{values[-1]:,}", (positions_all[-1], values[-1]), textcoords="offset points",
                        xytext=(6, 0), va="center", color=TEXT_PRIMARY, fontsize=8)
        else:
            width = 0.8 / len(names)
            positions = [i + index * width - 0.4 + width / 2 for i in positions_all]
            ax.bar(positions, values, width=width * 0.92, color=colour, label=name,
                   edgecolor=SURFACE, linewidth=1.0)
            for x, value in zip(positions, values):
                ax.annotate(f"{value:,}", (x, value), textcoords="offset points",
                            xytext=(0, 3), ha="center", color=TEXT_PRIMARY, fontsize=7)
    ax.set_xticks(positions_all)
    ax.set_xticklabels(categories, color=TEXT_SECONDARY, fontsize=8)
    ax.set_title(spec["title"], loc="left", color=TEXT_PRIMARY, fontsize=10, pad=10)
    ax.set_ylabel(spec["ylabel"], color=TEXT_SECONDARY, fontsize=8)
    ax.tick_params(colors=MUTED, labelsize=8, length=0)
    ax.yaxis.grid(True, color=GRIDLINE, linewidth=0.8)
    ax.set_axisbelow(True)
    for side in ("top", "right", "left"):
        ax.spines[side].set_visible(False)
    ax.spines["bottom"].set_color(BASELINE)
    if len(names) >= 2:
        legend = ax.legend(frameon=False, fontsize=8, loc="upper left", bbox_to_anchor=(0, -0.12),
                           ncol=len(names))
        for text in legend.get_texts():
            text.set_color(TEXT_SECONDARY)
    fig.tight_layout()
    fig.savefig(path, facecolor=SURFACE)
    plt.close(fig)
    return path
