"""Stage 5 - VISUALIZE: one simple bar chart per query result."""
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.ticker import MaxNLocator

from data_analysis import run_all

OUT = Path(__file__).parent / "charts"
ACCENT = "#9E1B32"  # single accent color


def bar(df, x, y, xlabel, ylabel, fname, horizontal=False):
    fig, ax = plt.subplots(figsize=(10, 6))
    if horizontal:
        ax.barh(df[x][::-1], df[y][::-1], color=ACCENT)
    else:
        ax.bar(df[x], df[y], color=ACCENT)
        plt.xticks(rotation=45, ha="right")
    # No chart title: the slide/report heading above each chart already states the question.
    ax.set_xlabel(ylabel if horizontal else xlabel, fontsize=13)
    ax.set_ylabel(xlabel if horizontal else ylabel, fontsize=13)
    ax.tick_params(labelsize=11)
    # Whole-number ticks only (you can't have 12.5 Pokemon)
    (ax.xaxis if horizontal else ax.yaxis).set_major_locator(MaxNLocator(integer=True, steps=[1, 2, 5, 10]))
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    fig.tight_layout()
    fig.savefig(OUT / fname, dpi=150)
    plt.close(fig)


def main():
    OUT.mkdir(exist_ok=True)
    r = list(run_all().values())
    bar(r[0], "type_name", "pokemon_count", "Type", "Pokemon", "q1_type_counts.png")
    bar(r[1], "type_name", "avg_total_stats", "Type", "Avg total stats", "q2_type_stats.png")
    bar(r[2], "name", "total_stats", "Pokemon", "Total base stats", "q3_top10.png", horizontal=True)
    bar(r[3], "ability_name", "pokemon_count", "Ability", "Pokemon", "q4_abilities.png")
    bar(r[4], "category", "avg_total_stats", "Category", "Avg total stats", "q5_dual_vs_single.png")
    print("Charts saved to", OUT)


if __name__ == "__main__":
    main()
