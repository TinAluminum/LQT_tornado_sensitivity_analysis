from project_paths import result_path
import pandas as pd
import matplotlib.pyplot as plt
from pathlib import Path
from matplotlib.ticker import FuncFormatter


def safe_icer(cost, qaly):
    if qaly is None or abs(qaly) < 1e-9:
        return None
    return cost / qaly


def plot_tornado_from_one_way_excel(
    input_excel="one_way_sensitivity_results.xlsx",
    output_image="tornado_plot.png",
    top_n=None,
    exclude_parameters=None
):
    file_path = result_path(input_excel)

    # Read the two sheets
    cost_df = pd.read_excel(file_path, sheet_name="Incremental Cost")
    qaly_df = pd.read_excel(file_path, sheet_name="Incremental QALY")
    input_df = pd.read_excel(file_path, sheet_name="Input Parameters")
    results = []

    for i in range(len(cost_df)):
        parameter = cost_df.loc[i, "Parameter"]

        cost_min = cost_df.loc[i, "Min"]
        cost_mean = cost_df.loc[i, "Mean"]
        cost_max = cost_df.loc[i, "Max"]

        qaly_min = qaly_df.loc[i, "Min"]
        qaly_mean = qaly_df.loc[i, "Mean"]
        qaly_max = qaly_df.loc[i, "Max"]

        icer_min = safe_icer(cost_min, qaly_min)
        icer_mean = safe_icer(cost_mean, qaly_mean)
        icer_max = safe_icer(cost_max, qaly_max)

        if icer_min is None or icer_mean is None or icer_max is None:
            continue

        low = min(icer_min, icer_max)
        high = max(icer_min, icer_max)

        results.append({
            "Parameter": parameter,
            "ICER Min": icer_min,
            "ICER Mean": icer_mean,
            "ICER Max": icer_max,
            "Low": low,
            "High": high,
            "Range": high - low
        })

    tornado_df = pd.DataFrame(results)

    if exclude_parameters is not None:
        tornado_df = tornado_df[
            ~tornado_df["Parameter"].isin(exclude_parameters)
        ]

    # Sort biggest effect first
    tornado_df = tornado_df.sort_values("Range", ascending=True)

    if top_n is not None:
        tornado_df = tornado_df.tail(top_n)

    # ==========================================
    # PLOT + TABLE
    # ==========================================

    def human_format(x, pos):
        if abs(x) >= 1_000_000:
            return f"{x / 1_000_000:.1f}M"
        elif abs(x) >= 1_000:
            return f"{x / 1_000:.0f}K"
        else:
            return f"{x:.0f}"

    fig, (ax_plot, ax_table) = plt.subplots(
        1,
        2,
        figsize=(18, 8),
        gridspec_kw={"width_ratios": [3, 1.6]}
    )

    y_positions = range(len(tornado_df))

    mean_icers = tornado_df["ICER Mean"]
    lows = tornado_df["Low"]
    highs = tornado_df["High"]

    # LEFT SIDE
    ax_plot.barh(
        y_positions,
        mean_icers - lows,
        left=lows,
        color="blue",
        label="Lower ICER side"
    )

    # RIGHT SIDE
    ax_plot.barh(
        y_positions,
        highs - mean_icers,
        left=mean_icers,
        color="red",
        label="Higher ICER side"
    )

    base_case_icer = tornado_df["ICER Mean"].mean()

    ax_plot.axvline(
        base_case_icer,
        linestyle="--",
        color="black",
        linewidth=2,
        label="Mean ICER reference"
    )

    ax_plot.grid(axis="x", linestyle="--", alpha=0.7)

    ax_plot.set_yticks(list(y_positions))
    ax_plot.set_yticklabels(tornado_df["Parameter"])


    ax_plot.set_xlabel("ICER = Incremental Cost / Incremental QALY")
    ax_plot.set_title("One-Way Sensitivity Analysis Tornado Plot")

    ax_plot.xaxis.set_major_formatter(
        FuncFormatter(human_format)
    )

    ax_plot.legend()

    # ==========================================
    # TABLE: INPUT PARAMETER VALUES
    # ORIGINAL EXCEL ORDER
    # ==========================================

    ax_table.axis("off")

    table_df = input_df[
        ["Parameter", "Min Input", "Mean Input", "Max Input"]
    ].copy()

    table_values = table_df[
        ["Min Input", "Mean Input", "Max Input"]
    ].round(4)

    table = ax_table.table(
        cellText=table_values.values,
        colLabels=["Min", "Mean", "Max"],
        rowLabels=table_df["Parameter"],
        loc="center",
        cellLoc="center"
    )

    table.auto_set_font_size(False)
    table.set_fontsize(8)
    table.scale(1.2, 1.4)

    ax_table.set_title("Input Values", pad=20)

    # ==========================================
    # MEAN REFERENCE LINE
    # ==========================================

    base_case_icer = tornado_df["ICER Mean"].mean()

    # ==========================================
    # ADD VERTICAL GRID LINES
    # ==========================================

    ax_plot.grid(
        axis="x",
        linestyle="--",
        alpha=0.7
    )

    # ==========================================
    # LABELS
    # ==========================================

    plt.yticks(
        y_positions,
        tornado_df["Parameter"]
    )

    plt.xlabel("ICER = Incremental Cost / Incremental QALY")

    plt.title("One-Way Sensitivity Analysis Tornado Plot")

    # ==========================================
    # LEGEND
    # ==========================================

    plt.legend()

    # ==========================================
    # LAYOUT
    # ==========================================

    plt.tight_layout()

    output_path = result_path(output_image)
    plt.savefig(output_path, dpi=300)

    print(f"Tornado plot saved to: {output_path}")

    plt.show(block=True)


plot_tornado_from_one_way_excel(
    input_excel="261008aDR1percent_one_way_sensitivity_results.xlsx",
    output_image="261008_tornado_full_with_table.png",
    top_n=17,
    exclude_parameters=None
)