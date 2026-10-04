from project_paths import result_path
import pandas as pd
import matplotlib.pyplot as plt


parameter_names = [
    "Genetic testing cost-Proband",
    "Family variant testing",
    "Beta Balocker",
    "ICD implant",
    "ICD follow-up",
    "Discount Rate",
    "Relative per Proband",
    "Gene positivity rate",
    "Gene false positive rate",
    "Pretest Probability-Relative",
    "Minor symptom rate",
    "Major symptom rate",
    "Death Rate LQTS Baseline",
    "Beta Blocker Effectiveness",
    "ICD Effectiveness",
    "QALY-Beta block",
    "QALY-ICD",
]

manual_values = [
    [121818.4272, 125667.0253, 141061.418],
    [117969.829, 125667.0253, 131439.9226],
    [121951.8781, 125667.0253, 125729.9939],
    [107054.5821, 125667.0253, 184606.429],
    [117501.2311, 125667.0253, 144720.5453],
    [131985.3796, 125667.0253, 119929.8915],
    [171850.2035, 125667.0253, 116430.3897],
    [133845.2965, 125667.0253, 120214.8446],
    [113835.3764, 125667.0253, 140510.9075],
    [193545.6224, 125667.0253, 99136.58987],
    [125667.0253, 125667.0253, 125667.0253],
    [138470.4489, 125667.0253, 115937.3816],
    [264470.5423, 125667.0253, 83950.82436],
    [204657.873, 125667.0253, 65479.93582],
    [164448.9811, 125667.0253, 113434.6885],
    [11597119.05, 125667.0253, 50595.76525],
    [-120838.3277, 125667.0253, 83223.74696],
]


def plot_manual_tornado(
    parameter_names,
    manual_values,
    output_image="manual_tornado_plot.png",
    top_n=None
):

    # ==========================================
    # CREATE DATAFRAME
    # ==========================================

    df = pd.DataFrame(
        manual_values,
        columns=["Min", "Mean", "Max"]
    )

    df.insert(0, "Parameter", parameter_names)

    # ==========================================
    # CALCULATE LOW/HIGH/RANGE
    # ==========================================

    df["Low"] = df[["Min", "Max"]].min(axis=1)

    df["High"] = df[["Min", "Max"]].max(axis=1)

    df["Range"] = df["High"] - df["Low"]

    # ==========================================
    # CALCULATE BAR WIDTHS
    # ==========================================

    df["Blue Bar Width"] = df["Mean"] - df["Low"]

    df["Red Bar Width"] = df["High"] - df["Mean"]

    # ==========================================
    # PRINT FULL TABLE
    # ==========================================

    print("\nFULL DATAFRAME:\n")

    print(df.to_string(index=False))

    # ==========================================
    # PRINT BAR INFORMATION
    # ==========================================

    print("\nBAR INFORMATION:\n")

    for _, row in df.iterrows():

        print("-" * 60)

        print(f"Parameter: {row['Parameter']}")

        print(f"Min value: {row['Min']}")
        print(f"Mean value: {row['Mean']}")
        print(f"Max value: {row['Max']}")

        print()

        print(f"Blue bar starts at: {row['Low']}")
        print(f"Blue bar ends at:   {row['Mean']}")
        print(f"Blue bar width:     {row['Blue Bar Width']}")

        print()

        print(f"Red bar starts at:  {row['Mean']}")
        print(f"Red bar ends at:    {row['High']}")
        print(f"Red bar width:      {row['Red Bar Width']}")

    # ==========================================
    # SORT FOR TORNADO PLOT
    # ==========================================

    df = df.sort_values("Range", ascending=True)

    if top_n is not None:
        df = df.tail(top_n)

    y_positions = range(len(df))

    # ==========================================
    # CREATE PLOT
    # ==========================================

    plt.figure(figsize=(12, 8))

    plt.barh(
        y_positions,
        df["Blue Bar Width"],
        left=df["Low"],
        color="blue",
        label="Min side"
    )

    plt.barh(
        y_positions,
        df["Red Bar Width"],
        left=df["Mean"],
        color="red",
        label="Max side"
    )

    # ==========================================
    # REFERENCE LINE
    # ==========================================

    base_value = 125667.0253

    plt.axvline(
        base_value,
        linestyle="--",
        color="black",
        linewidth=2,
        label="Mean reference"
    )

    # ==========================================
    # GRID
    # ==========================================

    plt.grid(axis="x", linestyle="--", alpha=0.7)

    # ==========================================
    # LABELS
    # ==========================================

    plt.yticks(y_positions, df["Parameter"])

    plt.xlabel("Outcome Value")

    plt.title("One-Way Sensitivity Tornado Plot")

    # ==========================================
    # NORMAL NUMBER FORMAT
    # ==========================================

    plt.ticklabel_format(style="plain", axis="x")

    # ==========================================
    # LEGEND
    # ==========================================

    plt.legend()

    plt.tight_layout()

    # ==========================================
    # SAVE + SHOW
    # ==========================================

    output_image = result_path(output_image)
    plt.savefig(output_image, dpi=300)

    print(f"\nPlot saved to: {output_image}")

    plt.show(block=True)


plot_manual_tornado(
    parameter_names=parameter_names,
    manual_values=manual_values,
    output_image="manual_tornado_plot.png",
    top_n=None
)