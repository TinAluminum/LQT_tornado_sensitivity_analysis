from project_paths import result_path
import pandas as pd
import matplotlib.pyplot as plt
from pathlib import Path


def plot_cost_effectiveness_plane(
    csv_file="full_sweep_results.csv",
    output_image="cost_effectiveness_plane.png",
    alpha=0.5,
    point_size=10
):

    # ==========================================
    # LOAD CSV
    # ==========================================

    file_path = result_path(csv_file)

    df = pd.read_csv(file_path)

    # ==========================================
    # EXTRACT DATA
    # ==========================================

    x = df["Incremental QALY"]
    y = df["Incremental Cost"]

    # ==========================================
    # CREATE PLOT
    # ==========================================

    plt.figure(figsize=(10, 8))

    plt.scatter(
        x,
        y,
        alpha=alpha,
        s=point_size
    )

    # ==========================================
    # AXIS LABELS
    # ==========================================

    plt.xlabel("Incremental QALY")
    plt.ylabel("Incremental Cost")

    plt.title("Cost-Effectiveness Plane")

    # ==========================================
    # REFERENCE LINES
    # ==========================================

    plt.axhline(
        0,
        color="red",
        linestyle="--",
        linewidth=1
    )

    plt.axvline(
        0,
        color="red",
        linestyle="--",
        linewidth=1
    )

    # ==========================================
    # GRID
    # ==========================================

    plt.grid(True, linestyle="--", alpha=0.5)

    # ==========================================
    # SAVE
    # ==========================================

    output_path = result_path(output_image)

    plt.savefig(output_path, dpi=300)

    print(f"Plot saved to: {output_path}")

    # ==========================================
    # SHOW
    # ==========================================

    plt.show(block=True)


plot_cost_effectiveness_plane(
    csv_file="full_sweep_results_12May26.csv",
    output_image="cost_effectiveness_plane.png",
    alpha=0.4,
    point_size=8
)