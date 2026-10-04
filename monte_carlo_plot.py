from project_paths import result_path
import pandas as pd
import matplotlib.pyplot as plt
from pathlib import Path


def plot_monte_carlo_scatter(
    csv_file,
    x_parameter,
    y_parameter,
    color_parameter="Incremental Cost",
    output_image="monte_carlo_scatter.png"
):
    csv_path = result_path(csv_file)

    print("Looking for CSV at:")
    print(csv_path)

    df = pd.read_csv(csv_path)

    print("\nCSV loaded.")
    print("Columns found:")
    print(df.columns.tolist())

    print("\nFirst few rows:")
    print(df.head())

    x = df[x_parameter]
    y = df[y_parameter]
    c = df[color_parameter]

    plt.figure(figsize=(10, 8))

    scatter = plt.scatter(
        x,
        y,
        c=c,
        cmap="viridis",
        s=40,
        alpha=0.8
    )

    plt.xlabel(x_parameter)
    plt.ylabel(y_parameter)
    plt.title(f"{x_parameter} vs {y_parameter}\nColored by {color_parameter}")

    cbar = plt.colorbar(scatter)
    cbar.set_label(color_parameter)

    plt.grid(True)

    output_path = result_path(output_image)
    plt.savefig(output_path, dpi=300)

    print("\nPlot saved to:")
    print(output_path)

    plt.show(block=True)


plot_monte_carlo_scatter(
    csv_file="monte_carlo_results.csv",
    x_parameter="Genetic testing cost-Proband",
    y_parameter="ICD implant",
    color_parameter="Incremental Cost",
    output_image="cost_scatter_plot.png"
)

input("Press Enter to exit...")