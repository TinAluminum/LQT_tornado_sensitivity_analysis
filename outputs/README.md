# Simulation outputs

Generated CSV results, Excel result tables, and PNG charts live here. Scripts
read and write this folder automatically, regardless of the working directory.
Relative result filenames resolve here; absolute result paths are preserved.

- `one_way_sensitivity_results.xlsx`: input for `plot_one_way_s_analysis.py`.
- `full_sweep_results_12May26.csv`: completed sweep used by `plot_full_sweep.py`
  and `color.py`.
- `monte_carlo_results.csv`: input for `monte_carlo_plot.py`.
- `full_sweep_results.csv` and `parameter_analysis_results.csv`: earlier runs,
  retained alongside their Excel exports.
- PNG files: previously generated charts, retained for reference.

Rerunning a script may overwrite its existing output. The main Excel model
remains in the project root as `260508_Use MatrixMultiply.xlsx`.
