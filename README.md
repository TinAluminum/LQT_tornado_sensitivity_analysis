# MarkovSim

MarkovSim runs sensitivity analyses on an Excel-based LQTS health-economic
model. Python writes input assumptions into Excel, asks Excel to recalculate,
and records incremental cost and incremental quality-adjusted life-years
(QALYs). Other scripts turn these results into charts and formatted tables.

The model calculations live in `260508_Use MatrixMultiply.xlsx`; these Python
scripts automate that workbook rather than implement a separate Markov model.
They read incremental cost from `Summary!C7` and incremental QALYs from
`Summary!I7`. ICER means incremental cost divided by incremental QALYs.

## What to run

| Goal | Run | Result |
| --- | --- | --- |
| Generate one-way sensitivity results | `one_way_s_analysis.py` | `outputs/one_way_sensitivity_results.xlsx` |
| Plot the one-way results as a tornado | `plot_one_way_s_analysis.py` | `outputs/tornado_full_with_table.png` |
| Test every combination of low/high inputs | `main.py` | `outputs/full_sweep_results_12May26.csv` |
| Plot sweep outcomes on a cost-effectiveness plane | `plot_full_sweep.py` | `outputs/cost_effectiveness_plane.png` |
| Export sweep results to Excel with colored input cells | `color.py` | `outputs/full_sweep_results_12May26.xlsx` |
| Plot existing Monte Carlo input draws, colored by incremental cost | `monte_carlo_plot.py` | `outputs/cost_scatter_plot.png` |
| Draw a tornado using manually entered outcome values | `manual_tornado_plot.py` | `outputs/manual_tornado_plot.png` |
| Run the older 10-combination demonstration | `MVP.py` | `outputs/parameter_analysis_results.csv` |
| Inspect workbook output cells | `cell_location_test.py` | Prints values in the terminal; see filename note below |

`project_paths.py` is a helper imported by the other scripts. You do not need
to run it directly. It creates the output directory and resolves result paths.
See `outputs/README.md` for more information about saved files.

## Requirements and setup

- Windows with desktop Microsoft Excel installed for scripts that run the model.
- Python with `xlwings`, `pandas`, `openpyxl`, and `matplotlib` installed.
- The model workbook in this project folder, with the expected sheet and cell names.

From a PowerShell terminal in this folder, create an environment if needed:

```powershell
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

If `.venv` already exists, use its Python interpreter. The `.gitignore` excludes
both `.venv/` and `venv/` from Git.

You can also use PyCharm: open this folder as a project, select
`.venv\Scripts\python.exe` as the project interpreter, then right-click the
desired Python file and choose **Run**. Use the same interpreter for all scripts.

Plotting scripts read saved results and do not require Excel to be running.
Close a displayed chart window when finished so the script can exit.

## One-way sensitivity analysis and tornado plot

Run these in order:

```powershell
.\.venv\Scripts\python.exe one_way_s_analysis.py
.\.venv\Scripts\python.exe plot_one_way_s_analysis.py
```

Edit `parameters_oneway` at the bottom of `one_way_s_analysis.py` to change
input cell references or the `[low, base, high]` values. The code calls the
middle value `Mean`, but it is the deterministic base-case assumption.

For each of the 17 inputs, the script resets all listed inputs to their base
values and tests that one input at low, base, and high. It saves separate
incremental-cost, incremental-QALY, and input-parameter sheets.

The plot calculates the ICER for each scenario, sorts parameters by the span
between their endpoint ICERs, and draws a tornado. Adjust `top_n` and
`exclude_parameters` in the call at the bottom of `plot_one_way_s_analysis.py`
to control which bars appear. The current call displays all 17 parameters.

This answers: **Which individual input has the largest effect around the base
case over its chosen range?** It does not estimate probabilities. Very small
incremental QALYs can produce very large ICERs; negative ICERs require checking
the signs of both cost and QALYs before interpretation.

## Full low/high combination sweep

```powershell
.\.venv\Scripts\python.exe main.py
.\.venv\Scripts\python.exe plot_full_sweep.py
.\.venv\Scripts\python.exe color.py
```

The active configuration at the bottom of `main.py` uses `mode="sweep"`,
`test=False`, and 17 parameters with two values each. That produces
`2 ** 17 = 131072` combinations and may take a long time because Excel
recalculates for every run. Change the input lists in `parameters_sweep` to
change the scenarios. Set `test=True` in the final call for a 10-run preview;
use a separate `output_csv` name for that preview.

Results are saved in batches of 100. Press Enter in the runner's terminal to
request a safe stop; pending results are flushed when the loop handles it.
By default, rerunning resumes after the largest saved `run_id`. Resume only
with the same sweep configuration. Use a new filename for changed parameters
or a fresh experiment. Setting `resume=False` overwrites the named CSV.

`plot_full_sweep.py` places incremental QALYs on the horizontal axis and
incremental cost on the vertical axis. `color.py` exports the CSV to Excel,
marking configured low inputs green and high inputs red. Its hard-coded bounds
must match the sweep: currently its QALY bounds differ from `main.py`, so those
cells may not be colored correctly until the bounds are aligned.

This answers: **What outcomes occur when low/high assumptions are combined?**
The combinations have no assigned probabilities. Their frequency in the plot
does not establish the probability of cost-effectiveness, and endpoint testing
does not guarantee finding extrema inside the ranges of a nonlinear model.

## Monte Carlo simulation

`main.py` also supports `mode="monte_carlo"`, but its example is currently
disabled inside a triple-quoted block. Running `main.py` as supplied runs the
full sweep, not Monte Carlo.

To use that example:

1. Correct the proband cost values from `[12000, 160000, 32000]` to
   `[12000, 16000, 32000]`; the current middle value is outside the bounds.
2. Remove the triple quotes around the Monte Carlo configuration and call.
3. Disable the final sweep call so it does not run afterward.
4. Choose `selected_parameters`, `num_trials`, `distribution`, and an output
   filename. The example selects two costs and requests 1,000 triangular draws.
5. Run `main.py`, then `monte_carlo_plot.py`.

The generator supports uniform, triangular, and clipped normal draws. In the
triangular case, the middle value is the **mode**, not necessarily the mean.
Selected inputs are drawn independently; unselected inputs retain their
workbook values, so check those values before running. This does not capture
uncertainty in unselected parameters.

The current Monte Carlo chart uses proband testing cost and ICD implant cost
as its axes, with incremental cost shown by color. Each point is one sampled
input pair. For an outcome cost-effectiveness plane instead, change the final
call in `plot_full_sweep.py` to read `monte_carlo_results.csv` and use a distinct
image filename. That plots each draw's incremental QALYs against cost.

Unlike the deterministic sweep, Monte Carlo can describe probabilities
conditional on the chosen input distributions. The current runner does not
save a random seed or generator state, so restarting does not reproduce the
original sequence of draws.

## Other scripts and current limitations

- `manual_tornado_plot.py` plots hard-coded values without running Excel. Edit
  its names, outcome triples, and base reference together to use different data.
- `MVP.py` is an older sweep runner with a 10-run limit enabled. It overwrites
  its CSV, has no resume support, and waits for Enter before closing Excel.
- `cell_location_test.py` currently requests `261003_Use MatrixMultiply.xlsx`,
  which is not present in this folder. Change its filename to
  `260508_Use MatrixMultiply.xlsx` before using it with the included model.
- Many scripts execute immediately when run or imported; avoid importing the
  analysis scripts just to inspect their functions.
- Parameter lists are duplicated between scripts and sometimes differ. Check
  ranges and workbook cell references before comparing results from different
  scripts. In particular, the minor-symptom input currently targets `Genetic!M5`;
  verify that this is the intended editable input in your workbook.
- Existing output files may be overwritten. Use distinct filenames to preserve
  experiments, and update plotting filenames to match the results you want.

The scripts open a separate Excel instance for model runs and close it afterward.
They do not explicitly save their changed model inputs back to the source workbook.
