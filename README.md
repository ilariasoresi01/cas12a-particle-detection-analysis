# CRISPR-Cas12a WT/MT discrimination analysis

MATLAB scripts used to analyse plate-reader fluorescence data from CRISPR-Cas12a trans-cleavage assays in my MSc thesis:

**"Particle-Based CRISPR-Cas12a Detection of Cancer-Associated DNA Mutations"**
Ilaria Soresi, BIOS Lab-on-a-Chip group, University of Twente, 2026

The scripts compare the signal from wild-type (WT) and mutant (MT) DNA targets to quantify how well a crRNA discriminates between them.

## Files

| File | Purpose |
|---|---|
| `discrimination_ratio_analysis.m` | Calculates endpoint and slope discrimination ratios and saves the results to Excel |
| `plot_WT_vs_MT_kinetics.m` | Plots background-corrected and raw WT/MT fluorescence over time |

## Requirements

- MATLAB R2019b or newer. No additional toolboxes are needed.
- Input: kinetic fluorescence data exported from SoftMax Pro as a CSV file.
- Optional: Windows with Microsoft Excel installed. The discrimination script uses Excel to colour the results in the master workbook. On other systems the results are still saved, only without colours.

## Input data format

Both scripts read the SoftMax Pro "plate" export of a kinetic measurement. In this format:

- one header row contains "Temperature" followed by the plate column numbers (1, 2, 3, ...);
- each time point (hh:mm:ss) starts a block with one line per exported plate row (e.g. rows A–E).

The scripts rebuild the well names (e.g. `B8`, `C8`) from this layout. The exported rows must be set in the CONFIG section (`EXPORTED_ROWS` or `exportedRowLabels`).

## 1. Discrimination ratio analysis

### How to use

1. Open `discrimination_ratio_analysis.m`.
2. Edit the CONFIG section:
   - `ENDPOINT_TIME_MIN`: time point used for the endpoint ratio (default 120 min)
   - `SLOPE_START_MIN`, `SLOPE_END_MIN`: time window for the slope fit (default 0–60 min)
   - `EXPORTED_ROWS`: plate rows included in the export
   - `MASTER_RESULTS_FILE`: location of the master workbook
   - one `assays(n)` block per condition, with the Cas12a, crRNA, condition, specificity (`"WT"` or `"MT"`), synthetic mismatch (`SM`) and the WT, MT and no-target control wells
3. Run the script and select the CSV file when asked.

### What the script does

1. **Background correction:** at each time point, the mean signal of the no-target control wells is subtracted from every WT and MT replicate.
2. **Endpoint analysis:** the corrected signal at the measured time point closest to `ENDPOINT_TIME_MIN` is taken for each replicate, and the mean and SD are calculated.
3. **Slope analysis:** a linear fit is made to the corrected signal of each replicate within the slope window. The mean and SD of the slopes (RFU/min) are calculated.
4. **Discrimination ratios:**

   | crRNA specificity | Endpoint ratio | Slope ratio |
   |---|---|---|
   | Mutant-specific | mean MT endpoint / mean WT endpoint | mean MT slope / mean WT slope |
   | WT-specific | mean WT endpoint / mean MT endpoint | mean WT slope / mean MT slope |

   A ratio above 1 means the crRNA gives more signal with its intended target.

5. **Interpretation** of each ratio:

   | Ratio | Interpretation |
   |---|---|
   | < 0 | Negative ratio after background correction |
   | < 0.95 | Signal is stronger in the wrong direction |
   | 0.95 – 1.05 | Approximately no discrimination |
   | 1.05 – 2 | Limited discrimination |
   | 2 – 5 | Good discrimination |
   | ≥ 5 | Strong discrimination |

   A warning is added when the denominator is zero, negative or close to zero (< 1), because the ratio may then be unreliable.

### Output

- `<CSV name>_discrimination_analysis.xlsx`, saved next to the CSV file, with three sheets:
  - `Summary`: means, SDs, ratios, interpretations and warnings per condition
  - `Endpoint replicates`: corrected endpoint value of each well
  - `Slope replicates`: slope of each well
- A master workbook (`CRISPR_discrimination_master.xlsx`, sheet `All results`). The ratios of every new analysis are added to it, so results from different experiments are collected in one table. Ratio cells are coloured green (≥ `GOOD_RATIO_THRESHOLD`), yellow (≥ `OK_RATIO_THRESHOLD`) or red (below).

## 2. WT vs MT kinetic plots

### How to use

1. Open `plot_WT_vs_MT_kinetics.m`.
2. Edit the CONFIG section:
   - `bgMethod`: `"mean"` subtracts the mean of the control wells; `"paired"` subtracts each control well from the replicate in the same position
   - `showReplicates`: `false` plots mean ± SD, `true` plots every replicate
   - `timeUnit`: `"minutes"` or `"hours"`
   - `showRawSignal`: also plot the uncorrected WT, MT and control signals
   - `exportedRowLabels`: plate rows included in the export
   - `plotTitle`, `layoutSize`, `tileOrder`: figure title and arrangement of the panels
   - one `expCfg(n)` block per condition, with a name and the WT, MT and background (BG) wells
3. Run the script and select the CSV file when asked.

### Output

- Figure 1: background-corrected WT and MT fluorescence over time, one panel per condition, all panels on the same y-axis scale.
- Figure 2 (optional): raw WT, MT and background fluorescence.

The figures are not saved automatically.

## Notes

- Background correction can produce negative values when a sample signal is close to the control. These are kept by default (`CLAMP_NEGATIVE_VALUES_TO_ZERO = false`) so that the mean is not biased.
- The ratios are calculated from the replicate means. No statistical test is included.

## Contact

Ilaria Soresi – ilaria.soresi01@gmail.com
