# CRISPR-Cas12a assay analysis and calculation templates

MATLAB scripts and Excel templates used in my MSc thesis:

**"Particle-Based CRISPR-Cas12a Detection of Cancer-Associated DNA Mutations"**
Ilaria Soresi, BIOS Lab-on-a-Chip group, University of Twente, 2026

- The **MATLAB scripts** analyse plate-reader fluorescence data from CRISPR-Cas12a trans-cleavage assays. They compare the signal from wild-type (WT) and mutant (MT) DNA targets to quantify how well a crRNA discriminates between them.
- The **Excel templates** are used to set up the assays (pipetting volumes) and to estimate the streptavidin coverage and free binding sites on SLB-coated beads.

## Repository structure

```
├── matlab_scripts/
│   ├── discrimination_ratio_analysis.m
│   └── plot_WT_vs_MT_kinetics.m
├── excel_templates/
│   ├── CRISPR_workbook.xlsx
│   └── Streptavidin_coverage_calculator.xlsx
└── README.md
```

| File | Purpose |
|---|---|
| [`matlab_scripts/discrimination_ratio_analysis.m`](matlab_scripts/discrimination_ratio_analysis.m) | Calculates endpoint and slope discrimination ratios and saves the results to Excel |
| [`matlab_scripts/plot_WT_vs_MT_kinetics.m`](matlab_scripts/plot_WT_vs_MT_kinetics.m) | Plots background-corrected and raw WT/MT fluorescence over time |
| [`excel_templates/CRISPR_workbook.xlsx`](excel_templates/CRISPR_workbook.xlsx) | Pipetting calculator for setting up a Cas12a assay plate |
| [`excel_templates/Streptavidin_coverage_calculator.xlsx`](excel_templates/Streptavidin_coverage_calculator.xlsx) | Estimates streptavidin coverage and free biotin-binding sites on SLB-coated beads |

In both Excel templates, only the input cells (blue text) should be edited. All other cells are calculated.

## Requirements

- MATLAB R2019b or newer for the scripts. No additional toolboxes are needed.
- Microsoft Excel (or a compatible program) for the templates.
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

## 3. Excel template: CRISPR assay setup

`CRISPR_workbook.xlsx` calculates the pipetting volumes for a Cas12a trans-cleavage assay with two crRNAs (two master mixes) and up to eight sample tubes.

### Sheet `Setup`

1. **Inputs:** enter the stock concentrations (reporter, WT and MT dsDNA, Cas12a, crRNA) and the sample parameters (final tube volume, volume per well, number of replicates, final reporter, RNP and dsDNA concentrations, buffer fraction, extra master-mix factor and mutant allele fraction).
2. **RNP complex:** Cas12a and crRNA are combined at a 2:1 crRNA:Cas12a ratio. The sheet calculates the resulting concentrations and the volume of diluted RNP needed per sample.
3. **dsDNA dilution series:** the WT and MT concentrations of each serial dilution are calculated from the stock concentrations.
4. **Master mixes:** reporter, RNP and 10x buffer per sample, and the total volume of each master mix (MM1 and MM2), including the extra factor for pipetting loss.
5. **Final sample tubes:** for each tube, choose the master mix, the target (`WT`, `MT`, `WT+MT` or `Water`) and the dilution to pipette from. The sheet gives the volumes of WT dsDNA, MT dsDNA, nuclease-free water and master mix. For `WT+MT` samples, the WT and MT amounts are set by the mutant allele fraction.

The workflow notes on the sheet describe the order of preparation.

### Sheet `Plate layout`

The position of samples A–H and the nuclease-free water wells on the plate, with three replicates per sample.

## 4. Excel template: streptavidin coverage calculator

`Streptavidin_coverage_calculator.xlsx` estimates how much streptavidin (SAv) binds to a biotinylated supported lipid bilayer (SLB) on a silica bead, and how many free biotin-binding sites remain for capturing biotinylated molecules. It follows the model of Hamming & Huskens (2021):

1. **Biotin density** facing the solution, from the mol% of biotinylated lipid, the area per lipid and the fraction of biotin lipids in the outer leaflet.
2. **Average number of biotins per SAv footprint** (λ). Biotin is assumed to be randomly (Poisson) distributed.
3. **SAv coverage** = 1 − e^(−λ), the fraction of footprints containing at least one biotin, relative to a full crystalline SAv layer.
4. **SAv density, SAv per bead and the average distance between SAv molecules.**
5. **Free biotin-binding sites per bead** = SAv per bead × residual free sites per SAv. A low and a high estimate are given, because the number of free sites per SAv on a fluid SLB is not exactly known (Dubacheva et al. 2017).

A comparison table shows the same results for different biotin percentages. These are model estimates, not measured values.

## Notes

- Background correction can produce negative values when a sample signal is close to the control. These are kept by default (`CLAMP_NEGATIVE_VALUES_TO_ZERO = false`) so that the mean is not biased.
- The ratios are calculated from the replicate means. No statistical test is included.

## References

- Hamming, P.H.E. & Huskens, J. (2021). doi: 10.1021/acsami.1c16446.
- Dubacheva, G.V. et al. (2017). doi: 10.1021/jacs.7b00540.
- Richter, R.P. et al. (2006). doi: 10.1021/la052687c.
- Kučerka, N. et al. (2006). doi: 10.1007/s00232-005-7006-8.

## Contact

Ilaria Soresi – ilaria.soresi01@gmail.com
