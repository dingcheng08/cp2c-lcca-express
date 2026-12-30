# 100-Trial Monte Carlo Pilot

## What is ready

The VBA module `src/vba/modMonteCarloPilot.bas` contains the `RunMonteCarlo100` macro for `output/LCCA-v8.xlsm`. It runs 100 trials and appends trial results and scenario summaries to a `Simulation Results` sheet.

Each run asks for a seed. The output includes trial PV cost, PV salvage and NPW, plus mean, median, sample standard deviation, minimum, P05, P95 and maximum for each scenario with treatments.

## Pilot assumptions

- Treatment Database column C is treated as mean cost per square yard; column D is its standard deviation.
- Costs use a positive-truncated normal distribution. The sampled unit cost for a treatment is shared across scenarios within each trial.
- Treatment lives, schedules, analysis periods, discount rates and functional unit remain fixed at workbook values.
- The calculation follows the current VBA salvage convention. Review the salvage method before using results for decisions.
- One hundred trials are for checking the workflow and seed replay, not for final statistical conclusions.

## Run it in Excel

1. Make a backup copy of `output/LCCA-v8.xlsm` and open the copy in desktop Excel.
2. Open the VBA editor. Choose **File → Import File…** and select `src/vba/modMonteCarloPilot.bas`.
3. Choose **Debug → Compile VBAProject** and save the workbook.
4. In Excel, choose **Tools → Macro → Macros**, select `RunMonteCarlo100`, and run it.
5. Enter an integer seed, such as `20261226`. Review the new `Simulation Results` sheet.
6. Run again with the same seed and unchanged inputs. Trial NPWs should match. A different seed should change results where standard deviations are nonzero.

## Verification status

The source is prepared but has not yet been compiled or run in Excel. Verify it on both Mac and Windows, and confirm that column C represents the intended mean and column D the intended standard deviation before relying on the results.
