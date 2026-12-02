# CP2C LCCA Express

## Development plan: Deterministic and stochastic pavement life-cycle cost analysis

**Status:** Proposed development roadmap  
**Baseline:** `LCCA-cp2c-express-v0.xlsm`  
**Platform:** Microsoft Excel desktop on Windows and macOS, macro-enabled workbook (.xlsm), Visual Basic for Applications (VBA)  
**Organization:** California Pavement Preservation Center (CP2C), Chico State

## 1. Purpose

Develop an extensible, transparent and user-friendly Life Cycle Cost Analysis (LCCA) tool for pavement maintenance, preservation and rehabilitation. The tool will help cities, counties and other transportation agencies compare alternative treatment strategies over a common analysis period, considering both expected costs and uncertainty in future costs and pavement treatment performance.

The tool will provide two complementary analysis modes:

- **Deterministic LCCA:** Calculate life-cycle costs using specified point estimates.
- **Stochastic LCCA:** Use Monte Carlo simulation to quantify the distribution of life-cycle costs and the economic risk associated with each alternative.

The initial implementation will remain self-contained in Excel and VBA, without requiring commercial simulation add-ins or Python installations on users' computers.

## 2. Existing workbook assessment

The following observations are based on inspection of the uploaded workbook structure and formulas, not execution of its macros.

| Existing worksheet | Function and implementation |
|---|---|
| LCCA input and calculation | Three fixed nine-column scenario blocks (A:I, J:R, S:AA); analysis periods B8/K8/T8; discount rates E8/N8/W8; total NPV H8/Q8/Z8; treatment schedules begin at row 15. |
| Treatment Database | Functional area B2 = 1760 × lane miles × lane width in yards; treatment table header at row 6; treatment name A, number B, cost/SY C, cost/functional unit E, life of investment G. |
| Directions for use | Existing user guidance; retain and update for new workflows. |
| Internal Calculations | Discounted treatment costs, salvage values and remarks checks using scenario-specific references. |

The supplied examples use a 30-year analysis period and a 4% discount rate. Scenarios 1 and 2 contain treatment schedules; Scenario 3 has no populated treatment schedule in the inspected input rows. The treatment database includes example service lives and advises agencies to use their own information when available.

### 2.1 Baseline audit before development

- Export and inspect the existing embedded VBA project, workbook events, buttons, named ranges, validation lists and chart dependencies in desktop Excel.
- Record baseline inputs and calculated outputs after full recalculation. Preserve an untouched copy of v0.
- Review `OFFSET`, whole-column lookup ranges and fixed scenario references for performance and scalability.
- Investigate apparent reference inconsistencies: the scenario 2 and 3 NPV summary formulas reference `Internal Calculations!S2` and `AB2`, whereas visible remarks totals occur at L2 and R2. Verify all dependencies before correcting them.
- Investigate the `Remarks` name used by internal formulas; it was not present among the inspected workbook-level defined names. Check sheet-local names and legacy dependencies.
- Check coverage of internal calculation formulas against the input sheet's rows through 2682; the inspected internal sheet has a used range ending at row 354.
- Review salvage discounting: the existing Scenario 1 formula E7 discounts the residual value using the treatment year, not the analysis-period end. Verify intended methodology before changing it.
- Review whether existing treatment-level EUAC values are suitable for scenario comparisons. Calculate scenario-level EUAC over the full common analysis period in the new engine.

These are audit items, not a completed validation or a claim that every existing result is incorrect. Document any approved methodological changes and retain legacy regression cases.

## 3. Functional requirements

### 3.1 Scenario management

- Add, duplicate, rename, reorder, enable/disable and delete scenarios using worksheet Form Control buttons; use a VBA UserForm only if validated on both platforms.
- Assign stable scenario IDs independent of display names or worksheet positions.
- Support a variable number of scenarios rather than hard-coding three column blocks. Initially test at least 10 and stress-test 20 or more.
- Allow an arbitrary treatment sequence within practical Excel memory and row limits.
- Support a common project analysis period, base year, functional unit and economic assumptions for comparable alternatives.
- Allow scenario-specific assumptions where justified; warn when scenarios are not directly comparable.
- Provide a baseline/reference scenario for incremental comparisons.
- Import the original three scenario blocks without losing treatment schedules or assumptions.

### 3.2 Treatment scheduling

Support two distinct modes:

1. **Fixed schedule:** The user specifies treatment years. Sampled service life affects residual value and performance-related warnings, but does not automatically change scheduled years.
2. **Service-life-driven schedule:** The user specifies a treatment sequence or repeat rule; sampled service lives determine subsequent treatment dates. Allow explicit fixed-date overrides.

Define how to handle treatments at year zero, at the horizon, and beyond the horizon. Default proposal: include events at year zero and at the horizon (with corresponding eligible residual value); exclude later events. Use continuous years internally or document an explicit rounding rule if integer-year schedules are required.

Preserve existing treatment compatibility checks, including treatments that require an AC overlay in the same year. Treat linked layers as one scheduling event where appropriate, and avoid double-counting residual value. Distinguish a repeatable treatment cycle from a finite list; never silently invent a treatment when the sequence ends before the horizon. Flag coverage gaps.

## 4. Proposed workbook architecture

Retain the original worksheets during migration. Introduce structured Excel Tables (`ListObject`) as the authoritative data model rather than extending fixed-width scenario blocks indefinitely.

| Proposed worksheet | Purpose |
|---|---|
| Project Settings | Project name, base year, analysis period, functional unit, currency, discount convention and reference scenario |
| Scenario Manager | Scenario IDs, names, descriptions, active status and scheduling modes |
| Treatment Schedule | One row per scenario treatment event or repeat rule |
| Treatment Database | Stable treatment IDs, base costs, service lives, units, sources and compatibility rules |
| Uncertainty Inputs | Distribution types, parameters, bounds, scope, correlation groups and data sources |
| Deterministic Results | Event-level cash flows, discounted costs, residual value, NPW and EUAC |
| Simulation Settings | Trial count, random seed, sampling options, progress and run controls |
| Simulation Results | Trial-level NPW and optional diagnostic outputs |
| Summary Dashboard | Scenario comparison, distributions, risk measures and charts |
| Sensitivity Analysis | Input influence and scenario-switching thresholds |
| Run Log | Run ID, version, timestamp, assumptions, seed, warnings and completion status |
| Directions for use | Updated instructions, definitions and examples |

### 4.1 Suggested table schemas

| Table | Key fields |
|---|---|
| `tblScenarios` | ScenarioID, Name, Description, Enabled, ScheduleMode |
| `tblTreatments` | TreatmentID, Name, Unit, UnitCost, ServiceLife, Source, CostBaseYear |
| `tblSchedule` | EventID, ScenarioID, Sequence, TreatmentID, PlannedYear, Quantity, RepeatRule, GroupID |
| `tblUncertainty` | ParameterID, TargetID, Variable, Distribution, Param1, Param2, Param3, LowerBound, UpperBound, SamplingScope, CorrelationGroup, Source |
| `tblTrials` | RunID, TrialID, ScenarioID, NPW, EUAC, PV_Cost, PV_Residual, Status |
| `tblSummary` | RunID, ScenarioID, DeterministicNPW, MeanNPW, MedianNPW, StdDev, P05, P95, ProbabilityLowest, ExpectedRegret |

Use stable IDs, explicit units and validated foreign keys. Maintain a migration map from legacy treatment numbers to stable IDs. The legacy sheets may remain as a familiar display or compatibility view, but avoid two independent editable sources of truth.

## 5. Economic calculation methodology

### 5.1 Functional unit and cost basis

Use a common project size and cost basis for all alternatives. The existing default functional unit is one lane-mile at four yards wide (7,040 square yards). Support unit costs in $/SY and explicit quantities; convert other units only with documented conversion factors.

Initially focus on agency costs. Later versions may add work-zone user costs, routine maintenance costs and other documented cost categories, reported separately as well as in total.

### 5.2 Net Present Worth (NPW)

Use a positive-cost convention. For analysis horizon T, annual discount rate r (decimal), treatment cost C_i at year t_i and residual value S_T at the end of the analysis period:

```text
PV_Cost = sum(C_i / (1 + r)^t_i), for 0 <= t_i <= T
PV_Residual = S_T / (1 + r)^T
NPW = PV_Cost - PV_Residual
```

NPW here is the present worth of net costs; the lowest NPW is economically preferable when alternatives deliver comparable service. The existing workbook calls its summary Total Net Present Value (NPV); document the terminology and sign convention explicitly.

Use real base-year costs with a real discount rate by default. If nominal costs are supported, use consistent nominal escalation and discount rates. Do not double-count inflation. Convert Excel inputs such as 4% or the legacy numeric value 4 to 0.04 according to the field's documented format.

### 5.3 Residual (salvage) value

Proposed straight-line remaining-service-life method for an eligible treatment still providing service at T:

```text
RemainingLife = max(0, min(L, t + L - T))
ResidualValue = EligibleCost * RemainingLife / L
```

Here L is treatment service life, t is its application year, and EligibleCost is its cost on the chosen consistent price basis. Discount the residual value from year T. Do not credit superseded treatments or overlapping layers unless independent residual benefits are explicitly justified. Establish rules for linked treatments and treatments exactly at the horizon. Provide an option for no residual credit. This methodology must be reviewed against the intended legacy and agency methods before release.

### 5.4 Equivalent Uniform Annual Cost (EUAC)

```text
EUAC = NPW * r * (1 + r)^T / ((1 + r)^T - 1), when r != 0
EUAC = NPW / T, when r = 0
```

Validate T > 0 and r > -1; enforce any tighter agency-approved rate bounds. Compute scenario-level EUAC, not a sum of treatment-level annualized costs.

## 6. Stochastic LCCA and uncertainty modeling

### 6.1 Random variables

| Variable | Proposed distribution options | Sampling considerations |
|---|---|---|
| Treatment unit cost | Fixed, triangular, lognormal, empirical, truncated normal | Positive costs; shared market effects and event-specific variation |
| Treatment service life | Fixed, triangular, lognormal, Weibull, empirical | Strictly positive; use sampled life consistently for scheduling and residual value |
| Discount rate | Fixed, uniform, triangular, bounded normal | Shared across scenarios within a trial; keep fixed for policy-defined rates unless uncertainty analysis is requested |
| Treatment quantity | Fixed, triangular, empirical | Nonnegative; shared project geometry where applicable |
| Real cost escalation | Fixed or bounded distribution | Optional; distinguish from general inflation |
| Treatment timing | Fixed or bounded discrete/continuous distribution | Optional; enforce ordering and linked-event constraints |

Implement fixed, uniform and triangular first. Add other distributions after validation. Distribution parameters are not interchangeable: triangular uses minimum/mode/maximum, normal uses mean/standard deviation, lognormal must state whether parameters are on the log scale or original scale, and Weibull uses shape/scale. Empirical distributions require a documented sample or weighted data set.

Do not automatically assume that the database's example service lives are distribution means. Ask users to identify whether point estimates represent means, medians, modes or other values. Use agency bid histories, performance records, research and documented engineering judgment to establish parameters. Example distributions must be labeled illustrative, not calibrated agency defaults.

### 6.2 Correlation and sampling scope

Use common random inputs across scenarios in each trial when they represent the same uncertain external condition (e.g., discount rate, market price factor, project area). Sample event-specific variation separately where appropriate. Repeated applications may share a treatment-level factor while retaining independent event-level variation.

Start with explicit shared-factor groups and independent residual draws. Later support a validated correlation matrix and a Gaussian copula or another documented dependence method. Check positive semidefiniteness and distinguish latent correlation from realized correlations of transformed variables. Do not assume independence silently. Store sampling scope and correlation assumptions with every run.

### 6.3 Monte Carlo procedure

Proposed defaults: 10,000 trials for routine analysis, 1,000 for quick checks, configurable higher counts for convergence testing. These are development defaults, not guarantees of statistical precision.

```text
Validate project, scenarios, schedules and distributions
Load Excel tables into VBA arrays / dictionaries
Initialize reproducible random number generator from user seed
Calculate deterministic baseline
For trial = 1 to N:
    Sample common project and economic variables
    Sample treatment-level and event-level variables as required
    For each active scenario:
        Build fixed or service-life-driven schedule
        Calculate discounted treatment costs
        Calculate eligible terminal residual value
        Calculate NPW and EUAC
        Store results and diagnostics
    Next scenario
    Calculate paired differences, minimum-cost scenario and regret
Next trial
Calculate summary statistics and convergence diagnostics
Write results to worksheets in batches
Refresh dashboard and save run metadata
```

Use one shared deterministic economic engine for both analysis modes. Never overwrite original user inputs with sampled values. For invalid samples, use a documented bounded distribution or reject/resample under a controlled rule; do not silently clip values or drop failed scenarios. Track invalid trials and fail or flag the run if a valid paired comparison cannot be maintained.

Implement a reproducible RNG with a documented algorithm and seed handling. If using VBA `Rnd`, explicitly test its seed-reset behavior; a simple `Randomize seed` alone should not be assumed sufficient for replay. Record RNG version, draw order, input snapshot and seed. Prefer stable parameter/event keys for shared draws so scenario reordering does not unintentionally alter results.

## 7. Results and decision support

For each scenario report:

- Deterministic NPW and EUAC.
- Mean, median, standard deviation and coefficient of variation (when mean is positive and non-negligible).
- Minimum, maximum, P05, P10, P25, P50, P75, P90 and P95 NPW.
- Probability of exceeding a user-defined budget threshold.
- Probability of having the lowest NPW among active alternatives, using paired trials; split ties equally within a documented tolerance.
- Mean incremental NPW relative to the reference scenario, percentile range of incremental NPW, and probability of being less costly than the reference.
- Expected regret: average of scenario NPW minus the minimum NPW in the same trial.
- Mean PV cost and residual value; optional treatment counts and timing statistics.
- Valid trial count and convergence diagnostics.

P05–P95 is a central 90% simulation outcome interval, not a confidence interval for the mean. Report Monte Carlo standard error of mean (sample standard deviation / sqrt(N)) and, where useful, uncertainty in estimated probabilities. Avoid claiming a scenario is universally optimal based solely on a mean or probability ranking. Service equivalence, agency budget constraints and risk tolerance remain important.

### 7.1 Dashboard and charts

- Deterministic NPW bar chart.
- Mean NPW with P05–P95 uncertainty bars.
- Overlaid empirical cumulative distribution functions (CDFs), using a common dollar axis.
- Histograms with consistent bins and scenario box plots.
- Probability of lowest NPW bar chart.
- Paired incremental NPW distribution relative to the baseline.
- Expected regret and budget exceedance summary.
- Sensitivity tornado chart.

A CDF at cost x gives the estimated probability that NPW is at or below x. Use clear labels, consistent currency units and distinguish simulated outcome variability from estimation error.

## 8. Sensitivity analysis

Implement deterministic one-at-a-time sensitivity analysis first: vary treatment costs, service lives and discount rate across documented low/base/high values while keeping other inputs fixed. Report NPW changes and break-even values where scenario rankings change.

For stochastic analysis, store selected sampled inputs and compute Spearman rank correlations with NPW and paired NPW differences. Label these as associations rather than causal effects, particularly when inputs are correlated. Later consider regression or global sensitivity methods with explicit assumptions and appropriate treatment of dependence.

## 9. VBA software design

Use `Option Explicit`, typed arguments, descriptive names and `Double` for monetary calculations. Avoid `Select`, `Activate`, implicit active-workbook references and repeated worksheet access in simulation loops.

| Proposed module | Responsibility |
|---|---|
| `modMain` | Entry points and workflow orchestration |
| `modScenarioManager` | Add, duplicate, rename, delete, migrate and validate scenarios |
| `modDataAccess` | Read/write structured Excel tables and input snapshots |
| `modValidation` | Economic, treatment, scheduling and distribution checks |
| `modSchedule` | Fixed and service-life-driven event generation |
| `modEconomics` | Present worth, residual value and EUAC pure calculation functions |
| `modRandom` | Seed management, uniform RNG and reproducibility |
| `modDistributions` | Sampling functions and parameter validation |
| `modCorrelation` | Shared factors and future dependence models |
| `modMonteCarlo` | Trial orchestration, cancellation and diagnostics |
| `modStatistics` | Percentiles, moments, paired comparisons and regret |
| `modSensitivity` | Sensitivity analysis and break-even comparisons |
| `modDashboard` | Summary tables and chart refresh |
| `modExport` | CSV export, run reports and metadata |
| `modTests` | Automated unit and regression tests |

Suggested class modules: `clsScenario`, `clsTreatment`, `clsTreatmentEvent`, `clsDistribution`, `clsProjectSettings`, `clsRunResult`. Use arrays in hot loops where class overhead is material.

Suggested public macro entry points:

```vb
Public Sub AddScenario()
End Sub
Public Sub DuplicateScenario()
End Sub
Public Sub DeleteScenario()
End Sub
Public Sub ValidateInputs()
End Sub
Public Sub RunDeterministicLCCA()
End Sub
Public Sub RunMonteCarloLCCA()
End Sub
Public Sub CancelSimulation()
End Sub
Public Sub RunSensitivityAnalysis()
End Sub
Public Sub ExportResults()
End Sub
Public Sub RunAllTests()
End Sub
```

These are interface stubs, not implemented macros. Keep business logic independent of UserForms and worksheet layout.

### 9.1 Performance and reliability

- Load inputs once, compute in memory, write results in batches with `.Value2`.
- Do not recalculate the entire workbook for every Monte Carlo trial.
- Save and restore Excel calculation mode, events, screen updating and status bar on success, error and cancellation.
- Use a progress indicator and guarded cancellation; prevent concurrent runs or input edits during simulation.
- Account for Excel's 1,048,576-row worksheet limit: long-format results require N × active scenarios rows. Use chunked CSV export or a compact wide-format matrix when needed; never silently truncate results.
- Store optional detailed sampled inputs only when requested; use streaming summaries or chunked output for large runs.
- Target current 64-bit desktop Excel on both Windows and macOS from the first development phase. Excel for the web does not execute VBA. See Section 12.1 for portability requirements.
- Use approved macro trust/signing procedures. Do not instruct users to disable macro security globally.

## 10. User workflow

1. Open the workbook in desktop Excel using the organization's approved macro security policy.
2. Enter project settings and review the treatment database.
3. Add or duplicate scenarios and specify treatment schedules.
4. Validate inputs and run deterministic LCCA.
5. Define uncertainty distributions, shared factors and sampling assumptions.
6. Set trial count and seed; run stochastic LCCA.
7. Review NPW distributions, economic risk, incremental comparisons and sensitivity results.
8. Export results, assumptions and run metadata for documentation.

Provide clear buttons for these steps and actionable validation messages that identify the affected scenario, treatment and input field.

## 11. Verification and acceptance tests

| Test | Expected result |
|---|---|
| Legacy migration | Existing scenario inputs preserved; outputs reconciled with legacy formulas and documented corrections |
| Year-zero cost | $100 at year zero has present worth $100 |
| Discounting | $110 at year 1 and 10% discount rate has present worth $100 |
| Residual value | $100 eligible cost, applied year 8, life 10, horizon 10: residual $80 before discounting, discounted from year 10 |
| Zero discount | NPW equals undiscounted net cost; EUAC = NPW/T |
| Fixed distributions | Every trial matches deterministic output within numerical tolerance; standard deviation is zero within tolerance |
| Identical scenarios | Paired NPW difference zero; equal tie shares for probability of lowest cost |
| Known distributions | Sample moments and quantiles agree with analytical or independently computed benchmarks within sampling tolerances |
| Shared inputs | Common factors are identical across relevant scenarios within a trial |
| Scheduling | Positive service lives, ordered events, linked overlays and horizon rules enforced |
| Seed replay | Identical inputs, engine version and seed reproduce results |
| Cross-platform parity | Windows and macOS produce matching schedules, NPW, EUAC and seeded trial results within documented tolerances |
| Cross-platform interface | Scenario controls, charts, CSV export, cancellation and save/reopen work on both platforms |
| Invalid inputs | Missing treatments, nonpositive life, invalid bounds and incompatible schedules produce clear errors |
| Cancellation/error | Workbook inputs and Excel application settings remain intact; partial runs clearly marked |
| Scalability | At least 10 scenarios × 10,000 trials run successfully on a documented reference machine |
| Convergence | Compare 1,000, 10,000 and higher trial counts; report stability of mean, tail quantiles and ranking probabilities |

Use independently calculated hand examples and optionally a Python reference implementation for developer testing only. Establish numerical tolerances and runtime targets before release; record hardware, Excel version and benchmark results. Validate with agency pavement engineers and real treatment histories before using results for consequential decisions.

## 12. Repository and version control

```text
cp2c-lcca-express/
├── README.md
├── CHANGELOG.md
├── .gitignore
├── .gitattributes
├── LCCA-cp2c-express-v0.xlsm
├── src/
│   └── vba/
│       ├── modules/       # .bas files
│       ├── classes/       # .cls files
│       └── forms/         # .frm and associated .frx files
├── scripts/
│   ├── windows/           # PowerShell and Excel COM helpers
│   ├── macos/             # optional tested macOS helpers
│   └── common/            # optional Python validation
├── tests/
│   ├── deterministic/
│   ├── stochastic/
│   └── cross-platform/
├── examples/              # illustrative pavement scenarios
├── docs/                  # methodology, user guide, data dictionary
└── releases/              # packaged workbook releases
```

Export VBA source from the Visual Basic Editor or a controlled Windows Excel automation script. Preserve UserForm binary resources and document-module code (ThisWorkbook and worksheet modules) with explicit import mappings. Programmatic access to the VBA project may require an approved trust setting on a development machine; manual export/import is an alternative. Do not require this setting for end users.

Treat text VBA source as reviewable code and the `.xlsm` as a versioned application artifact. Document the build/import process and verify that the packaged workbook matches the source. Use Git LFS if binary history becomes large. Exclude temporary Excel files (`~$*`), confidential agency inputs and generated large simulation outputs from Git. Confirm licensing and institutional distribution requirements before publishing publicly.

### 12.1 Cross-platform development requirements

Windows and macOS are first-class target platforms. The shared workbook and VBA calculation engine must run in desktop Excel without external dependencies for end users. Windows development uses native PowerShell (not WSL); macOS development uses Terminal. Both developers may use VS Code and GitHub.

| Component | Windows | macOS |
|---|---|---|
| Workbook and calculation engine | Excel desktop / VBA | Excel desktop / VBA |
| Source editing and Git | VS Code / PowerShell | VS Code / Terminal |
| VBA export/import | Manual VBE or Excel COM via PowerShell | Manual VBE where supported; optional automation after feasibility testing |
| Independent validation | Optional Python | Optional Python |

- Use native VBA arrays, collections, Excel tables and worksheet Form Controls. Avoid ActiveX, Windows DLLs, COM-dependent runtime libraries and Windows-only references. Do not assume UserForm design or execution parity; prefer worksheet interfaces.
- Isolate unavoidable OS-specific code using `#If Mac Then` conditional compilation. Use a tested path helper and file picker; do not hardcode drive letters or assume path separators and sandbox permissions are identical.
- Use a documented, portable seeded pseudo-random number generator with fixed test vectors and deterministic draw ordering. Test shared factors, distribution transforms, paired scenario rankings and numerical tolerances on both systems. Do not assume native `Rnd` provides cross-platform reproducibility.
- Use explicit numeric formats and CSV escaping; test decimal separators, Unicode paths and macOS file-access permissions.
- Keep Excel COM automation in Windows developer scripts only. PowerShell 7 on macOS does not provide Excel COM. AppleScript automation of VBA project import/export is exploratory, not a required capability. Manual integration by the Windows developer is the fallback if Mac VBE features are insufficient.
- Record supported Excel versions, OS versions, processor architecture and test results. Test on the partner’s actual MacBook before declaring compatibility.

### 12.2 GitHub collaboration

Use a private `cp2c-lcca-express` repository initially, invite the partner as a collaborator, and review changes through pull requests. Use `main` for validated builds and short-lived `feature/*` branches for development. Keep the original v0 workbook immutable; designate one integrator to assemble and commit updated workbook builds. Never attempt to merge concurrent binary workbook edits automatically. Review VBA text changes separately and coordinate edits to workbook layout and document modules.

On Windows (PowerShell):

```powershell
Set-Location C:\Projects
git clone https://github.com/YOUR_GITHUB_USERNAME/cp2c-lcca-express.git
Set-Location cp2c-lcca-express
```

On macOS (Terminal):

```bash
mkdir -p ~/Projects
cd ~/Projects
git clone https://github.com/YOUR_GITHUB_USERNAME/cp2c-lcca-express.git
cd cp2c-lcca-express
```

Replace the owner placeholder with the actual repository owner. These commands assume the repository exists and access has been granted. Both developers use the same Git workflow:

```bash
git switch main
git pull --ff-only origin main
git switch -c feature/scenario-manager
# Edit and test source files, then stage reviewed changes.
git add src tests
git commit -m "Implement scenario management"
git push -u origin feature/scenario-manager
```

Recommended `.gitattributes` (VBA exports must also be checked for encoding compatibility):

```gitattributes
*.xlsm binary
*.xlsx binary
*.frx binary
*.bas text eol=crlf
*.cls text eol=crlf
*.frm text eol=crlf
*.ps1 text eol=crlf
*.md text eol=lf
*.py text eol=lf
*.sh text eol=lf
```

### 12.3 Developer automation and release process

| Proposed helper | Purpose |
|---|---|
| `scripts/windows/export_vba.ps1` | Export VBA modules and document-module mappings using desktop Excel COM |
| `scripts/windows/import_vba.ps1` | Import reviewed sources into a development copy, preserving document-module identities and form resources |
| `scripts/windows/build.ps1` | Assemble a versioned workbook from the approved template and source |
| `scripts/common/validate.py` | Optional independent numerical reference and regression checks on both platforms |
| `scripts/macos/` | Optional tested helpers; manual workflow remains supported |

These scripts are planned, not implemented. Do not overwrite the original workbook. Validate builds in desktop Excel on both platforms, record test evidence and tag approved releases. VBA project access permissions are development-only and must follow institutional security policies.

## 13. Implementation roadmap

| Phase | Scope | Deliverable / exit criterion |
|---|---|---|
| 0 — Baseline audit | Export VBA, inspect formulas and names, establish test cases | Frozen v0, platform inventory and approved methodology decisions |
| 1 — Dynamic scenarios | Structured tables, migration, scenario CRUD and validation | More than three scenarios supported without copying formula blocks |
| 2 — Deterministic engine | Shared economics and scheduling functions, results view | Validated NPW/EUAC and reconciled legacy cases |
| 3 — Monte Carlo MVP | Fixed/uniform/triangular distributions, seed, shared inputs, batch execution | Reproducible trial results and deterministic equivalence tests |
| 4 — Risk dashboard | Percentiles, CDFs, histograms, paired differences, ranking and regret | Complete scenario comparison and export |
| 5 — Advanced analysis | Additional distributions, dependence, sensitivity and convergence | Validated advanced methods and documented assumptions |
| 6 — Release | Usability, performance, macro security, documentation and agency pilot | Tested Windows/macOS release workbook and source repository |

### Immediate development checklist

- [ ] Back up v0 and create a private GitHub repository and development branch.
- [ ] Invite the MacBook collaborator and confirm desktop Excel versions and VBA capabilities.
- [ ] Establish Windows/macOS source import/export workflow and designate a workbook integrator.
- [ ] Export existing VBA source and inventory dependencies.
- [ ] Recalculate baseline workbook and save regression fixtures.
- [ ] Resolve remarks references, named ranges, calculation coverage and salvage methodology.
- [ ] Approve economic conventions and fixed versus dynamic scheduling rules.
- [ ] Create scenario and treatment schedule tables and migration routine.
- [ ] Implement and test `modEconomics` before building simulation loops.
- [ ] Implement scenario management macros and deterministic results.
- [ ] Add uncertainty inputs and seeded Monte Carlo engine.
- [ ] Implement statistical summaries, dashboard and export.
- [ ] Conduct cross-platform parity, performance tests and agency pilot review.

## 14. Future enhancements

Potential later capabilities include pavement condition/PCI-triggered treatments, performance models calibrated to agency data, user costs, emissions or environmental life-cycle assessment, budget-constrained strategy optimization, Latin hypercube sampling, multi-project analysis, and a standalone Python or web application using the same validated methodology. Keep these outside the initial VBA release until the core deterministic and stochastic engines are verified.

## 15. Methodology references to review

- FHWA, *Life-Cycle Cost Analysis in Pavement Design — Interim Technical Bulletin* (FHWA-SA-98-079).
- FHWA RealCost LCCA software and associated documentation.
- Applicable Caltrans LCCA guidance and current agency discount-rate policies.
- Agency bid histories and pavement treatment performance data.

These are proposed references for the methodology review, not sources verified during preparation of this plan. Confirm current editions and applicability before adopting specific policies.

## 16. Open decisions and limitations

This README is a development proposal, not an implemented or validated software release. The original workbook was inspected but not modified; existing VBA source was not executed or audited. Proposed sheet names, module names, trial counts, scheduling rules, residual methodology and distributions are design recommendations subject to review. No probability distribution parameters have been calibrated to agency data. Confirm cost basis, residual rules, service equivalence, timing conventions, correlation assumptions and target Excel versions before implementation.

Windows/macOS compatibility is a development requirement, not a verified capability of the baseline workbook. Mac automation, UserForm support and seeded numerical parity remain to be tested.
