# Changelog

Every XL Edge release, newest first. Each version is a tagged release with the
`.xlam` attached: see [Releases](https://github.com/wfphillips128/xl-edge-excel-addin/releases).

## 2.47 — 2027-01-01 · Undo, Reconcile Two Lists and your own shortcut keys

- **Shortcut keys changed.** Date formats moved from Ctrl-Shift-5 to Ctrl-Shift-3, so Ctrl-Shift-5
  is Excel's percent format again. On by default: 1 number formats, 3 date formats, R fill right,
  D fill down, U formula bar. Number scale, font size, fonts, font colors and fill colors are off.
  **Settings > Shortcuts** lets you choose a number or letter for each of the ten commands.
- **Undo**: Ctrl+Z takes back the latest XL Edge command that changed cell contents or formats, also
  over several sheets. It asks first if you changed those cells since. One step, no redo. Not
  covered: removing empty rows or columns, Shrink File, Delete Custom Styles, page setup and footers,
  pivot table formatting, and inserted statistics functions.
- **Formula Tools → Reconcile Two Lists...**: compares two lists by the total amount per key (one or
  two key columns), with a tolerance. The result is a new workbook with differences, keys only in one
  list, matched keys and rows left out. The summary says at the top whether the lists agree, and
  checks that every source row is in the report.
- **Format Tools → Copy Styles Between Workbooks...**: copies the styles you tick; keep, replace or
  rename when the name is taken. Each copy is read back and checked.
- Settings, About, What's New, Formula Problems and Create Panel Chart have the look of the newer
  windows, and commands that ask for a value share one window.
- Fixed: with one cell selected, several commands changed the whole sheet (Multiply or Divide Range,
  Trim Spaces, prefix and suffix, blanks, SUM to SUBTOTAL, Remove Formulas from Selection).
  Auto Color Selection colored formulas outside any selection.
- Fixed: Multiply or Divide Range gave wrong numbers when the selection had gaps.
- Fixed: text such as `00123` could be turned into a number by the text commands and Change Sign.
- Fixed: the Change Case commands replaced formulas with their results.
- Fixed: removing formulas kept only the first value of a dynamic array.
- Fixed: Remove Same Sheet Refs damaged references to a sheet whose name ends the same way: on a
  sheet named Data, `=OldData!A1` became `=OldA1`.

## 2.46 — 2026-12-31 · Model Map

- **Formula Tools → Model Map...**: draws a map of every worksheet that shows which formulas
  are copies of the cell above or to the left, and which have to be read. Dynamic arrays get
  their own color, with `#` on the formula and dots on the cells it fills. Formulas and typed
  numbers that break a pattern are marked and listed, most important first. A summary counts
  distinct formulas and blocks and gives a plain reading, with the rules it uses shown.
- Model Map writes to a new workbook, or paints the model in colors that **Remove painted
  map** takes off again. Before painting it recommends working read-only or on a copy. The
  new workbook has no macros; double-click a map cell to go to that cell in the model.
- **Import LAMBDA library from Excel file** and **Import My Settings** no longer fail when
  another workbook with the same name is open ("Error 91"), or when the file is showing in
  Protected View. A file that is already open is read as it stands and stays open; before,
  the import closed it and unsaved edits were lost.
- LAMBDA library import and export work when no workbook is open. Before, they stopped with
  "Type mismatch".
- Importing a LAMBDA library from an `.xlsm` or `.xls` file never runs that file's macros.
- XL Edge's windows open over the Excel window you are using. Before, they always opened on the
  primary monitor, even with Excel on another one.
- Workbook Analysis: the row and column inputs of a What-If data table are no longer counted
  as cells filled by an array. The cells a data table reads now count as used.
- Workbook Analysis: names that hold a LAMBDA are no longer evaluated while reading. Before,
  that could leave the workbook marked as changed.
- Workbook Analysis: trim references (`A1:.A9`, `A1.:A9`, `A1.:.A9`) are read in full. Before,
  only the first cell counted as used, so the others were wrongly listed as unused inputs.
- Workbook Analysis: a LET or LAMBDA variable spelled like a workbook name is no longer
  mistaken for that name, which marked the name's cells as used.

## 2.45 — 2026-12-29 · Workbook Analysis

- **Formula Tools → Workbook Analysis...**: counts and lists what is in a workbook
  (warnings, sheets, links, formulas, inputs, names, formats) in one window. Tick one or
  more worksheets to filter the lists; used and unused inputs are always judged over the
  whole workbook. Double-click a row to go to the cell. **Export to Excel** writes a
  report with tie-out checks to a new workbook. The analyzed workbook is not changed.
- LAMBDA Solver windows: text that was bold by accident is now regular weight.

## 2.44 — 2026-12-27 · LAMBDA Solver

- **Stat Tools → LAMBDA Solver...**: a Solver-style dialog that optimizes a model on the
  sheet with the free Solver LAMBDA functions. Methods: Smooth Nonlinear, Simplex LP (with
  integer and binary cells), Evolutionary and Nelder-Mead. It reads and writes Excel
  Solver's own model, so existing models open filled in.
- Keep Solver Solution or Restore Original Values, as in Excel's Solver.
- **Live formula** option: one cell formula that solves the model again when its inputs
  change. The Solver functions it uses are added to the workbook.
- Cell models are turned into a LAMBDA formula. Models that use OFFSET, INDIRECT or random
  functions, or are too long for one formula, are explained rather than guessed at.

## 2.43 — 2026-11-29 · Ctrl-Shift-5 for date formats, and clean-up

- **Ctrl-Shift-5** toggles date formats on the selection (Toggle Date Formats). It takes
  over Excel's Percent Style key while the XL Edge shortcuts are on.
- The updater recognises its own file names written with hyphens (`XL-Edge-2.43.xlam`), so
  an old copy installed under the download's name is removed after an update.
- Worksheet formulas can no longer call the LAMBDA import and library functions, the Monte
  Carlo library functions or XL Edge's confirmation boxes.
- Release process: the malware scan covers all four release files, and the Company edition
  gets its own install notes.

## 2.42 — 2026-11-28 · Updates that come to you, Formula Problems, and a security-checked release

- **Automatic update check** (once a day, can be switched off in Settings): **Install now**
  downloads the new version, checks its size and SHA-256, loads it beside the old one, carries
  over your settings, company list and LAMBDA library, and unloads the old version. No
  restart is needed.
- **Find Formula Problems** (Formula Tools): error values, inconsistent formulas, numbers
  typed into formulas, links to other workbooks, and numbers stored as text.
- **Updates & Support menu** (Settings group): Check for Updates, What's New, Export /
  Import My Settings, Copy Support Info, and Uninstall XL Edge.
- The Add-ins list shows the version, for example "XL Edge 2.42".
- Security: worksheet formulas can no longer call XL Edge's settings or file functions, and
  release builds contain no test code. See [SECURITY.md](SECURITY.md).
- **Upgrading from 2.41:** install 2.42 by hand once, renamed to `XL Edge 2.42.xlam` (see
  the release page). From then on, updates arrive by themselves.

**The add-in is now built from this repository's source.** `tools/build.py` builds it from
the source in `src/` and `data/`, and the rebuilt 2.41 matched the released file part for
part: code, ribbon, icons and every table cell. Every change and release is scanned
(see [SECURITY.md](SECURITY.md)). The source moved from `src/*.bas` and `customUI/` into
`src/modules`, `src/forms`, `src/objects` and `src/ribbon`. The `.xlam` is no longer
kept at the repository root; download it from Releases.

## 2.41 — 2026-10-18 · Impulse response bands, a backtest fix, and two VAR guides

**New: Insert Time Series → Multivariate - VAR and cointegration → Impulse
Response Bands.** One shock → response pair, period by period, with its
asymptotic standard error and a confidence band. It is the 17th item on that
sub-menu, so Insert Time Series now has 57 commands.

**VAR Backtest** takes optional exogenous columns. Their held-out rows serve as
the future values.

**Library v0.9.1, 218 functions (1 new: `fx.RiskVARIRFBandsλ`).**

- **Fixed:** a held-out actual of exactly 0 made the VAR, SARIMA and Holt-Winters
  backtests return `#DIV/0!` for the whole block. MAPE is now taken over the
  non-zero actuals ("n/a" if there are none).
- **Fixed:** `fx.RiskVARSummaryλ` labels exogenous terms with the names given to
  `fx.RiskVARFitλ`, not exo1, exo2 ….
- The Time Series & Statistics gist grows to 137; the Monte Carlo gist is
  unchanged at 90.

**Guides:** two new, **VAR 1 Business Forecasting** (20 pages, simulated from a
known model) and **VAR 2 Real Macro Data** (14 pages, FRED data 1959 – Sep 2026).
The other nine were rebuilt on the new library. See [Guides](README.md#guides).

## 2.4 — 2026-10-17 · Bootstrap, portfolios, multivariate time series, and guides

**Tools is renamed Stat Tools** and now holds only the statistical tools.
Nothing was removed; everyday commands moved:

- To **Format Tools** (now 29 commands): Expand/Collapse Formula Bar, Toggle
  Grid, Speak Cell Contents, and the three Unmerge commands.
- To **Formula Tools** (now 37): Copy Sheets without Formulas, the three Remove
  Formulas commands, and Shrink Excel File. Multiply/Divide and Change Case are
  grouped into two sub-menus.

**New fly-outs on Stat Tools**

- **Insert Bootstrap ▸**: Bootstrap Distribution, Bootstrap Confidence
  Interval (BCa, percentile or basic), Bootstrap Regression.
- **Insert Portfolio ▸**: Covariance Estimate (sample, single-index, constant
  correlation or shrinkage), Efficient Portfolios (GMVP, tangency), Efficient
  Frontier (+ chart), Portfolio Mean and SD.

**Insert Statistical Diagnostics ▸, 6 → 15 commands**, now in three groups. New:
Linear Regression, Regression Residuals, Heteroskedasticity (Breusch-Pagan,
White), Serial Correlation (Breusch-Godfrey), Functional Form (Ramsey RESET),
Regression with AR Errors (Cochrane-Orcutt), Box-Cox Transform Fit, Benford
Test, Confidence Ellipse (+ chart).

**Insert Time Series ▸, 18 → 56 commands.** New:

- *Holt-Winters*: fit, forecast table, simulated paths, backtest.
- *Test a series*: Correlogram (ACF, PACF, Ljung-Box), ARCH-LM, Unit Root Tests
  (ADF, PP, KPSS), Autocovariance Matrix, Trend Test (Cochrane-Orcutt), Trend
  Test, Bootstrap (WBG).
- *Multivariate - VAR and cointegration ▸* (16): Select VAR Lags, Fit VAR,
  Coefficient Summary, Residuals, Stability, Impulse Responses, Variance
  Decomposition, Granger Causality, Residual Portmanteau Test, Forecast,
  Simulated Paths, Backtest, Johansen Cointegration Test, Fit VECM, VECM
  Forecast, Cross-Correlation (CCF).
- *Decomposition, smoothing and gaps ▸*, *AR structure and spectrum ▸*,
  *Forecast accuracy ▸*.

**Settings**

- New **Use the XL Edge Shortcuts?** setting. Off hands Excel its own
  Ctrl-Shift keys back. It applies on Save, with no restart.
- **Fixed:** Ctrl-Shift-R / Ctrl-Shift-D (fill right / down) did nothing. They
  called the ribbon callbacks, which need an argument `OnKey` cannot pass.

**Library v0.9.0, 217 functions (81 new)**, bundled in the add-in and installed
on demand, offline. The
[Monte Carlo gist](https://gist.github.com/wfphillips128/f91bff77212ab2c3d8f55a4f0a51b8b6)
is unchanged at 90 functions; the
[Time Series & Statistics gist](https://gist.github.com/wfphillips128/96171c91caba82aa708b12b9f8f575ce)
grows from 54 to 136. Validation: 938 library checks pass, and the build checks
(review, bundle, chart, storage) all pass on this build.

**New: [XL Edge Guides](README.md#guides)**: nine PDFs with example workbooks
in [`docs/guides`](docs/guides).

Ribbon: 199 buttons (was 145), 113 icons (was 77), 19 menus (was 11). VBA
components: 23, unchanged.

## 2.31 — 2026-10-04 · Time series, seasonal forecasting and diagnostics

**Two new fly-outs on the Tools menu**, after Insert Monte Carlo Chart:

- **Insert Time Series ▸**, in three groups:
  - *Simulate paths* (one row per trial, one column per period): geometric
    Brownian motion, jump-diffusion (Merton), mean reversion
    (Ornstein-Uhlenbeck), square-root mean reversion (CIR), ARMA,
    ARIMA (p, 1, q) and GARCH / GJR returns.
  - *Fit to a history*: a Parameter / Estimate block for each model.
  - *Seasonal ARIMA*: fit, forecast table with a P10–P90 band, simulated
    paths, backtest, and rank orders by AIC.
- **Insert Statistical Diagnostics ▸**: Correlation Matrix, Covariance Matrix,
  Normality Tests (Shapiro-Wilk, Anderson-Darling, Jarque-Bera),
  Multicollinearity (VIF), Eigenvalues and Condition Number, Outliers and
  Leverage. Each block's size is known in advance, so the target area is checked
  before writing.

**Also new**

- **Fan Chart (Time Series)** on Insert Monte Carlo Chart: the P10–P90 band,
  the median and an optional plan line, from any block of paths.
- **Metalog** and **SPT metalog** in the distribution selector (41 in all):
  fitted to data or quantiles, or to a P10 / P50 / P90 estimate.
- **Utility and certainty equivalent** in the library: `fx.RiskUtilλ`,
  `fx.RiskUtilInvλ`, `fx.RiskCertEquivλ` (no ribbon item).
- The install item is renamed **Install or Update Monte Carlo and Statistical
  Tools Library**.

**Library v0.7.0, 136 functions**, bundled in the add-in and installed on
demand, offline. It is published as two gists: the
[Monte Carlo gist](https://gist.github.com/wfphillips128/f91bff77212ab2c3d8f55a4f0a51b8b6)
(90 functions) and the new
[Time Series & Statistics gist](https://gist.github.com/wfphillips128/96171c91caba82aa708b12b9f8f575ce)
(54). Validation: 557 checks pass, and both live gists pass a 32-check install,
save and reopen round trip.

**Breaking changes (library v0.7)**

- Models **recalculate only when their inputs change**: no distribution,
  statistics block or chart block is volatile any more.
- `fx.RiskUλ`'s `"RAND"` method is retired and returns `#VALUE!`. Pass
  `fx.RiskRandλ(Trials)` as `Trials` for live resampling.
- Statistics and chart blocks no longer read their name from the cell above the
  trials (that needed `OFFSET`, which is volatile). Without `Name` the header
  shows "Value" / "Variable 1". The ribbon already passes `Name`.

Ribbon: 152 buttons (was 127), 77 images (was 57). VBA: 23 components; the
real changes are in `modMonteCarlo`, `modMonteCarloRibbon`,
`modMonteCarloCharts` and `modAbout`.

## 2.21 — 2026-10-01 · Copulas, charts, and a bundled library

**New on the Tools menu.** The Monte Carlo items are now five, three of them
fly-outs:

- **Insert Monte Carlo Copula ▸**: Gaussian, Student t, Clayton, Gumbel and
  Frank, plus Clayton and Frank with **negative dependence** for two inputs.
  Each writes a block of correlated uniforms, one column per input, to feed into
  the distributions' `Trials` argument, so inputs move together.
- **Insert Monte Carlo Statistics ▸**: Statistics and **Detailed Statistics**
  for one result; **Variables Table** and **Variables Table (Detailed)** for
  several at once; Histogram Data; Risk Measures. (Histogram Data and Risk
  Measures moved here from the top level of the menu.)
- **Insert Monte Carlo Chart ▸**: **Histogram + S-Curve**, **Outcome
  Histogram (P10 / P50 / P90)** and **Tornado (Sensitivity)**. Each writes its
  data and draws a native Excel chart, with the title linked to a cell.

**The library ships inside the add-in.** Monte Carlo LAMBDA library **v0.6.0**
(79 functions) is bundled on a hidden sheet. Every Monte Carlo command
installs **only the functions it needs**, plus their dependencies, into the
workbook. No internet connection is needed. **Install or Update Monte Carlo
Library** now reads the bundled copy: *Yes* installs what the workbook's
formulas use, *No* installs the full library. The public gist carries the same
v0.6.0 for anyone without the add-in.

**LAMBDA Studio starts lean.** The stored library now ships **5** LAMBDAs
(`fxZScore`, `fxZOutlier`, `fxZOutlierHigh`, `fxZOutlierLow`,
`fxSlicerSelection`) instead of 61. The 56 `fx.Risk…λ` rows moved to the
bundled Monte Carlo library above.

**Breaking changes in the statistics blocks** (library v0.6). Check any
workbook built with an earlier version:

- `fx.RiskStatsλ` now starts with a header row holding the variable's name, so
  it is **12 rows** (was 11). Its default percentiles are now **P10 / P50 / P90**
  (were P5 / P50 / P95). `fx.RiskStatsDetailλ` is 33 rows.
- `fx.RiskHistλ` also gains a header row; the chart data functions start with a
  title row.
- `fx.RiskChartMarkersλ` is **removed**; its rows are now inside
  `fx.RiskChartHistλ`.
- A block that grew by a row shows **#SPILL!** if anything sits directly below
  it; move what is underneath. A formula that picks a row by position, such as
  `INDEX(E1#, 3, 2)`, needs updating.

**Source.** 23 VBA components (was 21): new `modMonteCarloCharts` and the
library sheet's module. 18 new ribbon icons.

## 2.1 — 2026-09-26 · 39 distributions and risk measures

- **Insert Monte Carlo Distribution** offers **39 distributions** (was 15),
  each with its own icon: 19 new continuous (Cauchy, Chi-squared, F, Gumbel,
  Half-Cauchy, Half-normal, Half-Student t, Inverse chi-squared, Inverse gamma,
  Inverse Gaussian, Laplace, Logistic, Noncentral beta, Noncentral F,
  Noncentral t, Pareto, Skew normal, Student t, Truncated normal) and 5 new
  discrete (Benford, Geometric, Hypergeometric, Negative Binomial, Poisson).
- New **Insert Monte Carlo Risk Measures**: VaR, CVaR and Expected Shortfall at
  a confidence level you choose.
- Optional distribution parameters can be skipped by typing `none`.
- Monte Carlo LAMBDA library v0.3.0 (56 functions).

## 2.03 — 2026-09-23 · Monte Carlo distributions

- Four new **Tools** items under Create Panel Chart: **Insert Monte Carlo
  Distribution** (15 distributions), **Insert Monte Carlo Statistics**,
  **Insert Monte Carlo Histogram Data** and **Install or Update Monte Carlo
  Library** (from the public gist).
- **Removed:** Formula Tools → *Fill Range with Random Uniform / Normal Values*,
  and their `LOWER_BOUND` / `UPPER_BOUND` settings. The distribution LAMBDAs
  replace them.
- **Shortcuts:** Ctrl-Shift-R fills right and Ctrl-Shift-D fills down;
  Ctrl-Shift-8 (toggle indents) is removed.
- 21 VBA modules, including the new `modMonteCarlo` and `modMonteCarloRibbon`.

## 2.02 — 2026-09-09 · LAMBDA Studio fixes

- The **Active File (AF)** dropdown no longer loses its selection, including on
  alt-tabbing back into Excel.
- Clicking an AF function no longer resets the filter box.
- Lower-case `=lambda(` definitions are now found.
- "[None]" can no longer be acted on as though it were a function.
- The two *Fill Range with Random …* screentips now read "Between X to Y".

## 2.01 — 2026-08-22 · First public release

- **LAMBDA Studio**: a searchable, shareable library of custom LAMBDA functions
  in the ribbon, with import and export as an Excel workbook or Advanced Formula
  Environment gist text.
- Productivity macros for formatting, formulas and sheet management.
- *Updated 2026-08-30:* **Tools → Create Panel Chart** builds a grid of small
  charts on one shared scale as a single native chart. The asset was refreshed
  in place; the version string stayed at 2.01.
