# XL Edge

[![Latest release](https://img.shields.io/github/v/release/wfphillips128/xl-edge-excel-addin)](https://github.com/wfphillips128/xl-edge-excel-addin/releases/latest)
[![Security](https://github.com/wfphillips128/xl-edge-excel-addin/actions/workflows/security.yml/badge.svg?branch=main)](https://github.com/wfphillips128/xl-edge-excel-addin/actions/workflows/security.yml)
[![Malware scan](https://github.com/wfphillips128/xl-edge-excel-addin/actions/workflows/malware-scan.yml/badge.svg?branch=main)](https://github.com/wfphillips128/xl-edge-excel-addin/actions/workflows/malware-scan.yml)
[![OpenSSF Scorecard](https://api.scorecard.dev/projects/github.com/wfphillips128/xl-edge-excel-addin/badge)](https://scorecard.dev/viewer/?uri=github.com/wfphillips128/xl-edge-excel-addin)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue)](LICENSE)

An Excel add-in that puts a **library of custom LAMBDA functions in the ribbon** —
stored, searchable, described, and shareable — alongside a deep set of
productivity macros built up over years of finance and reporting work.

Free to use and free to modify. MIT licensed. No sign-up, no trial, no marketing emails.

![The XL Edge tab in the Excel ribbon: a Productivity Tools group, the Format Tools, Formula Tools and Stat Tools menus, a LAMBDA Studio group with a filter box and two dropdowns, and a Settings group with the Updates & Support menu](xl-edge-tab.png)

> ### Requirements, up front
>
> Windows Excel with macro (VBA) support — desktop Excel 2016 or later, or a
> Microsoft 365 build. LAMBDA authoring itself needs a version of Excel that has
> `LAMBDA` (Microsoft 365 / Excel 2024). This is a `.xlam` add-in; there is no
> Mac or web build.

**Overview in PDF:** a 12-page [brochure](docs/XL-Edge-brochure.pdf) (US Letter,
for printing or email) and a 14-page [carousel](docs/XL-Edge-carousel.pdf)
(the LinkedIn version).

**Guides:** twelve step-by-step [XL Edge Guides](#guides), each a PDF with an
example workbook: Bootstrap, Confidence Ellipse, Copula, Correlogram, Monte
Carlo, Multivariate Time Series, Outliers and Leverage, Portfolio, SARIMA,
Solver, and a two-part vector autoregression series (VAR 1 Business Forecasting, VAR 2 Real
Macro Data).

---

## Install

1. **Download** the latest `XL Edge.xlam` from the
   [Releases](https://github.com/wfphillips128/xl-edge-excel-addin/releases) page.
   Each release lists the file's SHA-256 so you can check the download (see
   [Security](#security)).
2. **Unblock it.** Excel blocks macros in any file downloaded from the internet.
   Right-click `XL Edge.xlam` → **Properties** → tick **Unblock** → **OK**.
   *Without this step the ribbon tab will not appear.* This is Windows security
   policy, not a fault in the add-in.
3. **Load it.** Either double-click the file, or add it permanently through
   **File → Options → Add-ins → Manage: Excel Add-ins → Go → Browse**.
4. An **XL Edge** tab appears in the ribbon.

---

## What it does

### LAMBDA Studio — the headline

Custom LAMBDA functions are powerful and almost impossible to manage. They live
in Name Manager, one workbook at a time, with a text box for a formula and
nowhere to record what the thing actually does. Moving one between workbooks
means copying strings by hand.

![The LAMBDA Tools menu open on its Manage LAMBDA Library submenu, showing inject, import, export and gist commands](xl-edge-ribbon.png)

LAMBDA Studio replaces that with a real library:

- **Filter box + dropdowns** — search the stored library, and see the LAMBDAs
  already defined in the active file, side by side.
- **Inject** a selected LAMBDA, or the entire library, into the active workbook —
  or pull LAMBDAs straight **from a GitHub gist**.
- **Manage the library** — rename, add a description, delete.
- **Import / export in two formats** — an **Excel workbook** for handing to a
  colleague, and the **Advanced Formula Environment gist text** format for
  anyone publishing to GitHub.
- **Round-trip with the active file** — import a LAMBDA (or all of them) from the
  workbook you're in back into the library.

The library ships with **five** LAMBDAs to start — `fxZScore`, `fxZOutlier`,
`fxZOutlierHigh`, `fxZOutlierLow` and `fxSlicerSelection` — and the rest is
yours to fill. (Before 2.21 it also carried the 56 Monte Carlo functions; those
now ship separately, below, and install only where they are used.)

Under the hood every operation is normalised to a single shape —
`(name, formula, description)` — so each menu item is just a *source* paired with
a *sink*. Adding a new source later (a different site, a database) is one
function, not a new menu.

### Panel Charts

**Stat Tools → Create Panel Chart** builds a grid of small charts — one chart per
region, product or partner, all sharing a single scale — as **one native chart
object**, not R × C copies whose axes drift apart the moment the data changes.

Select a block of data first to build from it, or run it with nothing selected
to get a placeholder block to paste your own numbers over. It lands on its own
new sheet, with print setup already fixed to one landscape page.

The whole grid runs two coordinate systems through one plot area: the primary
axes carry the data, with every panel's periods laid end to end; the secondary
axes carry the furniture — dividers, band rules, baselines, panel titles and
the tick labels that stand in for the hidden value axis. Every band is a
miniature copy of the same scale, which is what makes the panels comparable.

Line and bar orientations, and a self-check (`PanelSelfCheck`) that exercises
the geometry with every workbook closed.

### LAMBDA Solver

**Stat Tools → LAMBDA Solver...** opens a Solver-style dialog: set the objective
cell, Max / Min / Value Of, the variable cells and the constraints, then Solve.
It uses the free [Solver LAMBDAs](https://gist.github.com/wfphillips128/ba5673a3b89861d6f6e991e145d59d87),
Excel LAMBDA functions written from scratch that do the jobs of Excel's Solver
add-in:

- **Smooth Nonlinear** (augmented Lagrangian with quasi-Newton steps). Use
  Smooth Nonlinear where Excel Solver would use GRG Nonlinear.
- **Simplex LP**, with branch and bound for integer and binary cells.
- **Evolutionary** (differential evolution) and **Nelder-Mead** for
  non-smooth problems.

The dialog reads and writes Excel Solver's own saved model, so a sheet set up
for Excel's Solver opens filled in. After a solve you choose Keep or Restore,
and you can insert a **live formula** that solves the model again whenever its
inputs change. XL Edge turns the cells between the variables and the objective
into one LAMBDA, and says so plainly when a model can't be turned into one
(OFFSET, INDIRECT, random functions, or longer than Excel's formula limit).
These solvers run as formulas, so they suit models with up to a few dozen
variable cells. See the [Solver guide](docs/guides/XL-Edge-Guide-Solver.pdf).

<table>
<tr>
<td width="50%" valign="top"><img src="solver-chart-budget.png" alt="A line chart of the best profit at each advertising budget: profit climbs to $74,817 at a $50,000 budget, then flattens just below $80,000"></td>
<td width="50%" valign="top"><img src="solver-chart-frontier.png" alt="A chart of the best portfolio return at each level of risk: an orange line above single stocks A, B and C, with the optimal plan on it and the starting plan just below"></td>
</tr>
<tr>
<td align="center"><em>Best profit at each budget; every point is a separate solve</em></td>
<td align="center"><em>Best return at each level of risk (illustrative inputs)</em></td>
</tr>
</table>

### Monte Carlo

The **Stat Tools** menu (called Tools before 2.4) holds the statistical side of
XL Edge. Its first five fly-outs, below Create Panel Chart and LAMBDA Solver, put
Monte Carlo simulation into a workbook as **native LAMBDA formulas**, from the
inputs through to a finished chart. The functions are modern versions of the
distribution functions in tools such as XLRisk and @RISK. Three more,
[Statistical Diagnostics](#statistical-diagnostics), [Time Series](#time-series)
and [Portfolio](#portfolio), follow below.

![The Stat Tools menu: Create Panel Chart and LAMBDA Solver; Insert Monte Carlo Distribution, Copula, Statistics and Chart, and Insert Bootstrap; then under "Statistics, time series and portfolios", Insert Statistical Diagnostics, Insert Time Series and Insert Portfolio; Install or Update Monte Carlo and Statistical Tools Library; and the macro dialog, VBA editor, startup path and add-in location](xl-edge-tools.png)

> **New in 2.41:** **Impulse Response Bands** (Insert Time Series →
> Multivariate - VAR and cointegration): one shock → response pair with its
> standard error and a confidence band, period by period. VAR Backtest takes
> optional exogenous columns. A library correction: a held-out actual of exactly
> 0 no longer turns the VAR, SARIMA and Holt-Winters backtests into `#DIV/0!`.
> Library **v0.9.1 (218 functions)**. Two new [guides](#guides) take a VAR from
> first look to forecast, on a business pipeline and on real US macro data.
>
> **New in 2.4:** **bootstrap** and **portfolio** fly-outs; **regression
> diagnostics**, Box-Cox, Benford and the **confidence ellipse**; and a much
> larger **time series** menu: Holt-Winters, unit-root and trend tests, and
> **multivariate VAR / VECM**. Everyday commands moved off this menu to Format
> Tools and Formula Tools. The library is now **v0.9.0 (217 functions, 81
> new)**, bundled in the add-in and installed on demand, offline. Nine
> [guides](#guides) walk through the tools on worked examples. See the
> [changelog](CHANGELOG.md).

![The Stat Tools menu open on Insert Monte Carlo Distribution, with the Continuous fly-out showing a grid of thirty-two distributions from beta and Cauchy to metalog, truncated normal, uniform and Weibull](xl-edge-monte-carlo.png)

- **Insert Monte Carlo Distribution ▸** — pick from 41 distributions, each with
  a small picture of its shape:
  - *Continuous (32):* Beta, Cauchy, Chi-squared, Cumulative, Erlang,
    Exponential, F, Gamma, Gumbel, Half-Cauchy, Half-normal, Half-Student t,
    Inverse chi-squared, Inverse gamma, Inverse Gaussian, Laplace, Logistic,
    Lognormal, Metalog, Noncentral beta, Noncentral F, Noncentral t, Normal,
    Pareto, PERT, Skew normal, SPT metalog, Student t, Triangular, Truncated
    normal, Uniform, Weibull. The **metalog** is fitted to a range of data or to
    quantiles; the **SPT metalog** to a P10 / P50 / P90 estimate.
  - *Discrete (9):* Benford, Bernoulli, Binomial, Discrete, Discrete Uniform,
    Geometric, Hypergeometric, Negative Binomial, Poisson

  ![The Discrete group of the same fly-out: Benford, Bernoulli, Binomial, Discrete, Discrete Uniform, Geometric, Hypergeometric, Negative Binomial and Poisson](xl-edge-monte-carlo-discrete.png)

  It prompts for each parameter and writes an ordinary formula such as
  `=fx.RiskPertλ($C$4, $C$5, $C$6, MC_Trials, 7)`. The trial count lives in one
  workbook name (`MC_Trials`), and every input gets its own stream id so the
  inputs stay independent. Optional parameters (a beta's bounds, a truncated
  normal's limits) can be left out by typing `none`.

- **Insert Monte Carlo Copula ▸** — a block of **correlated uniforms**, one
  column per input. Feed one column into each distribution's `Trials` argument
  and the inputs move together while each keeps its own distribution:
  Gaussian, Student t, Clayton (joint crashes), Gumbel (joint booms) and Frank,
  plus Clayton and Frank with **negative dependence** for two inputs.

  ![The Insert Monte Carlo Copula fly-out: Gaussian (Normal), Student t, Clayton, Gumbel and Frank, then Clayton and Frank under Negative dependence (2 variables)](xl-edge-monte-carlo-copula.png)

- **Insert Monte Carlo Statistics ▸** — for a selected spilled result:
  - **Statistics** (12 × 2) or **Detailed Statistics** (33 × 2), named and
    ordered like the Analysis ToolPak, with the variable's name on top;
  - **Variables Table** and **Variables Table (Detailed)** — the same for
    several results at once, one column each;
  - **Histogram Data** — bin centres and counts;
  - **Risk Measures** — **VaR**, **CVaR** and **Expected Shortfall** at a
    confidence level you choose. Trials are read as P&L unless you say they are
    losses; either way the loss is reported as a positive number.

  ![The Insert Monte Carlo Statistics fly-out: Statistics and Detailed Statistics for a single variable, the Variables Table and Variables Table (Detailed), Histogram Data and Risk Measures](xl-edge-monte-carlo-stats.png)

- **Insert Monte Carlo Chart ▸** — writes the chart data and draws a **native
  Excel chart** from it, with the title linked to a cell, so it redraws when the
  model, seed or bin count changes: **Histogram + S-Curve**, **Outcome
  Histogram (P10 / P50 / P90)**, **Tornado (Sensitivity)** (select the output
  first, then Ctrl-click each input) and **Fan Chart (Time Series)** (see
  [Time Series](#time-series)).

  ![The Insert Monte Carlo Chart fly-out: Histogram + S-Curve, Outcome Histogram (P10 / P50 / P90), Tornado (Sensitivity) and Fan Chart (Time Series)](xl-edge-monte-carlo-charts.png)

  <table>
  <tr>
  <td width="33%" valign="top"><img src="mc-chart-s-curve.png" alt="A histogram of simulated gross profit with an orange S-curve rising from 0% to 100%"></td>
  <td width="33%" valign="top"><img src="mc-chart-outcome-histogram.png" alt="An outcome histogram with the central bars between P10 174.2 and P90 706.1 in orange and dashed lines at P10, P50 395.5 and P90"></td>
  <td width="33%" valign="top"><img src="mc-chart-tornado.png" alt="A tornado chart: volume moves gross profit most, then price, then cost"></td>
  </tr>
  <tr>
  <td align="center"><em>Histogram + S-Curve</em></td>
  <td align="center"><em>Outcome Histogram</em></td>
  <td align="center"><em>Tornado</em></td>
  </tr>
  </table>

  *Illustrative charts from synthetic inputs: a gross profit model of price,
  volume and cost. In the tornado, grey is an input in its lowest 10% of trials
  and orange its highest; cost runs the other way because higher cost lowers
  profit.*

- **Insert Bootstrap ▸** — how sure are your numbers? Resample your own data,
  with no distribution assumed: a **Bootstrap Distribution** of any statistic,
  a **Bootstrap Confidence Interval** (BCa, percentile or basic), and **Bootstrap
  Regression** standard errors. Block resampling keeps time-series order
  intact. See the [Bootstrap guide](docs/guides/XL-Edge-Guide-Bootstrap.pdf).

  ![The Insert Bootstrap fly-out: Bootstrap Distribution, Bootstrap Confidence Interval and Bootstrap Regression](xl-edge-bootstrap.png)

- **Install or Update Monte Carlo and Statistical Tools Library** — installs
  from the copy **bundled in the add-in** (no internet needed): **Yes** installs what the workbook's
  formulas use, **No** installs the full library. You rarely need it, because
  every command above installs what it uses as it goes.

Each distribution is a **non-volatile dynamic array**: one cell spills every
trial, and a model recalculates only when its own inputs change, because the
randomness is keyed to a seed rather than to `RAND`. (For live resampling, pass
`fx.RiskRandλ(Trials)` as a distribution's `Trials`; the old `"RAND"` method of
`fx.RiskUλ` is retired.) The add-in only
*writes* the formulas — the functions themselves are defined names inside the
workbook — so a finished model keeps calculating for people who have never
installed XL Edge.

The library is also published as two public gists for anyone without the
add-in: the
[Monte Carlo gist](https://gist.github.com/wfphillips128/f91bff77212ab2c3d8f55a4f0a51b8b6)
(90 functions) and the
[Time Series & Statistics gist](https://gist.github.com/wfphillips128/96171c91caba82aa708b12b9f8f575ce)
(137). Each is self-contained, and both can go into one workbook. The full
function reference, conventions and attribution are on the
[Monte Carlo](https://edgewisedata.com/projects/monte-carlo-lambdas) and
[Time Series and Statistical LAMBDAs](https://edgewisedata.com/projects/time-series-lambdas)
project pages. Guides: [Monte Carlo](docs/guides/XL-Edge-Guide-Monte-Carlo.pdf)
and [Copula](docs/guides/XL-Edge-Guide-Copula.pdf).

### Time Series

**Stat Tools → Insert Time Series ▸** simulates values over time — prices,
rates, volumes, returns — as **paths: one row per trial, one column per
period**, from a single cell. It also fits, tests and forecasts a history: 57
commands in all.

![The Insert Time Series fly-out in six groups: Simulate paths (GBM, jump-diffusion, OU, CIR, ARMA, ARIMA, GARCH / GJR); Fit to a history (a fit for each); Seasonal ARIMA (fit, forecast table, simulated paths, backtest, rank orders); Holt-Winters (fit, forecast table, simulated paths, backtest); Test a series (correlogram, ARCH-LM, unit-root tests, autocovariance matrix, two trend tests); and four sub-menus: Multivariate - VAR and cointegration, Decomposition smoothing and gaps, AR structure and spectrum, and Forecast accuracy](xl-edge-time-series.png)

- **Simulate paths** — geometric Brownian motion, jump-diffusion (Merton), mean
  reversion (Ornstein-Uhlenbeck), square-root mean reversion (CIR), ARMA,
  ARIMA (p, 1, q) and GARCH / GJR returns, with optional fat-tailed Student t
  shocks.
- **Fit to a history** — a Parameter / Estimate block for each model, from your
  data; point the simulator's arguments at it.
- **Seasonal ARIMA (SARIMA)** — for monthly or other seasonal series: fit a
  model (the airline model by default), write a **forecast table with a P10–P90
  band**, simulate continuations, **backtest** against held-out periods, and
  **rank** twelve candidate orders by AIC.
- **Holt-Winters** exponential smoothing — level, trend and season: fit,
  forecast table, simulated paths and backtest.
- **Test a series** — **Correlogram** (ACF, PACF, Ljung-Box), **ARCH-LM**,
  **Unit Root Tests** (ADF, Phillips-Perron, KPSS), an **Autocovariance
  Matrix**, and **trend tests** (Cochrane-Orcutt, and a bootstrap version).
- **Multivariate - VAR and cointegration ▸** — for several series that move
  together: select the lag order, fit a VAR, then its stability, **impulse
  responses** and their **confidence bands**, variance decomposition, **Granger causality** and a residual
  portmanteau test; forecast, simulate and backtest it. For levels that move
  together, the **Johansen** test and a **VECM** fit and forecast. Plus
  cross-correlation for leads and lags.
- **Decomposition, smoothing and gaps ▸**, **AR structure and spectrum ▸**
  (Yule-Walker and Burg fits, factor table, periodogram, smoothed spectrum)
  and **Forecast accuracy ▸** (accuracy measures and rolling-window RMSE).

Guides: [SARIMA](docs/guides/XL-Edge-Guide-SARIMA.pdf),
[Correlogram](docs/guides/XL-Edge-Guide-Correlogram.pdf),
[Multivariate Time Series](docs/guides/XL-Edge-Guide-Multivariate-Time-Series.pdf),
[VAR 1 Business Forecasting](docs/guides/XL-Edge-Guide-VAR-1-Business-Forecasting.pdf)
and [VAR 2 Real Macro Data](docs/guides/XL-Edge-Guide-VAR-2-Real-Macro-Data.pdf).

Any block of paths feeds **Insert Monte Carlo Chart → Fan Chart**: the P10–P90
band over time, the median, and an optional plan line. Below, the fan chart is
drawn from the SARIMA forecast's own simulated paths, with a stretch plan.

<table>
<tr>
<td width="50%" valign="top"><img src="ts-sarima-forecast.png" alt="Three years of monthly sales and a 24-month SARIMA forecast continuing the seasonal pattern between dashed P10 and P90 lines"></td>
<td width="50%" valign="top"><img src="ts-chart-fan.png" alt="A fan chart of the same monthly sales from the SARIMA's simulated paths: a shaded P10 to P90 band following the seasonal pattern, a median line and a dashed stretch plan above it"></td>
</tr>
<tr>
<td align="center"><em>SARIMA forecast</em></td>
<td align="center"><em>Fan Chart</em></td>
</tr>
</table>

*Illustrative; synthetic data.*

### Statistical Diagnostics

**Stat Tools → Insert Statistical Diagnostics ▸** checks a table of history
(one variable per column), or several simulated results side by side, before
you trust them as model inputs. Each writes one labelled block, and XL Edge
checks there is room for it first.

![The Insert Statistical Diagnostics fly-out in three groups: Correlation and normality (Correlation Matrix, Covariance Matrix, Normality Tests, Multicollinearity (VIF), Eigenvalues and Condition Number, Outliers and Leverage); Regression (Linear Regression, Regression Residuals, Heteroskedasticity, Serial Correlation, Functional Form, Regression with AR Errors); and Distribution checks (Box-Cox Transform Fit, Benford Test, Confidence Ellipse)](xl-edge-diagnostics.png)

- **Correlation Matrix** (Pearson or Spearman, with R², p-values or significance
  below the diagonal) and **Covariance Matrix**. The bare correlation matrix
  feeds straight into the Gaussian copula.
- **Normality Tests** — Shapiro-Wilk, Anderson-Darling and Jarque-Bera, each
  with a p-value and a verdict.
- **Multicollinearity (VIF)**, **Eigenvalues and Condition Number**, and
  **Outliers and Leverage** (Mahalanobis distance and hat-matrix leverage).
- **Regression** — Y in one column, X in one or more: **Linear Regression**,
  **Regression Residuals**, and the standard checks on them:
  heteroskedasticity (**Breusch-Pagan**, **White**), serial correlation
  (**Breusch-Godfrey**), functional form (**Ramsey RESET**), and **regression
  with AR errors** (Cochrane-Orcutt).
- **Distribution checks** — **Box-Cox** transform fit, a **Benford** test, and
  a **Confidence Ellipse** for two variables, drawn over the data as a chart.

Guides: [Outliers and Leverage](docs/guides/XL-Edge-Guide-Outliers-and-Leverage.pdf)
and [Confidence Ellipse](docs/guides/XL-Edge-Guide-Confidence-Ellipse.pdf).

![A correlation matrix with p-values below the diagonal, and a multicollinearity block of VIF, tolerance and R squared, for five synthetic variables](ts-diagnostics.png)

### Portfolio

**Stat Tools → Insert Portfolio ▸** builds a mean-variance portfolio model in
four live formulas, from a table of returns (one asset per column):

![The Insert Portfolio fly-out: Covariance Estimate, Efficient Portfolios (GMVP, Tangency), Efficient Frontier (+ chart) and Portfolio Mean and SD](xl-edge-portfolio.png)

- **Covariance Estimate** — the sample matrix, or one of three steadier
  estimates: single-index (each asset's beta on a market series), constant
  correlation, or shrinkage toward the diagonal.
- **Efficient Portfolios (GMVP, Tangency)** — the global minimum-variance
  portfolio and, given a risk-free rate, the highest-Sharpe tangency portfolio,
  each with its mean, SD, Sharpe ratio and weights.
- **Efficient Frontier (+ chart)** — the whole frontier with each asset, both
  portfolios and the capital market line, drawn as a native chart.
- **Portfolio Mean and SD** — for any set of weights you type.

See the [Portfolio guide](docs/guides/XL-Edge-Guide-Portfolio.pdf).

### Productivity Tools

Macros refactored to modern VBA standards for speed and reliability, grouped on
the ribbon:

- **Page setup & footers** — standard page setup, portrait/landscape switches,
  confidentiality-footer management, insert company name.
- **Format Tools** (30 commands) — expand/collapse the formula bar, toggle
  gridlines, speak cell contents, unmerge & center across (selection, selected
  sheets or all sheets), number-scale and date-format toggles,
  financial-formatting presets, font/colour/fill toggles, indent handling,
  remove empty rows & columns, strip special formatting, set row heights /
  column widths across a selection or the whole sheet, and more.
- **Undo** — Ctrl+Z takes back the latest command that changed cell contents or
  formats, even over several sheets. It does not cover removing empty rows or
  columns, Shrink File, deleting styles, page setup or pivot table formatting.
- **Reconcile Two Lists** (in Formula Tools) — compares two lists, such as a
  ledger and a bank statement, by the total amount per key, with a tolerance and
  one or two key columns. The result is a new workbook: differences, keys only in
  one list, matched keys and rows left out. The summary says at the top whether
  the lists agree, and checks that every source row is in the report.
- **Copy Styles Between Workbooks** (in Format Tools) — copies the cell styles you
  tick from one open workbook to another. When a name is taken, keep the style
  there, replace it, or add the copy under a new name.
- **Workbook Analysis** (in Formula Tools) — one window that lists what is in a
  workbook: warnings, hidden sheets, links, every kind of formula (errors,
  inconsistent, typed numbers, references to blank cells…), inputs nothing uses,
  names and formats, each with its count. Tick one or more worksheets to filter
  the lists; the whole workbook is still read, so an input used on another sheet
  is never called unused. Double-click a row to go to the cell, or **Export to
  Excel** for a report with tie-out checks. It changes nothing in the workbook.
- **Model Map** (in Formula Tools) — draws each worksheet as a map of its
  formulas: copied from the left, from above or both, new, or repeated from
  elsewhere on the sheet. Dynamic arrays are marked with the range they fill.
  Formulas and typed numbers that break a pattern stand out and are listed, most
  important first, with a review checklist and statistics on distinct formulas
  and blocks. It writes to a new workbook, or paints the model in colors you can
  remove again. Double-click a map cell to go to that cell in the model.
- **Formula Tools** (41 commands) — fill right/down, wrap with `ROUND` /
  `IFERROR` / parentheses / sign-flip, convert to absolute or relative
  references, change `SUM` to `SUBTOTAL`, list a formula as text,
  trim/prefix/suffix text, a **Multiply or Divide Range** sub-menu (by 1000 or
  by a selected value), a **Change Case of Text** sub-menu, copy sheets to a new
  file without formulas, remove formulas from a selection / sheet / workbook,
  and shrink the file.
- **Stat Tools** — the statistical menus above, plus quick jumps to the macro
  dialog, VBA editor, startup path and add-in location.

<table>
<tr>
<td width="50%" valign="top"><img src="xl-edge-format-tools.png" alt="The Format Tools menu: formula bar, gridline, speak-cells and unmerge commands; number-scale and date toggles and financial formatting presets; font, colour, fill and indent toggles; remove empty rows and columns, borders and special formatting; copy styles between workbooks and delete custom styles; and row-height / column-width commands"></td>
<td width="50%" valign="top"><img src="xl-edge-formula-tools.png" alt="The Formula Tools menu: find formula problems, workbook analysis, model map, reconcile two lists, fill right and down, list formula as text, wrap with ROUND / IFERROR / parentheses / flip sign, change signs, SUM to SUBTOTAL, absolute and relative refs, exact copy, blanks and text trim / prefix / suffix commands, the Multiply or Divide Range and Change Case of Text sub-menus, copy sheets without formulas, remove formulas and shrink file"></td>
</tr>
<tr>
<td align="center"><em>Format Tools</em></td>
<td align="center"><em>Formula Tools</em></td>
</tr>
</table>

### Settings & About

A settings form and an About dialog. Constants (footer text, default row
heights and column widths, formula-bar sizes) live in the settings store, so the
defaults are yours to change without touching code.

**Keyboard shortcuts.** Five Ctrl-Shift shortcuts are on by default: **1** number
formats, **3** date formats, **R** fill right, **D** fill down and **U**
expand/collapse the formula bar. In **Settings > Shortcuts** you can change those
keys, give one to number scale, font size, fonts, font colours or fill colours,
or turn all XL Edge shortcuts off. Keys you don't use stay Excel's own. Changes
apply on Save, with no restart.

<img src="xl-edge-settings-shortcuts.png" width="480" alt="The Shortcuts page of XL Edge Settings: a switch for all XL Edge shortcuts and one drop-down for each of the ten commands. Number formats, date formats, fill right, fill down and the formula bar have a Ctrl-Shift key; number scale, font size, fonts, font colors and fill colors are Off. A note beside some keys says what Excel itself uses them for.">

---

## Guides

Twelve guides walk through the more involved tools on a worked example. Each one
is a US Letter PDF with an **example workbook** whose numbers the guide quotes.
The workbooks carry their own `fx.Risk…λ` functions in Name Manager, so they
open and calculate **without XL Edge** (Microsoft 365 needed).

| Guide | Example workbook | What it answers |
|---|---|---|
| [Bootstrap](docs/guides/XL-Edge-Guide-Bootstrap.pdf) | [xlsx](docs/guides/XL-Edge-Example-Bootstrap.xlsx) | How sure are your numbers? |
| [Confidence Ellipse](docs/guides/XL-Edge-Guide-Confidence-Ellipse.pdf) | [xlsx](docs/guides/XL-Edge-Example-Confidence-Ellipse.xlsx) | An interval for two variables at once |
| [Copula](docs/guides/XL-Edge-Guide-Copula.pdf) | [xlsx](docs/guides/XL-Edge-Example-Copula.xlsx) | When your inputs move together |
| [Correlogram](docs/guides/XL-Edge-Guide-Correlogram.pdf) | [xlsx](docs/guides/XL-Edge-Example-Correlogram.xlsx) | Reading a series' memory |
| [Monte Carlo](docs/guides/XL-Edge-Guide-Monte-Carlo.pdf) | [xlsx](docs/guides/XL-Edge-Example-Monte-Carlo.xlsx) | Should we build Plant 2? |
| [Multivariate Time Series](docs/guides/XL-Edge-Guide-Multivariate-Time-Series.pdf) | [xlsx](docs/guides/XL-Edge-Example-Multivariate-Time-Series.xlsx) | Series that move together (VAR, VECM) |
| [Outliers and Leverage](docs/guides/XL-Edge-Guide-Outliers-and-Leverage.pdf) | [xlsx](docs/guides/XL-Edge-Example-Outliers-and-Leverage.xlsx) | Finding the observations that don't fit |
| [Portfolio](docs/guides/XL-Edge-Guide-Portfolio.pdf) | [xlsx](docs/guides/XL-Edge-Example-Portfolio.xlsx) | The efficient frontier in four formulas |
| [SARIMA](docs/guides/XL-Edge-Guide-SARIMA.pdf) | [xlsx](docs/guides/XL-Edge-Example-SARIMA.xlsx) | Forecasting a series with a yearly rhythm |
| [Solver](docs/guides/XL-Edge-Guide-Solver.pdf) | [xlsx](docs/guides/XL-Edge-Example-Solver.xlsx) | Seven classic problems, solved by live formulas |
| [VAR 1 Business Forecasting](docs/guides/XL-Edge-Guide-VAR-1-Business-Forecasting.pdf) | [xlsx](docs/guides/XL-Edge-Example-VAR-1-Business-Forecasting.xlsx) | Forecasting revenue from the orders pipeline (simulated, so every estimate can be graded against the truth) |
| [VAR 2 Real Macro Data](docs/guides/XL-Edge-Guide-VAR-2-Real-Macro-Data.pdf) | [xlsx](docs/guides/XL-Edge-Example-VAR-2-Real-Macro-Data.xlsx) | Inflation, unemployment and the Fed's rate, on FRED data |

The guides are also at [edgewisedata.com/xl-edge](https://edgewisedata.com/xl-edge).
Every example uses simulated, illustrative or public-domain data; each
workbook's Read me sheet gives its source.

---

## Source

**The source in this repository is what the add-in is built from.** Every
release `.xlam` is built from it by a script, not assembled by hand:

| Path | What it holds |
|---|---|
| [`src/modules`](src/modules), [`src/forms`](src/forms), [`src/objects`](src/objects) | All the VBA code (UTF-8 text; forms include their `.frx` designer data) |
| [`src/ribbon`](src/ribbon) | The ribbon (`customUI14.xml`) and its 114 icons |
| [`data`](data) | The settings, company list and LAMBDA library the add-in ships with |
| [`tools/build.py`](tools/build.py) | Builds `XL Edge.xlam` in a private, hidden Excel: imports the code, builds the hidden sheets, compiles, adds the ribbon, and checks the result |
| [`tools/release.py`](tools/release.py) | The release gates (see [Security](#security)) |
| [`security`](security) | The scanners' accepted-findings policy and scripts |

To build it yourself you need Windows Excel with *Trust access to the VBA
project object model* switched on, and Python 3.12 with `pywin32`:
`python tools\build.py --edition main`.

The macros were refactored by Claude Code using the author's
`excel-macro-optimizer` skill, to apply modern coding standards for speed,
reliability and maintainability. The build and release process was set up by
Claude Code in November 2026.

---

## Security

Every change is scanned, and so is every release file. In summary:
- **olevba and MacroRaptor:** the macro checks antivirus analysts use;
- **ClamAV and YARA-X**, with the full YARA Forge rule set;
- **Semgrep**, **pip-audit** and **zizmor**.

Anything a scanner flags must be explained in
[`security/accepted-findings.json`](security/accepted-findings.json), with a
reason checked against the code, the reviewer who signed it off, and an expiry
date.

[SECURITY.md](SECURITY.md) covers:
- what XL Edge can and cannot do on your PC;
- every check and when it runs;
- how to verify a download;
- what these checks do **not** prove (XL Edge is not yet code-signed);
- how to report a vulnerability privately.

The security process is modelled on
[xlide](https://github.com/WilliamSmithEdward/xlide_vbide) and Cloudflare's
[security-audit skill](https://github.com/cloudflare/security-audit-skill), both
MIT; see [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).

---

## Feedback and contributing

- **Bugs and ideas:** open an [issue](https://github.com/wfphillips128/xl-edge-excel-addin/issues).
  Issues are public and searchable, so check there first.
- **Security problems:** report privately, as [SECURITY.md](SECURITY.md) describes, not in an issue.
- **Changes:** see [CONTRIBUTING.md](CONTRIBUTING.md) for the process, the coding rules and
  how to run the tests.

---

## Licence

MIT — see [LICENSE](LICENSE). Free to use, free to modify, no attribution
required.
