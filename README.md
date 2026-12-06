# QRA: quantitative risk analysis in the browser

A web app for analysing a risk register with Monte Carlo simulation. You list the
risk events, say how likely each is and what it would cost, and the app shows the
range of total risk cost: P50, P80, P90 and everything in between.

It runs entirely in the browser. There is no server, no sign-in, and nothing you
enter leaves your computer.

## What it does

- **Risk register.** Each risk event has a chance (%) and an impact if it
  happens. By default the impact is PERT, with a minimum, most likely and
  maximum; the same value in all three boxes is a fixed impact. Type the rows
  into the table or paste them from Excel.
- **27 distributions.** The impact can follow any of them instead: Triangular,
  Normal, Lognormal, Uniform, Beta, Gamma, Weibull, Pareto, Poisson, Binomial and
  the rest (the full list is below). The table names the values each one needs
  and applies its rules, such as a standard deviation above 0.
- **Allocation.** For a public-private partnership, each risk is marked Retained
  (kept by the agency), Transferred (passed to the private partner) or Shared,
  with the % retained. When the register has both, a run gives three results:
  the total risk cost, the retained risk and the transferred risk.
- **Correlation matrix.** Risks are independent unless you say otherwise. Where
  two risks tend to happen together, enter a rank correlation (-1 to 1) for the
  pair. It is applied with the Iman-Conover method, so each risk keeps its own
  distribution.
- **Simulation.** 1,000 to 50,000 iterations, Latin Hypercube or Monte Carlo
  sampling, a seed for repeatable results, and an option to stop early once the
  results are stable.
- **Results.** P50 / P80 / P90, the chance a contingency allowance is enough, an
  S-curve, a histogram, what drives the result (four views), statistics from P1
  to P99, and what each risk actually took in the run.
- **Excel in and out.**
  - **Template** creates a blank workbook to fill in in Excel.
  - **Save** writes the register to the same layout; **Open** reads it back.
  - **Download results (Excel)** makes a report: a summary with native Excel
    charts, statistics, the risks, and the data behind the charts.
  - Results and every iteration can also be downloaded as CSV.

## Running it

You need [Node.js](https://nodejs.org) 20 or later.

```
npm install
npm start          # serves the app at http://localhost:3100
npm run build      # writes the finished page to dist/
```

After `npm run build`, open `dist/index.html` in Edge or Chrome, or copy the
`dist` folder to any web host or shared drive. It is a static page.

Opened straight from disk, Chrome and Edge don't allow background workers, so the
page is busy for the moment a run takes. Served from a web address it stays
responsive.

## Using the Excel file

The template and a saved register share one layout:

| Sheet | What it holds |
|---|---|
| Instructions | How to fill the workbook in |
| Risk Register | Project name, contingency allowance, and one row per risk: probability, distribution, its values, allocation and % retained. Formula columns say which values the chosen distribution needs, and show each risk's expected value, the retained part of it, and a check of the row |
| Correlations | A matrix of the same risks. Fill in the yellow cells above the diagonal; the grey half copies them |
| Distributions | The names the Distribution column takes, the values each needs, and what each is for. The register's formulas read it |
| Results | Only in a file saved after a run: the figures from that run |

The matrix is matched to the register by the IDs (R01, R02, ...), so don't
insert rows in Excel. Saving from the app always leaves spare rows.

## Distributions

Leave the distribution as PERT, or choose another for any risk. Each takes the
values shown, in order:

| Group | Distributions |
|---|---|
| Common | PERT (min, most likely, max), Triangular (min, most likely, max), Normal (mean, std dev), Lognormal (mean, std dev), Uniform (min, max) |
| Continuous | Lognormal with log parameters, Beta, Beta (general), Gamma, Erlang, Exponential, Weibull, Student t, Chi-squared, Logistic, Log-logistic, Pareto, Extreme value (Gumbel), Laplace, Rayleigh |
| Discrete | Bernoulli, Binomial, Poisson, Geometric, Negative binomial, Hypergeometric, Discrete uniform |

The chance still decides whether the risk happens at all; the distribution is
what it costs when it does. In the Excel file the expected value of every
distribution is a live formula, checked against the app's own figure in the tests.

The engine also has three distributions that take lists of values (discrete
values with weights, a custom cumulative curve, a histogram). They need a range
of cells, so the register doesn't offer them.

## How it works

The simulation engine (`src/engine`) works on a spreadsheet model: cells holding
Excel-style formulas, with `SIM.EVENT(...)` and other `SIM.` functions for
uncertain inputs and `SIM.OUTPUT(...)` for the results to track. It compiles the
formulas once, checks its own base case against the model's values, then runs the
iterations and summarises each output.

The app (`src/app`) turns the risk register into such a model: one row per risk,
its retained part (cost x share kept) and transferred part, their totals as
outputs, and a correlation matrix. `src/app/model.ts` does this.

Excel files are read and written with [exceljs](https://github.com/exceljs/exceljs).
exceljs can't create charts, so `src/app/resultsWorkbook.ts` writes the chart
parts into the finished file itself, using [JSZip](https://stuk.github.io/jszip/).

```
src/app       the pages, the register model, and the Excel reading and writing
src/engine    the simulation engine: formula compiler, sampling, correlation
src/shared    distributions and the shapes of a run's request and result
src/charts    the charts on the results page (SVG)
src/ui        styles, the theme switch and the run controls
test          checks that need no browser and no server
```

## Tests

```
npm test
npm run typecheck
```

`npm test` checks the register's rules, every distribution, allocation, the correlation matrix, the
engine's results, the Excel file (save, open, the blank template, a template
filled in by hand) and the results report.
