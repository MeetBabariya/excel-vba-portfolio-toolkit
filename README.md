# 📗 Excel VBA Portfolio Risk Toolkit

An **advanced Microsoft Excel / VBA** project: a macro-driven toolkit that reads a
table of asset prices and produces a formatted **portfolio risk report** — annualized
return, volatility (via the full covariance matrix), Sharpe ratio, and parametric
Value-at-Risk — complete with an auto-generated chart.

Built to demonstrate **advanced VBA** — object-oriented class modules, the covariance
math behind portfolio risk, a version-independent inverse-normal implementation,
`Scripting.Dictionary`, structured error handling, and programmatic worksheet &
chart automation.

---

## Why this project

Many analyst and finance roles list **"advanced Excel / VBA"** as a requirement. This
goes well beyond recorded macros: it's a small, well-structured VBA application with
real OOP and quantitative logic — the kind of automation an analyst builds to turn a
raw price table into a decision-ready risk report in one click.

## What it does

Given a sheet of dated closing prices for several assets, running one macro produces a
**Report** sheet containing:

- **Portfolio metrics** — annualized return, annualized volatility (covariance-based),
  Sharpe ratio, and 1-day parametric VaR at 95% and 99%
- **Per-asset table** — weight, annualized return, and annualized volatility
- **A column chart** of annualized volatility by asset

## Advanced VBA techniques demonstrated

| Technique | Where |
|-----------|-------|
| Object-oriented **class modules** | `clsAsset.cls`, `clsPortfolio.cls` |
| Property procedures (`Get`/`Let`) | `clsAsset.cls` |
| **Covariance-matrix** portfolio volatility | `clsPortfolio.DailyVolatility` |
| Numeric algorithm (Acklam inverse-normal) | `modRiskMetrics.RiskMetrics_NormInv` |
| `Scripting.Dictionary` for config lookup | `modMain.LoadWeights` |
| Dynamic arrays & array processing | throughout |
| Structured **error handling** (`On Error`) | `modMain`, helpers |
| Programmatic sheet creation, formatting, borders/fills | `modReport.bas` |
| **Chart generation** via VBA | `modReport.AddVolatilityChart` |

## Repository layout

```
excel-vba-portfolio-toolkit/
├── src/
│   ├── clsAsset.cls        # class: one asset (prices, returns, stats)
│   ├── clsPortfolio.cls    # class: weighted portfolio (return, vol, VaR, Sharpe)
│   ├── modRiskMetrics.bas  # mean, std dev, covariance, inverse-normal
│   ├── modMain.bas         # entry point: read data → build portfolio
│   └── modReport.bas       # formatted report sheet + chart
├── data/
│   └── sample_prices.csv   # sample data to test with
└── README.md
```

> VBA source is version-controlled as exported `.bas` / `.cls` text modules — the
> standard way to keep VBA under Git.

## How to run it

1. Open a new Excel workbook and save it as **`.xlsm`** (macro-enabled).
2. Press **Alt + F11** to open the VBA editor.
3. **File → Import File…** and import all files from `src/`
   (`clsAsset.cls`, `clsPortfolio.cls`, `modRiskMetrics.bas`, `modMain.bas`, `modReport.bas`).
4. Add a sheet named **`Prices`** and paste in `data/sample_prices.csv`
   (row 1 = `Date, AAPL, MSFT, NVDA`; rows below = dates + closing prices).
5. *(Optional)* add a **`Weights`** sheet — column A ticker, column B weight — to set
   custom weights; otherwise assets are equal-weighted.
6. Back in the editor, place the cursor inside `RunPortfolioAnalysis` and press **F5**
   (or add a button on the sheet and assign the macro).
7. Read the generated **Report** sheet.

## Design decisions

- **OOP over spaghetti macros.** Separating `clsAsset` and `clsPortfolio` keeps the math
  testable and the code readable — the difference between "recorded a macro" and
  "engineered a tool."
- **Real covariance math**, not a naive weighted average of volatilities — portfolio
  risk depends on correlations between assets.
- **Version-independent numerics.** VaR uses a self-contained inverse-normal
  approximation rather than relying on a specific Excel version's worksheet function.
- **Git-friendly.** Modules are stored as exported text so the VBA is diff-able and
  reviewable.

## Possible extensions

- Historical (non-parametric) VaR using `RiskMetrics_Percentile`
- A `UserForm` for interactive weight entry
- Pull live prices via `QueryTables` / Power Query
- Monte Carlo simulation of portfolio paths

---

*Built by [Meet Babariya](https://github.com/MeetBabariya).*
