# SmartForecast – Demand Forecasting & Decision Support

*AI-Developed Operations Management Application | MAN3506 – 10% extra-credit assignment*

**Deliverable:** [`MAN3506_SmartForecast_Application.xlsx`](MAN3506_SmartForecast_Application.xlsx). This is a formula-based Excel workbook with no macros.

It builds four time-series forecasting models from historical demand:

- simple moving average
- weighted moving average
- exponential smoothing
- linear regression (expanding window)

It then backtests all selected models on the **same** historical periods, ranks them by MAD, MSE, RMSE, MAPE or absolute MFE, and recommends the best one along with its next-period forecast.

## How to use it (no Run button needed)

1. **Dashboard → Step 1:** set *Include?* to Yes or No for each model.
2. **Step 2:** enter the number of observations N (up to 500) and the period frequency.
3. **Historical Data sheet:** paste demand, oldest first, into the blue column C. To use one of the built-in simulated test datasets instead, pick it under *Data source*.
4. **Step 3 (optional):** change the MA window, the WMA periods and weights, alpha, and the recommendation criterion.
5. Everything recalculates automatically. Read the validation status, the recommendation and the accuracy summary, then open the model sheets and the **Model Comparison** sheet.

## Workbook sheets

Dashboard · Historical Data · Moving Average · Weighted Moving Average · Exponential Smoothing · Linear Regression · Model Comparison · Instructions & Testing

## Repository contents

| Path | Purpose |
|---|---|
| `MAN3506_SmartForecast_Application.xlsx` | The application (the main deliverable) |
| `vba/SmartForecast_Wizard.bas` | *Optional* VBA module that adds the professor's pop-up workflow. Import it with Alt+F11 → File → Import, then save the workbook as .xlsm. **Not tested in Excel.** |
| `tools/build_workbook.py` | Generates the workbook (openpyxl) |
| `tools/reference_model.py` | Independent Python implementation of every model and accuracy measure |
| `tools/run_tests.py` | Automated tests: changes inputs, recalculates in LibreOffice and compares the results with Python |
| `tests/test_results.json` | Latest test results (also written into the *Instructions & Testing* sheet) |

## Verification

- **55 automated tests pass:**
  - recalculated in LibreOffice Calc and compared with the independent Python reference at a tolerance of 1e-6
  - covers the worked examples, all scenarios, parameter changes, invalid inputs, ties, zero demand, look-ahead bias and 500 observations
  - includes checks on the workbook's structure
- **Not yet tested in Microsoft Excel:** opening the file, the user interface and the VBA module. Open the file in Excel and check it before you submit.

Rebuild and retest (needs Python 3 with openpyxl, plus LibreOffice):

```bash
python tools/build_workbook.py
```

```bash
python tools/run_tests.py MAN3506_SmartForecast_Application.xlsx <path-to>/recalc.py tests/test_results.json
```

All sample data is simulated. The application was built with AI assistance (Claude), which the instructor allowed.
