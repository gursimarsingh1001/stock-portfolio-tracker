# Stock Portfolio Tracker & Return Analysis

An AI-assisted beginner Excel project that tracks a sample stock portfolio. All ticker labels and prices are fictional. Prices are entered manually; there is no live data feed.

## Generate the Excel workbook

```sh
python -m pip install -r requirements.txt
python generate_workbook.py
```

This produces `Stock_Portfolio_Tracker.xlsx` locally. The workbook generator reproduces the sample data, formulas and charts.

## How to use
Open `Stock_Portfolio_Tracker.xlsx` in Excel. Replace the blue input cells on Holdings with quantities, purchase prices and current prices. Review the Dashboard for the total investment, current value, unrealized profit/loss and allocation chart.

## Calculations
- Invested amount = quantity × purchase price.
- Current value = quantity × current price.
- Unrealized P/L = current value minus invested amount.
- Return = unrealized P/L / invested amount.
- Allocation weight = holding value / total current portfolio value.

Example portfolio: INR 53,000 invested, INR 55,500 current value, INR 2,500 unrealized gain (4.72%). These simple returns exclude dividends, fees, taxes and cash flows; they are not annualized.

## Data note
The workbook is an educational example with synthetic data.
