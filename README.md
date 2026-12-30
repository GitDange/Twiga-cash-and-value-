# Twiga Cement: where did the cash go, and what is the business worth?

**Problem:** Tanzania Portland Cement's cash fell from TZS 131bn (end 2023) to TZS 49bn (end 2025), down 62%.

## 1. Accounting (twiga_model.xlsx, Accounts tab)
Three years of published figures, balance checks and ratios.
- Operating margin fell from 28.9% to 16.7%.
- Other operating expenses rose to TZS 23.9bn in 2025, including higher provisions for pending tax matters.
- Inventory days reached 106.

## 2. Finance (Assumptions, Forecast and Valuation tabs)
Simplified linked forecast and DCF. My base case gives about TZS 2,450 per share against a market price of TZS 6,150 (31 Dec 2025).
This is a result of my assumptions, not a recommendation. The market may expect stronger growth or margins, or use a lower discount rate.

## 3. Data analysis (sql/, analysis.py, charts/)
Over 2024 and 2025: operating cash flow TZS 208bn, dividends TZS 177bn, capital spending TZS 66bn and an acquisition TZS 40bn.
**Answer:** dividends and investment together were larger than the cash the business generated.

![Cash](charts/cash.png)
![Profit](charts/profit.png)

## Run
    pip install pandas openpyxl matplotlib
    python build.py
    python analysis.py

## Sources and limits
- Twiga Cement audited annual report 2025: https://www.twigacement.com/system/files/2026-06/Annual%20Report%202025.pdf
- Figures transcribed via https://data.africanexponent.com/company/tanzania-portland-cement-public-limited-company/
- Some balance sheet lines are grouped. The forecast leaves out finance income and holds other liabilities flat.
- Independent portfolio analysis; not affiliated with the company and not investment advice.
