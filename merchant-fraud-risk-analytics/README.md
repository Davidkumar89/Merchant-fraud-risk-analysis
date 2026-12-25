# Merchant Fraud Risk Analytics

Which card payments should a risk team review first? This personal project uses **synthetic data** (not American Express or any real company's data).

**Tools:** SQL (SQLite), Python, Excel, HTML

## Results
- Reviewing 2.9% of May-June payments catches 28.3% of fraud.
- 10.3% of alerts are fraud, against 1.05% of all test payments.
- Online Electronics (2.71%) and online Digital Goods (2.37%) are the riskiest segments.

## Method
1. Clean the raw data (180 duplicate or blank-amount rows removed).
2. Analyse monthly trend, segments and merchants in SQL.
3. Score each payment with simple rules, pick the threshold on Jan-Apr, test on May-Jun.

**Limitation:** the fraud patterns and rules were both written by the author, so results are optimistic compared with real data.

## Files
| File | Purpose |
|---|---|
| index.html | Live web view of the results |
| fraud_dashboard.xlsx | Excel dashboard with formulas |
| make_data.py | Creates payments_raw.csv |
| analyze.py | Cleans data, runs SQL, builds both dashboards |
| analysis.sql | SQL queries |

## Run
    pip install openpyxl
    python3 make_data.py
    python3 analyze.py
