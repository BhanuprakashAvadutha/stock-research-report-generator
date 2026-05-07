# Stock Research Report Generator

Automated NSE stock research report generator using **Trendlyne.com** as the sole data source.

Produces a formatted `.docx` report with:
- Company Overview & Key Metrics table
- Daily + Weekly Candlestick charts (dark theme)
- Shareholding Pie Chart
- Top Shareholders & Block/Bulk Deals
- Analyst Reports & Key Triggers
- Final Verdict (Bullish/Bearish factors)
- SEBI-compliant Disclaimer & Disclosure

## Usage

### Single Stock (Jupyter / Colab)
```python
STOCK_SYMBOL = "WIPRO"   # any NSE symbol
OUTPUT_DIR   = "."
analyze_stock(STOCK_SYMBOL, output_dir=OUTPUT_DIR)
```

### Batch Mode
```python
STOCK_LIST = ["TCS", "INFY", "HDFCBANK", "RELIANCE"]
analyze_multiple_stocks(
    symbols       = STOCK_LIST,
    output_dir    = ".",
    folder_name   = "My_Stock_Reports",
    delay_seconds = 5,
)
```

## Pre-mapped Stocks (instant, no network lookup)
IT, Banking, Consumer, Auto, Pharma, Infra, Metals, Cement — 50+ Nifty stocks.

Any other NSE symbol → auto-resolved from Trendlyne at runtime.

## Install
```bash
pip install requests beautifulsoup4 python-docx matplotlib pandas
```

## Notes
- Data source: Trendlyne.com only (zero cross-contamination between stocks)
- Batch mode has resume support — re-run after crash skips completed reports
- Memory-safe for 120+ stock batches (gc.collect + matplotlib cleanup between stocks)
