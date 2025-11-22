# PSAR Buy Signal Scanner

A Python-based scanner that identifies Parabolic SAR (PSAR) buy signals across major stock indices and IBD lists.

## 🎯 Features

- **Scans 700+ stocks** from S&P 500, NASDAQ 100, Russell 1000, and IBD lists
- **Automatic IBD list integration** - converts Excel exports to CSV
- **PSAR buy signals** with Distance %, volume ratios, and fundamentals
- **Multi-list tracking** - shows which lists each stock belongs to
- **Excel & CSV output** for easy analysis
- **Fixed dividend yield calculation** handling multiple API formats

## 📋 Supported Lists

- S&P 500 (~500 stocks)
- NASDAQ 100 (~100 stocks)
- Russell 1000 (additional ~80 stocks)
- IBD 50
- IBD Big Cap 20
- IBD IPO Leaders
- IBD Stock Spotlight
- IBD Sector Leaders

## 🚀 Quick Start

### Installation

```bash
# Clone the repository
git clone https://github.com/yourusername/psar-scanner.git
cd psar-scanner

# Install dependencies
pip install -r requirements.txt
```

### First Run

```bash
# Convert your IBD Excel files to CSV (one-time setup)
python3 ibd_converter.py

# Run the scanner
python3 psar_scanner_final.py
```

## 📊 Output

The scanner produces:
- **Excel file** (`psar_buy_signals_YYYYMMDD_HHMMSS.xlsx`) - Formatted spreadsheet
- **CSV file** (`psar_buy_signals_YYYYMMDD_HHMMSS.csv`) - For Google Sheets import

### Columns Explained

| Column | Description |
|--------|-------------|
| **Ticker** | Stock symbol |
| **Source** | Which list(s) the stock appears in |
| **Company** | Company name |
| **Sector** | Business sector |
| **Price** | Current stock price |
| **PSAR** | Parabolic SAR value (stop-loss level) |
| **Distance %** | % distance between price and PSAR (lower = more recent signal) |
| **Day Change %** | Today's price change |
| **Vol 1D/Prev** | Today's volume vs yesterday |
| **Vol 1D/10D Avg** | Today's volume vs 10-day average |
| **Div Yield %** | Annual dividend yield |
| **P/E** | Price-to-Earnings ratio |
| **P/S** | Price-to-Sales ratio |
| **Mkt Cap ($B)** | Market capitalization in billions |

## 🔄 Updating IBD Lists

IBD updates their lists regularly. To get the latest:

1. **Download Excel files from IBD**:
   - Visit [IBD Stock Lists](https://www.investors.com/stock-lists/)
   - Export: IBD 50, Big Cap 20, IPO Leaders, Stock Spotlight, Sector Leaders

2. **Save files in the `ibd_lists/` directory**

3. **Run the converter**:
   ```bash
   python3 ibd_converter.py
   ```

4. **Run the scanner with fresh data**:
   ```bash
   python3 psar_scanner_final.py
   ```

## 📁 Repository Structure

```
psar-scanner/
├── README.md                   # This file
├── requirements.txt            # Python dependencies
├── psar_scanner_final.py       # Main scanner
├── ibd_converter.py            # IBD Excel to CSV converter
├── ibd_lists/                  # IBD Excel files (from IBD.com)
│   ├── IBD 50.xlsx
│   ├── IBD Big Cap 20.xlsx
│   ├── IPO Leaders.xlsx
│   ├── Stock Spotlight.xlsx
│   └── IBD Sector Leaders.xlsx
├── ibd_50.csv                  # Generated CSV files
├── ibd_big_cap_20.csv
├── ibd_ipo_leaders.csv
├── ibd_stock_spotlight.csv
├── ibd_sector_leaders.csv
└── .gitignore
```

## 🎓 Understanding PSAR Signals

### What is PSAR?
Parabolic SAR (Stop and Reverse) is a trend-following indicator:
- **PSAR below price** = Bullish (BUY signal) ✅
- **PSAR above price** = Bearish (SELL signal) ❌

This scanner only shows stocks with **PSAR below price** (buy signals).

### Distance %
- **Lower % (0-5%)**: Recent buy signal, tight stop-loss
- **Higher % (10%+)**: Older signal, wider stop-loss
- Sort by Distance % ascending to see newest signals first

### Volume Confirmation
- **Vol 1D/10D Avg > 1.5**: Strong buying interest
- **Vol 1D/Prev > 1.2**: Increasing momentum

### Multi-List Stocks
Stocks appearing in multiple lists (e.g., "IBD 50, S&P 500") often have:
- Stronger fundamentals
- Better momentum
- Higher institutional interest

## 💡 Usage Tips

1. **Weekly Scan**: Update IBD lists and run scanner every Monday
2. **Focus on Distance < 5%**: Most recent signals
3. **Check volume**: Confirm with Vol 1D/10D Avg > 1.5
4. **Multi-list candidates**: Stocks in 2+ lists deserve extra attention
5. **Dividend plays**: Filter by Div Yield % for income opportunities

## 🔧 Configuration

### PSAR Parameters
Default settings (in `psar_scanner_final.py`):
- **Initial Acceleration Factor**: 0.02
- **Maximum Acceleration Factor**: 0.2

These are standard PSAR settings suitable for most timeframes.

### Customizing Stock Lists
Edit the functions in `psar_scanner_final.py`:
- `get_all_sp500_tickers()`
- `get_all_nasdaq100_tickers()`
- `get_russell1000_additional()`

## 📈 Example Output

```
Ticker  Source                        Price   PSAR  Distance%  Vol 1D/10D  Div%  P/E
NVDA    IBD 50, S&P 500, NASDAQ      850.00  840   1.18       2.3         0.04  65
PLTR    IBD 50, IBD Big Cap 20        45.00   43.5  3.33       1.8         0     125
RDDT    IBD IPO Leaders, NASDAQ      120.00  115   4.17       2.1         0     N/A
```

## 🐛 Troubleshooting

### "Module not found" errors
```bash
pip install -r requirements.txt
```

### "No CSV files found"
Run the converter first:
```bash
python3 ibd_converter.py
```

### Dividend yields look incorrect
The scanner handles multiple API formats. Cross-check a few manually if concerned.

### IBD Excel files not converting
Ensure filenames match:
- "IBD 50.xlsx" or "IBD_50.xlsx"
- "IBD Big Cap 20.xlsx" or "IBD_Big_Cap_20.xlsx"
- etc.

## 📝 Requirements

- Python 3.9+
- pandas
- numpy
- yfinance
- openpyxl
- xlsxwriter
- beautifulsoup4
- requests
- lxml

## 🤝 Contributing

Contributions welcome! Please:
1. Fork the repository
2. Create a feature branch
3. Submit a pull request

## 📄 License

MIT License - feel free to use and modify as needed.

## ⚠️ Disclaimer

This tool is for informational purposes only. Not financial advice. Always do your own research before making investment decisions.

## 🙏 Acknowledgments

- IBD (Investors Business Daily) for stock list data
- Yahoo Finance (via yfinance) for market data
- PSAR indicator methodology

## 📞 Support

Issues? Open a GitHub issue or check existing discussions.

---

**Happy Trading!** 📈🚀
