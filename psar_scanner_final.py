#!/usr/bin/env python3
"""
PARABOLIC SAR BUY SIGNAL SCANNER v4.0 - FINAL VERSION
Parameters: Initial AF = 0.02, Max AF = 0.2

FEATURES:
- Auto-scrapes IBD 50, IBD Big Cap 20, and IPO Leaders lists
- Clearly marks which list each stock comes from
- Fixed dividend yield calculation
- Volume ratios (1-day and 10-day)
- Includes S&P 500, NASDAQ 100, Russell 1000
- Outputs Excel and CSV (manual upload to Google Sheets)

INSTALLATION:
pip3 install yfinance pandas numpy openpyxl xlsxwriter beautifulsoup4 requests lxml

USAGE:
python3 psar_scanner_final.py
"""

import yfinance as yf
import pandas as pd
import numpy as np
from datetime import datetime
import warnings
import logging
warnings.filterwarnings('ignore')
logging.getLogger('yfinance').setLevel(logging.CRITICAL)

def calculate_psar(df, iaf=0.02, maxaf=0.2):
    """Calculate Parabolic SAR with specified acceleration factors"""
    length = len(df)
    high = df['High'].values
    low = df['Low'].values
    close = df['Close'].values
    
    psar = np.zeros(length)
    bull = True
    af = iaf
    hp = high[0]
    lp = low[0]
    psar[0] = close[0]
    
    for i in range(1, length):
        if bull:
            psar[i] = psar[i-1] + af * (hp - psar[i-1])
            if i >= 2:
                psar[i] = min(psar[i], low[i-1], low[i-2])
            else:
                psar[i] = min(psar[i], low[i-1])
        else:
            psar[i] = psar[i-1] + af * (lp - psar[i-1])
            if i >= 2:
                psar[i] = max(psar[i], high[i-1], high[i-2])
            else:
                psar[i] = max(psar[i], high[i-1])
        
        reverse = False
        
        if bull:
            if low[i] < psar[i]:
                bull = False
                reverse = True
                psar[i] = hp
                lp = low[i]
                af = iaf
        else:
            if high[i] > psar[i]:
                bull = True
                reverse = True
                psar[i] = lp
                hp = high[i]
                af = iaf
        
        if not reverse:
            if bull:
                if high[i] > hp:
                    hp = high[i]
                    af = min(af + iaf, maxaf)
                if low[i-1] < psar[i]:
                    psar[i] = low[i-1]
            else:
                if low[i] < lp:
                    lp = low[i]
                    af = min(af + iaf, maxaf)
                if high[i-1] > psar[i]:
                    psar[i] = high[i-1]
    
    return psar, bull

def get_ibd_from_csv():
    """Try to load IBD lists from CSV files first"""
    import os
    
    lists = {}
    
    csv_files = {
        'ibd_50': ('ibd_50.csv', 'IBD 50'),
        'ibd_bigcap': ('ibd_big_cap_20.csv', 'IBD Big Cap 20'),
        'ibd_ipo': ('ibd_ipo_leaders.csv', 'IPO Leaders'),
        'ibd_spotlight': ('ibd_stock_spotlight.csv', 'Stock Spotlight'),
        'ibd_sector': ('ibd_sector_leaders.csv', 'Sector Leaders')
    }
    
    for key, (filename, display_name) in csv_files.items():
        if os.path.exists(filename):
            try:
                df = pd.read_csv(filename)
                lists[key] = df['Ticker'].tolist()
                print(f"  ✓ Loaded {display_name} from CSV file ({len(lists[key])} stocks)")
            except Exception as e:
                lists[key] = None
        else:
            lists[key] = None
    
    return lists

def scrape_ibd_50():
    """Scrape IBD 50 list from Investors.com"""
    try:
        import requests
        from bs4 import BeautifulSoup
        
        print("  Attempting to scrape IBD 50...")
        
        # Try to import credentials
        try:
            from ibd_config import IBD_EMAIL, IBD_PASSWORD
            has_credentials = IBD_EMAIL and IBD_PASSWORD
        except:
            has_credentials = False
        
        session = requests.Session()
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
        }
        
        # Login if credentials provided
        if has_credentials:
            print("    Logging in to IBD...")
            login_url = 'https://www.investors.com/login/'
            session.get(login_url, headers=headers)
            
            # Post login
            login_data = {
                'email': IBD_EMAIL,
                'password': IBD_PASSWORD
            }
            response = session.post(login_url, data=login_data, headers=headers)
            
            if response.status_code != 200:
                print("    ⚠ Login failed, trying without auth...")
                has_credentials = False
        
        # Try to get the page
        url = 'https://www.investors.com/stock-lists/ibd-50/'
        response = session.get(url, headers=headers, timeout=15)
        
        if response.status_code == 200:
            soup = BeautifulSoup(response.content, 'html.parser')
            tickers = []
            
            # Look for stock ticker links
            for link in soup.find_all('a', href=True):
                href = link.get('href', '')
                text = link.get_text().strip()
                
                # Check if it's a stock research link
                if '/research/' in href and '/stock-checkup/' in href:
                    # Extract ticker from URL like: /research/NVDA-stock-checkup/
                    parts = href.split('/')
                    for part in parts:
                        if '-stock-checkup' in part:
                            ticker = part.replace('-stock-checkup', '').upper()
                            if ticker and len(ticker) <= 5 and ticker.isalpha():
                                tickers.append(ticker)
                
                # Also look for explicit ticker mentions in tables
                if text and len(text) <= 5 and text.isupper() and text.isalpha():
                    if text not in ['RANK', 'STOCK', 'SYMBOL', 'COMP', 'EPS', 'RS', 'IBD', 'CLOSE']:
                        tickers.append(text)
            
            if tickers:
                tickers = list(set(tickers))[:50]
                print(f"  ✓ Scraped {len(tickers)} tickers from IBD 50")
                return tickers
        
        print("  ⚠ Could not scrape IBD 50, using fallback list")
        return get_ibd_50_fallback()
        
    except Exception as e:
        print(f"  ⚠ IBD 50 scraping failed: {type(e).__name__}")
        return get_ibd_50_fallback()

def scrape_ibd_big_cap_20():
    """Scrape IBD Big Cap 20 list"""
    try:
        import requests
        from bs4 import BeautifulSoup
        
        print("  Attempting to scrape IBD Big Cap 20...")
        
        # Try to import credentials
        try:
            from ibd_config import IBD_EMAIL, IBD_PASSWORD
            has_credentials = IBD_EMAIL and IBD_PASSWORD
        except:
            has_credentials = False
        
        session = requests.Session()
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
        }
        
        # Login if credentials provided
        if has_credentials:
            login_url = 'https://www.investors.com/login/'
            session.get(login_url, headers=headers)
            login_data = {'email': IBD_EMAIL, 'password': IBD_PASSWORD}
            session.post(login_url, data=login_data, headers=headers)
        
        url = 'https://www.investors.com/stock-lists/ibd-big-cap-20/'
        response = session.get(url, headers=headers, timeout=15)
        
        if response.status_code == 200:
            soup = BeautifulSoup(response.content, 'html.parser')
            tickers = []
            
            for link in soup.find_all('a', href=True):
                href = link.get('href', '')
                text = link.get_text().strip()
                
                if '/research/' in href and '/stock-checkup/' in href:
                    parts = href.split('/')
                    for part in parts:
                        if '-stock-checkup' in part:
                            ticker = part.replace('-stock-checkup', '').upper()
                            if ticker and len(ticker) <= 5 and ticker.isalpha():
                                tickers.append(ticker)
                
                if text and len(text) <= 5 and text.isupper() and text.isalpha():
                    if text not in ['RANK', 'STOCK', 'SYMBOL', 'COMP', 'EPS', 'RS', 'IBD', 'CLOSE']:
                        tickers.append(text)
            
            if tickers:
                tickers = list(set(tickers))[:20]
                print(f"  ✓ Scraped {len(tickers)} tickers from IBD Big Cap 20")
                return tickers
        
        print("  ⚠ Could not scrape IBD Big Cap 20, using fallback list")
        return get_ibd_bigcap_fallback()
        
    except Exception as e:
        print(f"  ⚠ IBD Big Cap 20 scraping failed: {type(e).__name__}")
        return get_ibd_bigcap_fallback()

def scrape_ibd_ipo_leaders():
    """Scrape IPO Leaders list"""
    try:
        import requests
        from bs4 import BeautifulSoup
        
        print("  Attempting to scrape IPO Leaders...")
        
        # Try to import credentials
        try:
            from ibd_config import IBD_EMAIL, IBD_PASSWORD
            has_credentials = IBD_EMAIL and IBD_PASSWORD
        except:
            has_credentials = False
        
        session = requests.Session()
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
        }
        
        # Login if credentials provided
        if has_credentials:
            login_url = 'https://www.investors.com/login/'
            session.get(login_url, headers=headers)
            login_data = {'email': IBD_EMAIL, 'password': IBD_PASSWORD}
            session.post(login_url, data=login_data, headers=headers)
        
        url = 'https://www.investors.com/stock-lists/ipo-leaders/'
        response = session.get(url, headers=headers, timeout=15)
        
        if response.status_code == 200:
            soup = BeautifulSoup(response.content, 'html.parser')
            tickers = []
            
            for link in soup.find_all('a', href=True):
                href = link.get('href', '')
                text = link.get_text().strip()
                
                if '/research/' in href:
                    if '/stock-checkup/' in href:
                        parts = href.split('/')
                        for part in parts:
                            if '-stock-checkup' in part:
                                ticker = part.replace('-stock-checkup', '').upper()
                                if ticker and len(ticker) <= 5 and ticker.isalpha():
                                    tickers.append(ticker)
                
                if text and len(text) <= 5 and text.isupper() and text.isalpha():
                    if text not in ['RANK', 'STOCK', 'SYMBOL', 'COMP', 'EPS', 'RS', 'IBD', 'CLOSE', 'IPO']:
                        tickers.append(text)
            
            if tickers:
                tickers = list(set(tickers))[:30]
                print(f"  ✓ Scraped {len(tickers)} tickers from IPO Leaders")
                return tickers
        
        print("  ⚠ Could not scrape IPO Leaders, using fallback list")
        return get_ibd_ipo_fallback()
        
    except Exception as e:
        print(f"  ⚠ IPO Leaders scraping failed: {type(e).__name__}")
        return get_ibd_ipo_fallback()

def get_ibd_50_fallback():
    """Fallback IBD 50 list (updated Nov 2024)"""
    return [
        'NVDA', 'AVGO', 'PLTR', 'ANET', 'APP', 'COIN', 'HOOD', 'SMCI', 'MSTR',
        'TSLA', 'CVNA', 'CELH', 'VST', 'CAVA', 'DECK', 'RKLB', 'IOT', 'TOST',
        'ARM', 'CRWD', 'FTNT', 'PANW', 'NOW', 'AXON', 'META', 'NFLX', 'TTD',
        'SE', 'HIMS', 'UBER', 'DASH', 'SPOT', 'MELI', 'SHOP', 'SQ', 'DKNG',
        'ABNB', 'BROS', 'DUOL', 'FICO', 'GEV', 'INSM', 'LITE', 'NTRA',
        'PEGA', 'RDDT', 'SOUN', 'WING', 'ASTS'
    ]

def get_ibd_bigcap_fallback():
    """Fallback IBD Big Cap 20 list"""
    return [
        'NVDA', 'META', 'AAPL', 'MSFT', 'GOOGL', 'AMZN', 'TSLA', 'AVGO',
        'NFLX', 'AMD', 'COST', 'ABBV', 'LLY', 'V', 'MA', 'WMT',
        'JPM', 'UNH', 'XOM', 'JNJ'
    ]

def get_ibd_ipo_fallback():
    """Fallback IPO Leaders list"""
    return [
        'RDDT', 'ARM', 'RKLB', 'CAVA', 'GEV', 'SOUN', 'BROS', 'ONON', 
        'IOT', 'HIMS', 'APP', 'DUOL', 'SNOW', 'RIVN', 'LCID', 'COIN',
        'HOOD', 'SOFI', 'RBLX', 'DASH', 'ABNB', 'ASTS', 'TOST', 'CVNA',
        'PATH', 'NET', 'DDOG', 'CRWD', 'ZS', 'BILL'
    ]

def get_all_sp500_tickers():
    """Complete S&P 500 ticker list"""
    return [
        'AAPL', 'MSFT', 'GOOGL', 'AMZN', 'NVDA', 'META', 'TSLA', 'BRK-B', 'LLY', 'V',
        'UNH', 'JPM', 'XOM', 'MA', 'PG', 'JNJ', 'HD', 'AVGO', 'CVX', 'MRK',
        'ABBV', 'COST', 'PEP', 'ADBE', 'KO', 'WMT', 'CRM', 'CSCO', 'ACN', 'MCD',
        'TMO', 'NFLX', 'ABT', 'LIN', 'DIS', 'AMD', 'NKE', 'DHR', 'VZ', 'WFC',
        'CMCSA', 'TXN', 'PM', 'ORCL', 'INTC', 'QCOM', 'NEE', 'UPS', 'BMY', 'RTX',
        'COP', 'AMGN', 'HON', 'INTU', 'BA', 'CAT', 'LOW', 'UNP', 'SBUX', 'T',
        'SPGI', 'DE', 'GS', 'ELV', 'PLD', 'AXP', 'BLK', 'BKNG', 'MDT', 'GILD',
        'PFE', 'ADI', 'TJX', 'SYK', 'MDLZ', 'C', 'SCHW', 'LMT', 'VRTX', 'ADP',
        'NOW', 'REGN', 'MMC', 'AMT', 'ISRG', 'TMUS', 'MO', 'CI', 'CB', 'ETN',
        'PGR', 'BSX', 'DUK', 'BDX', 'LRCX', 'SLB', 'SO', 'ZTS', 'NOC', 'EOG',
        'APD', 'CME', 'ITW', 'CSX', 'WM', 'HUM', 'MMM', 'SHW', 'GE', 'TT',
        'ICE', 'CL', 'EQIX', 'USB', 'PNC', 'MU', 'GD', 'FI', 'EMR', 'MS',
        'AON', 'NSC', 'MCO', 'PSA', 'APH', 'GM', 'PYPL', 'CCI', 'EW', 'FCX',
        'SNPS', 'TGT', 'ECL', 'KLAC', 'CDNS', 'DLR', 'MAR', 'HCA', 'AJG', 'MCK',
        'AFL', 'SRE', 'BK', 'CARR', 'TDG', 'ROP', 'PCAR', 'WMB', 'AZO', 'NXPI',
        'ORLY', 'OXY', 'AIG', 'MCHP', 'JCI', 'PSX', 'ADSK', 'MSCI', 'TFC', 'FTNT',
        'AEP', 'CVS', 'MPC', 'D', 'MNST', 'EL', 'PAYX', 'KMB', 'TEL', 'ROST',
        'SPG', 'VLO', 'ANET', 'O', 'F', 'SYY', 'CMG', 'TRGP', 'CTVA', 'KMI',
        'A', 'PRU', 'WELL', 'PH', 'CPRT', 'MSI', 'CHTR', 'GWW', 'CNC', 'HSY',
        'YUM', 'HLT', 'KVUE', 'DHI', 'IQV', 'KR', 'FAST', 'PCG', 'CTAS', 'RSG',
        'EA', 'CTSH', 'NDAQ', 'CEG', 'URI', 'ALL', 'DD', 'ODFL', 'BKR', 'AME',
        'GEHC', 'DXCM', 'GRMN', 'IDXX', 'IT', 'XEL', 'EXC', 'GLW', 'HWM', 'RMD',
        'CBRE', 'ACGL', 'KDP', 'ANSS', 'KEYS', 'VMC', 'MLM', 'PWR', 'MTD', 'GPN',
        'ED', 'LEN', 'LHX', 'EXR', 'HPQ', 'VICI', 'VRSK', 'NUE', 'DAL',
        'WTW', 'IR', 'EIX', 'DOW', 'ROK', 'FTV', 'AXON', 'ON', 'BIIB', 'FANG',
        'CHD', 'CDW', 'STZ', 'LVS', 'PPG', 'RCL', 'MPWR', 'CSGP', 'DVN', 'TSN',
        'EBAY', 'WAB', 'EFX', 'TTWO', 'FITB', 'NTAP', 'ETR', 'PHM', 'TSCO', 'IFF',
        'AVB', 'ZBH', 'HAL', 'DTE', 'FDS', 'CAH', 'BAX', 'AWK', 'BALL',
        'CCL', 'DG', 'ARE', 'UAL', 'WEC', 'MTB', 'TYL', 'VTR', 'TDY', 'STE',
        'CNP', 'HBAN', 'BRO', 'RF', 'SBAC', 'STT', 'LUV', 'COF', 'PEG', 'EXPE',
        'ZBRA', 'IRM', 'HPE', 'TROW', 'INVH', 'ESS', 'MAA', 'OMC', 'SWK', 'HUBB',
        'STLD', 'BBY', 'CF', 'APTV', 'K', 'TXT', 'NTRS', 'PKG', 'CFG', 'DLTR',
        'CZR', 'FE', 'ATO', 'PTC', 'VRSN', 'GPC', 'LDOS', 'CLX', 'MKC', 'NVR',
        'DOV', 'NI', 'LYB', 'SYF', 'ESI', 'EG', 'POOL', 'LW', 'BLDR', 'ULTA',
        'LH', 'PFG', 'HOLX', 'J', 'JBHT', 'HST', 'DRI', 'IPG', 'AEE', 'MAS',
        'CHRW', 'WAT', 'SNA', 'KIM', 'IEX', 'CE', 'AKAM', 'LYV', 'FICO', 'WBD',
        'AMCR', 'CBOE', 'CPT', 'ENPH', 'LNT', 'HII', 'EVRG', 'KEY', 'CAG',
        'NDSN', 'AVY', 'REG', 'CMS', 'VTRS', 'CPB', 'DGX', 'EMN',
        'NCLH', 'UDR', 'TECH', 'AAL', 'IP', 'BG', 'DAY', 'SWKS', 'GL', 'TAP',
        'EPAM', 'WRB', 'MKTX', 'BBWI', 'HRL', 'FFIV', 'RJF', 'TPR', 'NRG', 'JKHY',
        'ALLE', 'HSIC', 'AIZ', 'KMX', 'BWA', 'AOS', 'BEN', 'ALB', 'APA', 'PAYC',
        'BXP', 'FRT', 'EXPD', 'PNR', 'INCY', 'GNRC', 'MGM', 'WYNN', 'MOH', 'TFX',
        'ETSY', 'IVZ', 'SJM', 'CRL', 'MTCH', 'WHR', 'RL',
        'ZION', 'XRAY', 'FOXA', 'FOX', 'NWSA', 'NWS'
    ]

def get_all_nasdaq100_tickers():
    """Complete NASDAQ 100 ticker list"""
    return [
        'AAPL', 'MSFT', 'AMZN', 'NVDA', 'META', 'GOOGL', 'GOOG', 'TSLA', 'AVGO', 'COST',
        'NFLX', 'AMD', 'PEP', 'ADBE', 'CSCO', 'TMUS', 'CMCSA', 'INTC', 'TXN', 'QCOM',
        'INTU', 'AMGN', 'AMAT', 'HON', 'ISRG', 'BKNG', 'VRTX', 'SBUX', 'ADP', 'GILD',
        'PANW', 'ADI', 'REGN', 'MU', 'MDLZ', 'LRCX', 'PYPL', 'SNPS', 'KLAC', 'CDNS',
        'ASML', 'MAR', 'MRVL', 'CRWD', 'CSX', 'FTNT', 'ABNB', 'MELI', 'ORLY', 'NXPI',
        'MNST', 'ADSK', 'WDAY', 'DASH', 'PCAR', 'CPRT', 'CHTR', 'AEP', 'ROST', 'PAYX',
        'KDP', 'KHC', 'FAST', 'CEG', 'ODFL', 'DXCM', 'EA', 'IDXX', 'BKR', 'CTSH',
        'VRSK', 'GEHC', 'XEL', 'CTAS', 'EXC', 'LULU', 'TEAM', 'BIIB', 'CCEP', 'TTD',
        'ZS', 'ANSS', 'ON', 'FANG', 'DDOG', 'TTWO', 'MDB', 'MRNA', 'CDW', 'WBD',
        'ILMN', 'GFS', 'SMCI', 'ARM', 'DLTR'
    ]

def get_russell1000_additional():
    """Russell 1000 stocks not in S&P 500"""
    return [
        'BILL', 'SNOW', 'DKNG', 'PATH', 'RBLX', 'ROKU', 'NET', 'COIN', 'PLTR',
        'UBER', 'LYFT', 'PINS', 'SNAP', 'SPOT', 'SQ', 'SHOP', 'SE', 'SOFI',
        'RIVN', 'LCID', 'OPEN', 'Z', 'ZG', 'CVNA', 'CARG', 'KMX', 'AN',
        'LAD', 'PAG', 'ABG', 'SAH', 'CPRI', 'VSCO', 'GPS', 'ANF', 'AEO',
        'URBN', 'RVLV', 'REAL', 'ETSY', 'W', 'PRTS', 'FL', 'DECK', 'ONON',
        'BIRK', 'CROX', 'SKX', 'VFC', 'HBI', 'COLM', 'GRMN', 'GRND', 'WOLF',
        'SMCI', 'DELL', 'HPE', 'NTAP', 'PSTG', 'WDC', 'STX', 'IONS', 'VRTX',
        'REGN', 'BIIB', 'BMRN', 'ALNY', 'MRNA', 'NVAX', 'BNTX', 'SGEN', 'EXEL',
        'NBIX', 'UTHR', 'JAZZ', 'TECH', 'INCY', 'EXAS', 'TWST', 'PACB', 'ILMN'
    ]

def analyze_stock(ticker, ticker_sources, iaf=0.02, maxaf=0.2):
    """Analyze a single stock for PSAR buy signal with fundamental metrics"""
    try:
        stock = yf.Ticker(ticker)
        df = stock.history(period='6mo')
        
        if len(df) < 50:
            return None
        
        # Calculate PSAR
        psar, is_bull = calculate_psar(df, iaf, maxaf)
        
        # Only return bullish stocks
        if not is_bull:
            return None
        
        # Get price data
        latest_close = df['Close'].iloc[-1]
        latest_psar = psar[-1]
        latest_volume = df['Volume'].iloc[-1]
        change_pct = ((latest_close - df['Close'].iloc[-2]) / df['Close'].iloc[-2]) * 100
        
        # Volume ratios
        avg_volume_10d = df['Volume'].tail(10).mean()
        vol_ratio_10d = latest_volume / avg_volume_10d if avg_volume_10d > 0 else 0
        
        # 1-day volume ratio
        yesterday_volume = df['Volume'].iloc[-2] if len(df) >= 2 else latest_volume
        vol_ratio_1d = latest_volume / yesterday_volume if yesterday_volume > 0 else 1.0
        
        # Determine source lists
        sources = ticker_sources.get(ticker, [])
        source_str = ', '.join(sources) if sources else 'Other'
        
        # Get fundamental data
        try:
            info = stock.info
            name = info.get('longName', ticker)
            sector = info.get('sector', 'N/A')
            
            # Dividend yield - handle different API return formats
            div_yield = info.get('dividendYield', None)
            if div_yield and div_yield > 0:
                if div_yield > 10:  
                    # Basis points (e.g., 314 = 3.14%)
                    div_yield = div_yield / 100
                elif div_yield > 1:  
                    # Already a percentage
                    pass
                else:  
                    # Decimal format
                    div_yield = div_yield * 100
            else:
                div_yield = 0
            
            # P/E Ratio
            pe_ratio = info.get('trailingPE', None)
            if pe_ratio is None:
                pe_ratio = info.get('forwardPE', None)
            
            # P/S Ratio
            ps_ratio = info.get('priceToSalesTrailing12Months', None)
            
            # Market cap
            market_cap = info.get('marketCap', 0)
            
        except Exception as e:
            name = ticker
            sector = 'N/A'
            div_yield = 0
            pe_ratio = None
            ps_ratio = None
            market_cap = 0
        
        return {
            'Ticker': ticker,
            'Source': source_str,
            'Company': name[:40],
            'Sector': sector,
            'Price': round(latest_close, 2),
            'PSAR': round(latest_psar, 2),
            'Distance %': round(((latest_close - latest_psar) / latest_close) * 100, 2),
            'Day Change %': round(change_pct, 2),
            'Vol 1D/Prev': round(vol_ratio_1d, 2),
            'Vol 1D/10D Avg': round(vol_ratio_10d, 2),
            'Div Yield %': round(div_yield, 2) if div_yield else 0,
            'P/E': round(pe_ratio, 2) if pe_ratio else None,
            'P/S': round(ps_ratio, 2) if ps_ratio else None,
            'Mkt Cap ($B)': round(market_cap / 1e9, 2) if market_cap else 0
        }
            
    except Exception as e:
        return None

def create_excel_report(df_results, filename):
    """Create a formatted Excel report with explanations"""
    
    with pd.ExcelWriter(filename, engine='xlsxwriter') as writer:
        # Write main data
        df_results.to_excel(writer, sheet_name='PSAR Buy Signals', index=False, startrow=4)
        
        workbook = writer.book
        worksheet = writer.sheets['PSAR Buy Signals']
        
        # Define formats
        title_format = workbook.add_format({
            'bold': True,
            'font_size': 16,
            'align': 'center',
            'valign': 'vcenter',
            'bg_color': '#4472C4',
            'font_color': 'white'
        })
        
        explanation_format = workbook.add_format({
            'font_size': 10,
            'align': 'left',
            'text_wrap': True
        })
        
        # Title
        worksheet.merge_range('A1:N1', 'PARABOLIC SAR BUY SIGNALS REPORT', title_format)
        worksheet.merge_range('A2:N2', f'Generated: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}', explanation_format)
        worksheet.merge_range('A3:N3', 'Sorted by Distance % (Higher = Older Signal, Lower = More Recent Signal)', explanation_format)
        
        # Format columns
        worksheet.set_column('A:A', 8)
        worksheet.set_column('B:B', 30)
        worksheet.set_column('C:C', 35)
        worksheet.set_column('D:D', 20)
        worksheet.set_column('E:F', 10)
        worksheet.set_column('G:G', 12)
        worksheet.set_column('H:H', 12)
        worksheet.set_column('I:J', 12)
        worksheet.set_column('K:K', 12)
        worksheet.set_column('L:L', 10)
        worksheet.set_column('M:M', 10)
        worksheet.set_column('N:N', 12)

def main():
    print("=" * 100)
    print("PARABOLIC SAR BUY SIGNAL SCANNER v4.0 - FINAL")
    print(f"Parameters: Initial AF = 0.02, Max AF = 0.2")
    print(f"Date: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("=" * 100)
    print()
    
    # Get all ticker lists
    print("Fetching ticker lists...")
    sp500_tickers = get_all_sp500_tickers()
    nasdaq100_tickers = get_all_nasdaq100_tickers()
    russell_add = get_russell1000_additional()
    
    # Scrape IBD lists
    print("\nGetting IBD lists...")
    
    # Try CSV files first
    csv_lists = get_ibd_from_csv()
    
    # IBD 50
    if csv_lists.get('ibd_50'):
        ibd_50 = csv_lists['ibd_50']
    else:
        ibd_50 = scrape_ibd_50()
    
    # IBD Big Cap 20
    if csv_lists.get('ibd_bigcap'):
        ibd_bigcap = csv_lists['ibd_bigcap']
    else:
        ibd_bigcap = scrape_ibd_big_cap_20()
    
    # IPO Leaders
    if csv_lists.get('ibd_ipo'):
        ibd_ipo = csv_lists['ibd_ipo']
    else:
        ibd_ipo = scrape_ibd_ipo_leaders()
    
    # Stock Spotlight
    ibd_spotlight = csv_lists.get('ibd_spotlight', [])
    
    # Sector Leaders  
    ibd_sector = csv_lists.get('ibd_sector', [])
    
    # Track which lists each ticker belongs to
    ticker_sources = {}
    
    for ticker in sp500_tickers:
        ticker_sources.setdefault(ticker, []).append('S&P 500')
    for ticker in nasdaq100_tickers:
        ticker_sources.setdefault(ticker, []).append('NASDAQ 100')
    for ticker in russell_add:
        ticker_sources.setdefault(ticker, []).append('Russell 1000')
    for ticker in ibd_50:
        ticker_sources.setdefault(ticker, []).append('IBD 50')
    for ticker in ibd_bigcap:
        ticker_sources.setdefault(ticker, []).append('IBD Big Cap 20')
    for ticker in ibd_ipo:
        ticker_sources.setdefault(ticker, []).append('IBD IPO Leaders')
    for ticker in ibd_spotlight:
        ticker_sources.setdefault(ticker, []).append('IBD Stock Spotlight')
    for ticker in ibd_sector:
        ticker_sources.setdefault(ticker, []).append('IBD Sector Leaders')
    
    all_tickers = list(ticker_sources.keys())
    
    print()
    print(f"Total stocks to analyze: {len(all_tickers)}")
    print(f"  - S&P 500: {len(sp500_tickers)}")
    print(f"  - NASDAQ 100: {len(nasdaq100_tickers)}")
    print(f"  - Russell 1000 (additional): {len(russell_add)}")
    print(f"  - IBD 50: {len(ibd_50)}")
    print(f"  - IBD Big Cap 20: {len(ibd_bigcap)}")
    print(f"  - IBD IPO Leaders: {len(ibd_ipo)}")
    if ibd_spotlight:
        print(f"  - IBD Stock Spotlight: {len(ibd_spotlight)}")
    if ibd_sector:
        print(f"  - IBD Sector Leaders: {len(ibd_sector)}")
    print()
    print("This will take several minutes...")
    print()
    
    buy_signals = []
    total = len(all_tickers)
    
    print("Scanning for PSAR buy signals...")
    for i, ticker in enumerate(all_tickers, 1):
        if i % 50 == 0 or i == total:
            print(f"Progress: {i}/{total} ({(i/total)*100:.1f}%)")
        
        result = analyze_stock(ticker, ticker_sources)
        if result:
            buy_signals.append(result)
    
    print()
    print("=" * 100)
    print(f"RESULTS: Found {len(buy_signals)} stocks with PSAR BUY signals")
    print("=" * 100)
    print()
    
    if buy_signals:
        # Create DataFrame and sort by Distance % DESCENDING
        df_results = pd.DataFrame(buy_signals)
        df_results = df_results.sort_values('Distance %', ascending=False)
        
        # Generate filenames
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        excel_filename = f'psar_buy_signals_{timestamp}.xlsx'
        csv_filename = f'psar_buy_signals_{timestamp}.csv'
        
        # Create Excel report
        print("Creating Excel report...")
        create_excel_report(df_results, excel_filename)
        
        # Save CSV
        df_results.to_csv(csv_filename, index=False)
        
        # Display top results
        print("Top 30 stocks with PSAR buy signals:")
        print()
        pd.set_option('display.max_rows', 30)
        pd.set_option('display.width', 300)
        pd.set_option('display.max_columns', None)
        print(df_results.head(30).to_string(index=False))
        print()
        print(f"✅ Excel report saved to: {excel_filename}")
        print(f"✅ CSV file saved to: {csv_filename}")
        print()
        print("=" * 100)
        print("SUMMARY STATISTICS:")
        print(f"- Total buy signals: {len(df_results)}")
        print(f"- Average Distance%: {df_results['Distance %'].mean():.2f}%")
        print(f"- Median Distance%: {df_results['Distance %'].median():.2f}%")
        print(f"- Stocks with Distance < 5%: {len(df_results[df_results['Distance %'] < 5])}")
        print(f"- Stocks with dividends: {len(df_results[df_results['Div Yield %'] > 0])}")
        if len(df_results[df_results['Div Yield %'] > 0]) > 0:
            print(f"- Avg dividend yield: {df_results[df_results['Div Yield %'] > 0]['Div Yield %'].mean():.2f}%")
        print(f"- High volume stocks (>1.5x avg): {len(df_results[df_results['Vol 1D/10D Avg'] > 1.5])}")
        
        # Show breakdown by source
        print()
        print("BREAKDOWN BY SOURCE:")
        for source in ['IBD 50', 'IBD Big Cap 20', 'IBD IPO Leaders', 'IBD Stock Spotlight', 
                       'IBD Sector Leaders', 'S&P 500', 'NASDAQ 100', 'Russell 1000']:
            count = len(df_results[df_results['Source'].str.contains(source, na=False)])
            if count > 0:
                print(f"  - {source}: {count} stocks")
        
        print("=" * 100)
        print()
        print("📊 TO UPLOAD TO GOOGLE SHEETS:")
        print("   1. Go to https://sheets.google.com")
        print("   2. Create blank sheet")
        print("   3. File → Import → Upload")
        print(f"   4. Drag {csv_filename}")
        print("   5. Click 'Import data'")
        print()
        
    else:
        print("No buy signals found.")

if __name__ == "__main__":
    main()
