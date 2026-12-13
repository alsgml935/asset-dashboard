import re
import pandas as pd
import openpyxl
import urllib.parse
import io
import requests

# Ticker correction map to resolve common user input errors
TICKER_CORRECTION_MAP = {
    '465500': '357870',  # TIGER CD금리투자KIS(합성) (user error -> correct code)
    '463990': '494220',  # UNICORN SK하이닉스밸류체인액티브 (user error -> correct code)
    '433580': '0072R0',  # TIGER KRX금현물 (user error -> correct code)
}

# ISIN to Yahoo Ticker mapping (19 major stocks)
ISIN_MAP = {
    'US0378331005': 'AAPL',  # Apple
    'US88160R1014': 'TSLA',  # Tesla
    'US67066G1040': 'NVDA',  # Nvidia
    'US5949181045': 'MSFT',  # Microsoft
    'US0231351067': 'AMZN',  # Amazon
    'US02079K3059': 'GOOGL', # Alphabet Class A
    'US02079K1079': 'GOOG',  # Alphabet Class C
    'US30303M1027': 'META',  # Meta Platforms
    'US0846707026': 'BRK-B', # Berkshire Hathaway
    'US5324571083': 'LLY',   # Eli Lilly
    'US11135F1012': 'AVGO',  # Broadcom
    'US46625H1005': 'JPM',   # JPMorgan Chase
    'US78462F1030': 'SPY',   # SPDR S&P 500 ETF Trust
    'US46090E1038': 'QQQ',   # Invesco QQQ Trust
    'US0079031075': 'AMD',   # Advanced Micro Devices
    'US64110L1061': 'NFLX',  # Netflix
    'US8740391003': 'TSM',   # TSMC ADR
    'US00206R1023': 'ASML',  # ASML ADR
    'US30231G1022': 'XOM',   # Exxon Mobil
    'US4781601046': 'JNJ',   # Johnson & Johnson
}

# Substring keywords to stock code mapping
NAME_CODE_MAP = {
    '삼성전자우': '005935',
    '삼성전자': '005930',
    '하이닉스밸류체인': '494220',
    '하이닉스': '000660',
    'S&P500': '360750',       # default to TIGER 미국S&P500
    '나스닥100': '133690',     # default to TIGER 미국나스닥100
    'KODEX 200': '069500',
    '코덱스 200': '069500',
    '현대차': '005380',
    '네이버': '035420',
    'NAVER': '035420',
    'LG에너지': '373220',
    'POSCO': '005490',
    '셀트리온': '068270',
    '기아': '000270',
    '신한지주': '055550',
    'KB금융': '105560',
    '카카오': '035720',
    'CD금리': '357870',
    'KRX금현물': '0072R0',
}

def clean_ticker_code(code):
    if not isinstance(code, str):
        if pd.isna(code):
            return ""
        code = str(code)
    code = code.strip()
    
    # Remove float formatting if any (e.g. "465500.0" -> "465500")
    if code.endswith('.0'):
        code = code[:-2]
        
    # Check Ticker Correction Map
    if code in TICKER_CORRECTION_MAP:
        return TICKER_CORRECTION_MAP[code]
        
    # Check ISIN Map first
    if code in ISIN_MAP:
        return ISIN_MAP[code]
        
    # Remove prefix 'A' for domestic tickers (e.g. A005930 -> 005930)
    if code.startswith('A') and len(code) == 7 and code[1:].isdigit():
        return code[1:]
        
    # If the ticker is domestic and length is 5 or 6, pad it
    if code.isdigit() and len(code) > 0 and len(code) < 6:
        return code.zfill(6)
        
    return code

def resolve_code_from_name(name):
    if not isinstance(name, str):
        if pd.isna(name):
            return ""
        name = str(name)
    name_clean = name.strip()
    
    for keyword, code in NAME_CODE_MAP.items():
        if keyword in name_clean:
            return code
            
    # Check if cash-like
    if any(cash_kw in name_clean.lower() for cash_kw in ['현금', '예수금', 'cash', 'cma', '원화']):
        return 'CASH'
        
    return ""

def clean_float(val):
    if val is None or pd.isna(val):
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    val_str = str(val).strip()
    # Replace anything that isn't a digit, period, or minus sign
    cleaned = re.sub(r'[^\d.-]', '', val_str)
    try:
        return float(cleaned) if cleaned else 0.0
    except ValueError:
        return 0.0

def standardize_asset_class(asset_class, ticker=""):
    if not isinstance(asset_class, str):
        if pd.isna(asset_class):
            asset_class = ""
        else:
            asset_class = str(asset_class)
    asset_class = asset_class.strip().upper()
    ticker = str(ticker).strip().upper()
    
    # Check for cash keywords or ticker CASH
    if ticker == 'CASH' or any(kw in asset_class for kw in ['현금', '예수금', 'CASH', 'MONEY', 'CMA']):
        return '현금/예수금'
    
    if any(kw in asset_class for kw in ['예금', '적금', '예적금', 'DEPOSIT', 'SAVINGS']):
        return '예적금'
        
    if '주식' in asset_class or 'STOCK' in asset_class or 'EQUITY' in asset_class:
        # Check if overseas ticker
        is_us_stock = False
        if ticker and not ticker.isdigit():
            # If ticker contains English letters and is not CASH/DEP/etc.
            if ticker not in ['CASH'] and not ticker.startswith('DEP'):
                is_us_stock = True
        if '해외' in asset_class or '외국' in asset_class or is_us_stock:
            return '해외주식'
        return '국내주식'
        
    if 'ETF' in asset_class or '펀드' in asset_class or 'FUND' in asset_class:
        return 'ETF'
        
    # Default fallback mapping based on ticker type
    if ticker == 'CASH':
        return '현금/예수금'
    elif ticker.startswith('DEP'):
        return '예적금'
    elif ticker.isdigit() and len(ticker) == 6:
        return '국내주식'
    elif ticker and not ticker.isdigit():
        return '해외주식'
        
    return asset_class if asset_class else '기타'

def parse_user_portfolio_v2(file_path_or_bytes):
    """
    Parses excel portfolios (either simple grid or HTS-exported style).
    Looks for headers '계좌구분', '종목명', '수량', '매입단가', '자산분류', and optionally '종목코드'.
    """
    if isinstance(file_path_or_bytes, bytes):
        wb = openpyxl.load_workbook(io.BytesIO(file_path_or_bytes), data_only=True)
    else:
        wb = openpyxl.load_workbook(file_path_or_bytes, data_only=True)
        
    sheet = wb.active
    
    header_row_idx = -1
    col_mapping = {}
    
    # Search first 25 rows for the header columns
    required_cols = {'계좌구분', '종목명', '수량', '매입단가'}
    for r in range(1, min(25, sheet.max_row + 1)):
        row_vals = [str(sheet.cell(row=r, column=c).value).strip() if sheet.cell(row=r, column=c).value is not None else "" for c in range(1, sheet.max_column + 1)]
        
        temp_map = {}
        for c_idx, val in enumerate(row_vals):
            for req in required_cols.union({'종목코드', '티커', '자산분류'}):
                if req in val:
                    # Map to 1-indexed column
                    temp_map[req] = c_idx + 1 
                    
        # If we found at least 3 required ones, we consider this the header row
        if sum(1 for req in required_cols if req in temp_map) >= 3:
            header_row_idx = r
            col_mapping = temp_map
            break
            
    # Fallback if header row not found
    if header_row_idx == -1:
        header_row_idx = 1
        for col_idx in range(1, sheet.max_column + 1):
            val = str(sheet.cell(row=1, column=col_idx).value or "").strip()
            if '계좌' in val: col_mapping['계좌구분'] = col_idx
            elif '종목명' in val or '명칭' in val: col_mapping['종목명'] = col_idx
            elif '코드' in val or '티커' in val: col_mapping['종목코드'] = col_idx
            elif '수량' in val or '잔고' in val: col_mapping['수량'] = col_idx
            elif '단가' in val or '매입' in val: col_mapping['매입단가'] = col_idx
            elif '분류' in val or '구분' in val: col_mapping['자산분류'] = col_idx

    # Set hard fallbacks if missing key keys
    if '계좌구분' not in col_mapping: col_mapping['계좌구분'] = 1
    if '종목명' not in col_mapping: col_mapping['종목명'] = 2
    if '종목코드' not in col_mapping and '티커' not in col_mapping: col_mapping['종목코드'] = 3
    if '수량' not in col_mapping: col_mapping['수량'] = 4
    if '매입단가' not in col_mapping: col_mapping['매입단가'] = 5
    if '자산분류' not in col_mapping: col_mapping['자산분류'] = 6

    parsed_rows = []
    for r in range(header_row_idx + 1, sheet.max_row + 1):
        # Extract cell values
        acc_type = str(sheet.cell(row=r, column=col_mapping.get('계좌구분', 1)).value or "").strip()
        name = str(sheet.cell(row=r, column=col_mapping.get('종목명', 2)).value or "").strip()
        code_key = '종목코드' if '종목코드' in col_mapping else ('티커' if '티커' in col_mapping else '종목코드')
        code = str(sheet.cell(row=r, column=col_mapping.get(code_key, 3)).value or "").strip()
        qty_val = sheet.cell(row=r, column=col_mapping.get('수량', 4)).value
        price_val = sheet.cell(row=r, column=col_mapping.get('매입단가', 5)).value
        asset_class = str(sheet.cell(row=r, column=col_mapping.get('자산분류', 6)).value or "").strip()
        
        # Skip fully empty rows
        if not name and not acc_type and qty_val is None:
            continue
            
        qty = clean_float(qty_val)
        buy_price = clean_float(price_val)
        
        # Check Ticker cleaning
        ticker = clean_ticker_code(code)
        if not ticker:
            ticker = resolve_code_from_name(name)
            
        # Standardize asset class
        std_asset_class = standardize_asset_class(asset_class, ticker)
        
        # Determine currency
        currency = 'KRW'
        raw_price_str = str(price_val).upper() if price_val is not None else ""
        raw_name = name.upper()
        
        if 'USD' in raw_price_str or '$' in raw_price_str or 'USD' in raw_name or '달러' in raw_name:
            currency = 'USD'
        elif 'KRW' in raw_price_str or '₩' in raw_price_str or '원화' in raw_name:
            currency = 'KRW'
        else:
            # Fallback based on ticker
            if ticker == 'CASH' or ticker.startswith('DEP') or std_asset_class in ['현금/예수금', '예적금']:
                currency = 'KRW'
            elif ticker.isdigit():
                currency = 'KRW'
            elif ticker:
                currency = 'USD'
        
        parsed_rows.append({
            '계좌구분': acc_type if acc_type else '미분류 계좌',
            '종목명': name,
            '종목코드': ticker,
            '수량': qty,
            '매입단가': buy_price,
            '자산분류': std_asset_class,
            '통화': currency
        })
        
    return pd.DataFrame(parsed_rows)

def load_from_google_sheet(share_url):
    """
    Downloads and parses google sheet data from the '포트폴리오_v2' tab.
    """
    spreadsheet_id = extract_spreadsheet_id(share_url)
    if not spreadsheet_id:
        raise ValueError("올바른 Google 스프레드시트 URL 형식이 아닙니다.")
        
    sheet_name_encoded = urllib.parse.quote('포트폴리오_v2')
    csv_url = f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/export?format=csv&sheet={sheet_name_encoded}"
    
    response = requests.get(csv_url, timeout=15)
    if response.status_code != 200:
        raise Exception(f"Google 시트 데이터를 가져오는 데 실패했습니다 (상태 코드: {response.status_code})")
        
    csv_data = response.content.decode('utf-8')
    df = pd.read_csv(io.StringIO(csv_data))
    
    col_map = {}
    for col in df.columns:
        col_clean = str(col).strip()
        normalized_col = col_clean.replace(' ', '').lower()
        if '통화기준' in normalized_col or normalized_col == '통화' or normalized_col == 'currency':
            col_map[col] = '통화'
        elif '계좌' in col_clean: col_map[col] = '계좌구분'
        elif '종목명' in col_clean or '명칭' in col_clean: col_map[col] = '종목명'
        elif '코드' in col_clean or '티커' in col_clean: col_map[col] = '종목코드'
        elif '수량' in col_clean: col_map[col] = '수량'
        elif '단가' in col_clean or '매입' in col_clean: col_map[col] = '매입단가'
        elif '분류' in col_clean or '구분' in col_clean: col_map[col] = '자산분류'
        
    df = df.rename(columns=col_map)
    
    # Fill in missing columns if any
    for col in ['계좌구분', '종목명', '종목코드', '수량', '매입단가', '자산분류', '통화']:
        if col not in df.columns:
            df[col] = ""
            
    # Save raw price values as string before cleaning
    raw_prices = df['매입단가'].astype(str) if '매입단가' in df.columns else pd.Series(dtype=str)
    raw_currencies = df['통화'].astype(str)
    
    df['수량'] = df['수량'].apply(clean_float)
    df['매입단가'] = df['매입단가'].apply(clean_float)
    df['종목코드'] = df['종목코드'].apply(lambda x: clean_ticker_code(x) if pd.notna(x) else "")
    
    parsed_rows = []
    for idx, row in df.iterrows():
        name = str(row['종목명']).strip()
        acc_type = str(row['계좌구분']).strip()
        qty = row['수량']
        buy_price = row['매입단가']
        code = str(row['종목코드']).strip()
        asset_class = str(row['자산분류']).strip()
        raw_currency = raw_currencies.iloc[idx].strip().upper()
        
        if not name and not acc_type and qty == 0.0:
            continue
            
        ticker = code
        if not ticker:
            ticker = resolve_code_from_name(name)
            
        std_asset_class = standardize_asset_class(asset_class, ticker)
        
        # Extract currency
        currency = 'KRW'
        raw_price_str = raw_prices.iloc[idx].upper() if idx < len(raw_prices) else ""
        raw_name = name.upper()
        
        if 'USD' in raw_currency or '$' in raw_currency:
            currency = 'USD'
        elif 'KRW' in raw_currency or '₩' in raw_currency or '원화' in raw_currency:
            currency = 'KRW'
        elif 'USD' in raw_price_str or '$' in raw_price_str or 'USD' in raw_name or '달러' in raw_name:
            currency = 'USD'
        elif 'KRW' in raw_price_str or '₩' in raw_price_str or '원화' in raw_name:
            currency = 'KRW'
        else:
            # Fallback based on ticker
            if ticker == 'CASH' or ticker.startswith('DEP') or std_asset_class in ['현금/예수금', '예적금']:
                currency = 'KRW'
            elif ticker.isdigit():
                currency = 'KRW'
            elif ticker:
                currency = 'USD'
        
        parsed_rows.append({
            '계좌구분': acc_type if acc_type else '미분류 계좌',
            '종목명': name,
            '종목코드': ticker,
            '수량': qty,
            '매입단가': buy_price,
            '자산분류': std_asset_class,
            '통화': currency
        })
        
    return pd.DataFrame(parsed_rows)

def extract_spreadsheet_id(url):
    match = re.search(r'/d/([a-zA-Z0-9-_]+)', url)
    if match:
        return match.group(1)
    return None
