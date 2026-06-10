import re
import requests
import yfinance as yf
import pandas as pd

def get_usd_krw_rate():
    try:
        t = yf.Ticker('USDKRW=X')
        try:
            price = t.fast_info['lastPrice']
            if price is not None and price > 100:
                return price
        except:
            pass
        
        hist = t.history(period='1d')
        if not hist.empty:
            return hist['Close'].iloc[-1]
            
        t2 = yf.Ticker('KRW=X')
        hist2 = t2.history(period='1d')
        if not hist2.empty:
            return hist2['Close'].iloc[-1]
    except Exception as e:
        print(f"Error fetching USD/KRW rate: {e}")
    return 1350.0

def get_naver_price(code):
    if not code or not str(code).isdigit():
        return None
    url = f"https://finance.naver.com/item/main.naver?code={code}"
    try:
        res = requests.get(url, headers={'User-Agent': 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'}, timeout=5)
        if res.status_code == 200:
            match = re.search(r'no_today.*?blind.*?([\d,]+)', res.text, re.DOTALL)
            if match:
                price_str = match.group(1).replace(',', '')
                return float(price_str)
    except Exception as e:
        print(f"Naver price fetch error for {code}: {e}")
    return None

def get_us_price(ticker):
    if not ticker:
        return None
    try:
        t = yf.Ticker(ticker)
        try:
            price = t.fast_info['lastPrice']
            if price is not None and price > 0:
                return price
        except:
            pass
            
        hist = t.history(period='1d')
        if not hist.empty:
            return hist['Close'].iloc[-1]
            
        try:
            return t.info.get('regularMarketPrice') or t.info.get('previousClose')
        except:
            pass
    except Exception as e:
        print(f"US price fetch error for {ticker}: {e}")
    return None

def update_portfolio_prices(df):
    """
    Applies live prices and FX conversions.
    Returns a dataframe with columns:
    '계좌구분', '종목명', '종목코드', '수량', '매입단가', '자산분류', 
    '통화', '매입금액', '실시간현재가', '실시간현재가(환산)', '실시간평가금액', '평가손익', '수익률(%)'
    """
    usd_krw = get_usd_krw_rate()
    
    updated_rows = []
    
    for _, row in df.iterrows():
        name = str(row['종목명']).strip()
        code = str(row['종목코드']).strip()
        qty = row['수량']
        buy_price = row['매입단가']
        asset_class = str(row['자산분류']).strip()
        acc_type = str(row['계좌구분']).strip()
        
        # Default currency determination
        is_us = False
        currency = 'KRW'
        
        if '통화' in row and row['통화'] in ['KRW', 'USD']:
            currency = row['통화']
            is_us = (currency == 'USD')
        else:
            if code == 'CASH' or code.startswith('DEP') or asset_class in ['현금/예수금', '예적금']:
                currency = 'KRW'
            elif code.isdigit():
                currency = 'KRW'
            elif code:
                currency = 'USD'
                is_us = True
            
        # Get live price
        live_price = 0.0
        if code == 'CASH' or code.startswith('DEP') or asset_class in ['현금/예수금', '예적금']:
            live_price = buy_price
        elif currency == 'KRW':
            # Try Naver Finance first
            live_price = get_naver_price(code)
            if live_price is None:
                # Try yfinance KOSPI
                live_price = get_us_price(f"{code}.KS")
                if live_price is None:
                    # Try yfinance KOSDAQ
                    live_price = get_us_price(f"{code}.KQ")
            if live_price is None:
                live_price = buy_price
        else:
            # US stock
            live_price = get_us_price(code)
            if live_price is None:
                live_price = buy_price
                
        # Calculations
        if currency == 'USD':
            buy_amount_krw = qty * buy_price * usd_krw
            eval_price_krw = live_price * usd_krw
            eval_amount_krw = qty * eval_price_krw
            profit_krw = eval_amount_krw - buy_amount_krw
            return_pct = ((live_price - buy_price) / buy_price * 100) if buy_price > 0 else 0.0
        else:
            buy_amount_krw = qty * buy_price
            eval_price_krw = live_price
            eval_amount_krw = qty * eval_price_krw
            profit_krw = eval_amount_krw - buy_amount_krw
            return_pct = ((live_price - buy_price) / buy_price * 100) if buy_price > 0 else 0.0
            
        # For cash/deposits, profit and return percent should be 0.0
        if code == 'CASH' or code.startswith('DEP') or asset_class in ['현금/예수금', '예적금']:
            profit_krw = 0.0
            return_pct = 0.0
            if currency == 'USD':
                eval_amount_krw = qty * buy_price * usd_krw
                eval_price_krw = buy_price * usd_krw
            else:
                eval_amount_krw = qty * buy_price
                eval_price_krw = buy_price
            live_price = buy_price
            
        updated_rows.append({
            '계좌구분': acc_type,
            '종목명': name,
            '종목코드': code,
            '수량': qty,
            '매입단가': buy_price,
            '자산분류': asset_class,
            '통화': currency,
            '매입금액': buy_amount_krw,
            '실시간현재가': live_price,
            '실시간현재가(환산)': eval_price_krw,
            '실시간평가금액': eval_amount_krw,
            '평가손익': profit_krw,
            '수익률(%)': return_pct
        })
        
    return pd.DataFrame(updated_rows)
