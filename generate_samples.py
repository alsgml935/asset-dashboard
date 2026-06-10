import os
import pandas as pd

def generate_samples():
    os.makedirs('data', exist_ok=True)
    
    # 1. Shinhan Investment Sample (Simulated Account)
    invest_data = {
        '계좌구분': ['신한투자 CMA', '신한투자 ISA', '신한투자 ISA', '신한투자 연금저축', '신한투자 연금저축', '신한투자 CMA'],
        '종목명': ['삼성전자', 'TIGER 미국S&P500', 'Apple Inc.', 'Tesla Inc.', 'TIGER 미국나스닥100', '예수금'],
        '종목코드': ['005930', '360750', 'US0378331005', 'US88160R1014', '', 'CASH'], # Empty code for TIGER 미국나스닥100 to test keyword resolver
        '수량': [20, 100, 10, 15, 50, 1500000],
        '매입단가': [73500, 14200, 175.2, 210.5, 18500, 1],
        '자산분류': ['국내주식', 'ETF', '해외주식', '해외주식', 'ETF', '현금']
    }
    df_invest = pd.DataFrame(invest_data)
    df_invest.to_excel('data/shinhan_invest_sample.xlsx', index=False)
    print("Created data/shinhan_invest_sample.xlsx")
    
    # 2. Shinhan Bank Sample (Simulated DC Pension Account)
    bank_data = {
        '계좌구분': ['신한은행 DC퇴직연금', '신한은행 DC퇴직연금', '신한은행 DC퇴직연금'],
        '종목명': ['KODEX 200', '정기예금 1년', '예수금'],
        '종목코드': ['069500', 'DEP001', 'CASH'],
        '수량': [50, 1, 3000000],
        '매입단가': [32100, 10000000, 1],
        '자산분류': ['ETF', '예적금', '예수금']
    }
    df_bank = pd.DataFrame(bank_data)
    df_bank.to_excel('data/shinhan_bank_sample.xlsx', index=False)
    print("Created data/shinhan_bank_sample.xlsx")

if __name__ == '__main__':
    generate_samples()
