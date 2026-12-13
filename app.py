import os
import streamlit as st
import pandas as pd
import plotly.express as px
from src.parser import parse_user_portfolio_v2, load_from_google_sheet
from src.market import update_portfolio_prices, get_usd_krw_rate
from generate_samples import generate_samples

# Set page config
st.set_page_config(
    page_title="신한 금융 통합 자산 대시보드",
    page_icon="🏦",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Inject custom CSS
st.html("""
<style>
/* Background and text colors */
.stApp {
    background: linear-gradient(135deg, #0A1E3D 0%, #15305B 100%) !important;
    color: #F1F5F9 !important;
}

/* Sidebar background */
section[data-testid="stSidebar"] {
    background-color: #0F172A !important;
}

/* Sidebar font visibility */
section[data-testid="stSidebar"] h1, 
section[data-testid="stSidebar"] h2, 
section[data-testid="stSidebar"] h3, 
section[data-testid="stSidebar"] h4, 
section[data-testid="stSidebar"] h5, 
section[data-testid="stSidebar"] h6, 
section[data-testid="stSidebar"] p, 
section[data-testid="stSidebar"] span, 
section[data-testid="stSidebar"] li, 
section[data-testid="stSidebar"] label {
    color: #F1F5F9 !important;
}

/* Dropzone and browse button for File Uploader */
div[data-testid="stFileUploader"] {
    background-color: #1E293B !important;
    border: 1px dashed rgba(255, 255, 255, 0.2) !important;
    border-radius: 8px;
    padding: 10px;
}

div[data-testid="stFileUploader"] button {
    background-color: #334155 !important;
    color: #F1F5F9 !important;
    border: none !important;
    border-radius: 6px !important;
}

div[data-testid="stFileUploader"] button:hover {
    background-color: #475569 !important;
}

/* Glassmorphism Metric Cards styling */
.glass-card {
    background: rgba(30, 41, 59, 0.45);
    border-radius: 12px;
    border: 1px solid rgba(255, 255, 255, 0.1);
    backdrop-filter: blur(10px);
    padding: 20px;
    margin: 10px 0;
    box-shadow: 0 8px 32px 0 rgba(0, 0, 0, 0.3);
}

.glass-title {
    font-size: 0.85rem;
    color: #94A3B8;
    margin-bottom: 5px;
    font-weight: 500;
}

.glass-value {
    font-size: 1.5rem;
    font-weight: 700;
    color: #F8FAFC;
}

.glass-desc {
    font-size: 0.8rem;
    margin-top: 5px;
    font-weight: 600;
}

.text-positive {
    color: #34D399;
}

.text-negative {
    color: #F87171;
}

.text-neutral {
    color: #94A3B8;
}
</style>
""")

# Title
st.html("<h1 style='text-align: center; color: #F1F5F9; font-weight: 800; margin-bottom: 25px;'>🏦 신한 금융 통합 자산 대시보드</h1>")

# Generate sample data if they do not exist
if not os.path.exists('data/shinhan_invest_sample.xlsx') or not os.path.exists('data/shinhan_bank_sample.xlsx'):
    generate_samples()

# Sidebar Setup
st.sidebar.html("<h2 style='text-align: center; font-weight: 700;'>⚙️ 데이터 연동 설정</h2>")
st.sidebar.write("---")

data_source = st.sidebar.radio(
    "데이터 소스 선택",
    ["1. 구글 스프레드시트 연동", "2. 로컬 엑셀 파일 업로드"]
)

portfolio_df = None
data_loaded_msg = ""

if data_source == "1. 구글 스프레드시트 연동":
    st.sidebar.subheader("🔗 Google Sheets 연동")
    st.sidebar.info("구글 시트에 **'포트폴리오_v2'** 탭이 존재해야 하며, 링크가 **'링크가 있는 모든 사용자에게 공개(뷰어)'** 상태여야 합니다.")
    
    sheet_url = st.sidebar.text_input(
        "구글 스프레드시트 공유 링크 입력",
        value="https://docs.google.com/spreadsheets/d/10SYiw-VXgxQy0NtoYePJbzAgQHoelwd8kfp6YOyZaFA/edit?copiedFromTrash=&gid=0#gid=0",
        placeholder="https://docs.google.com/spreadsheets/d/..."
    )
    
    if sheet_url:
        try:
            with st.spinner("구글 스프레드시트에서 데이터를 로드하는 중..."):
                portfolio_df = load_from_google_sheet(sheet_url)
                data_loaded_msg = "✅ 구글 스프레드시트 연동 성공!"
        except Exception as e:
            st.sidebar.error(f"연동 실패: {e}")
            st.sidebar.warning("실패하여 기본 데모 데이터를 로드합니다.")
            
else:
    st.sidebar.subheader("### 📁 로컬 엑셀 파일 업로드")
    st.sidebar.info("신한투자증권 또는 신한은행 HTS/CMA 엑셀 파일을 업로드해 주세요. 여러 파일을 동시에 선택할 수 있습니다.")
    
    uploaded_files = st.sidebar.file_uploader(
        "엑셀 파일 업로드 (.xlsx, .xlsm)",
        type=["xlsx", "xlsm"],
        accept_multiple_files=True
    )
    
    if uploaded_files:
        dfs = []
        for file in uploaded_files:
            try:
                df_parsed = parse_user_portfolio_v2(file.read())
                if not df_parsed.empty:
                    dfs.append(df_parsed)
            except Exception as e:
                st.sidebar.error(f"파일 파싱 에러 ({file.name}): {e}")
        
        if dfs:
            portfolio_df = pd.concat(dfs, ignore_index=True)
            data_loaded_msg = f"✅ 업로드된 {len(dfs)}개 파일 통합 완료!"

# Fallback to local demo data
if portfolio_df is None or portfolio_df.empty:
    df1 = parse_user_portfolio_v2('data/shinhan_invest_sample.xlsx')
    df2 = parse_user_portfolio_v2('data/shinhan_bank_sample.xlsx')
    portfolio_df = pd.concat([df1, df2], ignore_index=True)
    data_loaded_msg = "💡 기본 데모 데이터를 사용 중입니다. (자체 파일 업로드 또는 구글 시트 연동 가능)"

# Live Market Updating
with st.spinner("실시간 금융 시세 및 환율 반영 중..."):
    live_df = update_portfolio_prices(portfolio_df)

usd_krw_rate = get_usd_krw_rate()
st.sidebar.success(data_loaded_msg)
st.sidebar.write("---")
st.sidebar.subheader("💱 실시간 환율 정보")
st.sidebar.write(f"**USD/KRW**: `₩{usd_krw_rate:,.2f}`")

# Metrics Calculation
total_eval = live_df['실시간평가금액'].sum()
total_buy = live_df['매입금액'].sum()
total_profit = live_df['평가손익'].sum()
total_return = (total_profit / total_buy * 100) if total_buy > 0 else 0.0

# Cash/Deposits filter matching the specific guide requirements:
# '자산분류'가 '현금/예수금'이거나 '현금'/'예수금' 단어를 포함하거나, 종목코드가 'CASH'인 항목 포괄 합산
cash_mask = (
    (live_df['자산분류'] == '현금/예수금') |
    (live_df['자산분류'].str.contains('현금|예수금', case=False, na=False)) |
    (live_df['종목코드'].str.upper() == 'CASH') |
    (live_df['종목명'].str.contains('예수금|현금', case=False, na=False))
)
total_cash = live_df[cash_mask]['실시간평가금액'].sum()

accounts_list = live_df['계좌구분'].unique()
accounts_count = len(accounts_list)

# Render Metric Cards (Glassmorphism layout)
col1, col2, col3, col4 = st.columns(4)

with col1:
    st.html(f"""
    <div class="glass-card">
        <div class="glass-title">💰 총 자산 평가액</div>
        <div class="glass-value">₩{total_eval:,.0f}</div>
        <div class="glass-desc text-neutral">매입금액: ₩{total_buy:,.0f}</div>
    </div>
    """)

with col2:
    profit_class = "text-positive" if total_profit > 0 else ("text-negative" if total_profit < 0 else "text-neutral")
    st.html(f"""
    <div class="glass-card">
        <div class="glass-title">📈 총 평가 손익</div>
        <div class="glass-value {profit_class}">₩{total_profit:+,.0f}</div>
        <div class="glass-desc {profit_class}">{total_return:+.2f}%</div>
    </div>
    """)

with col3:
    st.html(f"""
    <div class="glass-card">
        <div class="glass-title">💵 총 예수금 및 현금</div>
        <div class="glass-value">₩{total_cash:,.0f}</div>
        <div class="glass-desc text-neutral">비중: {((total_cash / total_eval * 100) if total_eval > 0 else 0):.1f}%</div>
    </div>
    """)

with col4:
    accounts_str = ", ".join(accounts_list[:2])
    if len(accounts_list) > 2:
        accounts_str += f" 외 {len(accounts_list)-2}개"
    st.html(f"""
    <div class="glass-card">
        <div class="glass-title">🔗 연동 계좌 현황</div>
        <div class="glass-value">{accounts_count}개 계좌</div>
        <div class="glass-desc text-neutral" title="{', '.join(accounts_list)}">{accounts_str}</div>
    </div>
    """)

st.write("")

# Visualizations Section
chart_col1, chart_col2 = st.columns(2)

# Groupings
df_grouped_acc = live_df.groupby('계좌구분', as_index=False)['실시간평가금액'].sum()
chart_df = live_df.copy()
cash_or_deposit = chart_df['자산분류'].eq('현금/예수금')
is_deposit = chart_df['종목명'].astype(str).str.contains('예수금', case=False, na=False)
chart_df.loc[cash_or_deposit, '자산분류'] = '현금'
chart_df.loc[cash_or_deposit & is_deposit, '자산분류'] = '예수금'
df_grouped_class = chart_df.groupby('자산분류', as_index=False)['실시간평가금액'].sum()

with chart_col1:
    fig_acc = px.pie(
        df_grouped_acc, 
        values='실시간평가금액', 
        names='계좌구분', 
        hole=0.45,
        color_discrete_sequence=px.colors.qualitative.Pastel
    )
    fig_acc.update_layout(
        paper_bgcolor='rgba(0,0,0,0)',
        plot_bgcolor='rgba(0,0,0,0)',
        font=dict(color='#F1F5F9'),
        legend=dict(font=dict(color='#F1F5F9', size=11)),
        margin=dict(t=40, b=0, l=0, r=0),
        title=dict(text='🏦 계좌별 자산 분배', font=dict(color='#F1F5F9', size=16, weight='bold'))
    )
    st.plotly_chart(fig_acc, use_container_width=True)

with chart_col2:
    fig_class = px.pie(
        df_grouped_class, 
        values='실시간평가금액', 
        names='자산분류', 
        hole=0.45,
        color_discrete_sequence=px.colors.qualitative.Safe
    )
    fig_class.update_layout(
        paper_bgcolor='rgba(0,0,0,0)',
        plot_bgcolor='rgba(0,0,0,0)',
        font=dict(color='#F1F5F9'),
        legend=dict(font=dict(color='#F1F5F9', size=11)),
        margin=dict(t=40, b=0, l=0, r=0),
        title=dict(text='📊 자산 분류별 비중', font=dict(color='#F1F5F9', size=16, weight='bold'))
    )
    st.plotly_chart(fig_class, use_container_width=True)

st.write("---")

# Portfolio Details Section
st.html("<h3 style='color: #F1F5F9; font-weight: 700; margin-bottom: 15px;'>📋 보유 자산 상세 목록</h3>")

formatted_rows = []
for _, row in live_df.iterrows():
    qty = row['수량']
    buy = row['매입단가']
    curr = row['실시간현재가']
    curr_h = row['실시간현재가(환산)']
    eval_amt = row['실시간평가금액']
    profit = row['평가손익']
    ret = row['수익률(%)']
    
    qty_str = f"{qty:,.2f}" if qty % 1 != 0 else f"{qty:,.0f}"
    buy_str = f"${buy:,.2f}" if row['통화'] == 'USD' else f"₩{buy:,.0f}"
    curr_str = f"${curr:,.2f}" if row['통화'] == 'USD' else f"₩{curr:,.0f}"
    curr_h_str = f"₩{curr_h:,.0f}"
    eval_str = f"₩{eval_amt:,.0f}"
    
    if row['종목코드'] == 'CASH' or row['종목코드'].startswith('DEP') or row['자산분류'] in ['현금/예수금', '예적금']:
        buy_str = "-"
        curr_str = "-"
        curr_h_str = "-"
        profit_str = "-"
        ret_str = "-"
    else:
        profit_str = f"₩{profit:+,.0f}" if profit != 0 else "₩0"
        ret_str = f"{ret:+.2f}%" if ret != 0 else "0.00%"
        
    formatted_rows.append({
        '계좌구분': row['계좌구분'],
        '자산분류': row['자산분류'],
        '종목명': row['종목명'],
        '종목코드': row['종목코드'],
        '수량': qty_str,
        '매입단가': buy_str,
        '실시간현재가': curr_str,
        '현재가(환산)': curr_h_str,
        '평가금액': eval_str,
        '평가손익': profit_str,
        '수익률': ret_str
    })

df_display = pd.DataFrame(formatted_rows)

st.dataframe(
    df_display, 
    use_container_width=True,
    column_config={
        "계좌구분": st.column_config.TextColumn("계좌구분"),
        "자산분류": st.column_config.TextColumn("자산분류"),
        "종목명": st.column_config.TextColumn("종목명"),
        "종목코드": st.column_config.TextColumn("종목코드"),
        "수량": st.column_config.TextColumn("수량", help="보유 주수 또는 계약 수"),
        "매입단가": st.column_config.TextColumn("매입단가", help="원화 또는 USD 기준 매입단가"),
        "실시간현재가": st.column_config.TextColumn("실시간현재가", help="원화 또는 USD 기준 실시간 주가"),
        "현재가(환산)": st.column_config.TextColumn("현재가(환산)", help="원화 환산 실시간 주가"),
        "평가금액": st.column_config.TextColumn("평가금액", help="원화 환산 평가금액"),
        "평가손익": st.column_config.TextColumn("평가손익", help="원화 환산 평가손익"),
        "수익률": st.column_config.TextColumn("수익률", help="평가손익 비율")
    },
    hide_index=True
)
