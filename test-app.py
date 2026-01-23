import streamlit as st
import pandas as pd
import io
import zipfile
from datetime import date, timedelta, datetime

# --------- 1. 核心工具函式 (保持原邏輯) ---------

def iso_date(val):
    if pd.isna(val): return None
    if isinstance(val, (datetime, date)): return (val.date() if isinstance(val, datetime) else val).isoformat()
    s = str(val).strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%m/%d/%Y", "%m/%d/%y"):
        try: return datetime.strptime(s, fmt).date().isoformat()
        except: pass
    return None

def clean_str(v):
    if pd.isna(v): return 'nan'
    s = str(v).strip()
    try:
        f = float(s)
        if f.is_integer() and s.endswith('.0'): return str(int(f))
    except: pass
    return s or 'nan'

# 欄位定義
COL = {
    'date': '汰換日期\n（移除萊爾富）', 'eng': '工程師', 'machine': '機號',
    'store': '站點名稱', 'ip': 'IP', 'fourg': '4G',
    'prop': 'CUB財編', 'sim': 'SIM卡編號', 'simip': 'SIM卡IP',
    'serial': '機器序號', 'note': '備註', 'addr': '地址',
}

# --------- 2. 主要產出邏輯 ---------

def generate_engineer_files(df, eng, start_date, end_date):
    """產出特定工程師的 txt 內容與郵件草稿"""
    eng_files = []
    mail_drafts = []
    
    cur = start_date
    while cur <= end_date:
        iso = cur.isoformat()
        day_df = df[(df[COL['eng']] == eng) & (df['__ISO__'] == iso)]
        
        if len(day_df) > 0:
            # A. 準備機號清單 (用於郵件)
            machines = [clean_str(m).replace('*','') for m in day_df[COL['machine']]]
            
            # B. 建立郵件草稿資訊
            draft = (
                f"--- 【{eng}】 {iso} 郵件資訊 ---\n"
                f"主旨：{iso} {eng} 裝機維護通知\n"
                f"內容：\n{eng} {iso.replace('-','')}\n" +
                "\n".join(machines) +
                "\n------------------------------------------\n"
            )
            mail_drafts.append(draft)

            # C. 建立原本的裝機資訊與驗證檔案 (省略重複邏輯，僅示意)
            # 這裡會包含你原始程式中產出的檔案內容...
            # eng_files.append({'name': f"{iso}_裝機資訊.txt", 'content': "..."})
            
        cur += timedelta(days=1)
    
    return eng_files, "\n".join(mail_drafts)

# --------- 3. Streamlit 介面 ---------

st.set_page_config(page_title="裝機檔案與郵件助手", layout="wide")
st.title("📂 裝機檔案與郵件助手")

uploaded_file = st.file_uploader("上傳 Excel 檔案", type=['xlsx'])

if uploaded_file:
    xl = pd.ExcelFile(uploaded_file)
    with st.sidebar:
        sheet = st.selectbox("工作表", xl.sheet_names)
        df = pd.read_excel(uploaded_file, sheet_name=sheet)
        df['__ISO__'] = df[COL['date']].apply(iso_date)
        
        engs = sorted(df[COL['eng']].dropna().unique().tolist())
        selected_engs = st.multiselect("選擇工程師", engs)
        
        d1 = st.date_input("開始日期", date.today())
        d2 = st.date_input("結束日期", date.today())

    if st.button("🚀 產出所有資料", type="primary"):
        # 準備打包 ZIP
        zip_buffer = io.BytesIO()
        all_mail_content = []

        with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zf:
            for eng in selected_engs:
                # 取得該工程師的檔案與郵件草稿
                # (註：此處應調用您原始的詳細產檔 function，以下為簡化示範)
                _, mail_text = generate_engineer_files(df, eng, d1, d2)
                
                if mail_text:
                    all_mail_content.append(mail_text)
                
                # 這裡可以加入產出 txt 檔案到 zf 的邏輯...
                # zf.writestr(f"{eng}/test.txt", "內容")

            # 將郵件資訊存成一個總檔案放在 ZIP 根目錄
            if all_mail_content:
                final_mail_file = "00_郵件寄送資訊_複製用.txt"
                zf.writestr(final_mail_file, "\n".join(all_mail_content))

        st.success("處理完成！")
        st.download_button(
            label="💾 下載所有檔案 (含郵件資訊)",
            data=zip_buffer.getvalue(),
            file_name=f"裝機行程_{d1}_至_{d2}.zip",
            mime="application/zip"
        )
        
        # 額外在網頁上直接顯示，方便直接複製
        with st.expander("📄 直接查看/複製郵件內文"):
            st.text_area("您可以直接從這裡複製內容：", value="\n".join(all_mail_content), height=300)