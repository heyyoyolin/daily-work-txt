import streamlit as st
import pandas as pd
import io
import zipfile
from datetime import date, timedelta, datetime

# --------- 共用工具函式 (保持原邏輯不變) ---------

def iso_date(val):
    if pd.isna(val):
        return None
    if isinstance(val, (datetime, date)):
        return (val.date() if isinstance(val, datetime) else val).isoformat()
    s = str(val).strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%m/%d/%Y", "%m/%d/%y"):
        try:
            return datetime.strptime(s, fmt).date().isoformat()
        except Exception:
            pass
    try:
        return pd.to_datetime(float(s), unit='D', origin='1899-12-30').date().isoformat()
    except Exception:
        return None

def ymd_compact(iso):
    return iso.replace('-', '') if iso else 'nan'

def clean_str(v):
    if pd.isna(v):
        return 'nan'
    s = str(v).strip()
    try:
        f = float(s)
        if f.is_integer() and s.endswith('.0'):
            return str(int(f))
    except Exception:
        pass
    return s or 'nan'

def model_from_4g(v):
    s = '' if pd.isna(v) else str(v).strip()
    if '4G' in s:
        return 'FortiGate 40F 3G/4G'
    return 'FortiGate 40F' if s else 'nan'

def sniffer_host(ip):
    s = clean_str(ip)
    parts = s.split('.')
    return '.'.join(parts[:3] + ['1']) if len(parts) == 4 else 'nan'

# 欄位名稱對應
COL = {
    'date': '汰換日期\n（移除萊爾富）',
    'eng': '工程師',
    'machine': '機號',
    'store': '站點名稱',
    'ip': 'IP',
    'fourg': '4G',
    'prop': 'CUB財編',
    'sim': 'SIM卡編號',
    'simip': 'SIM卡IP',
    'serial': '機器序號',
    'note': '備註',
    'addr': '地址',
}

# --------- 核心產出邏輯 (修改為回傳資料而非直接寫檔) ---------

def generate_data_for_engineer(df: pd.DataFrame, engineer_key: str, start_date: date, end_date: date,
                               empty_days: bool, suffix_engineer: bool) -> list[dict]:
    """針對單一工程師，產生檔案內容 (在記憶體中運作)"""
    # 過濾工程師
    eng_mask = df[COL['eng']].astype(str).str.contains(str(engineer_key), na=False)
    fdf = df[eng_mask].copy()
    
    generated_files = [] # 格式: {'filename': str, 'content': str}

    cur = start_date
    while cur <= end_date:
        iso = cur.isoformat()
        day_df = fdf[fdf['__ISO__'] == iso]

        if len(day_df) == 0 and not empty_days:
            cur = cur + timedelta(days=1)
            continue

        # 裝機資訊
        install_blocks = []
        for _, r in day_df.iterrows():
            machine = clean_str(r[COL['machine']]).replace('*', '')
            block = [
                f"機號：{machine}",
                f"店名：{clean_str(r[COL['store']])}",
                f"IP位置：{clean_str(r[COL['ip']])}",
                f"型號：{model_from_4g(r[COL['fourg']])}",
                f"財產編號：{clean_str(r[COL['prop']])}",
                f"SIM卡號碼：{clean_str(r[COL['sim']])}",
                f"4G IP：{clean_str(r[COL['simip']])}",
                f"設備序號：{clean_str(r[COL['serial']])}",
                f"備註：",
                f"地址：{clean_str(r[COL['addr']])}",
            ]
            install_blocks.append('\n'.join(block))
        install_content = ('\n\n\n').join(install_blocks) if len(day_df) else ''

        # 驗證指令及驗收報告
        verify_blocks = []
        for _, r in day_df.iterrows():
            machine = clean_str(r[COL['machine']]).replace('*', '')
            ymd_str = ymd_compact(iso)
            blocks = [
                f"01.財編序號機號-{ymd_str}-{machine}",
                f"02.裝機完成-{ymd_str}-{machine}",
                f"03.介面截圖-{ymd_str}-{machine}",
                f"04.介面截圖T1-{ymd_str}-{machine}",
                f"04.介面截圖T2-{ymd_str}-{machine}",
                f"05.RSRP截圖-{ymd_str}-{machine}",
                f"diagnose sniffer packet any \"host {sniffer_host(r[COL['ip']])}\" 4",
                "diagnose sys lte-modem signal-info",
                "diagnose sys lte-modem sim-info",
            ]
            verify_blocks.append('\n'.join(blocks))
        verify_content = ('\n\n\n').join(verify_blocks) if len(day_df) else ''

        suffix = f"_{engineer_key}" if suffix_engineer else ''
        
        generated_files.append({
            'filename': f"{iso}_裝機資訊{suffix}.txt",
            'content': install_content
        })
        generated_files.append({
            'filename': f"{iso}_驗證指令及驗收報告{suffix}.txt",
            'content': verify_content
        })

        cur = cur + timedelta(days=1)

    return generated_files

# --------- Streamlit GUI ---------

st.set_page_config(page_title="每日檔案產生器", layout="wide")
st.title("📂 每日檔案產生器 (Web版)")
st.markdown("公版 Excel → 多工程師 + 日期區間 → 自動產出每日文字檔並打包 ZIP")

# 1. 上傳檔案
uploaded_file = st.file_uploader("請上傳公版 Excel 檔案 (.xlsx)", type=['xlsx'])

if uploaded_file:
    try:
        # 讀取 Sheet 名稱
        xl = pd.ExcelFile(uploaded_file, engine='openpyxl')
        sheet_names = xl.sheet_names
        
        with st.sidebar:
            st.header("設定選項")
            selected_sheet = st.selectbox("選擇工作表", sheet_names)
            
            # 載入 Dataframe
            df = pd.read_excel(uploaded_file, sheet_name=selected_sheet, dtype={
                COL['sim']: str, COL['prop']: str, COL['serial']: str
            })
            
            # 驗證欄位
            missing = [v for v in COL.values() if v not in df.columns]
            if missing:
                st.error(f"Excel 缺少必要欄位: {missing}")
                st.stop()
                
            df['__ISO__'] = df[COL['date']].apply(iso_date)
            
            # 取得工程師名單
            if COL['eng'] in df.columns:
                all_engineers = sorted(df[COL['eng']].dropna().astype(str).str.strip().unique().tolist())
            else:
                all_engineers = []
            
            # 選項介面
            selected_engineers = st.multiselect("選擇工程師 (可多選)", all_engineers, default=all_engineers[:1] if all_engineers else None)
            
            col1, col2 = st.columns(2)
            with col1:
                start_date = st.date_input("開始日期", value=date.today())
            with col2:
                end_date = st.date_input("結束日期", value=date.today())
                
            empty_days = st.checkbox("無資料日期也建立空白檔", value=False)
            suffix_engineer = st.checkbox("檔名加上工程師後綴 (_姓名)", value=False)
            group_by_engineer = st.checkbox("ZIP 內以工程師分資料夾", value=True)
            zip_mode = st.radio("ZIP 打包模式", ('合併一個 ZIP', '每位工程師各自一個 ZIP'))

        # 主畫面資訊
        st.info(f"已載入 {len(df)} 筆資料。請在左側側邊欄完成設定後點擊按鈕。")

        if st.button("🚀 開始產出並下載", type="primary"):
            if not selected_engineers:
                st.warning("請至少選擇一位工程師")
                st.stop()
            if end_date < start_date:
                st.error("結束日期不可早於開始日期")
                st.stop()

            # 進度條
            progress_bar = st.progress(0)
            status_text = st.empty()
            
            # 準備 ZIP 緩衝區
            # 結構: key=zip_filename, value=BytesIO buffer
            zip_buffers = {} 
            
            total_engs = len(selected_engineers)
            
            # 如果是合併一個 ZIP
            if zip_mode == '合併一個 ZIP':
                main_zip_buffer = io.BytesIO()
                with zipfile.ZipFile(main_zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zf:
                    for i, eng in enumerate(selected_engineers):
                        status_text.text(f"正在處理: {eng}...")
                        files = generate_data_for_engineer(df, eng, start_date, end_date, empty_days, suffix_engineer)
                        
                        for f in files:
                            # 路徑處理
                            path = f"{eng}/{f['filename']}" if group_by_engineer else f['filename']
                            zf.writestr(path, f['content'])
                        
                        progress_bar.progress((i + 1) / total_engs)
                
                zip_buffers[f"每日檔案_{start_date}_{end_date}.zip"] = main_zip_buffer

            else: # 每位工程師各自 ZIP
                for i, eng in enumerate(selected_engineers):
                    status_text.text(f"正在處理: {eng}...")
                    files = generate_data_for_engineer(df, eng, start_date, end_date, empty_days, suffix_engineer)
                    
                    eng_zip_buffer = io.BytesIO()
                    with zipfile.ZipFile(eng_zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zf:
                        for f in files:
                            # 即使是個人 ZIP，如果勾選分資料夾，還是可以建立一層資料夾，或者直接放在根目錄
                            path = f"{eng}/{f['filename']}" if group_by_engineer else f['filename']
                            zf.writestr(path, f['content'])
                    
                    zip_buffers[f"{eng}_{start_date}_{end_date}.zip"] = eng_zip_buffer
                    progress_bar.progress((i + 1) / total_engs)

            status_text.success("產出完成！請點擊下方按鈕下載。")
            
            # 顯示下載按鈕
            st.write("### 下載檔案")
            cols = st.columns(len(zip_buffers))
            # 為了美觀，如果檔案太多，就直接列表
            for filename, buf in zip_buffers.items():
                st.download_button(
                    label=f"⬇️ 下載 {filename}",
                    data=buf.getvalue(),
                    file_name=filename,
                    mime="application/zip"
                )

    except Exception as e:
        st.error(f"發生錯誤: {e}")
        import traceback
        st.text(traceback.format_exc())

else:
    st.write("👋 請先從上方上傳檔案以開始使用。")