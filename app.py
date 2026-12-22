from datetime import datetime
from urllib.parse import quote
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="臺中市立大甲高中 115-1 課表衝堂檢測與調課系統",
    page_icon="📅",
    layout="wide",
)

# ====== 請在這裡填入你的 Google 試算表 ID ======
SHEET_ID = "18oVgJOtDWjAAFq2uWc-y8qDnzvnmz_NH64piQFgiJus"
SHEET_NAME = "總課表"
# ================================================


@st.cache_data(ttl=300)  # 每 5 分鐘自動重新抓取一次雲端最新資料
def load_timetable_from_gsheet(sheet_id: str, sheet_name: str):
  encoded_name = quote(sheet_name)
  csv_url = (
      f"https://docs.google.com/spreadsheets/d/{sheet_id}/gviz/tq"
      f"?tqx=out:csv&sheet={encoded_name}"
  )
  df = pd.read_csv(csv_url)
  # 清理欄位名稱前後可能多餘的空白、換行或 BOM 字元
  df.columns = [
      str(c).replace("\ufeff", "").replace("\n", "").strip() for c in df.columns
  ]
  for col in [
      "教師姓名",
      "星期",
      "節次",
      "班級名稱",
      "科目",
      "教室/備註",
      "節數類型",
      "原始格子內容",
  ]:
    if col in df.columns:
      df[col] = df[col].fillna("").astype(str).str.strip()
  return df


if "swap_logs" not in st.session_state:
  st.session_state.swap_logs = []

st.title("📅 臺中市立大甲高中 115-1 課表衝堂檢測與強行調課系統")
st.caption("資料來源：Google 雲端試算表（含原排課與 PDF 補齊之原無排課時段）")

# 側邊欄手動重新同步按鈕
with st.sidebar:
  st.header("🔄 雲端資料同步")
  if st.button("立即重新讀取雲端試算表"):
    st.cache_data.clear()
    st.rerun()
  st.caption("系統預設每 5 分鐘自動同步一次雲端最新課表。")

try:
  df_total = load_timetable_from_gsheet(SHEET_ID, SHEET_NAME)
except Exception as e:
  st.error("無法讀取 Google 雲端試算表！請確認：")
  st.markdown("""
    1. `SHEET_ID` 是否填寫正確（純英文數字，不要包含 `/edit` 或 `.xlsx`）。
    2. 試算表共用權限是否已設為「**知道連結的任何人均可檢視**」。
    3. 檔案是否已轉存為原生 **Google 試算表**（左上角沒有綠色 `.XLSX` 標籤）。
    4. 工作表名稱是否確實叫做「**總課表**」。
    """)
  st.code(str(e))
  st.stop()

# 防呆檢查：如果抓到的資料表沒有「教師姓名」欄位，直接印出實際抓到的內容方便排查
if
