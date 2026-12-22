from datetime import datetime
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="臺中市立大甲高中 115-1 課表衝堂檢測與調課系統",
    page_icon="📅",
    layout="wide",
)

# ====== 請在這裡填入你的 Google 試算表 ID ======
SHEET_ID = "18oVgJOtDWjAAFq2uWc-y8qDnzvnmz_NH64piQFgiJus"
SHEET_GID = "1611919041"
# ================================================


@st.cache_data(ttl=300)  # 每 5 分鐘自動重新抓取一次雲端最新資料
def load_timetable_from_gsheet(sheet_id: str, gid: str):
    csv_url = (
        f"https://docs.google.com/spreadsheets/d/{sheet_id}/export"
        f"?format=csv&gid={gid}"
    )
    df = pd.read_csv(csv_url)
    # 清理欄位名稱前後可能多餘的空白、換行或 BOM 字元
    df.columns = [
        str(c).replace("\ufeff", "").replace("\n", "").strip()
        for c in df.columns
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
    df_total = load_timetable_from_gsheet(SHEET_ID, SHEET_GID)
except Exception as e:
    st.error("無法讀取 Google 雲端試算表！請確認：")
    st.markdown("""
    1. `SHEET_ID` 是否填寫正確（純英文數字，不要包含 `/edit` 或 `.xlsx`）。
    2. 試算表共用權限是否已設為「**知道連結的任何人均可檢視**」。
    3. 檔案是否已轉存為原生 **Google 試算表**（左上角沒有綠色 `.XLSX` 標籤）。
    """)
    st.code(str(e))
    st.stop()

# 防呆檢查：如果抓到的資料表沒有「教師姓名」欄位，直接印出實際抓到的內容方便排查
if "教師姓名" not in df_total.columns:
    st.error("已成功連線到試算表，但找不到「教師姓名」欄位！")
    st.write("**目前實際抓到的欄位名稱有：**", list(df_total.columns))
    st.write("**前 5 列資料預覽：**")
    st.dataframe(df_total.head(5), use_container_width=True)
    st.stop()

teachers = sorted(
    [t for t in df_total["教師姓名"].unique() if t and t != "(無指定教師/跑班)"]
)
days = ["一", "二", "三", "四", "五"]
periods = [
    "第一節",
    "第二節",
    "第三節",
    "第四節",
    "第五節",
    "第六節",
    "第七節",
    "第八節",
]

st.subheader("1. 衝堂檢測與調課條件")
col1, col2, col3, col4 = st.columns(4)
with col1:
    sel_teacher = st.selectbox("目標教師姓名", teachers, index=0)
with col2:
    sel_day = st.selectbox("目標星期", days, index=0)
with col3:
    sel_period = st.selectbox("目標節次", periods, index=0)
with col4:
    sel_orig_class = st.text_input("原班級（選填）", placeholder="例如：201")

# 即時檢測衝堂
conflicts = df_total[
    (df_total["教師姓名"] == sel_teacher)
    & (df_total["星期"] == sel_day)
    & (df_total["節次"] == sel_period)
]

st.divider()
st.subheader("2. 檢測結果與出單確認")

if len(conflicts) > 0:
    st.error(
        f"⚠️ **警語：教師「{sel_teacher}」於星期{sel_day} {sel_period}"
        f" 已有 {len(conflicts)} 筆排課（衝堂）！**"
    )
    show_cols = [
        c
        for c in ["班級名稱", "科目", "教室/備註", "節數類型", "原始格子內容"]
        if c in conflicts.columns
    ]
    st.dataframe(
        conflicts[show_cols],
        use_container_width=True,
        hide_index=True,
    )

    force_confirm = st.checkbox(
        "我已確認上述衝堂警語，仍要**強行調課出單**（系統將**不會勾選**「調課」或「代課」）"
    )

    if st.button("確認強行調課並出單", type="primary", disabled=not force_confirm):
        conflict_desc = " / ".join([
            f"{r.get('班級名稱', '')} {r.get('科目', '')}"
            for _, r in conflicts.iterrows()
        ])
        st.session_state.swap_logs.append({
            "申請日期": datetime.now().strftime("%Y/%m/%d %H:%M"),
            "教師姓名": sel_teacher,
            "原班級": sel_orig_class,
            "目標星期": sel_day,
            "目標節次": sel_period,
            "衝堂檢測": f"⚠️ 衝堂（{conflict_desc}）",
            "強行調課確認": "是（確認強行調課）",
            "調課/代課勾選": "☐ 調課 ☐ 代課（不勾選）",
            "出單狀態": "已強行調課出單（無勾選調/代課）",
        })
        st.warning("已依強行調課規定出單，**調課／代課欄位維持未勾選**。")
else:
    st.success(
        f"✅ 教師「{sel_teacher}」於星期{sel_day}"
        f" {sel_period} **無衝堂**，可正常排課／調課。"
    )
    if st.button("產生調課出單紀錄", type="primary"):
        st.session_state.swap_logs.append({
            "申請日期": datetime.now().strftime("%Y/%m/%d %H:%M"),
            "教師姓名": sel_teacher,
            "原班級": sel_orig_class,
            "目標星期": sel_day,
            "目標節次": sel_period,
            "衝堂檢測": "無衝堂",
            "強行調課確認": "否（無需強行）",
            "調課/代課勾選": "☐ 調課 ☐ 代課",
            "出單狀態": "可出單（無衝堂）",
        })
        st.success("已產生調課出單紀錄！")

st.divider()
st.subheader("3. 調課申請與強行出單紀錄表")

if st.session_state.swap_logs:
    df_logs = pd.DataFrame(st.session_state.swap_logs)
    st.dataframe(df_logs, use_container_width=True, hide_index=True)

    csv_data = df_logs.to_csv(index=False).encode("utf-8-sig")
    st.download_button(
        label="📥 下載出單紀錄 (CSV)",
        data=csv_data,
        file_name=f"調課出單紀錄_{datetime.now().strftime('%Y%m%d')}.csv",
        mime="text/csv",
    )
else:
    st.info("目前尚無出單紀錄。")

with st.expander("🔍 瀏覽全校總課表（含 PDF 補齊標記）"):
    st.dataframe(df_total, use_container_width=True, hide_index=True)
