import html
import pandas as pd
import streamlit as st

st.set_page_config(page_title="大甲高中 115-1 課表查詢與調課系統", layout="wide")

DAYS = ["一", "二", "三", "四", "五"]
PERIODS = ["第一節", "第二節", "第三節", "第四節", "第五節", "第六節", "第七節", "第八節"]

# 從雲端 Google 試算表讀取最新課表（每 60 秒自動重新抓取）
@st.cache_data(ttl=60)
def load_data():
    url_sched = "https://docs.google.com/spreadsheets/d/12wfigMNbZxA6j90Iq1D_nOoaF6hymdGM4sdfe3Zkcq8/export?format=csv&gid=0"
    url_teacher = "https://docs.google.com/spreadsheets/d/12wfigMNbZxA6j90Iq1D_nOoaF6hymdGM4sdfe3Zkcq8/export?format=csv&gid=592192436"
    df_sched = pd.read_csv(url_sched)
    df_teacher = pd.read_csv(url_teacher)
    return df_sched, df_teacher

try:
    df_sched, df_teacher = load_data()
except Exception:
    st.error("❌ 無法讀取雲端 Google 試算表！請確認試算表共用權限已設為「知道連結的人」→「檢視者」。")
    st.stop()

# 產生美觀、不壓縮、支援自動換行的 HTML 週課表
def render_timetable_html(sub_df, value_cols):
    grid = {p: {d: [] for d in DAYS} for p in PERIODS}
    for _, row in sub_df.iterrows():
        d, p = str(row["星期"]).strip(), str(row["節次"]).strip()
        if d in DAYS and p in PERIODS:
            parts = []
            for idx, c in enumerate(value_cols):
                if c in row and pd.notna(row[c]) and str(row[c]).strip() != "":
                    val = html.escape(str(row[c]).strip())
                    if idx == 0:
                        parts.append(f"<div class='cell-main'>{val}</div>")
                    else:
                        parts.append(f"<div class='cell-sub'>{val}</div>")
            if parts:
                grid[p][d].append("".join(parts))

    css = """
    <style>
        .tt-wrap { width: 100%; overflow-x: auto; margin-top: 8px; }
        .tt-table {
            width: 100%;
            border-collapse: collapse;
            table-layout: fixed;
            font-family: "Microsoft JhengHei", sans-serif;
            background-color: #ffffff;
            color: #1f2937;
        }
        .tt-table th, .tt-table td {
            border: 1px solid #d1d5db;
            padding: 10px 8px;
            text-align: center;
            vertical-align: middle;
            word-wrap: break-word;
            line-height: 1.45;
        }
        .tt-table th {
            background-color: #f3f4f6;
            font-weight: 700;
            font-size: 15px;
            color: #111827;
        }
        .tt-period {
            width: 90px;
            background-color: #f9fafb;
            font-weight: 600;
            font-size: 14px;
            color: #374151;
        }
        .tt-cell {
            min-height: 64px;
            height: 70px;
        }
        .tt-cell:hover { background-color: #f0f9ff; }
        .cell-block { margin: 4px 0; }
        .cell-block + .cell-block {
            border-top: 1px dashed #d1d5db;
            padding-top: 6px;
            margin-top: 6px;
        }
        .cell-main { font-weight: 700; font-size: 15px; color: #1e3a8a; }
        .cell-sub { font-size: 13px; color: #4b5563; }
    </style>
    """

    header = "<tr><th class='tt-period'>節次 \\ 星期</th>" + "".join(f"<th>星期{d}</th>" for d in DAYS) + "</tr>"
    rows_html = []
    for p in PERIODS:
        tds = [f"<td class='tt-period'>{p}</td>"]
        for d in DAYS:
            entries = grid[p][d]
            if entries:
                content = "".join(f"<div class='cell-block'>{e}</div>" for e in entries)
            else:
                content = ""
            tds.append(f"<td class='tt-cell'>{content}</td>")
        rows_html.append("<tr>" + "".join(tds) + "</tr>")

    table_html = f"{css}<div class='tt-wrap'><table class='tt-table'><thead>{header}</thead><tbody>{''.join(rows_html)}</tbody></table></div>"
    st.markdown(table_html, unsafe_allow_html=True)

# 查詢某位老師在指定時段的所有課程
def get_courses(name, day, period):
    cond = (
        (df_sched["教師姓名"].astype(str) == name)
        & (df_sched["星期"].astype(str) == day)
        & (df_sched["節次"].astype(str) == period)
    )
    return df_sched[cond]

st.title("📅 臺中市立大甲高中 115-1 課表查詢與調課系統")

# 側邊欄手動重新整理按鈕
if st.sidebar.button("🔄 立即同步最新課表"):
    st.cache_data.clear()
    st.rerun()

tab1, tab2, tab3 = st.tabs(["👨‍🏫 教師課表查詢", "🏫 班級課表查詢", "🔄 調課衝堂檢測"])
depts = ["全部"] + sorted(df_teacher["科別"].dropna().astype(str).unique().tolist())

# --- 分頁 1：教師課表查詢 ---
with tab1:
    sel_dept = st.selectbox("篩選科別", depts, key="tab1_dept")
    t_list = df_teacher if sel_dept == "全部" else df_teacher[df_teacher["科別"].astype(str) == sel_dept]
    sel_teacher = st.selectbox("選擇教師", sorted(t_list["教師姓名"].dropna().astype(str).unique().tolist()), key="tab1_teacher")

    t_info = df_teacher[df_teacher["教師姓名"].astype(str) == sel_teacher].iloc[0]
    role = t_info["身分別"] if pd.notna(t_info["身分別"]) and str(t_info["身分別"]).strip() != "" else "專任教師"
    st.info(
        f"**{sel_teacher}**（{t_info['科別']}｜{role}） "
        f"總時數：{t_info['總時數']} 基本時數：{t_info['基本時數']} 超鐘點：{t_info['超鐘點']}"
    )

    sub = df_sched[df_sched["教師姓名"].astype(str) == sel_teacher]
    render_timetable_html(sub, ["班級名稱", "科目", "教室/備註"])

# --- 分頁 2：班級課表查詢 ---
with tab2:
    classes = sorted(df_sched["班級名稱"].dropna().astype(str).unique().tolist())
    sel_class = st.selectbox("選擇班級", classes)
    sub_c = df_sched[df_sched["班級名稱"].astype(str) == sel_class]
    render_timetable_html(sub_c, ["科目", "教師姓名", "教室/備註"])

# --- 分頁 3：調課衝堂檢測（含科別篩選 + 預設「請選擇」） ---
with tab3:
    col1, col2 = st.columns(2)
    with col1:
        st.subheader("原課程 A")
        dept_A = st.selectbox("篩選科別 A", depts, key="dept_A")
        t_df_A = df_teacher if dept_A == "全部" else df_teacher[df_teacher["科別"].astype(str) == dept_A]
        t_opts_A = ["請選擇"] + sorted(t_df_A["教師姓名"].dropna().astype(str).unique().tolist())
        tA = st.selectbox("原教師 A", t_opts_A, key="tA")
        dA = st.selectbox("原星期", DAYS, key="dA")
        pA = st.selectbox("原節次", PERIODS, key="pA")

        courses_A = pd.DataFrame()
        if tA != "請選擇":
            courses_A = get_courses(tA, dA, pA)
            if not courses_A.empty:
                c = courses_A.iloc[0]
                st.success(f"📌 目前有課：**{c['班級名稱']}｜{c['科目']}**")
            else:
                st.warning("⚠️ 此時段目前為空堂（無課可調）")

    with col2:
        st.subheader("對調課程 B")
        dept_B = st.selectbox("篩選科別 B", depts, key="dept_B")
        t_df_B = df_teacher if dept_B == "全部" else df_teacher[df_teacher["科別"].astype(str) == dept_B]
        t_opts_B = ["請選擇"] + sorted(t_df_B["教師姓名"].dropna().astype(str).unique().tolist())
        tB = st.selectbox("對調教師 B", t_opts_B, key="tB")
        dB = st.selectbox("目標星期", DAYS, key="dB")
        pB = st.selectbox("目標節次", PERIODS, key="pB")

        courses_B = pd.DataFrame()
        if tB != "請選擇":
            courses_B = get_courses(tB, dB, pB)
            if not courses_B.empty:
                c = courses_B.iloc[0]
                st.success(f"📌 目前有課：**{c['班級名稱']}｜{c['科目']}**")
            else:
                st.info("ℹ️ 此時段目前為空堂（將判定為單向調課／代課評估）")

    if st.button("🔍 檢測是否可調課 / 對調", type="primary"):
        if tA == "請選擇" or tB == "請選擇":
            st.warning("⚠️ 請先選擇「原教師 A」與「對調教師 B」後再進行檢測！")
        else:
            has_A = not courses_A.empty
            has_B = not courses_B.empty
            a_busy_at_b = not get_courses(tA, dB, pB).empty
            b_busy_at_a = not get_courses(tB, dA, pA).empty

            # 情況 1：原教師 A 該時段根本沒課
            if not has_A:
                st.error(f"❌ 無法調課：**{tA}** 在 星期{dA}{pA} 沒有排課，沒有課程可以調動！")
            # 情況 2：兩人是同一人（單純移課到空堂）
            elif tA == tB:
                if not a_busy_at_b:
                    st.success(f"✅ 可以移動課程！**{tA}** 在 星期{dB}{pB} 為空堂，可將 星期{dA}{pA} 的課移過去。（請自行確認班級是否衝堂）")
                else:
                    st.error(f"❌ 無法移動：**{tA}** 在 星期{dB}{pB} 已經有課了！")
            # 情況 3：B 在目標時段沒課（無法雙向對調，但檢查是否可由 B 代課或單向調整）
            elif not has_B:
                if not b_busy_at_a:
                    st.warning(
                        f"⚠️ **{tB}** 在 星期{dB}{pB} 沒有課，因此無法「雙向對調」。\n\n"
                        f"不過 **{tB}** 在 星期{dA}{pA} 是空堂，若是要請 **{tB} 代課** 是沒有衝堂的！"
                    )
                else:
                    st.error(f"❌ **{tB}** 在 星期{dB}{pB} 沒有課可對調，且在 星期{dA}{pA} 已有課，無法代課。")
            # 情況 4：兩人皆有課，進行完整雙向對調衝堂檢查
            else:
                if not a_busy_at_b and not b_busy_at_a:
                    cls_A = str(courses_A.iloc[0]["班級名稱"]).strip()
                    cls_B = str(courses_B.iloc[0]["班級名稱"]).strip()
                    if cls_A == cls_B:
                        st.success(f"✅ 完美對調！兩位老師皆為 **{cls_A}** 班，且互換時段後皆無衝堂！")
                    else:
                        st.success(f"✅ 教師時段可對調！{tA} 與 {tB} 在目標時段皆無衝堂。（⚠️ 注意：兩堂課班級不同，分別為 **{cls_A}** 與 **{cls_B}**）")
                else:
                    reasons = []
                    if a_busy_at_b:
                        reasons.append(f"{tA} 在星期{dB}{pB}已有課")
                    if b_busy_at_a:
                        reasons.append(f"{tB} 在星期{dA}{pA}已有課")
                    st.error("❌ 無法對調：" + "；".join(reasons))
