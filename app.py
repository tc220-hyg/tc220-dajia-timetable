import html
import io
import datetime
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

st.set_page_config(page_title="大甲高中 115-1 課表查詢與調課系統", layout="wide")

# 加強版防翻譯：盡最大可能阻止 Chrome / Edge 自動翻譯干擾 Streamlit 導致 removeChild 錯誤
st.markdown('<meta name="google" content="notranslate">', unsafe_allow_html=True)
components.html(
    """
    <script>
        try {
            window.parent.document.documentElement.setAttribute("lang", "zh-Hant");
            window.parent.document.documentElement.setAttribute("translate", "no");
            window.parent.document.documentElement.classList.add("notranslate");
        } catch (e) {}
    </script>
    """,
    height=0,
)

DAYS = ["一", "二", "三", "四", "五"]
PERIODS = ["第一節", "第二節", "第三節", "第四節", "第五節", "第六節", "第七節", "第八節"]

# 初始化「調代課單待印清單」
if "cart" not in st.session_state:
    st.session_state.cart = []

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

# 設定 Word 儲存格字型（標楷體相容）
def set_run_font(run, font_name="標楷體", size=11, bold=False):
    run.font.name = font_name
    run.font.size = Pt(size)
    run.bold = bold
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:eastAsia"), font_name)

def set_cell_text(cell, text, size=10, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER):
    cell.text = ""
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run(text)
    set_run_font(run, "標楷體", size=size, bold=bold)

# 設定 Word 儲存格單側框線（用於加粗分隔線）
def set_border(cell, side, val="single", sz="18", color="000000"):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)
    border = tcBorders.find(qn(f"w:{side}"))
    if border is None:
        border = OxmlElement(f"w:{side}")
        tcBorders.append(border)
    border.set(qn("w:val"), val)
    border.set(qn("w:sz"), sz)
    border.set(qn("w:space"), "0")
    border.set(qn("w:color"), color)

# 自動產生「臺中市立大甲高級中等學校 教師調代課單」(.docx)
# 支援多筆課程：每 5 筆自動分成一頁，不會跑版！
def generate_doc(teacher_name, leave_type, date_start, date_end, rows_data):
    doc = Document()
    section = doc.sections[0]
    section.orientation = 1  # LANDSCAPE (橫向 A4)
    new_w, new_h = section.page_height, section.page_width
    section.page_width, section.page_height = new_w, new_h
    section.top_margin = Cm(1.2)
    section.bottom_margin = Cm(1.2)
    section.left_margin = Cm(1.2)
    section.right_margin = Cm(1.2)

    def roc(d):
        return f"{d.year - 1911} 年 {d.month} 月 {d.day} 日"

    leave_marks = {k: ("☑" if k == leave_type else "□") for k in ["事假", "病假", "公假", "其他"]}

    # 每 5 筆切成一頁
    chunks = [rows_data[i:i + 5] for i in range(0, len(rows_data), 5)] or [[]]

    for page_idx, chunk in enumerate(chunks):
        if page_idx > 0:
            doc.add_page_break()

        # 標題
        p_title = doc.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_title.paragraph_format.space_after = Pt(6)
        r = p_title.add_run("臺中市立大甲高級中等學校  教師調代課單")
        set_run_font(r, "標楷體", size=18, bold=True)

        # 姓名與假別
        p_info = doc.add_paragraph()
        p_info.paragraph_format.space_after = Pt(4)
        r_info = p_info.add_run(
            f"姓名：{teacher_name}    假別：{leave_marks['事假']}事假  "
            f"{leave_marks['病假']}病假  {leave_marks['公假']}公假  {leave_marks['其他']}其他___________"
        )
        set_run_font(r_info, "標楷體", size=12)

        # 請假日期（轉民國年）
        p_date = doc.add_paragraph()
        p_date.paragraph_format.space_after = Pt(8)
        r_date = p_date.add_run(f"請假日期：自 {roc(date_start)} 起至 {roc(date_end)} 止")
        set_run_font(r_date, "標楷體", size=12)

        # 主表格：表頭 2 列 + 資料 5 列 + 教學組列 1 列 = 8 列，共 14 欄
        table = doc.add_table(rows=8, cols=14)
        table.style = "Table Grid"
        table.alignment = WD_TABLE_ALIGNMENT.CENTER

        # 第 0 列：原課 (0..5) / 調代課程 (6..13)
        table.cell(0, 0).merge(table.cell(0, 5))
        set_cell_text(table.cell(0, 0), "原 課", size=13, bold=True)
        table.cell(0, 6).merge(table.cell(0, 13))
        set_cell_text(table.cell(0, 6), "調代課程", size=13, bold=True)

        # 第 1 列：細項表頭
        headers = ["月", "日", "星期", "節次", "班級", "科目", "調代課", "月", "日", "星期", "節次", "班級", "科目", "任課教師簽章"]
        for i, h in enumerate(headers):
            set_cell_text(table.cell(1, i), h, size=10, bold=True)

        # 設定欄寬（總寬約 27.3 cm）
        col_widths = [Cm(1.0), Cm(1.0), Cm(1.2), Cm(1.5), Cm(2.0), Cm(2.6), Cm(2.1),
                      Cm(1.0), Cm(1.0), Cm(1.2), Cm(1.5), Cm(2.0), Cm(2.6), Cm(4.2)]
        for row in table.rows:
            for idx, w in enumerate(col_widths):
                row.cells[idx].width = w

        # 填入資料（共 5 列，沒填滿的保留空白與勾選框）
        for r_idx in range(5):
            tr = table.rows[2 + r_idx]
            tr.height = Cm(1.5)
            if r_idx < len(chunk):
                item = chunk[r_idx]
                vals = [
                    item["o_m"], item["o_d"], item["o_w"], item["o_p"], item["o_cls"], item["o_sub"],
                    f"{'☑' if item['mode']=='調課' else '□'}調課\n{'☑' if item['mode']=='代課' else '□'}代課",
                    item["n_m"], item["n_d"], item["n_w"], item["n_p"], item["n_cls"], item["n_sub"],
                    ""
                ]
            else:
                vals = ["", "", "", "", "", "", "□調課\n□代課", "", "", "", "", "", "", ""]
            for c_idx, val in enumerate(vals):
                set_cell_text(tr.cells[c_idx], val, size=10)

        # 第 0～6 列：「原課」(第5欄右邊) 與「調代課程」(第6欄左邊) 中間分隔線加粗
        for r_idx in range(7):
            set_border(table.cell(r_idx, 5), "right", val="single", sz="18")
            set_border(table.cell(r_idx, 6), "left", val="single", sz="18")

        # 第 7 列：教學組欄
        last_row = table.cell(7, 0).merge(table.cell(7, 13))
        set_cell_text(last_row, "□ 無課務問題       教學組：", size=12, align=WD_ALIGN_PARAGRAPH.LEFT)

        # 注意事項（已補齊第 1、2 點）
        p_note = doc.add_paragraph()
        p_note.paragraph_format.space_before = Pt(8)
        rn = p_note.add_run(
            "注意事項：\n"
            "1、事假、病假(三日內)及休假者，課務問題請自理，並請任課教師簽名。\n"
            "2、本單請與請假卡一併交至教學組，待課務事宜處理妥善後，本單由教學組留存。"
        )
        set_run_font(rn, "標楷體", size=10)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf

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
                    parts.append(f"<div class='{'cell-main' if idx == 0 else 'cell-sub'}'>{val}</div>")
            if parts:
                grid[p][d].append("".join(parts))

    css = """
    <style>
        .tt-wrap { width: 100%; overflow-x: auto; margin-top: 8px; }
        .tt-table { width: 100%; border-collapse: collapse; table-layout: fixed; font-family: "Microsoft JhengHei", sans-serif; background-color: #ffffff; color: #1f2937; }
        .tt-table th, .tt-table td { border: 1px solid #d1d5db; padding: 10px 8px; text-align: center; vertical-align: middle; word-wrap: break-word; line-height: 1.45; }
        .tt-table th { background-color: #f3f4f6; font-weight: 700; font-size: 15px; color: #111827; }
        .tt-period { width: 90px; background-color: #f9fafb; font-weight: 600; font-size: 14px; color: #374151; }
        .tt-cell { min-height: 64px; height: 70px; }
        .tt-cell:hover { background-color: #f0f9ff; }
        .cell-block { margin: 4px 0; }
        .cell-block + .cell-block { border-top: 1px dashed #d1d5db; padding-top: 6px; margin-top: 6px; }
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
            content = "".join(f"<div class='cell-block'>{e}</div>" for e in entries) if entries else ""
            tds.append(f"<td class='tt-cell'>{content}</td>")
        rows_html.append("<tr>" + "".join(tds) + "</tr>")

    st.markdown(f"{css}<div class='tt-wrap notranslate' translate='no'><table class='tt-table'><thead>{header}</thead><tbody>{''.join(rows_html)}</tbody></table></div>", unsafe_allow_html=True)

def get_courses(name, day, period):
    cond = (
        (df_sched["教師姓名"].astype(str) == name)
        & (df_sched["星期"].astype(str) == day)
        & (df_sched["節次"].astype(str) == period)
    )
    return df_sched[cond]

st.title("📅 臺中市立大甲高中 115-1 課表查詢與調課系統")
st.caption("創作者：余鼎元")

if st.sidebar.button("🔄 立即同步最新課表"):
    st.cache_data.clear()
    st.rerun()
st.sidebar.caption("創作者：余鼎元")

tab1, tab2, tab3 = st.tabs(["👨‍🏫 教師課表查詢", "🏫 班級課表查詢", "🔄 調課衝堂檢測 & 產單"])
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

# --- 分頁 3：調課衝堂檢測 + 多節批次加入調代課單 ---
with tab3:
    col1, col2 = st.columns(2)
    with col1:
        st.subheader("原課程 A（請假教師）")
        dept_A = st.selectbox("篩選科別 A", depts, key="dept_A")
        t_df_A = df_teacher if dept_A == "全部" else df_teacher[df_teacher["科別"].astype(str) == dept_A]
        t_opts_A = ["請選擇"] + sorted(t_df_A["教師姓名"].dropna().astype(str).unique().tolist())
        tA = st.selectbox("原教師 A（請假教師）", t_opts_A, key="tA")
        date_A = st.date_input("原課程日期", value=datetime.date.today(), key="date_A")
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
        st.subheader("對調／代課課程 B")
        dept_B = st.selectbox("篩選科別 B", depts, key="dept_B")
        t_df_B = df_teacher if dept_B == "全部" else df_teacher[df_teacher["科別"].astype(str) == dept_B]
        t_opts_B = ["請選擇"] + sorted(t_df_B["教師姓名"].dropna().astype(str).unique().tolist())
        tB = st.selectbox("對調教師 B", t_opts_B, key="tB")
        date_B = st.date_input("目標課程日期", value=datetime.date.today(), key="date_B")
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

    # 進行檢測並決定是否可加入清單
    can_export = False
    export_mode = "調課"
    row_item = None

    if tA != "請選擇" and tB != "請選擇":
        has_A = not courses_A.empty
        has_B = not courses_B.empty
        a_busy_at_b = not get_courses(tA, dB, pB).empty
        b_busy_at_a = not get_courses(tB, dA, pA).empty

        if st.button("🔍 檢測是否可調課 / 對調", type="primary"):
            if not has_A:
                st.error(f"❌ 無法調課：**{tA}** 在 星期{dA}{pA} 沒有排課，沒有課程可以調動！")
            elif tA == tB:
                if not a_busy_at_b:
                    st.success(f"✅ 可以移動課程！**{tA}** 在 星期{dB}{pB} 為空堂，可將 星期{dA}{pA} 的課移過去。")
                else:
                    st.error(f"❌ 無法移動：**{tA}** 在 星期{dB}{pB} 已經有課了！")
            elif not has_B:
                if not b_busy_at_a:
                    st.warning(f"⚠️ **{tB}** 在 星期{dB}{pB} 沒有課，但可在 星期{dA}{pA} **代課**（無衝堂）。")
                else:
                    st.error(f"❌ **{tB}** 在 星期{dB}{pB} 沒有課可對調，且在 星期{dA}{pA} 已有課，無法代課。")
            else:
                if not a_busy_at_b and not b_busy_at_a:
                    cls_A = str(courses_A.iloc[0]["班級名稱"]).strip()
                    cls_B = str(courses_B.iloc[0]["班級名稱"]).strip()
                    if cls_A == cls_B:
                        st.success(f"✅ 完美對調！兩位老師皆為 **{cls_A}** 班，且互換時段後皆無衝堂！")
                    else:
                        st.success(f"✅ 教師時段可對調！（⚠️ 注意：兩堂課班級不同，分別為 **{cls_A}** 與 **{cls_B}**）")
                else:
                    reasons = []
                    if a_busy_at_b:
                        reasons.append(f"{tA} 在星期{dB}{pB}已有課")
                    if b_busy_at_a:
                        reasons.append(f"{tB} 在星期{dA}{pA}已有課")
                    st.error("❌ 無法對調：" + "；".join(reasons))

        # 組合調代課單資料列
        if has_A:
            cA = courses_A.iloc[0]
            if tA == tB and not a_busy_at_b:
                export_mode = "調課"
                n_cls, n_sub = str(cA["班級名稱"]).strip(), str(cA["科目"]).strip()
                can_export = True
            elif has_B and not a_busy_at_b and not b_busy_at_a:
                cB = courses_B.iloc[0]
                export_mode = "調課"
                n_cls, n_sub = str(cB["班級名稱"]).strip(), str(cB["科目"]).strip()
                can_export = True
            elif not has_B and not b_busy_at_a:
                export_mode = "代課"
                n_cls, n_sub = str(cA["班級名稱"]).strip(), str(cA["科目"]).strip()
                can_export = True

        if can_export:
            row_item = {
                "teacher": tA,
                "date_obj": date_A,
                "o_m": str(date_A.month), "o_d": str(date_A.day), "o_w": dA,
                "o_p": pA.replace("第", "").replace("節", ""),
                "o_cls": str(cA["班級名稱"]).strip(), "o_sub": str(cA["科目"]).strip(),
                "mode": export_mode,
                "n_m": str(date_B.month), "n_d": str(date_B.day), "n_w": dB,
                "n_p": pB.replace("第", "").replace("節", ""),
                "n_cls": n_cls, "n_sub": n_sub,
            }
            if st.button(f"➕ 加入調代課單清單（{export_mode}：星期{dA}{pA} → 星期{dB}{pB}）"):
                st.session_state.cart.append(row_item)
                st.toast(f"已加入清單！目前共 {len(st.session_state.cart)} 節課。")
                st.rerun()

    # --- 待列印的調代課單清單區 ---
    st.divider()
    st.subheader(f"📋 調代課單待印清單（目前共 {len(st.session_state.cart)} 筆）")

    if st.session_state.cart:
        default_name = st.session_state.cart[0]["teacher"]
        c_info1, c_info2, c_info3, c_info4 = st.columns([1.2, 1.8, 1.2, 1.2])
        with c_info1:
            form_teacher = st.text_input("請假教師姓名", value=default_name)
        with c_info2:
            leave_type = st.radio("假別", ["事假", "病假", "公假", "其他"], horizontal=True)
        with c_info3:
            dates_in_cart = [x["date_obj"] for x in st.session_state.cart]
            form_start = st.date_input("請假起日", value=min(dates_in_cart))
        with c_info4:
            form_end = st.date_input("請假迄日", value=max(dates_in_cart))

        # 顯示清單明細與單筆刪除按鈕
        for i, item in enumerate(st.session_state.cart):
            cols = st.columns([8, 1])
            cols[0].write(
                f"**{i+1}. [{item['mode']}]** 原：{item['o_m']}/{item['o_d']} ({item['o_w']}) 第{item['o_p']}節 "
                f"{item['o_cls']} {item['o_sub']} → "
                f"調/代：{item['n_m']}/{item['n_d']} ({item['n_w']}) 第{item['n_p']}節 {item['n_cls']} {item['n_sub']}"
            )
            if cols[1].button("🗑️ 移除", key=f"del_{i}"):
                st.session_state.cart.pop(i)
                st.rerun()

        if len(st.session_state.cart) > 5:
            pages = (len(st.session_state.cart) + 4) // 5
            st.info(f"ℹ️ 超過 5 節課，系統將自動幫您分成 **{pages} 頁**（每頁 5 格，格式完全一致）。")

        btn_col1, btn_col2 = st.columns([2, 1])
        with btn_col1:
            doc_file = generate_doc(form_teacher, leave_type, form_start, form_end, st.session_state.cart)
            st.download_button(
                label=f"📄 下載 {form_teacher} 教師調代課單（共 {len(st.session_state.cart)} 節）",
                data=doc_file,
                file_name=f"教師調代課單_{form_teacher}_{form_start.month}{form_start.day}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                type="primary",
            )
        with btn_col2:
            if st.button("🧹 清空清單"):
                st.session_state.cart = []
                st.rerun()
    else:
        st.caption("目前清單是空的。請在上方選好課程並檢測無衝堂後，點擊「➕ 加入調代課單清單」，即可一次合併產生多節調代課單！")

# --- 頁尾警語 ---
st.divider()
st.warning("⚠️ **調課僅供參考，仍需與教務處確認。**")
