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

# 加強版防翻譯：阻止 Chrome / Edge 自動翻譯干擾 Streamlit 導致 removeChild 錯誤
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

# 初始化狀態
if "cart" not in st.session_state:
    st.session_state.cart = []
if "sel_A" not in st.session_state:
    st.session_state.sel_A = None  # (星期, 節次)
if "sel_B" not in st.session_state:
    st.session_state.sel_B = None  # (星期, 節次)
if "last_tA" not in st.session_state:
    st.session_state.last_tA = None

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
    chunks = [rows_data[i:i + 5] for i in range(0, len(rows_data), 5)] or [[]]

    for page_idx, chunk in enumerate(chunks):
        if page_idx > 0:
            doc.add_page_break()

        p_title = doc.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_title.paragraph_format.space_after = Pt(6)
        r = p_title.add_run("臺中市立大甲高級中等學校  教師調代課單")
        set_run_font(r, "標楷體", size=18, bold=True)

        p_info = doc.add_paragraph()
        p_info.paragraph_format.space_after = Pt(4)
        r_info = p_info.add_run(
            f"姓名：{teacher_name}    假別：{leave_marks['事假']}事假  "
            f"{leave_marks['病假']}病假  {leave_marks['公假']}公假  {leave_marks['其他']}其他___________"
        )
        set_run_font(r_info, "標楷體", size=12)

        p_date = doc.add_paragraph()
        p_date.paragraph_format.space_after = Pt(8)
        r_date = p_date.add_run(f"請假日期：自 {roc(date_start)} 起至 {roc(date_end)} 止")
        set_run_font(r_date, "標楷體", size=12)

        table = doc.add_table(rows=8, cols=14)
        table.style = "Table Grid"
        table.alignment = WD_TABLE_ALIGNMENT.CENTER

        table.cell(0, 0).merge(table.cell(0, 5))
        set_cell_text(table.cell(0, 0), "原 課", size=13, bold=True)
        table.cell(0, 6).merge(table.cell(0, 13))
        set_cell_text(table.cell(0, 6), "調代課程", size=13, bold=True)

        headers = ["月", "日", "星期", "節次", "班級", "科目", "調代課", "月", "日", "星期", "節次", "班級", "科目", "任課教師簽章"]
        for i, h in enumerate(headers):
            set_cell_text(table.cell(1, i), h, size=10, bold=True)

        col_widths = [Cm(1.0), Cm(1.0), Cm(1.2), Cm(1.5), Cm(2.0), Cm(2.6), Cm(2.1),
                      Cm(1.0), Cm(1.0), Cm(1.2), Cm(1.5), Cm(2.0), Cm(2.6), Cm(4.2)]
        for row in table.rows:
            for idx, w in enumerate(col_widths):
                row.cells[idx].width = w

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

        last_row = table.cell(7, 0).merge(table.cell(7, 13))
        set_cell_text(last_row, "□ 無課務問題       教學組：", size=12, align=WD_ALIGN_PARAGRAPH.LEFT)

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

# 產生純展示用的 HTML 週課表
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

# --- 步驟 ①：請假教師的可點選週課表 ---
def render_teacher_clickable_timetable(teacher_name):
    grid = {p: {d: None for d in DAYS} for p in PERIODS}
    sub_df = df_sched[df_sched["教師姓名"].astype(str) == teacher_name]
    for _, row in sub_df.iterrows():
        d, p = str(row["星期"]).strip(), str(row["節次"]).strip()
        if d in DAYS and p in PERIODS:
            grid[p][d] = (str(row["班級名稱"]).strip(), str(row["科目"]).strip())

    selected = st.session_state.sel_A
    h_cols = st.columns([0.8, 1, 1, 1, 1, 1])
    h_cols[0].markdown("<div style='text-align:center;font-weight:700;padding-top:6px;'>節次</div>", unsafe_allow_html=True)
    for i, d in enumerate(DAYS):
        h_cols[i + 1].markdown(f"<div style='text-align:center;font-weight:700;padding-top:6px;'>星期{d}</div>", unsafe_allow_html=True)

    for p in PERIODS:
        cols = st.columns([0.8, 1, 1, 1, 1, 1])
        p_short = p.replace("第", "").replace("節", "")
        cols[0].markdown(
            f"<div style='text-align:center;font-weight:600;padding-top:10px;color:#374151;'>第{p_short}節</div>",
            unsafe_allow_html=True,
        )
        for i, d in enumerate(DAYS):
            cell_data = grid[p][d]
            if cell_data:
                cls_name, subj_name = cell_data
                label = f"{cls_name}\n{subj_name}"
                is_selected = (selected == (d, p))
                if cols[i + 1].button(
                    label,
                    key=f"pickA_{teacher_name}_{d}_{p}",
                    use_container_width=True,
                    type="primary" if is_selected else "secondary",
                ):
                    st.session_state.sel_A = (d, p)
                    st.session_state.sel_B = None
                    st.rerun()
            else:
                cols[i + 1].markdown(
                    "<div style='text-align:center;color:#9ca3af;border:1px dashed #e5e7eb;"
                    "border-radius:6px;padding:8px 2px;font-size:13px;'>空堂</div>",
                    unsafe_allow_html=True,
                )

# --- 步驟 ②：班級課表（綠色＝可調課、紅色＝不可調課） ---
def render_class_swap_timetable(tA, dA, pA, target_cls, target_sub):
    st.markdown(
        f"""
        <div style="margin:6px 0 12px 0;font-size:14px;">
            <span style="display:inline-block;background:#dcfce7;border:1px solid #16a34a;color:#14532d;padding:2px 10px;border-radius:6px;margin-right:8px;"><b>🟩 綠色：可調課</b>（雙方無衝堂）</span>
            <span style="display:inline-block;background:#fee2e2;border:1px solid #dc2626;color:#7f1d1d;padding:2px 10px;border-radius:6px;margin-right:8px;"><b>🟥 紅色：不可調課</b>（會衝堂）</span>
            <span style="display:inline-block;background:#dbeafe;border:1px solid #2563eb;color:#1e3a8a;padding:2px 10px;border-radius:6px;"><b>🟦 藍色：原課程</b></span>
        </div>
        """,
        unsafe_allow_html=True,
    )

    cls_df = df_sched[df_sched["班級名稱"].astype(str).str.strip() == target_cls]
    grid = {p: {d: None for d in DAYS} for p in PERIODS}
    for _, row in cls_df.iterrows():
        d, p = str(row["星期"]).strip(), str(row["節次"]).strip()
        if d in DAYS and p in PERIODS:
            grid[p][d] = (str(row["科目"]).strip(), str(row["教師姓名"]).strip())

    h_cols = st.columns([0.8, 1, 1, 1, 1, 1])
    h_cols[0].markdown("<div style='text-align:center;font-weight:700;padding-top:6px;'>節次</div>", unsafe_allow_html=True)
    for i, d in enumerate(DAYS):
        h_cols[i + 1].markdown(f"<div style='text-align:center;font-weight:700;padding-top:6px;'>星期{d}</div>", unsafe_allow_html=True)

    for p in PERIODS:
        cols = st.columns([0.8, 1, 1, 1, 1, 1])
        p_short = p.replace("第", "").replace("節", "")
        cols[0].markdown(
            f"<div style='text-align:center;font-weight:600;padding-top:18px;color:#374151;'>第{p_short}節</div>",
            unsafe_allow_html=True,
        )
        for i, d in enumerate(DAYS):
            cell_data = grid[p][d]
            if not cell_data:
                cols[i + 1].markdown(
                    "<div style='background:#f9fafb;border:1px dashed #d1d5db;border-radius:8px;"
                    "padding:10px 4px;text-align:center;color:#9ca3af;font-size:13px;min-height:76px;'>"
                    "無排課</div>",
                    unsafe_allow_html=True,
                )
                continue

            subB, tB = cell_data
            # 1. 原課程本身
            if d == dA and p == pA:
                cols[i + 1].markdown(
                    f"<div style='background:#dbeafe;border:2px solid #2563eb;border-radius:8px;"
                    f"padding:6px 4px;text-align:center;color:#1e3a8a;min-height:76px;'>"
                    f"<div style='font-weight:700;font-size:14px;'>{html.escape(subB)}</div>"
                    f"<div style='font-size:12px;'>{html.escape(tB)}</div>"
                    f"<div style='font-size:11px;font-weight:700;margin-top:2px;'>🟦 原課程</div></div>",
                    unsafe_allow_html=True,
                )
                continue

            # 2. 檢查是否可對調
            a_busy_at_b = not get_courses(tA, d, p).empty
            b_busy_at_a = (tB != tA) and (not get_courses(tB, dA, pA).empty)

            if tB == tA:
                can_swap = False
                reason = "同老師此時段已有課"
            elif a_busy_at_b and b_busy_at_a:
                can_swap = False
                reason = "雙方皆衝堂"
            elif a_busy_at_b:
                can_swap = False
                reason = f"{tA}此時段有課"
            elif b_busy_at_a:
                can_swap = False
                reason = f"{tB}原時段有課"
            else:
                can_swap = True
                reason = "可調課"

            if can_swap:
                is_picked = (st.session_state.sel_B == (d, p))
                border_style = "3px solid #15803d" if is_picked else "1.5px solid #22c55e"
                cols[i + 1].markdown(
                    f"<div style='background:#dcfce7;border:{border_style};border-radius:8px;"
                    f"padding:6px 4px;text-align:center;color:#14532d;min-height:66px;margin-bottom:4px;'>"
                    f"<div style='font-weight:700;font-size:14px;'>{html.escape(subB)}</div>"
                    f"<div style='font-size:12px;'>{html.escape(tB)}</div>"
                    f"<div style='font-size:11px;font-weight:700;margin-top:2px;'>✅ 可調課</div></div>",
                    unsafe_allow_html=True,
                )
                if cols[i + 1].button(
                    "已選中" if is_picked else "選這節",
                    key=f"pickB_{target_cls}_{d}_{p}",
                    use_container_width=True,
                    type="primary" if is_picked else "secondary",
                ):
                    st.session_state.sel_B = (d, p)
                    st.rerun()
            else:
                cols[i + 1].markdown(
                    f"<div style='background:#fee2e2;border:1.5px solid #ef4444;border-radius:8px;"
                    f"padding:6px 4px;text-align:center;color:#7f1d1d;min-height:76px;'>"
                    f"<div style='font-weight:700;font-size:14px;'>{html.escape(subB)}</div>"
                    f"<div style='font-size:12px;'>{html.escape(tB)}</div>"
                    f"<div style='font-size:11px;font-weight:700;margin-top:2px;'>❌ {html.escape(reason)}</div></div>",
                    unsafe_allow_html=True,
                )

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

# --- 分頁 3：請假教師點選課表 -> 班級課表紅綠燈自動比對 -> 產單 ---
with tab3:
    st.subheader("① 選擇請假教師並點選要調動的課程")
    top1, top2, top3 = st.columns([1.2, 1.4, 1.2])
    with top1:
        dept_A = st.selectbox("篩選科別", depts, key="dept_A")
    with top2:
        t_df_A = df_teacher if dept_A == "全部" else df_teacher[df_teacher["科別"].astype(str) == dept_A]
        t_opts_A = ["請選擇"] + sorted(t_df_A["教師姓名"].dropna().astype(str).unique().tolist())
        tA = st.selectbox("原教師 A（請假教師）", t_opts_A, key="tA")
    with top3:
        date_A = st.date_input("請假日期（原課程）", value=datetime.date.today(), key="date_A")

    # 切換老師時自動清除舊的選擇
    if st.session_state.last_tA != tA:
        st.session_state.sel_A = None
        st.session_state.sel_B = None
        st.session_state.last_tA = tA

    if tA != "請選擇":
        st.caption(f"👇 以下是 **{tA}** 老師的課表，請直接點選要調動的那一節課：")
        render_teacher_clickable_timetable(tA)

        if st.session_state.sel_A:
            dA, pA = st.session_state.sel_A
            courses_A = get_courses(tA, dA, pA)
            if not courses_A.empty:
                cA = courses_A.iloc[0]
                target_cls = str(cA["班級名稱"]).strip()
                target_sub = str(cA["科目"]).strip()

                st.divider()
                st.subheader(f"② 【{target_cls}】班級課表 — 可調課時段一覽（原：星期{dA} {pA} {target_sub}）")
                render_class_swap_timetable(tA, dA, pA, target_cls, target_sub)

                # 若已點選某個綠色格子，顯示確認加入清單區
                if st.session_state.sel_B:
                    dB, pB = st.session_state.sel_B
                    cls_target_df = df_sched[
                        (df_sched["班級名稱"].astype(str).str.strip() == target_cls)
                        & (df_sched["星期"].astype(str).str.strip() == dB)
                        & (df_sched["節次"].astype(str).str.strip() == pB)
                    ]
                    if not cls_target_df.empty:
                        cB = cls_target_df.iloc[0]
                        subB = str(cB["科目"]).strip()
                        tB = str(cB["教師姓名"]).strip()
                        st.success(
                            f"✅ 已選擇對調：**{target_cls}** 星期{dA}{pA}（{tA}｜{target_sub}）"
                            f" ⇄ 星期{dB}{pB}（{tB}｜{subB}）"
                        )
                        d_col1, d_col2 = st.columns([1.2, 2.5])
                        with d_col1:
                            date_B = st.date_input("調課目標日期", value=date_A, key="date_B")
                        with d_col2:
                            st.write("")
                            st.write("")
                            if st.button(f"➕ 加入調代課單清單（{target_cls}：星期{dA}{pA} ⇄ 星期{dB}{pB}）", type="primary"):
                                row_item = {
                                    "teacher": tA,
                                    "date_obj": date_A,
                                    "o_m": str(date_A.month), "o_d": str(date_A.day), "o_w": dA,
                                    "o_p": pA.replace("第", "").replace("節", ""),
                                    "o_cls": target_cls, "o_sub": target_sub,
                                    "mode": "調課",
                                    "n_m": str(date_B.month), "n_d": str(date_B.day), "n_w": dB,
                                    "n_p": pB.replace("第", "").replace("節", ""),
                                    "n_cls": target_cls, "n_sub": subB,
                                }
                                st.session_state.cart.append(row_item)
                                st.session_state.sel_B = None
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
        st.caption("目前清單是空的。請先在上方選好請假教師並點選課程，再從綠色的可調課格子中選擇對象加入清單！")

# --- 頁尾警語 ---
st.divider()
st.warning("⚠️ **調課僅供參考，仍需與教務處確認。**")
