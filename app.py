from datetime import date, datetime
from io import BytesIO
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="臺中市立大甲高中 115-1 課表查詢與調代課系統",
    page_icon="📅",
    layout="wide",
)

# ====== 請在這裡填入你的 Google 試算表 ID ======
SHEET_ID = "18oVgJOtDWjAAFq2uWc-y8qDnzvnmz_NH64piQFgiJus"
SHEET_GID = "1611919041"
# ================================================

PERIODS = [
    "第一節",
    "第二節",
    "第三節",
    "第四節",
    "第五節",
    "第六節",
    "第七節",
    "第八節",
]
DAYS = ["一", "二", "三", "四", "五"]
PERIOD_SHORT = {
    "第一節": "一",
    "第二節": "二",
    "第三節": "三",
    "第四節": "四",
    "第五節": "五",
    "第六節": "六",
    "第七節": "七",
    "第八節": "八",
}
WEEKDAY_MAP = {0: "一", 1: "二", 2: "三", 3: "四", 4: "五", 5: "六", 6: "日"}


@st.cache_data(ttl=300)
def load_timetable_from_gsheet(sheet_id: str, gid: str):
  csv_url = (
      f"https://docs.google.com/spreadsheets/d/{sheet_id}/export"
      f"?format=csv&gid={gid}"
  )
  df = pd.read_csv(csv_url)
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


# ---------- Word 表格樣式輔助函數 ----------
def set_run_font(run, font_name="標楷體", size_pt=11, bold=False):
  run.font.name = font_name
  run.font.size = Pt(size_pt)
  run.bold = bold
  rPr = run._r.get_or_add_rPr()
  rFonts = rPr.find(qn("w:rFonts"))
  if rFonts is None:
    rFonts = OxmlElement("w:rFonts")
    rPr.insert(0, rFonts)
  rFonts.set(qn("w:ascii"), font_name)
  rFonts.set(qn("w:hAnsi"), font_name)
  rFonts.set(qn("w:eastAsia"), font_name)


def set_cell_borders(
    cell, top=None, bottom=None, left=None, right=None
):
  """自訂儲存格框線，例如 {'val': 'single', 'sz': '18', 'color': '000000'}"""
  tcPr = cell._tc.get_or_add_tcPr()
  tcBorders = tcPr.find(qn("w:tcBorders"))
  if tcBorders is None:
    tcBorders = OxmlElement("w:tcBorders")
    tcPr.append(tcBorders)
  for edge, spec in (
      ("top", top),
      ("bottom", bottom),
      ("left", left),
      ("right", right),
  ):
    if spec is None:
      continue
    existing = tcBorders.find(qn(f"w:{edge}"))
    if existing is not None:
      tcBorders.remove(existing)
    el = OxmlElement(f"w:{edge}")
    el.set(qn("w:val"), spec.get("val", "single"))
    el.set(qn("w:sz"), str(spec.get("sz", "4")))
    el.set(qn("w:space"), "0")
    el.set(qn("w:color"), spec.get("color", "000000"))
    tcBorders.append(el)


def set_cell_text(
    cell,
    text,
    font_name="標楷體",
    size_pt=10.5,
    bold=False,
    align=WD_ALIGN_PARAGRAPH.CENTER,
):
  cell.text = ""
  cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
  p = cell.paragraphs[0]
  p.alignment = align
  p.paragraph_format.space_before = Pt(2)
  p.paragraph_format.space_after = Pt(2)
  run = p.add_run(text)
  set_run_font(run, font_name=font_name, size_pt=size_pt, bold=bold)


def set_cell_width(cell, cm_val):
  cell.width = Cm(cm_val)
  tcPr = cell._tc.get_or_add_tcPr()
  tcW = tcPr.find(qn("w:tcW"))
  if tcW is None:
    tcW = OxmlElement("w:tcW")
    tcPr.append(tcW)
  tcW.set(qn("w:w"), str(int(cm_val * 567)))
  tcW.set(qn("w:type"), "dxa")


def generate_swap_docx(
    teacher_name: str,
    leave_type: str,
    start_date: date,
    end_date: date,
    items: list,
) -> BytesIO:
  """依據 教師調代課單.doc 版面生成橫式 A4 Word 檔，每頁最多 5 節，超過自動換頁。"""
  doc = Document()

  # 設定橫式 A4
  section = doc.sections[0]
  section.page_width = Cm(29.7)
  section.page_height = Cm(21.0)
  section.top_margin = Cm(1.5)
  section.bottom_margin = Cm(1.5)
  section.left_margin = Cm(1.6)
  section.right_margin = Cm(1.6)

  # 每頁 5 筆，不足補空白
  rows_per_page = 5
  pages = [
      items[i : i + rows_per_page]
      for i in range(0, max(len(items), 1), rows_per_page)
  ]

  roc_s_y = start_date.year - 1911
  roc_e_y = end_date.year - 1911

  # 13 欄寬度（總寬約 26.5 cm）
  col_widths = [
      1.1,
      1.1,
      1.2,
      1.2,
      2.2,
      3.5,  # 原課：月 日 星期 節次 班級 科目
      1.8,  # 調代課
      1.1,
      1.1,
      1.2,
      1.2,
      2.2,
      3.5,
      4.1,  # 調代課程：月 日 星期 節次 班級 科目 任課教師簽章
  ]

  THICK = {"val": "single", "sz": "18", "color": "000000"}
  THIN = {"val": "single", "sz": "4", "color": "000000"}
  DOUBLE = {"val": "double", "sz": "12", "color": "000000"}

  for p_idx, page_items in enumerate(pages):
    if p_idx > 0:
      doc.add_page_break()

    # 標題
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_after = Pt(8)
    r_title = p_title.add_run("臺中市立大甲高級中等學校 教師調代課單")
    set_run_font(r_title, size_pt=18, bold=True)

    # 姓名與假別
    leave_checks = " ".join([
        f"{'☑' if leave_type == lt else '□'}{lt}"
        for lt in ["事假", "病假", "公假", "其他"]
    ])
    p_info = doc.add_paragraph()
    p_info.paragraph_format.space_after = Pt(4)
    r_info = p_info.add_run(
        f"姓名：{teacher_name}  假別：{leave_checks}____________"
    )
    set_run_font(r_info, size_pt=12)

    # 請假日期
    p_date = doc.add_paragraph()
    p_date.paragraph_format.space_after = Pt(8)
    r_date = p_date.add_run(
        f"請假日期：自 {roc_s_y} 年 {start_date.month} 月"
        f" {start_date.day} 日 起至 {roc_e_y} 年 {end_date.month} 月"
        f" {end_date.day} 日 止"
    )
    set_run_font(r_date, size_pt=12)

    # 建立主表格：標題列 2 列 + 資料 5 列 + 底部「無課務問題 / 教學組」1 列 = 8 列
    table = doc.add_table(rows=8, cols=14)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    # 設置表格外框線
    tblPr = table._tbl.tblPr
    tblBorders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="double" w:sz="12" w:space="0" w:color="000000"/>'
        '<w:bottom w:val="double" w:sz="12" w:space="0" w:color="000000"/>'
        '<w:left w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        '<w:right w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        "</w:tblBorders>"
    )
    existing_borders = tblPr.find(qn("w:tblBorders"))
    if existing_borders is not None:
      tblPr.remove(existing_borders)
    tblPr.append(tblBorders)

    # 第 0 列：原課 / 調代課程 合併
    c_orig_hdr = table.cell(0, 0).merge(table.cell(0, 5))
    set_cell_text(c_orig_hdr, "原 課", size_pt=12, bold=True)
    c_new_hdr = table.cell(0, 6).merge(table.cell(0, 13))
    set_cell_text(c_new_hdr, "調代課程", size_pt=12, bold=True)

    # 第 1 列：欄位標題
    headers = [
        "月",
        "日",
        "星期",
        "節次",
        "班級",
        "科目",
        "調代課",
        "月",
        "日",
        "星期",
        "節次",
        "班級",
        "科目",
        "任課教師簽章",
    ]
    for ci, h_text in enumerate(headers):
      set_cell_text(table.cell(1, ci), h_text, size_pt=10.5, bold=True)

    # 第 2~6 列：5 筆資料列
    for r_offset in range(rows_per_page):
      row_idx = 2 + r_offset
      table.rows[row_idx].height = Cm(1.85)
      if r_offset < len(page_items):
        it = page_items[r_offset]
        # 原課資訊
        orig_d = it["orig_date"]
        set_cell_text(table.cell(row_idx, 0), str(orig_d.month), size_pt=10)
        set_cell_text(table.cell(row_idx, 1), str(orig_d.day), size_pt=10)
        set_cell_text(table.cell(row_idx, 2), it["orig_day"], size_pt=10)
        set_cell_text(
            table.cell(row_idx, 3),
            PERIOD_SHORT.get(it["orig_period"], it["orig_period"]),
            size_pt=10,
        )
        set_cell_text(table.cell(row_idx, 4), it["orig_class"], size_pt=9.5)
        set_cell_text(table.cell(row_idx, 5), it["orig_subject"], size_pt=9.5)

        # 調代課勾選（強行調課時維持未勾選）
        if it.get("force_swap", False):
          chk_text = "□調課\n□代課"
        elif it.get("swap_type") == "調課":
          chk_text = "☑調課\n□代課"
        elif it.get("swap_type") == "代課":
          chk_text = "□調課\n☑代課"
        else:
          chk_text = "□調課\n□代課"
        set_cell_text(table.cell(row_idx, 6), chk_text, size_pt=9.5)

        # 目標課程資訊
        tgt_d = it["tgt_date"]
        set_cell_text(table.cell(row_idx, 7), str(tgt_d.month), size_pt=10)
        set_cell_text(table.cell(row_idx, 8), str(tgt_d.day), size_pt=10)
        set_cell_text(table.cell(row_idx, 9), it["tgt_day"], size_pt=10)
        set_cell_text(
            table.cell(row_idx, 10),
            PERIOD_SHORT.get(it["tgt_period"], it["tgt_period"]),
            size_pt=10,
        )
        set_cell_text(table.cell(row_idx, 11), it["tgt_class"], size_pt=9.5)
        set_cell_text(table.cell(row_idx, 12), it["tgt_subject"], size_pt=9.5)
        set_cell_text(table.cell(row_idx, 13), "", size_pt=10)
      else:
        for ci in range(14):
          val = "□調課\n□代課" if ci == 6 else ""
          set_cell_text(table.cell(row_idx, ci), val, size_pt=9.5)

    # 第 7 列：底部無課務問題 / 教學組
    c_foot = table.cell(7, 0).merge(table.cell(7, 13))
    set_cell_text(
        c_foot,
        " □ 無課務問題     教學組：",
        size_pt=11,
        align=WD_ALIGN_PARAGRAPH.LEFT,
    )
    table.rows[7].height = Cm(1.1)

    # 設定欄寬與中間分隔線加粗（第 5 欄右側 / 第 6 欄左側）
    for r_i in range(8):
      for c_i in range(14):
        cell = table.cell(r_i, c_i)
        if r_i not in (0, 7):
          set_cell_width(cell, col_widths[c_i])
        if r_i <= 6:
          if c_i == 5:
            set_cell_borders(cell, right=THICK)
          elif c_i == 6:
            set_cell_borders(cell, left=THICK)

    # 注意事項
    p_note_title = doc.add_paragraph()
    p_note_title.paragraph_format.space_before = Pt(8)
    p_note_title.paragraph_format.space_after = Pt(2)
    r_nt = p_note_title.add_run("注意事項：")
    set_run_font(r_nt, size_pt=10)

    for line in [
        "1、事假、病假(三日內)及休假者，課務問題請自理，並請任課教師簽名。",
        "2、本單請與請假卡一併交至教學組，待課務事宜處理妥善後，本單由教學組留存。",
    ]:
      p_n = doc.add_paragraph()
      p_n.paragraph_format.space_before = Pt(0)
      p_n.paragraph_format.space_after = Pt(2)
      r_n = p_n.add_run(line)
      set_run_font(r_n, size_pt=10)

  buf = BytesIO()
  doc.save(buf)
  buf.seek(0)
  return buf


# ---------- 初始化 Session State ----------
if "swap_cart" not in st.session_state:
  st.session_state.swap_cart = []
if "last_check" not in st.session_state:
  st.session_state.last_check = None

# ---------- 頁面標題與資料讀取 ----------
st.title("📅 臺中市立大甲高中 115-1 課表查詢與調代課系統")
st.caption(
    "資料來源：Google 雲端試算表（含原排課與 PDF 補齊之原無排課時段）｜設計：余鼎元"
)

with st.sidebar:
  st.header("🔄 雲端資料同步")
  if st.button("立即重新讀取雲端試算表"):
    st.cache_data.clear()
    st.rerun()
  st.caption("系統預設每 5 分鐘自動同步一次雲端最新課表。")

try:
  df_total = load_timetable_from_gsheet(SHEET_ID, SHEET_GID)
except Exception as e:
  st.error(
      "無法讀取 Google 雲端試算表！請確認 SHEET_ID 與「知道連結的任何人均可檢視」權限。"
  )
  st.code(str(e))
  st.stop()

if "教師姓名" not in df_total.columns:
  st.error("找不到「教師姓名」欄位！實際抓到的欄位：")
  st.write(list(df_total.columns))
  st.stop()

teachers = sorted(
    [t for t in df_total["教師姓名"].unique() if t and t != "(無指定教師/跑班)"]
)


def find_lessons(df, teacher, day, period):
  return df[
      (df["教師姓名"] == teacher)
      & (df["星期"] == day)
      & (df["節次"] == period)
  ]


# ---------- 區塊一：雙欄課表查詢與對調檢測 ----------
col_a, col_b = st.columns(2)

with col_a:
  st.markdown("**原教師 A（請假教師）**")
  teacher_a = st.selectbox(
      "原教師 A", teachers, index=0, label_visibility="collapsed"
  )
  st.markdown("**原課程日期**")
  orig_date = st.date_input(
      "原課程日期", value=date(2026, 12, 23), label_visibility="collapsed"
  )
  st.markdown("**原星期**")
  orig_day_default = WEEKDAY_MAP.get(orig_date.weekday(), "一")
  orig_day_idx = DAYS.index(orig_day_default) if orig_day_default in DAYS else 0
  orig_day = st.selectbox(
      "原星期", DAYS, index=orig_day_idx, label_visibility="collapsed"
  )
  st.markdown("**原節次**")
  orig_period = st.selectbox(
      "原節次", PERIODS, index=2, label_visibility="collapsed"
  )

  lessons_a = find_lessons(df_total, teacher_a, orig_day, orig_period)
  if len(lessons_a) > 0:
    a_class = lessons_a.iloc[0]["班級名稱"]
    a_subj = lessons_a.iloc[0]["科目"]
    st.success(f"📌 目前有課：**{a_class} ｜ {a_subj}**")
  else:
    a_class = ""
    a_subj = ""
    st.info("目前此時段無排課")

with col_b:
  st.markdown("**對調教師 B**")
  teacher_b = st.selectbox(
      "對調教師 B",
      teachers,
      index=1 if len(teachers) > 1 else 0,
      label_visibility="collapsed",
  )
  st.markdown("**目標課程日期**")
  tgt_date = st.date_input(
      "目標課程日期", value=date(2026, 12, 24), label_visibility="collapsed"
  )
  st.markdown("**目標星期**")
  tgt_day_default = WEEKDAY_MAP.get(tgt_date.weekday(), "一")
  tgt_day_idx = DAYS.index(tgt_day_default) if tgt_day_default in DAYS else 0
  tgt_day = st.selectbox(
      "目標星期", DAYS, index=tgt_day_idx, label_visibility="collapsed"
  )
  st.markdown("**目標節次**")
  tgt_period = st.selectbox(
      "目標節次", PERIODS, index=2, label_visibility="collapsed"
  )

  lessons_b = find_lessons(df_total, teacher_b, tgt_day, tgt_period)
  if len(lessons_b) > 0:
    b_class = lessons_b.iloc[0]["班級名稱"]
    b_subj = lessons_b.iloc[0]["科目"]
    st.success(f"📌 目前有課：**{b_class} ｜ {b_subj}**")
  else:
    b_class = ""
    b_subj = ""
    st.info("目前此時段無排課")

# 檢測按鈕
if st.button("🔴 檢測是否可調課／對調", type="primary"):
  # 檢查對調雙方是否在目標／原時段衝堂
  b_at_orig = find_lessons(df_total, teacher_b, orig_day, orig_period)
  a_at_tgt = find_lessons(df_total, teacher_a, tgt_day, tgt_period)
  has_conflict = len(b_at_orig) > 0 or len(a_at_tgt) > 0
  st.session_state.last_check = {
      "teacher_a": teacher_a,
      "teacher_b": teacher_b,
      "orig_date": orig_date,
      "orig_day": orig_day,
      "orig_period": orig_period,
      "orig_class": a_class,
      "orig_subject": a_subj,
      "tgt_date": tgt_date,
      "tgt_day": tgt_day,
      "tgt_period": tgt_period,
      "tgt_class": b_class,
      "tgt_subject": b_subj,
      "has_conflict": has_conflict,
      "b_at_orig": b_at_orig,
      "a_at_tgt": a_at_tgt,
  }

if st.session_state.last_check:
  lc = st.session_state.last_check
  if lc["has_conflict"]:
    st.error("⚠️ **偵測到衝堂警語！**")
    if len(lc["a_at_tgt"]) > 0:
      r = lc["a_at_tgt"].iloc[0]
      st.warning(
          f"• {lc['teacher_a']} 於星期{lc['tgt_day']} {lc['tgt_period']} 已有課：{r['班級名稱']}｜{r['科目']}"
      )
    if len(lc["b_at_orig"]) > 0:
      r = lc["b_at_orig"].iloc[0]
      st.warning(
          f"• {lc['teacher_b']} 於星期{lc['orig_day']} {lc['orig_period']} 已有課：{r['班級名稱']}｜{r['科目']}"
      )

    if st.button("＋ 強行加入調代課單清單（不勾選調課或代課）"):
      st.session_state.swap_cart.append({
          "swap_type": "強行",
          "force_swap": True,
          "orig_date": lc["orig_date"],
          "orig_day": lc["orig_day"],
          "orig_period": lc["orig_period"],
          "orig_class": lc["orig_class"],
          "orig_subject": lc["orig_subject"],
          "tgt_date": lc["tgt_date"],
          "tgt_day": lc["tgt_day"],
          "tgt_period": lc["tgt_period"],
          "tgt_class": lc["tgt_class"],
          "tgt_subject": lc["tgt_subject"],
      })
      st.success("已強行加入待印清單（Word 單上調課／代課欄將保持未勾選）。")
  else:
    diff_note = ""
    if (
        lc["orig_class"]
        and lc["tgt_class"]
        and lc["orig_class"] != lc["tgt_class"]
    ):
      diff_note = f"（⚠️ 注意：兩堂課班級不同，分別為 **{lc['orig_class']}** 與 **{lc['tgt_class']}**）"
    st.success(f"✅ 教師時段可對調！ {diff_note}")

    if st.button(
        f"＋ 加入調代課單清單（調課：星期{lc['orig_day']}{lc['orig_period']} → 星期{lc['tgt_day']}{lc['tgt_period']}）"
    ):
      st.session_state.swap_cart.append({
          "swap_type": "調課",
          "force_swap": False,
          "orig_date": lc["orig_date"],
          "orig_day": lc["orig_day"],
          "orig_period": lc["orig_period"],
          "orig_class": lc["orig_class"],
          "orig_subject": lc["orig_subject"],
          "tgt_date": lc["tgt_date"],
          "tgt_day": lc["tgt_day"],
          "tgt_period": lc["tgt_period"],
          "tgt_class": lc["tgt_class"],
          "tgt_subject": lc["tgt_subject"],
      })
      st.rerun()

st.divider()

# ---------- 區塊二：調代課單待印清單與 Word 出單 ----------
st.subheader(f"📋 調代課單待印清單（目前共 {len(st.session_state.swap_cart)} 筆）")

c1, c2, c3, c4 = st.columns([1.2, 1.5, 1, 1])
with c1:
  form_teacher = st.text_input("請假教師姓名", value=teacher_a)
with c2:
  leave_type = st.radio(
      "假別", ["事假", "病假", "公假", "其他"], horizontal=True
  )
with c3:
  leave_start = st.date_input("請假起日", value=orig_date)
with c4:
  leave_end = st.date_input("請假迄日", value=orig_date)

if st.session_state.swap_cart:
  for idx, item in enumerate(st.session_state.swap_cart):
    row_c1, row_c2 = st.columns([5, 1])
    tag = "強行／未勾選" if item.get("force_swap") else item["swap_type"]
    with row_c1:
      st.markdown(
          f"**{idx + 1}. [{tag}]** 原：{item['orig_date'].month}/{item['orig_date'].day} ({item['orig_day']}) "
          f"{item['orig_period']} {item['orig_class']} {item['orig_subject']} "
          f"→ 調/代：{item['tgt_date'].month}/{item['tgt_date'].day} ({item['tgt_day']}) "
          f"{item['tgt_period']} {item['tgt_class']} {item['tgt_subject']}"
      )
    with row_c2:
      if st.button("🗑️ 移除", key=f"del_{idx}"):
        st.session_state.swap_cart.pop(idx)
        st.rerun()

  btn_c1, btn_c2 = st.columns([2, 1])
  with btn_c1:
    docx_buf = generate_swap_docx(
        form_teacher,
        leave_type,
        leave_start,
        leave_end,
        st.session_state.swap_cart,
    )
    st.download_button(
        label=f"📄 下載 {form_teacher} 教師調代課單（共 {len(st.session_state.swap_cart)} 節）",
        data=docx_buf,
        file_name=f"{form_teacher}_教師調代課單_{datetime.now().strftime('%Y%m%d')}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        type="primary",
    )
  with btn_c2:
    if st.button("🧹 清空清單"):
      st.session_state.swap_cart = []
      st.rerun()
else:
  st.info("目前待印清單是空的，請先在上方檢測後點擊「加入調代課單清單」。")

with st.expander("🔍 瀏覽全校總課表（含 PDF 補齊標記）"):
  st.dataframe(df_total, use_container_width=True, hide_index=True)
