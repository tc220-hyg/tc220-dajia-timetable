import base64
from datetime import date, datetime, time, timedelta, timezone
import html
from io import BytesIO
import re
import uuid
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt
from google.oauth2.service_account import Credentials
import gspread
import pandas as pd
from PIL import Image, ImageDraw, ImageFont
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(
    page_title="臺中市立大甲高中 115-1 課表查詢與調代課系統",
    page_icon="📅",
    layout="wide",
)

# ====== Google 雲端試算表設定 ======
SHEET_ID = "18oVgJOtDWjAAFq2uWc-y8qDnzvnmz_NH64piQFgiJus"
SHEET_GID = "1611919041"
SWAP_SHEET_NAME = "調代課紀錄"
# ====================================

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

# 各節課開始時間（可依學校實際作息微調）
PERIOD_START_TIME = {
    "第一節": time(8, 10),
    "第二節": time(9, 10),
    "第三節": time(10, 10),
    "第四節": time(11, 10),
    "第五節": time(13, 15),
    "第六節": time(14, 15),
    "第七節": time(15, 15),
    "第八節": time(16, 15),
}

DAYS = ["一", "二", "三", "四", "五"]
DAY_TO_NUM = {"一": 0, "二": 1, "三": 2, "四": 3, "五": 4}
PERIOD_TO_NUM = {p: i for i, p in enumerate(PERIODS)}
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
TW_TZ = timezone(timedelta(hours=8))

# ---------- 側邊欄：字體與字型自訂 + 網站網址設定 ----------
with st.sidebar:
    st.header("🎨 顯示設定")
    font_choice = st.selectbox(
        "網頁字型",
        ["系統預設黑體", "微軟正黑體", "標楷體", "新細明體"],
        index=0,
    )
    font_size = st.slider("網頁字體大小 (px)", min_value=14, max_value=24, value=16)
    docx_font_choice = st.selectbox(
        "調代課單 Word 字型",
        ["標楷體", "微軟正黑體", "新細明體"],
        index=0,
    )
    st.divider()
    st.header("🔗 線上簽署網址設定")
    app_base_url = st.text_input(
        "自訂網站網址（留空會自動偵測）",
        value="",
        placeholder="例如：https://tc220-dajia-timetable.streamlit.app",
    )

FONT_CSS_MAP = {
    "系統預設黑體": "sans-serif",
    "微軟正黑體": '"Microsoft JhengHei", "微軟正黑體", sans-serif',
    "標楷體": '"DFKai-SB", "BiauKai", "標楷體", serif',
    "新細明體": '"PMingLiU", "新細明體", serif',
}

st.markdown(
    f"""
    <style>
    html, body, [class*="css"] {{
        font-family: {FONT_CSS_MAP[font_choice]} !important;
        font-size: {font_size}px !important;
    }}
    .block-container {{
        padding-top: 1.5rem !important;
        padding-bottom: 2rem !important;
        max-width: 98% !important;
    }}
    header[data-testid="stHeader"] {{
        background: transparent !important;
        height: 2.2rem !important;
    }}
    .hero-banner {{
        background: linear-gradient(135deg, #0b3c5d 0%, #1d5b79 60%, #0969da 100%);
        color: #ffffff;
        padding: 18px 24px;
        border-radius: 12px;
        margin-bottom: 14px;
        box-shadow: 0 4px 12px rgba(9, 105, 218, 0.18);
        display: flex;
        align-items: center;
        justify-content: space-between;
        flex-wrap: wrap;
        gap: 10px;
    }}
    .hero-title {{
        font-size: 1.75em;
        font-weight: 800;
        letter-spacing: 1px;
        margin: 0;
        line-height: 1.3;
    }}
    .hero-sub {{
        font-size: 0.92em;
        opacity: 0.9;
        margin-top: 4px;
    }}

    /* ===== 放大頂部功能分頁標籤（Tabs：外框 + 文字同步放大） ===== */
    div[data-baseweb="tab-list"] {{
        gap: 14px !important;
        overflow-x: auto !important;
        flex-wrap: nowrap !important;
        padding: 8px 4px 12px 4px !important;
        -webkit-overflow-scrolling: touch;
    }}
    button[data-baseweb="tab"] {{
        min-height: 62px !important;
        padding: 14px 30px !important;
        border-radius: 12px !important;
        background-color: #f0f4f8 !important;
        border: 2px solid #d0d7de !important;
        color: #24292f !important;
        white-space: nowrap !important;
        transition: all 0.2s ease;
    }}
    button[data-baseweb="tab"] p,
    button[data-baseweb="tab"] div,
    button[data-baseweb="tab"] span {{
        font-size: 22px !important;
        font-weight: 800 !important;
        line-height: 1.3 !important;
        margin: 0 !important;
    }}
    button[data-baseweb="tab"]:hover {{
        background-color: #ddf4ff !important;
        border-color: #0969da !important;
        color: #0550ae !important;
    }}
    button[data-baseweb="tab"][aria-selected="true"] {{
        background-color: #0969da !important;
        border-color: #0969da !important;
        color: #ffffff !important;
        box-shadow: 0 4px 12px rgba(9, 105, 218, 0.3);
    }}
    button[data-baseweb="tab"][aria-selected="true"] p,
    button[data-baseweb="tab"][aria-selected="true"] div,
    button[data-baseweb="tab"][aria-selected="true"] span {{
        color: #ffffff !important;
    }}
    div[data-baseweb="tab-highlight"] {{
        display: none !important;
    }}

    /* ===== 顯眼版：待印清單（暫時清單）卡片 ===== */
    .cart-card {{
        background: #fff8e1;
        color: #1f2328 !important;
        border: 1.5px solid #f59e0b;
        border-left: 6px solid #d97706;
        border-radius: 10px;
        padding: 12px 16px;
        margin-bottom: 8px;
        line-height: 1.6;
        box-shadow: 0 2px 6px rgba(217, 119, 6, 0.12);
    }}
    .cart-card b, .cart-card span {{
        color: #1f2328 !important;
    }}
    .cart-tag-normal {{
        background: #0969da;
        color: #ffffff !important;
        padding: 2px 8px;
        border-radius: 6px;
        font-size: 0.85em;
        font-weight: 700;
        margin-right: 6px;
    }}
    .cart-tag-force {{
        background: #cf222e;
        color: #ffffff !important;
        padding: 2px 8px;
        border-radius: 6px;
        font-size: 0.85em;
        font-weight: 700;
        margin-right: 6px;
    }}

    /* ===== 響應式橫向捲動週課表（教師/班級查詢用，深淺模式文字皆清晰） ===== */
    .tt-table-wrap {{
        width: 100%;
        overflow-x: auto;
        -webkit-overflow-scrolling: touch;
        border-radius: 10px;
        border: 1px solid #d0d7de;
        background: #ffffff;
        box-shadow: 0 1px 4px rgba(0, 0, 0, 0.04);
    }}
    table.tt-grid {{
        width: 100%;
        min-width: 720px;
        border-collapse: collapse;
        table-layout: fixed;
        color: #1f2328 !important;
    }}
    table.tt-grid th {{
        background: #f0f4f8;
        color: #1f2328 !important;
        font-weight: 800;
        text-align: center;
        padding: 12px 6px;
        border: 1px solid #d0d7de;
        font-size: 1.02em;
    }}
    table.tt-grid th.period-col {{
        width: 86px;
    }}
    table.tt-grid td {{
        border: 1px solid #d0d7de;
        padding: 10px 6px;
        text-align: center;
        vertical-align: middle;
        height: 92px;
        line-height: 1.4;
        color: #1f2328 !important;
    }}
    table.tt-grid td.period-cell {{
        background: #fafbfc;
        font-weight: 700;
        color: #24292f !important;
        white-space: nowrap;
    }}
    table.tt-grid td.empty-cell {{
        background: #fafbfc;
        color: #8c959f !important;
    }}
    table.tt-grid tr.noon-row td {{
        background: #1f2328;
        color: #ffffff !important;
        font-weight: 700;
        font-size: 0.9em;
        height: 28px;
        padding: 4px;
        letter-spacing: 3px;
    }}

    .tt-card {{
        border-radius: 10px;
        padding: 12px 8px;
        margin-bottom: 6px;
        text-align: center;
        min-height: 98px;
        display: flex;
        flex-direction: column;
        justify-content: center;
        line-height: 1.4;
    }}
    .tt-empty {{
        border: 1px dashed #d0d7de;
        background-color: #fafbfc;
        color: #8c959f !important;
    }}
    .tt-green {{
        border: 1.5px solid #2da44e;
        background-color: #dafbe1;
        color: #116329 !important;
    }}
    .tt-red {{
        border: 1.5px solid #cf222e;
        background-color: #ffebe9;
        color: #82071e !important;
    }}
    .tt-blue {{
        border: 2px solid #0969da;
        background-color: #ddf4ff;
        color: #0550ae !important;
    }}
    .tt-done {{
        border: 1.5px solid #8250df;
        background-color: #fbefff;
        color: #512a97 !important;
    }}
    .tt-warn {{
        border: 1.5px solid #bf8700;
        background-color: #fff8c5;
        color: #7d4e00 !important;
    }}
    .tt-banned {{
        border: 1.5px solid #6e7781;
        background-color: #eaeef2;
        color: #424a53 !important;
    }}
    .tt-normal {{
        border: 1px solid #d0d7de;
        background-color: #ffffff;
        color: #24292f !important;
    }}
    .tt-subj {{
        font-weight: 700;
        font-size: 1.08em;
    }}
    .tt-meta {{
        font-size: 0.95em;
        margin-top: 3px;
    }}
    .tt-badge {{
        font-size: 0.86em;
        margin-top: 4px;
        font-weight: 600;
    }}
    .noon-divider {{
        border-top: 4px solid #1f2328;
        margin: 10px 0 12px 0;
        text-align: center;
        position: relative;
    }}
    .noon-label {{
        background: #1f2328;
        color: #ffffff !important;
        font-size: 0.85em;
        font-weight: 700;
        padding: 2px 14px;
        border-radius: 12px;
        display: inline-block;
        margin-top: -12px;
    }}
    .teacher-info-box {{
        background: #f0f7ff;
        color: #1f2328 !important;
        border: 1px solid #b6d4fe;
        border-left: 5px solid #0969da;
        border-radius: 8px;
        padding: 10px 16px;
        margin: 8px 0 14px 0;
        font-size: 0.98em;
        line-height: 1.6;
    }}
    .teacher-info-box b, .teacher-info-box span {{
        color: #0b3c5d !important;
    }}
    .footer-warning {{
        margin-top: 28px;
        padding: 14px 18px;
        background-color: #fff8c5;
        border: 1.5px solid #bf8700;
        border-radius: 8px;
        text-align: center;
        font-weight: 700;
        font-size: 1.05em;
        color: #7d4e00 !important;
        line-height: 1.7;
    }}
    .footer-credit {{
        margin-top: 10px;
        padding: 10px 14px;
        text-align: center;
        font-size: 0.95em;
        color: #57606a;
    }}
    .footer-credit a {{
        color: #0969da;
        text-decoration: none;
        font-weight: 600;
    }}
    .footer-credit a:hover {{
        text-decoration: underline;
    }}

    /* ===== RWD 響應式設計（平板 / 手機自動適應） ===== */
    @media (max-width: 1024px) {{
        .hero-title {{
            font-size: 1.45em !important;
        }}
        button[data-baseweb="tab"] {{
            min-height: 56px !important;
            padding: 12px 22px !important;
        }}
        button[data-baseweb="tab"] p,
        button[data-baseweb="tab"] div,
        button[data-baseweb="tab"] span {{
            font-size: 19px !important;
        }}
    }}

    @media (max-width: 768px) {{
        .block-container {{
            padding-top: 0.8rem !important;
            padding-left: 0.6rem !important;
            padding-right: 0.6rem !important;
            max-width: 100% !important;
        }}
        .hero-banner {{
            padding: 14px 16px !important;
        }}
        .hero-title {{
            font-size: 1.25em !important;
        }}
        .hero-sub {{
            font-size: 0.85em !important;
        }}
        button[data-baseweb="tab"] {{
            min-height: 52px !important;
            padding: 10px 18px !important;
        }}
        button[data-baseweb="tab"] p,
        button[data-baseweb="tab"] div,
        button[data-baseweb="tab"] span {{
            font-size: 17px !important;
        }}
        .tt-card {{
            min-height: 76px !important;
            padding: 8px 6px !important;
        }}
        .teacher-info-box {{
            font-size: 0.9em !important;
            padding: 10px 12px !important;
            line-height: 1.5 !important;
        }}
        .stButton > button, .stDownloadButton > button {{
            min-height: 44px !important;
            font-size: 0.95em !important;
        }}
    }}
    </style>
    """,
    unsafe_allow_html=True,
)


def clean_teacher_name(name: str) -> str:
    s = str(name).strip()
    s = re.sub(r"^A(?=\s*[\u4e00-\u9fff])", "", s).strip()
    return s


def calc_date_in_week(ref_date: date, target_day_char: str) -> date:
    target_weekday = DAY_TO_NUM.get(target_day_char, ref_date.weekday())
    monday = ref_date - timedelta(days=ref_date.weekday())
    return monday + timedelta(days=target_weekday)


def is_wed_afternoon_banned(day_char: str, period_str: str) -> bool:
    return day_char == "三" and period_str in ("第六節", "第七節")


def is_lesson_in_past(lesson_date: date, period_str: str) -> bool:
    """判斷某天某節課是否已早於當下臺灣時間。"""
    now_dt = datetime.now(TW_TZ)
    start_t = PERIOD_START_TIME.get(period_str, time(8, 0))
    lesson_dt = datetime.combine(lesson_date, start_t, tzinfo=TW_TZ)
    return lesson_dt < now_dt


def sort_swap_items(items: list) -> list:
    """依原課程日期由早到晚、同日依節次順序排列。"""
    return sorted(
        items,
        key=lambda it: (
            it["orig_date"],
            PERIOD_TO_NUM.get(it["orig_period"], 99),
        ),
    )


@st.cache_data(ttl=300)
def load_timetable_from_gsheet(sheet_id: str, gid: str):
    csv_url = (
        f"https://docs.google.com/spreadsheets/d/{sheet_id}/export"
        f"?format=csv&gid={gid}"
    )
    df = pd.read_csv(csv_url)
    df.columns = [
        str(c).replace("\ufeff", "").replace("\n", "").strip()
        for c in df.columns
    ]
    for col in df.columns:
        df[col] = df[col].fillna("").astype(str).str.strip()
    if "教師姓名" in df.columns:
        df["教師姓名"] = df["教師姓名"].apply(clean_teacher_name)
    return df


# ---------- Google 試算表寫入與快取讀取輔助函數 ----------
def get_swap_worksheet():
    """使用 Streamlit Secrets 裡存放的 Service Account 連線至「調代課紀錄」工作表。"""
    scopes = ["https://www.googleapis.com/auth/spreadsheets"]
    creds = Credentials.from_service_account_info(
        st.secrets["gcp_service_account"], scopes=scopes
    )
    client = gspread.authorize(creds)
    sh = client.open_by_key(SHEET_ID)
    return sh.worksheet(SWAP_SHEET_NAME)


@st.cache_data(ttl=15)
def load_swap_records():
    """快取 15 秒，避免每次操作都打 Google API 導致 429 Quota exceeded 錯誤。"""
    ws = get_swap_worksheet()
    return ws.get_all_records()


def get_teacher_code(df_all: pd.DataFrame, teacher_name: str) -> str:
    if "教師代碼" not in df_all.columns or not teacher_name:
        return ""
    sub = df_all[df_all["教師姓名"] == teacher_name]
    if len(sub) == 0:
        return ""
    return str(sub.iloc[0].get("教師代碼", "")).strip()


def resolve_teacher_title(raw_title: str) -> str:
    t = str(raw_title).strip()
    admin_keywords = [
        "校長", "主任", "組長", "秘書", "教官", "幹事", "行政", "職員",
        "助理", "技士", "技佐", "護理師", "營養師", "專員", "館員", "導師", "教師",
    ]
    if not t or not any(kw in t for kw in admin_keywords):
        return "教師"
    return t


def render_teacher_summary(df_all: pd.DataFrame, teacher_name: str):
    sub = df_all[df_all["教師姓名"] == teacher_name]
    if len(sub) == 0:
        return
    first = sub.iloc[0]
    dept = first.get("科別", "") or "—"
    code = first.get("教師代碼", "") or "—"
    raw_title = first.get("身分別", "") or first.get("職稱", "")
    title = resolve_teacher_title(raw_title)
    total_hours = len(sub)
    overtime_hours = (
        sub["節數類型"].str.contains("超鐘點", na=False).sum()
        if "節數類型" in sub.columns
        else 0
    )

    extra_parts = []
    for extra_col in ["總時數", "基本鐘點", "減授", "超鐘點", "超鐘數", "兼課"]:
        if extra_col in sub.columns:
            val = first.get(extra_col, "")
            if val:
                extra_parts.append(f"｜<b>{extra_col}：</b>{val}")

    extra_html = "".join(extra_parts)
    st.markdown(
        f"<div class='teacher-info-box'>"
        f"<b>教師姓名：</b>{teacher_name} ｜ "
        f"<b>代碼：</b>{code} ｜ "
        f"<b>科別：</b>{dept} ｜ "
        f"<b>職稱/身分別：</b>{title} ｜ "
        f"<b>排課總時數：</b>{total_hours} 節 ｜ "
        f"<b>超鐘數：</b>{overtime_hours} 節"
        f"{extra_html}"
        f"</div>",
        unsafe_allow_html=True,
    )


def render_responsive_timetable_html(df_sub: pd.DataFrame, mode: str = "teacher") -> str:
    """產生支援 RWD 左右滑動的 HTML 週課表，手機上不會把同一節的週一～週五拆成直排。"""
    th_days = "".join([f"<th>星期{d}</th>" for d in DAYS])
    rows_html = []
    for p in PERIODS:
        if p == "第五節":
            rows_html.append("<tr class='noon-row'><td colspan='6'>午休時間</td></tr>")
        tds = [f"<td class='period-cell'>{p}</td>"]
        for d in DAYS:
            cell_df = df_sub[(df_sub["星期"] == d) & (df_sub["節次"] == p)]
            if len(cell_df) == 0:
                tds.append("<td class='empty-cell'>無排課</td>")
            elif mode == "teacher":
                parts = [
                    f"<div class='tt-subj'>{html.escape(rw['科目'])}</div>"
                    f"<div class='tt-meta'>{html.escape(rw['班級名稱'])}｜{html.escape(rw['教室/備註'])}</div>"
                    for _, rw in cell_df.iterrows()
                ]
                tds.append(f"<td>{''.join(parts)}</td>")
            else:
                rw = cell_df.iloc[0]
                tds.append(
                    f"<td>"
                    f"<div class='tt-subj'>{html.escape(rw['科目'])}</div>"
                    f"<div class='tt-meta'>{html.escape(rw['教師姓名'])}</div>"
                    f"<div class='tt-badge'>{html.escape(rw['教室/備註'])}</div>"
                    f"</td>"
                )
        rows_html.append(f"<tr>{''.join(tds)}</tr>")

    return (
        "<div class='tt-table-wrap'>"
        "<table class='tt-grid'>"
        f"<thead><tr><th class='period-col'>節次</th>{th_days}</tr></thead>"
        f"<tbody>{''.join(rows_html)}</tbody>"
        "</table></div>"
    )


# ---------- Word 表格樣式輔助函數 ----------
def set_run_font(run, font_name="標楷體", size_pt=12, bold=False, color_rgb=None):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    if color_rgb is not None:
        run.font.color.rgb = color_rgb
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:eastAsia"), font_name)


def set_cell_borders(cell, top=None, bottom=None, left=None, right=None):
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
    size_pt=11,
    bold=False,
    align=WD_ALIGN_PARAGRAPH.CENTER,
    valign=WD_ALIGN_VERTICAL.CENTER,
    color_rgb=None,
):
    cell.text = ""
    cell.vertical_alignment = valign
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    run = p.add_run(text)
    set_run_font(run, font_name=font_name, size_pt=size_pt, bold=bold, color_rgb=color_rgb)


def set_cell_width(cell, cm_val):
    cell.width = Cm(cm_val)
    tcPr = cell._tc.get_or_add_tcPr()
    tcW = tcPr.find(qn("w:tcW"))
    if tcW is None:
        tcW = OxmlElement("w:tcW")
        tcPr.append(tcW)
    tcW.set(qn("w:w"), str(int(cm_val * 567)))
    tcW.set(qn("w:type"), "dxa")


def set_cell_signature_image(cell, b64_sig: str):
    """將 Base64 簽名圖嵌入 Word 簽章欄位中。"""
    cell.text = ""
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    run = p.add_run()
    img_bytes = base64.b64decode(b64_sig)
    run.add_picture(BytesIO(img_bytes), width=Cm(2.8))


def generate_swap_docx(
    teacher_name: str,
    leave_type: str,
    start_date: date,
    end_date: date,
    items: list,
    font_name: str = "標楷體",
) -> BytesIO:
    """精準限制於單頁 A4 橫向（29.7 x 21.0 cm），自動依原課程日期排序，每頁固定 5 節。支援內嵌簽名圖。"""
    sorted_items = sort_swap_items(items)
    doc = Document()

    section = doc.sections[0]
    section.page_width = Cm(29.7)
    section.page_height = Cm(21.0)
    section.top_margin = Cm(0.7)
    section.bottom_margin = Cm(0.7)
    section.left_margin = Cm(1.0)
    section.right_margin = Cm(1.0)

    rows_per_page = 5
    pages = [
        sorted_items[i : i + rows_per_page]
        for i in range(0, max(len(sorted_items), 1), rows_per_page)
    ]

    roc_s_y = start_date.year - 1911
    roc_e_y = end_date.year - 1911

    col_widths = [
        1.1,
        1.1,
        1.3,
        1.3,
        2.4,
        3.8,
        2.1,
        1.1,
        1.1,
        1.3,
        1.3,
        2.4,
        3.8,
        3.6,
    ]
    THICK = {"val": "single", "sz": "18", "color": "000000"}

    for p_idx, page_items in enumerate(pages):
        if p_idx > 0:
            doc.add_page_break()

        p_title = doc.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_title.paragraph_format.space_before = Pt(0)
        p_title.paragraph_format.space_after = Pt(6)
        r_title = p_title.add_run("臺中市立大甲高級中等學校 教師調代課單")
        set_run_font(r_title, font_name=font_name, size_pt=20, bold=True)

        leave_checks = " ".join(
            [
                f"{'☑' if leave_type == lt else '□'}{lt}"
                for lt in ["事假", "病假", "公假", "其他"]
            ]
        )
        p_info = doc.add_paragraph()
        p_info.paragraph_format.space_before = Pt(0)
        p_info.paragraph_format.space_after = Pt(3)
        r_info = p_info.add_run(
            f"姓名：{teacher_name}   假別：{leave_checks}____________"
        )
        set_run_font(r_info, font_name=font_name, size_pt=12.5)

        p_date = doc.add_paragraph()
        p_date.paragraph_format.space_before = Pt(0)
        p_date.paragraph_format.space_after = Pt(6)
        r_date = p_date.add_run(
            f"請假日期：自 {roc_s_y} 年 {start_date.month} 月"
            f" {start_date.day} 日 起至 {roc_e_y} 年 {end_date.month} 月"
            f" {end_date.day} 日 止"
        )
        set_run_font(r_date, font_name=font_name, size_pt=12.5)

        table = doc.add_table(rows=8, cols=14)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False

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

        c_orig_hdr = table.cell(0, 0).merge(table.cell(0, 5))
        set_cell_text(
            c_orig_hdr, "原 課", font_name=font_name, size_pt=13, bold=True
        )
        c_new_hdr = table.cell(0, 6).merge(table.cell(0, 13))
        set_cell_text(
            c_new_hdr, "調代課程", font_name=font_name, size_pt=13, bold=True
        )
        table.rows[0].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        table.rows[0].height = Cm(0.75)

        headers = [
            "月", "日", "星期", "節次", "班級", "科目", "調代課",
            "月", "日", "星期", "節次", "班級", "科目", "任課教師簽章",
        ]
        for ci, h_text in enumerate(headers):
            set_cell_text(
                table.cell(1, ci), h_text, font_name=font_name, size_pt=11, bold=True
            )
        table.rows[1].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        table.rows[1].height = Cm(0.8)

        for r_offset in range(rows_per_page):
            row_idx = 2 + r_offset
            table.rows[row_idx].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
            table.rows[row_idx].height = Cm(1.85)
            if r_offset < len(page_items):
                it = page_items[r_offset]
                orig_d = it["orig_date"]
                set_cell_text(table.cell(row_idx, 0), str(orig_d.month), font_name=font_name, size_pt=11.5)
                set_cell_text(table.cell(row_idx, 1), str(orig_d.day), font_name=font_name, size_pt=11.5)
                set_cell_text(table.cell(row_idx, 2), it["orig_day"], font_name=font_name, size_pt=11.5)
                set_cell_text(table.cell(row_idx, 3), PERIOD_SHORT.get(it["orig_period"], it["orig_period"]), font_name=font_name, size_pt=11.5)
                set_cell_text(table.cell(row_idx, 4), it["orig_class"], font_name=font_name, size_pt=11)
                set_cell_text(table.cell(row_idx, 5), it["orig_subject"], font_name=font_name, size_pt=11)

                if it.get("force_swap", False):
                    chk_text = "□調課\n□代課"
                elif it.get("swap_type") == "調課":
                    chk_text = "☑調課\n□代課"
                elif it.get("swap_type") == "代課":
                    chk_text = "□調課\n☑代課"
                else:
                    chk_text = "□調課\n□代課"
                set_cell_text(table.cell(row_idx, 6), chk_text, font_name=font_name, size_pt=10.5)

                tgt_d = it["tgt_date"]
                set_cell_text(table.cell(row_idx, 7), str(tgt_d.month), font_name=font_name, size_pt=11.5)
                set_cell_text(table.cell(row_idx, 8), str(tgt_d.day), font_name=font_name, size_pt=11.5)
                set_cell_text(table.cell(row_idx, 9), it["tgt_day"], font_name=font_name, size_pt=11.5)
                set_cell_text(table.cell(row_idx, 10), PERIOD_SHORT.get(it["tgt_period"], it["tgt_period"]), font_name=font_name, size_pt=11.5)
                set_cell_text(table.cell(row_idx, 11), it["tgt_class"], font_name=font_name, size_pt=11)

                tgt_subj = it["tgt_subject"]
                if "空堂強行調課" in tgt_subj:
                    cell_tgt = table.cell(row_idx, 12)
                    set_cell_text(
                        cell_tgt,
                        "空堂強行調課",
                        font_name=font_name,
                        size_pt=7.5,
                        align=WD_ALIGN_PARAGRAPH.RIGHT,
                        valign=WD_ALIGN_VERTICAL.BOTTOM,
                    )
                    tcPr = cell_tgt._tc.get_or_add_tcPr()
                    if tcPr.find(qn("w:noWrap")) is None:
                        tcPr.append(OxmlElement("w:noWrap"))
                elif it.get("force_swap", False):
                    set_cell_text(
                        table.cell(row_idx, 12),
                        f"{tgt_subj}\n(強行)",
                        font_name=font_name,
                        size_pt=10,
                        align=WD_ALIGN_PARAGRAPH.CENTER,
                        valign=WD_ALIGN_VERTICAL.CENTER,
                    )
                else:
                    set_cell_text(
                        table.cell(row_idx, 12),
                        tgt_subj,
                        font_name=font_name,
                        size_pt=11,
                    )

                sig_b64 = it.get("sig_b64", "")
                if sig_b64:
                    try:
                        set_cell_signature_image(table.cell(row_idx, 13), sig_b64)
                    except Exception:
                        set_cell_text(table.cell(row_idx, 13), "(簽名圖檔錯誤)", font_name=font_name, size_pt=9)
                else:
                    set_cell_text(table.cell(row_idx, 13), "", font_name=font_name, size_pt=11)
            else:
                for ci in range(14):
                    val = "□調課\n□代課" if ci == 6 else ""
                    set_cell_text(table.cell(row_idx, ci), val, font_name=font_name, size_pt=10.5)

        c_foot = table.cell(7, 0).merge(table.cell(7, 13))
        set_cell_text(
            c_foot,
            " □ 無課務問題        教學組：",
            font_name=font_name,
            size_pt=12,
            align=WD_ALIGN_PARAGRAPH.LEFT,
        )
        table.rows[7].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        table.rows[7].height = Cm(1.0)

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

        p_note_title = doc.add_paragraph()
        p_note_title.paragraph_format.space_before = Pt(6)
        p_note_title.paragraph_format.space_after = Pt(2)
        r_nt = p_note_title.add_run("注意事項：")
        set_run_font(r_nt, font_name=font_name, size_pt=11, bold=True)

        for line in [
            "1、事假、病假(三日內)及休假者，課務問題請自理，並請任課教師簽名。",
            "2、本單請與請假卡一併交至教學組，待課務事宜處理妥善後，本單由教學組留存。",
        ]:
            p_n = doc.add_paragraph()
            p_n.paragraph_format.space_before = Pt(0)
            p_n.paragraph_format.space_after = Pt(1)
            p_n.paragraph_format.line_spacing = 1.0
            r_n = p_n.add_run(line)
            set_run_font(r_n, font_name=font_name, size_pt=10.5)

    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


# ---------- 免下載：產生 A4 橫向專用列印版 HTML ----------
def build_printable_html(
    teacher_name: str,
    leave_type: str,
    start_date: date,
    end_date: date,
    items: list,
    font_name: str = "標楷體",
) -> str:
    sorted_items = sort_swap_items(items)
    rows_per_page = 5
    pages = [
        sorted_items[i : i + rows_per_page]
        for i in range(0, max(len(sorted_items), 1), rows_per_page)
    ]
    roc_s_y = start_date.year - 1911
    roc_e_y = end_date.year - 1911
    leave_checks = " ".join(
        [f"{'☑' if leave_type == lt else '□'}{lt}" for lt in ["事假", "病假", "公假", "其他"]]
    )
    font_css = FONT_CSS_MAP.get(font_name, '"DFKai-SB", "BiauKai", "標楷體", serif')

    pages_html = []
    for p_idx, page_items in enumerate(pages):
        body_rows = []
        for r_offset in range(rows_per_page):
            if r_offset < len(page_items):
                it = page_items[r_offset]
                od, td = it["orig_date"], it["tgt_date"]
                if it.get("force_swap", False):
                    chk = "□調課<br>□代課"
                elif it.get("swap_type") == "調課":
                    chk = "☑調課<br>□代課"
                elif it.get("swap_type") == "代課":
                    chk = "□調課<br>☑代課"
                else:
                    chk = "□調課<br>□代課"

                tgt_subj = html.escape(it["tgt_subject"])
                if "空堂強行調課" in it["tgt_subject"]:
                    subj_td = (
                        "<td style='vertical-align:bottom;text-align:right;"
                        "font-size:9px;white-space:nowrap;'>空堂強行調課</td>"
                    )
                elif it.get("force_swap", False):
                    subj_td = f"<td>{tgt_subj}<br>(強行)</td>"
                else:
                    subj_td = f"<td>{tgt_subj}</td>"

                sig_b64 = it.get("sig_b64", "")
                sig_td = (
                    f"<td><img src='data:image/png;base64,{sig_b64}' style='max-height:48px;max-width:95%;'/></td>"
                    if sig_b64
                    else "<td></td>"
                )

                body_rows.append(
                    f"<tr>"
                    f"<td>{od.month}</td><td>{od.day}</td><td>{html.escape(it['orig_day'])}</td>"
                    f"<td>{html.escape(PERIOD_SHORT.get(it['orig_period'], it['orig_period']))}</td>"
                    f"<td>{html.escape(it['orig_class'])}</td>"
                    f"<td class='thick-r'>{html.escape(it['orig_subject'])}</td>"
                    f"<td class='thick-l'>{chk}</td>"
                    f"<td>{td.month}</td><td>{td.day}</td><td>{html.escape(it['tgt_day'])}</td>"
                    f"<td>{html.escape(PERIOD_SHORT.get(it['tgt_period'], it['tgt_period']))}</td>"
                    f"<td>{html.escape(it['tgt_class'])}</td>"
                    f"{subj_td}{sig_td}"
                    f"</tr>"
                )
            else:
                body_rows.append(
                    "<tr><td></td><td></td><td></td><td></td><td></td><td class='thick-r'></td>"
                    "<td class='thick-l'>□調課<br>□代課</td>"
                    "<td></td><td></td><td></td><td></td><td></td><td></td><td></td></tr>"
                )

        page_break = "page-break-before: always;" if p_idx > 0 else ""
        pages_html.append(
            f"""
            <div class="sheet" style="{page_break}">
                <h2>臺中市立大甲高級中等學校 教師調代課單</h2>
                <div class="meta">姓名：{html.escape(teacher_name)}   假別：{leave_checks}____________</div>
                <div class="meta">請假日期：自 {roc_s_y} 年 {start_date.month} 月 {start_date.day} 日 起至 {roc_e_y} 年 {end_date.month} 月 {end_date.day} 日 止</div>
                <table>
                    <thead>
                        <tr>
                            <th colspan="6" class="thick-r">原 課</th>
                            <th colspan="8" class="thick-l">調代課程</th>
                        </tr>
                        <tr>
                            <th style="width:4%">月</th><th style="width:4%">日</th><th style="width:5%">星期</th>
                            <th style="width:5%">節次</th><th style="width:9%">班級</th><th style="width:13%" class="thick-r">科目</th>
                            <th style="width:8%" class="thick-l">調代課</th>
                            <th style="width:4%">月</th><th style="width:4%">日</th><th style="width:5%">星期</th>
                            <th style="width:5%">節次</th><th style="width:9%">班級</th><th style="width:13%">科目</th>
                            <th style="width:12%">任課教師簽章</th>
                        </tr>
                    </thead>
                    <tbody>
                        {''.join(body_rows)}
                        <tr><td colspan="14" class="foot"> □ 無課務問題        教學組：</td></tr>
                    </tbody>
                </table>
                <div class="notes">
                    <strong>注意事項：</strong><br>
                    1、事假、病假(三日內)及休假者，課務問題請自理，並請任課教師簽名。<br>
                    2、本單請與請假卡一併交至教學組，待課務事宜處理妥善後，本單由教學組留存。
                </div>
            </div>
            """
        )

    return f"""
    <!DOCTYPE html>
    <html>
    <head>
    <meta charset="utf-8">
    <style>
        @page {{ size: A4 landscape; margin: 7mm 10mm; }}
        body {{ font-family: {font_css}; margin: 0; padding: 0; color: #000; }}
        .sheet {{ width: 100%; }}
        h2 {{ text-align: center; font-size: 22px; margin: 0 0 8px 0; }}
        .meta {{ font-size: 14px; margin-bottom: 5px; }}
        table {{ width: 100%; border-collapse: collapse; border: 2px solid #000; table-layout: fixed; }}
        th, td {{ border: 1px solid #000; text-align: center; vertical-align: middle; font-size: 13px; padding: 4px; }}
        thead tr:first-child th {{ height: 28px; font-size: 15px; }}
        thead tr:nth-child(2) th {{ height: 30px; }}
        tbody tr {{ height: 68px; }}
        tbody tr:last-child {{ height: 36px; }}
        .thick-r {{ border-right: 3px solid #000 !important; }}
        .thick-l {{ border-left: 3px solid #000 !important; }}
        .foot {{ text-align: left; font-size: 14px; padding-left: 10px; }}
        .notes {{ font-size: 12.5px; margin-top: 8px; line-height: 1.5; }}
        .print-btn {{
            background: #0969da; color: #fff; border: none; padding: 10px 18px;
            border-radius: 8px; font-size: 15px; font-weight: 700; cursor: pointer;
            font-family: 'Microsoft JhengHei', sans-serif;
        }}
        .print-btn:hover {{ background: #0550ae; }}
        @media print {{ .no-print {{ display: none !important; }} }}
    </style>
    </head>
    <body>
        <div class="no-print" style="margin-bottom:8px;">
            <button class="print-btn" onclick="triggerPrint()">🖨️ 直接列印調代課單（免下載）</button>
        </div>
        <div id="print-area" style="display:none;">{''.join(pages_html)}</div>
        <script>
        function triggerPrint() {{
            const content = document.getElementById('print-area').innerHTML;
            const win = window.open('', '_blank', 'width=1050,height=700');
            if (!win) {{
                alert('瀏覽器阻擋了彈出視窗，請允許彈出視窗後再按一次列印！');
                return;
            }}
            win.document.write('<!DOCTYPE html><html><head><meta charset="utf-8"><title>教師調代課單列印</title>' +
                document.head.querySelector('style').outerHTML +
                '</head><body>' + content +
                '<script>window.onload=function(){{window.print();window.close();}}<\\/script></body></html>');
            win.document.close();
        }}
        </script>
    </body>
    </html>
    """


# ---------- 讀取課表資料 ----------
try:
    df_total = load_timetable_from_gsheet(SHEET_ID, SHEET_GID)
except Exception as e:
    st.error("無法讀取 Google 雲端試算表！請確認 SHEET_ID 與「知道連結的任何人均可檢視」權限。")
    st.code(str(e))
    st.stop()

if "教師姓名" not in df_total.columns:
    st.error("找不到「教師姓名」欄位！實際抓到的欄位：")
    st.write(list(df_total.columns))
    st.stop()

# ---------- 專屬線上簽署模式（網址帶有 ?id=單號 時觸發） ----------
query_id = st.query_params.get("id", None)
if query_id:
    st.markdown(
        """
        <div class="hero-banner">
            <div>
                <div class="hero-title">✍️ 臺中市立大甲高中 教師調代課線上簽署</div>
                <div class="hero-sub">防誤簽保護模式｜請核對身份後再進行電子簽署</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.markdown(f"#### 單號：`{query_id}`")

    try:
        records = load_swap_records()
    except Exception as e:
        st.error("無法連線至 Google 試算表「調代課紀錄」，請稍候 1 分鐘再重試，或確認 Streamlit Secrets 與工作表權限設定。")
        st.code(str(e))
        st.stop()

    matches = [
        (i + 2, r) for i, r in enumerate(records) if str(r.get("單號", "")).strip() == query_id
    ]
    if not matches:
        st.error("找不到這筆調代課單號，請確認連結是否正確或已被刪除。")
        st.stop()

    for row_idx, r in matches:
        target_teacher = str(r.get("對方教師", "")).strip()
        status = str(r.get("狀態", "")).strip()

        st.markdown("---")
        st.info(
            f"**請假教師**：{r.get('請假教師', '')}（{r.get('假別', '')}）  \n"
            f"**原課程**：{r.get('原日期', '')} (星期{r.get('原星期', '')}) {r.get('原節次', '')}｜{r.get('原班級', '')} {r.get('原科目', '')}  \n"
            f"**調/代課程**：{r.get('目標日期', '')} (星期{r.get('目標星期', '')}) {r.get('目標節次', '')}｜{r.get('目標班級', '')} {r.get('目標科目', '')}  \n"
            f"**待簽署教師**：**{target_teacher or '未指定'}** ｜ **目前狀態**：`{status}`"
        )

        if status == "已簽署":
            st.success(f"✅ 已於 **{r.get('簽署時間', '')}** 完成簽署！")
            if r.get("簽名圖Base64"):
                try:
                    sig_bytes = base64.b64decode(r["簽名圖Base64"])
                    st.image(sig_bytes, caption="已存檔之電子簽名", width=220)
                except Exception:
                    pass
            continue

        # ===== 防誤簽機制：有教師代碼用代碼，無班級/抓不到老師資料一律輸入 djsh =====
        expected_code = get_teacher_code(df_total, target_teacher) if target_teacher else ""
        st.markdown("##### 🔒 步驟 1：身分驗證（防止連結傳錯被誤簽）")
        if expected_code:
            user_verify = st.text_input(
                f"請輸入「{target_teacher}」老師的 **教師代碼** 以解鎖簽署：",
                key=f"verify_code_{row_idx}",
                type="password",
            )
            verified = (user_verify.strip().upper() == expected_code.upper())
            if user_verify and not verified:
                st.error("❌ 教師代碼不符，請重新確認！")
        else:
            user_verify = st.text_input(
                "本筆無對應教師資料，請輸入校內預設驗證碼（`djsh`）以解鎖簽署：",
                key=f"verify_djsh_{row_idx}",
                type="password",
            )
            verified = (user_verify.strip().lower() == "djsh")
            if user_verify and not verified:
                st.error("❌ 驗證碼不符，請輸入 `djsh`！")

        if verified:
            st.success("✅ 身分驗證通過！請選擇以下任一種方式完成簽署：")
            sig_method = st.radio(
                "選擇簽署方式",
                ["🖨️ 產生電子簽名章（最推薦・一鍵秒簽）", "📷 上傳手寫簽名圖片（PNG/JPG）"],
                horizontal=True,
                key=f"sig_method_{row_idx}",
            )

            sig_b64_ready = ""
            if "產生電子簽名章" in sig_method:
                signer_name = st.text_input(
                    "確認簽署人姓名（將自動產生簽名章圖檔並嵌入調代課單）：",
                    value=target_teacher or "",
                    key=f"signer_name_{row_idx}",
                )
                if signer_name.strip():
                    img = Image.new("RGBA", (320, 120), (255, 255, 255, 0))
                    draw = ImageDraw.Draw(img)
                    # 外框（仿職章）
                    draw.rectangle([10, 15, 310, 105], outline=(180, 0, 0, 255), width=4)
                    # 嘗試載入中文字型，若無則使用預設字型
                    try:
                        font = ImageFont.truetype("/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc", 42)
                    except Exception:
                        font = ImageFont.load_default()
                    text = f"{signer_name.strip()}（電子簽）"
                    draw.text((28, 38), text, fill=(180, 0, 0, 255), font=font)
                    buf = BytesIO()
                    img.save(buf, format="PNG")
                    sig_b64_ready = base64.b64encode(buf.getvalue()).decode("utf-8")
                    st.image(buf.getvalue(), caption="預覽即將嵌入調代課單的電子簽章", width=220)
            else:
                uploaded_sig = st.file_uploader(
                    "請上傳您的手寫簽名圖檔（白底拍照或截圖皆可）：",
                    type=["png", "jpg", "jpeg"],
                    key=f"sig_upload_{row_idx}",
                )
                if uploaded_sig is not None:
                    img = Image.open(uploaded_sig).convert("RGBA")
                    img.thumbnail((320, 120))
                    buf = BytesIO()
                    img.save(buf, format="PNG")
                    sig_b64_ready = base64.b64encode(buf.getvalue()).decode("utf-8")
                    st.image(buf.getvalue(), caption="預覽即將嵌入調代課單的手寫簽名", width=220)

            if st.button(f"✅ 確認同意並送出簽署（{target_teacher or '預設簽署'}）", key=f"sig_submit_{row_idx}", type="primary"):
                if not sig_b64_ready:
                    st.warning("⚠️ 請先確認簽署人姓名或上傳簽名圖片後，再按送出！")
                else:
                    with st.spinner("正在寫入 Google 試算表，請稍候..."):
                        try:
                            now_str = datetime.now(TW_TZ).strftime("%Y/%m/%d %H:%M")
                            ws = get_swap_worksheet()
                            ws.update_cell(row_idx, 18, "已簽署")
                            ws.update_cell(row_idx, 19, now_str)
                            ws.update_cell(row_idx, 20, sig_b64_ready)
                            load_swap_records.clear()
                            st.success("🎉 簽署完成！感謝您的協助。（可關閉此分頁）")
                            st.balloons()
                        except Exception as e:
                            st.error(f"❌ 寫入 Google 試算表失敗：{e}")

    st.markdown(
        """
        <div class='footer-warning'>
            ⚠️ 本系統由衛生組基於資訊興趣開發，方便同仁輔助使用，非教學組官方系統。<br>
            <span style='font-size:0.92em;font-weight:500;'>
                正式調代課規定與最終課務仍以教學組公告及核准為準。
            </span>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.stop()


# ---------- 初始化 Session State ----------
if "swap_cart" not in st.session_state:
    st.session_state.swap_cart = []
if "swap_alert" not in st.session_state:
    st.session_state.swap_alert = None
if "selected_orig_lbl" not in st.session_state:
    st.session_state.selected_orig_lbl = "請選擇"
if "last_teacher_a" not in st.session_state:
    st.session_state.last_teacher_a = "請選擇"
if "last_created_id" not in st.session_state:
    st.session_state.last_created_id = ""

# ---------- 置頂滿版標題橫幅與科技風霓虹電子鐘 ----------
now_tw = datetime.now(TW_TZ)
st.markdown(
    """
    <div class="hero-banner">
        <div>
            <div class="hero-title">📅 臺中市立大甲高中 115-1 課表查詢與調代課系統</div>
            <div class="hero-sub">個人與班級課表檢視｜調代課單自動排序與產出（支援線上簽署＋防誤簽保護）</div>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

components.html(
    """
    <style>
        @import url('https://fonts.googleapis.com/css2?family=Orbitron:wght@600;800&display=swap');
        body { margin: 0; padding: 2px 0; background: transparent; }
        .clock-wrap {
            display: inline-flex;
            align-items: center;
            gap: 14px;
            background: linear-gradient(135deg, #0b132b 0%, #1c2541 55%, #0f3460 100%);
            border: 1.5px solid rgba(56, 189, 248, 0.55);
            box-shadow: 0 0 16px rgba(56, 189, 248, 0.28), inset 0 0 10px rgba(14, 165, 233, 0.15);
            border-radius: 12px;
            padding: 10px 18px;
            font-family: 'Microsoft JhengHei', sans-serif;
            max-width: 100%;
            box-sizing: border-box;
        }
        .pulse-dot {
            width: 10px;
            height: 10px;
            border-radius: 50%;
            background: #22d3ee;
            box-shadow: 0 0 10px #22d3ee, 0 0 20px #06b6d4;
            animation: pulse 1.2s infinite ease-in-out;
            flex-shrink: 0;
        }
        @keyframes pulse {
            0%, 100% { transform: scale(1); opacity: 1; }
            50% { transform: scale(1.35); opacity: 0.45; }
        }
        .date-box {
            color: #cbd5e1;
            font-size: 13.5px;
            font-weight: 700;
            letter-spacing: 0.8px;
            border-right: 1px solid rgba(148, 163, 184, 0.35);
            padding-right: 14px;
            line-height: 1.3;
        }
        .date-tag {
            color: #38bdf8;
            font-size: 11px;
            letter-spacing: 1.5px;
            font-weight: 800;
        }
        .time-box {
            display: flex;
            align-items: baseline;
            gap: 4px;
            font-family: 'Orbitron', 'Courier New', monospace;
            color: #e0f2fe;
            text-shadow: 0 0 8px rgba(56, 189, 248, 0.85), 0 0 18px rgba(14, 165, 233, 0.55);
        }
        .hm {
            font-size: 24px;
            font-weight: 800;
            letter-spacing: 2px;
        }
        .sec {
            font-size: 14px;
            font-weight: 600;
            color: #38bdf8;
            background: rgba(56, 189, 248, 0.14);
            border: 1px solid rgba(56, 189, 248, 0.4);
            border-radius: 5px;
            padding: 1px 6px;
            margin-left: 2px;
        }
    </style>
    <div class="clock-wrap">
        <div class="pulse-dot"></div>
        <div class="date-box">
            <div class="date-tag">LIVE · TAIPEI</div>
            <div id="c-date">----/--/--</div>
        </div>
        <div class="time-box">
            <span class="hm" id="c-hm">--:--</span>
            <span class="sec" id="c-sec">--</span>
        </div>
    </div>
    <script>
    function updateClock() {
        const now = new Date();
        const dateFmt = new Intl.DateTimeFormat('zh-TW', {
            timeZone: 'Asia/Taipei',
            year: 'numeric', month: '2-digit', day: '2-digit', weekday: 'short'
        }).format(now);
        const timeParts = new Intl.DateTimeFormat('en-GB', {
            timeZone: 'Asia/Taipei',
            hour: '2-digit', minute: '2-digit', second: '2-digit', hour12: false
        }).formatToParts(now);
        const get = t => timeParts.find(p => p.type === t).value;
        document.getElementById('c-date').innerText = dateFmt;
        document.getElementById('c-hm').innerText = get('hour') + ':' + get('minute');
        document.getElementById('c-sec').innerText = get('second');
    }
    updateClock();
    setInterval(updateClock, 1000);
    </script>
    """,
    height=68,
)

has_dept = "科別" in df_total.columns
if has_dept:
    valid_depts = [
        d for d in df_total["科別"].unique()
        if d and ("PDF" not in d.upper()) and ("補齊" not in d)
    ]
    dept_list = ["全部科別"] + sorted(valid_depts)
else:
    dept_list = ["全部科別"]

class_list = sorted([c for c in df_total["班級名稱"].unique() if c])


def get_teachers_by_dept(df, selected_dept):
    sub = df[df["科別"] == selected_dept] if (has_dept and selected_dept != "全部科別") else df
    return ["請選擇"] + sorted([t for t in sub["教師姓名"].unique() if t and t != "(無指定教師/跑班)"])


def find_teacher_lessons(df, teacher, day, period):
    return df[(df["教師姓名"] == teacher) & (df["星期"] == day) & (df["節次"] == period)]


def is_orig_in_cart(orig_d: date, orig_day_c: str, orig_p: str) -> bool:
    for existing in st.session_state.swap_cart:
        if (
            existing["orig_date"] == orig_d
            and existing["orig_day"] == orig_day_c
            and existing["orig_period"] == orig_p
        ):
            return True
    return False


def is_tgt_in_cart(tgt_d: date, tgt_day_c: str, tgt_p: str) -> bool:
    for existing in st.session_state.swap_cart:
        if (
            existing["tgt_date"] == tgt_d
            and existing["tgt_day"] == tgt_day_c
            and existing["tgt_period"] == tgt_p
        ):
            return True
    return False


def try_add_swap(item: dict):
    if is_orig_in_cart(item["orig_date"], item["orig_day"], item["orig_period"]):
        st.session_state.swap_alert = (
            "error",
            f"❌ 無法重複新增：{item['orig_date'].month}/{item['orig_date'].day} "
            f"星期{item['orig_day']} {item['orig_period']} 已經在調代課清單中！",
        )
        return False

    if is_tgt_in_cart(item["tgt_date"], item["tgt_day"], item["tgt_period"]):
        st.session_state.swap_alert = (
            "warning",
            f"⚠️ 重複選擇相同時間！您要調入的 {item['tgt_date'].month}/{item['tgt_date'].day} "
            f"星期{item['tgt_day']} {item['tgt_period']} 已經被選過了，請變更其他時間！",
        )
        return False

    st.session_state.swap_cart.append(item)
    st.session_state.swap_cart = sort_swap_items(st.session_state.swap_cart)
    st.session_state.selected_orig_lbl = "請選擇"

    orig_past = is_lesson_in_past(item["orig_date"], item["orig_period"])
    tgt_past = is_lesson_in_past(item["tgt_date"], item["tgt_period"])
    past_note = ""
    if orig_past or tgt_past:
        past_note = " ⏰ **警告：您選擇了早於當下時間的課程！**"

    if (item["orig_period"] == "第八節") != (item["tgt_period"] == "第八節"):
        extra_msg = "（強行調課，Word 單將維持不勾選）" if item.get("force_swap", False) else ""
        st.session_state.swap_alert = (
            "warning",
            f"⚠️ 鐘點費不同，請注意！已將 星期{item['orig_day']} {item['orig_period']} "
            f"與 {item['tgt_date'].month}/{item['tgt_date'].day} 星期{item['tgt_day']} {item['tgt_period']} 加入清單並自動依日期排序。{extra_msg}{past_note}",
        )
    elif item.get("force_swap", False):
        st.session_state.swap_alert = (
            "warning",
            f"⚠️ 已強行加入：{item['tgt_date'].month}/{item['tgt_date'].day} 星期{item['tgt_day']} {item['tgt_period']}（{item['tgt_subject'] or '無排課'}），"
            f"Word 單上將維持不勾選調課／代課。{past_note}",
        )
    elif orig_past or tgt_past:
        st.session_state.swap_alert = (
            "warning",
            f"⏰ **警告：您選擇了早於當下時間的課程！** 已加入調課：{item['tgt_date'].month}/{item['tgt_date'].day} 星期{item['tgt_day']} {item['tgt_period']}（{item['tgt_subject']}），請確認是否為補填單據。",
        )
    else:
        st.session_state.swap_alert = (
            "success",
            f"✅ 已加入調課：{item['tgt_date'].month}/{item['tgt_date'].day} 星期{item['tgt_day']} {item['tgt_period']}（{item['tgt_subject']}）！（已自動依日期排序）",
        )
    return True


def render_noon_line():
    st.markdown(
        "<div class='noon-divider'><span class='noon-label'>午休時間</span></div>",
        unsafe_allow_html=True,
    )


# ---------- 跳出式視窗：選擇對調／代課課程 ----------
@st.dialog("🔄 選擇對調／代課課程", width="large")
def show_swap_dialog(df_all, teacher_a, orig_row, orig_date, tgt_week_date):
    orig_day = orig_row["星期"]
    orig_period = orig_row["節次"]
    orig_class = orig_row["班級名稱"]
    orig_subject = orig_row["科目"]
    actual_orig_date = calc_date_in_week(orig_date, orig_day)

    if is_lesson_in_past(actual_orig_date, orig_period):
        st.warning(
            f"⏰ **時間警告**：原課程（{actual_orig_date.month}/{actual_orig_date.day} 星期{orig_day} {orig_period}）**早於當下時間**，請確認是否要辦理補調課／補代課。"
        )

    if is_wed_afternoon_banned(orig_day, orig_period):
        st.warning(
            f"⛔ 注意：原課程（星期三 {orig_period}）屬於**禮拜三下午第 6、7 節禁調時段**，如仍需調整請使用下方「強行調課」按鈕。"
        )

    st.markdown(
        f"#### 班級：**{orig_class}** ｜ 原課程：**{actual_orig_date.month}/{actual_orig_date.day} (星期{orig_day}) {orig_period} {orig_subject}**"
    )

    dc1, dc2 = st.columns([1.6, 2.4])
    with dc1:
        dlg_tgt_week = st.date_input(
            "📅 選擇要對調的目標週（可跨週）",
            value=tgt_week_date,
            key=f"dlg_week_{orig_class}_{orig_day}_{orig_period}",
        )
    with dc2:
        st.caption(
            "🔵 原課程 🟢 可調課 🟡 第八節鐘點費不同 🚫 本人已有課（禁止調） 🔴 對方衝堂（可強行） ⬜ 無排課（可強行） ⛔ 週三 6、7 節禁調 ⏰ 早於當下時間"
        )

    df_cls = df_all[df_all["班級名稱"] == orig_class]

    hdr_cols = st.columns([0.85] + [2] * 5)
    hdr_cols[0].markdown("**節次**")
    for di, d in enumerate(DAYS):
        d_date = calc_date_in_week(dlg_tgt_week, d)
        hdr_cols[di + 1].markdown(
            f"<div style='text-align:center;font-weight:700;'>星期{d}<br><span style='font-weight:400;color:#57606a;'>({d_date.month}/{d_date.day})</span></div>",
            unsafe_allow_html=True,
        )

    for p in PERIODS:
        if p == "第五節":
            render_noon_line()
        row_cols = st.columns([0.85] + [2] * 5)
        row_cols[0].markdown(
            f"<div style='padding-top:24px;font-weight:700;text-align:center;'>{p}</div>",
            unsafe_allow_html=True,
        )
        for di, d in enumerate(DAYS):
            cell_tgt_date = calc_date_in_week(dlg_tgt_week, d)
            cell_df = df_cls[(df_cls["星期"] == d) & (df_cls["節次"] == p)]
            diff_p8 = (orig_period == "第八節") != (p == "第八節")
            wed_banned = is_wed_afternoon_banned(d, p) or is_wed_afternoon_banned(orig_day, orig_period)
            tgt_dup = is_tgt_in_cart(cell_tgt_date, d, p)
            cell_past = is_lesson_in_past(cell_tgt_date, p)
            past_badge_html = "<div class='tt-badge' style='color:#cf222e;'>⏰ 已過當下時間</div>" if cell_past else ""
            a_busy = len(find_teacher_lessons(df_all, teacher_a, d, p)) > 0

            with row_cols[di + 1]:
                if len(cell_df) == 0:
                    if a_busy:
                        st.markdown(
                            f"<div class='tt-card tt-red'><div class='tt-meta'>無排課</div>"
                            f"<div class='tt-badge'>🚫 {teacher_a}該節已有課，不可調</div>{past_badge_html}</div>",
                            unsafe_allow_html=True,
                        )
                    else:
                        if wed_banned:
                            dup_note = "｜已選過此時間" if tgt_dup else ""
                            st.markdown(
                                f"<div class='tt-card tt-banned'><div class='tt-meta'>無排課</div><div class='tt-badge'>⛔ 週三下午禁調{dup_note}</div>{past_badge_html}</div>",
                                unsafe_allow_html=True,
                            )
                            btn_lbl, key_pfx = "強行調課", "dlg_empty_ban"
                        else:
                            p8_badge = "<div class='tt-badge' style='color:#9a6700;'>⚠️ 鐘點費不同</div>" if diff_p8 else ""
                            dup_badge = "<div class='tt-badge' style='color:#cf222e;'>⚠️ 已選過此時間</div>" if tgt_dup else ""
                            st.markdown(
                                f"<div class='tt-card tt-empty'><div class='tt-meta'>無排課</div>{p8_badge}{dup_badge}{past_badge_html}</div>",
                                unsafe_allow_html=True,
                            )
                            btn_lbl, key_pfx = "強行選這節", "dlg_empty"

                        if not tgt_dup:
                            if st.button(btn_lbl, key=f"{key_pfx}_{orig_class}_{d}_{p}_{cell_tgt_date}", use_container_width=True):
                                try_add_swap({
                                    "swap_type": "強行", "force_swap": True,
                                    "orig_date": actual_orig_date, "orig_day": orig_day, "orig_period": orig_period,
                                    "orig_class": orig_class, "orig_subject": orig_subject,
                                    "tgt_date": cell_tgt_date, "tgt_day": d, "tgt_period": p,
                                    "tgt_class": orig_class, "tgt_subject": "空堂強行調課",
                                    "tgt_teacher": "",
                                })
                                st.rerun()
                else:
                    is_orig = (cell_tgt_date == actual_orig_date and p == orig_period)

                    if is_orig:
                        st.markdown(
                            f"<div class='tt-card tt-blue'><div class='tt-subj'>{orig_subject}</div><div class='tt-meta'>{teacher_a}</div><div class='tt-badge'>■ 原課程</div>{past_badge_html}</div>",
                            unsafe_allow_html=True,
                        )
                    else:
                        r = cell_df.iloc[0]
                        subj, other_t = r["科目"], r["教師姓名"]
                        if a_busy:
                            dup_note = "｜已選過此時間" if tgt_dup else ""
                            st.markdown(
                                f"<div class='tt-card tt-red'><div class='tt-subj'>{subj}</div>"
                                f"<div class='tt-meta'>{other_t}</div>"
                                f"<div class='tt-badge'>🚫 {teacher_a}該節已有課，不可調{dup_note}</div>{past_badge_html}</div>",
                                unsafe_allow_html=True,
                            )
                        elif wed_banned:
                            dup_note = "｜已選過此時間" if tgt_dup else ""
                            st.markdown(
                                f"<div class='tt-card tt-banned'><div class='tt-subj'>{subj}</div><div class='tt-meta'>{other_t}</div><div class='tt-badge'>⛔ 週三下午禁調{dup_note}</div>{past_badge_html}</div>",
                                unsafe_allow_html=True,
                            )
                            if not tgt_dup:
                                if st.button("強行調課", key=f"dlg_ban_{orig_class}_{d}_{p}_{other_t}_{cell_tgt_date}", use_container_width=True):
                                    try_add_swap({
                                        "swap_type": "強行", "force_swap": True,
                                        "orig_date": actual_orig_date, "orig_day": orig_day, "orig_period": orig_period,
                                        "orig_class": orig_class, "orig_subject": orig_subject,
                                        "tgt_date": cell_tgt_date, "tgt_day": d, "tgt_period": p,
                                        "tgt_class": orig_class, "tgt_subject": subj,
                                        "tgt_teacher": other_t,
                                    })
                                    st.rerun()
                        else:
                            b_busy = len(find_teacher_lessons(df_all, other_t, orig_day, orig_period)) > 0
                            dup_note = "｜已選過此時間" if tgt_dup else ""
                            if b_busy:
                                p8_tag = "｜鐘點費不同" if diff_p8 else ""
                                st.markdown(
                                    f"<div class='tt-card tt-red'><div class='tt-subj'>{subj}</div><div class='tt-meta'>{other_t}</div><div class='tt-badge'>✕ {other_t}原時段有課{p8_tag}{dup_note}</div>{past_badge_html}</div>",
                                    unsafe_allow_html=True,
                                )
                                btn_lbl, swap_t, is_force = "強行調課", "強行", True
                            elif diff_p8:
                                st.markdown(
                                    f"<div class='tt-card tt-warn'><div class='tt-subj'>{subj}</div><div class='tt-meta'>{other_t}</div><div class='tt-badge'>⚠️ 鐘點費不同{dup_note}</div>{past_badge_html}</div>",
                                    unsafe_allow_html=True,
                                )
                                btn_lbl, swap_t, is_force = "仍選這節", "調課", False
                            elif cell_past:
                                st.markdown(
                                    f"<div class='tt-card tt-warn'><div class='tt-subj'>{subj}</div><div class='tt-meta'>{other_t}</div><div class='tt-badge'>⏰ 已過當下時間{dup_note}</div></div>",
                                    unsafe_allow_html=True,
                                )
                                btn_lbl, swap_t, is_force = "仍選這節", "調課", False
                            else:
                                st.markdown(
                                    f"<div class='tt-card tt-green'><div class='tt-subj'>{subj}</div><div class='tt-meta'>{other_t}</div><div class='tt-badge'>✅ 可調課{dup_note}</div></div>",
                                    unsafe_allow_html=True,
                                )
                                btn_lbl, swap_t, is_force = "選這節", "調課", False

                            if not tgt_dup:
                                if st.button(btn_lbl, key=f"dlg_pick_{orig_class}_{d}_{p}_{other_t}_{cell_tgt_date}", use_container_width=True):
                                    try_add_swap({
                                        "swap_type": swap_t, "force_swap": is_force,
                                        "orig_date": actual_orig_date, "orig_day": orig_day, "orig_period": orig_period,
                                        "orig_class": orig_class, "orig_subject": orig_subject,
                                        "tgt_date": cell_tgt_date, "tgt_day": d, "tgt_period": p,
                                        "tgt_class": orig_class, "tgt_subject": subj,
                                        "tgt_teacher": other_t,
                                    })
                                    st.rerun()


# ---------- 三大功能頁籤 ----------
tab_swap, tab_teacher, tab_class = st.tabs([
    "🔄 調代課查詢及出單",
    "👨‍🏫 各科教師課表查詢",
    "🏫 各班級課表查詢",
])

# ==================== 分頁 1：調代課查詢及出單 ====================
with tab_swap:
    if st.session_state.swap_alert:
        level, msg = st.session_state.swap_alert
        if level == "error":
            st.error(msg)
        elif level == "warning":
            st.warning(msg)
        else:
            st.success(msg)
        st.session_state.swap_alert = None

    c_top1, c_top2, c_top3, c_top4 = st.columns([1.2, 1.3, 1.2, 1.3])
    with c_top1:
        dept_a = st.selectbox("科別篩選", dept_list, index=0, key="swap_dept_a")
    teachers_a = get_teachers_by_dept(df_total, dept_a)
    with c_top2:
        teacher_a = st.selectbox("請假教師（原教師）", teachers_a, index=0, key="swap_teacher_a")
    with c_top3:
        orig_date = st.date_input("原課程所在週日期", value=now_tw.date(), key="swap_orig_date")
    with c_top4:
        tgt_week_date = st.date_input("目標調課預設週（彈窗內亦可切換）", value=now_tw.date(), key="swap_tgt_week_date")

    if teacher_a != st.session_state.last_teacher_a:
        st.session_state.last_teacher_a = teacher_a
        st.session_state.selected_orig_lbl = "請選擇"

    if teacher_a == "請選擇":
        st.info("👆 請先在上方選擇「請假教師（原教師）」。")
    else:
        render_teacher_summary(df_total, teacher_a)

        df_a_all = df_total[df_total["教師姓名"] == teacher_a].copy()
        df_a_all["_day_ord"] = df_a_all["星期"].map(DAY_TO_NUM).fillna(99)
        df_a_all["_period_ord"] = df_a_all["節次"].map(PERIOD_TO_NUM).fillna(99)
        df_a_all = df_a_all.sort_values(by=["_day_ord", "_period_ord"])

        lesson_options = ["請選擇"]
        lesson_map = {}
        for _, row in df_a_all.iterrows():
            lbl = f"星期{row['星期']} {row['節次']}｜{row['班級名稱']} {row['科目']}"
            if lbl not in lesson_map:
                lesson_options.append(lbl)
                lesson_map[lbl] = row

        if len(lesson_options) == 1:
            st.info(f"目前查無「{teacher_a}」的排課資料。")
        else:
            if st.session_state.selected_orig_lbl not in lesson_options:
                st.session_state.selected_orig_lbl = "請選擇"

            sel_idx = lesson_options.index(st.session_state.selected_orig_lbl)
            picked_lbl = st.selectbox(
                "步驟 1：選擇要請假／調出的原課程（可從下拉選單選，或直接點下方課表按鈕）：",
                lesson_options,
                index=sel_idx,
            )
            if picked_lbl != "請選擇" and picked_lbl != st.session_state.selected_orig_lbl:
                st.session_state.selected_orig_lbl = "請選擇"
                show_swap_dialog(df_total, teacher_a, lesson_map[picked_lbl], orig_date, tgt_week_date)

            st.markdown(f"#### 🗓️ **{teacher_a}** 老師 個人週課表（點選按鈕會跳出對調課視窗）")
            st.caption("🟣 紫色：已加入清單 ⛔ 灰色：週三下午 6、7 節禁調 ⏰ 早於當下時間（點擊會跳出警告）")

            view_mode = st.radio(
                "課表檢視模式",
                ["💻 電腦橫式（週一～週五）", "📱 手機直式（週一 1～8 節依序排列）"],
                horizontal=True,
                key="swap_view_mode",
            )

            if "手機直式" in view_mode:
                for d in DAYS:
                    d_date = calc_date_in_week(orig_date, d)
                    st.markdown(f"##### 📅 星期{d}（{d_date.month}/{d_date.day}）")
                    for p in PERIODS:
                        if p == "第五節":
                            render_noon_line()
                        cell_df = df_a_all[(df_a_all["星期"] == d) & (df_a_all["節次"] == p)]
                        if len(cell_df) == 0:
                            st.markdown(
                                f"<div class='tt-card tt-empty' style='min-height:56px;'>"
                                f"<div class='tt-meta'><b>{p}</b>｜無排課</div></div>",
                                unsafe_allow_html=True,
                            )
                        else:
                            rw = cell_df.iloc[0]
                            already_added = is_orig_in_cart(d_date, d, p)
                            wed_ban = is_wed_afternoon_banned(d, p)
                            orig_past = is_lesson_in_past(d_date, p)
                            past_tag = " ｜ ⏰ 已過期" if orig_past else ""
                            if already_added:
                                st.markdown(
                                    f"<div class='tt-card tt-done' style='min-height:66px;'>"
                                    f"<div class='tt-subj'>{p}｜{rw['科目']}</div>"
                                    f"<div class='tt-meta'>{rw['班級名稱']}｜{rw['教室/備註']}｜✔ 已加入清單</div></div>",
                                    unsafe_allow_html=True,
                                )
                            elif wed_ban:
                                st.markdown(
                                    f"<div class='tt-card tt-banned' style='min-height:66px;'>"
                                    f"<div class='tt-subj'>{p}｜{rw['科目']}</div>"
                                    f"<div class='tt-meta'>{rw['班級名稱']}｜{rw['教室/備註']}｜⛔ 週三下午禁調{past_tag}</div></div>",
                                    unsafe_allow_html=True,
                                )
                                if st.button(f"強行選 {p} 請假", key=f"m_pick_orig_ban_{teacher_a}_{d}_{p}_{rw['班級名稱']}", use_container_width=True):
                                    show_swap_dialog(df_total, teacher_a, rw, orig_date, tgt_week_date)
                            else:
                                st.markdown(
                                    f"<div class='tt-card tt-normal' style='min-height:66px;'>"
                                    f"<div class='tt-subj'>{p}｜{rw['科目']}</div>"
                                    f"<div class='tt-meta'>{rw['班級名稱']}｜{rw['教室/備註']}{past_tag}</div></div>",
                                    unsafe_allow_html=True,
                                )
                                if st.button(f"選 {p} 請假", key=f"m_pick_orig_{teacher_a}_{d}_{p}_{rw['班級名稱']}", use_container_width=True):
                                    show_swap_dialog(df_total, teacher_a, rw, orig_date, tgt_week_date)
            else:
                hdr_orig = st.columns([0.85] + [2] * 5)
                hdr_orig[0].markdown("**節次**")
                for di, d in enumerate(DAYS):
                    d_date = calc_date_in_week(orig_date, d)
                    hdr_orig[di + 1].markdown(
                        f"<div style='text-align:center;font-weight:700;'>星期{d}<br><span style='font-weight:400;color:#57606a;'>({d_date.month}/{d_date.day})</span></div>",
                        unsafe_allow_html=True,
                    )

                for p in PERIODS:
                    if p == "第五節":
                        render_noon_line()
                    row_orig = st.columns([0.85] + [2] * 5)
                    row_orig[0].markdown(
                        f"<div style='padding-top:28px;font-weight:700;text-align:center;'>{p}</div>",
                        unsafe_allow_html=True,
                    )
                    for di, d in enumerate(DAYS):
                        d_date = calc_date_in_week(orig_date, d)
                        cell_df = df_a_all[(df_a_all["星期"] == d) & (df_a_all["節次"] == p)]
                        with row_orig[di + 1]:
                            if len(cell_df) == 0:
                                st.markdown("<div class='tt-card tt-empty'><div class='tt-meta'>無排課</div></div>", unsafe_allow_html=True)
                            else:
                                rw = cell_df.iloc[0]
                                already_added = is_orig_in_cart(d_date, d, p)
                                wed_ban = is_wed_afternoon_banned(d, p)
                                orig_past = is_lesson_in_past(d_date, p)
                                past_tag = "<div class='tt-badge' style='color:#cf222e;'>⏰ 已過期</div>" if orig_past else ""

                                if already_added:
                                    st.markdown(
                                        f"<div class='tt-card tt-done'><div class='tt-subj'>{rw['科目']}</div>"
                                        f"<div class='tt-meta'>{rw['班級名稱']}｜{rw['教室/備註']}</div>"
                                        f"<div class='tt-badge'>✔ 已加入清單</div></div>",
                                        unsafe_allow_html=True,
                                    )
                                elif wed_ban:
                                    st.markdown(
                                        f"<div class='tt-card tt-banned'><div class='tt-subj'>{rw['科目']}</div>"
                                        f"<div class='tt-meta'>{rw['班級名稱']}｜{rw['教室/備註']}</div>"
                                        f"<div class='tt-badge'>⛔ 週三下午禁調</div>{past_tag}</div>",
                                        unsafe_allow_html=True,
                                    )
                                    if st.button("強行選這節請假", key=f"pick_orig_ban_{teacher_a}_{d}_{p}_{rw['班級名稱']}", use_container_width=True):
                                        show_swap_dialog(df_total, teacher_a, rw, orig_date, tgt_week_date)
                                else:
                                    st.markdown(
                                        f"<div class='tt-card tt-normal'><div class='tt-subj'>{rw['科目']}</div>"
                                        f"<div class='tt-meta'>{rw['班級名稱']}｜{rw['教室/備註']}</div>{past_tag}</div>",
                                        unsafe_allow_html=True,
                                    )
                                    if st.button("選這節請假", key=f"pick_orig_{teacher_a}_{d}_{p}_{rw['班級名稱']}", use_container_width=True):
                                        show_swap_dialog(df_total, teacher_a, rw, orig_date, tgt_week_date)

    # ---------- 待印清單：送出線上簽署、直接列印、Word 下載 ----------
    st.divider()
    st.subheader(f"📋 調代課單待印清單（目前共 {len(st.session_state.swap_cart)} 筆）")
    st.caption("📌 系統會自動依「原課程日期與節次」由小到大排序；每張單據固定 5 節，超過 5 節（如 6 節）將自動拆分為兩張。")

    fc1, fc2, fc3, fc4 = st.columns([1.2, 1.5, 1, 1])
    with fc1:
        default_name = "" if teacher_a == "請選擇" else teacher_a
        form_teacher = st.text_input("請假教師姓名", value=default_name)
    with fc2:
        leave_type = st.radio("假別", ["事假", "病假", "公假", "其他"], horizontal=True)
    with fc3:
        leave_start = st.date_input("請假起日", value=orig_date)
    with fc4:
        leave_end = st.date_input("請假迄日", value=orig_date)

    if st.session_state.swap_cart:
        st.session_state.swap_cart = sort_swap_items(st.session_state.swap_cart)
        for idx, item in enumerate(st.session_state.swap_cart):
            rc1, rc2 = st.columns([5.2, 0.8])
            is_force = item.get("force_swap", False)
            tag_text = "強行／未勾選" if is_force else item["swap_type"]
            tag_cls = "cart-tag-force" if is_force else "cart-tag-normal"
            tgt_t_str = f"（{item.get('tgt_teacher')}）" if item.get("tgt_teacher") else ""
            with rc1:
                st.markdown(
                    f"<div class='cart-card'>"
                    f"<b>{idx + 1}.</b> <span class='{tag_cls}'>{tag_text}</span>"
                    f"<b>原：</b>{item['orig_date'].month}/{item['orig_date'].day} ({item['orig_day']}) "
                    f"{item['orig_period']} {item['orig_class']} {item['orig_subject']} "
                    f"<b> ➔ 調/代：</b>{item['tgt_date'].month}/{item['tgt_date'].day} ({item['tgt_day']}) "
                    f"{item['tgt_period']} {item['tgt_class']} {item['tgt_subject']}{tgt_t_str}"
                    f"</div>",
                    unsafe_allow_html=True,
                )
            with rc2:
                st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
                if st.button("🗑️ 移除", key=f"del_{idx}", use_container_width=True):
                    st.session_state.swap_cart.pop(idx)
                    st.rerun()

        docx_buf = generate_swap_docx(
            form_teacher or "請假教師",
            leave_type,
            leave_start,
            leave_end,
            st.session_state.swap_cart,
            font_name=docx_font_choice,
        )
        docx_bytes = docx_buf.getvalue()
        docx_filename = f"{form_teacher or '教師'}_教師調代課單_{now_tw.strftime('%Y%m%d')}.docx"

        bc1, bc2, bc3, bc4 = st.columns([1.8, 1.8, 1.8, 1])
        with bc1:
            print_html = build_printable_html(
                form_teacher or "請假教師",
                leave_type,
                leave_start,
                leave_end,
                st.session_state.swap_cart,
                font_name=docx_font_choice,
            )
            components.html(print_html, height=56)
        with bc2:
            st.download_button(
                label=f"📄 下載 Word 單（{len(st.session_state.swap_cart)} 節）",
                data=docx_bytes,
                file_name=docx_filename,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                type="primary",
                use_container_width=True,
            )
        with bc3:
            if st.button("📤 送出線上簽署申請", use_container_width=True):
                try:
                    ws = get_swap_worksheet()
                    new_id = f"SWAP-{now_tw.strftime('%Y%m%d')}-{uuid.uuid4().hex[:4].upper()}"
                    now_str = now_tw.strftime("%Y/%m/%d %H:%M")
                    rows_to_add = []
                    for it in st.session_state.swap_cart:
                        rows_to_add.append([
                            new_id,
                            now_str,
                            form_teacher or "請假教師",
                            leave_type,
                            leave_start.strftime("%Y/%m/%d"),
                            leave_end.strftime("%Y/%m/%d"),
                            it["orig_date"].strftime("%Y/%m/%d"),
                            it["orig_day"],
                            it["orig_period"],
                            it["orig_class"],
                            it["orig_subject"],
                            it["tgt_date"].strftime("%Y/%m/%d"),
                            it["tgt_day"],
                            it["tgt_period"],
                            it["tgt_class"],
                            it["tgt_subject"],
                            it.get("tgt_teacher", ""),
                            "待簽署",
                            "",
                            "",
                        ])
                    ws.append_rows(rows_to_add)
                    load_swap_records.clear()
                    st.session_state.last_created_id = new_id
                    st.success(f"🎉 已建立線上簽署單！單號：`{new_id}`")
                except Exception as e:
                    st.error("寫入 Google 試算表失敗，請確認 Streamlit Secrets 與工作表名稱是否為「調代課紀錄」。")
                    st.code(str(e))
        with bc4:
            if st.button("🧹 清空", use_container_width=True):
                st.session_state.swap_cart = []
                st.rerun()

        if st.session_state.last_created_id:
            cid = st.session_state.last_created_id
            manual_base = app_base_url.rstrip("/")
            components.html(
                f"""
                <div style="
                    background: #eef6ff;
                    border: 1.5px solid #0969da;
                    border-radius: 10px;
                    padding: 12px 16px;
                    font-family: 'Microsoft JhengHei', sans-serif;
                ">
                    <div style="font-weight:700;color:#0550ae;margin-bottom:8px;">
                        🔗 專屬簽署連結已產生！（可直接複製傳給對方老師）
                    </div>
                    <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;">
                        <input id="share-url" type="text" readonly style="
                            flex: 1;
                            min-width: 240px;
                            padding: 8px 10px;
                            border: 1px solid #93c5fd;
                            border-radius: 6px;
                            font-size: 14px;
                            color: #1f2328;
                            background: #ffffff;
                        " />
                        <button id="copy-btn" onclick="copyShareUrl()" style="
                            background: #0969da;
                            color: #ffffff;
                            border: none;
                            padding: 9px 16px;
                            border-radius: 6px;
                            font-size: 14px;
                            font-weight: 700;
                            cursor: pointer;
                            white-space: nowrap;
                        ">📋 一鍵複製連結</button>
                    </div>
                </div>
                <script>
                    (function() {{
                        const manual = "{manual_base}";
                        let base = manual;
                        if (!base) {{
                            try {{
                                base = window.parent.location.origin;
                            }} catch (e) {{
                                base = window.location.origin;
                            }}
                        }}
                        const fullUrl = base + "/?id={cid}";
                        document.getElementById("share-url").value = fullUrl;
                    }})();

                    function copyShareUrl() {{
                        const input = document.getElementById("share-url");
                        const btn = document.getElementById("copy-btn");
                        navigator.clipboard.writeText(input.value).then(() => {{
                            btn.innerText = "✅ 已複製！";
                            btn.style.background = "#1a7f37";
                            setTimeout(() => {{
                                btn.innerText = "📋 一鍵複製連結";
                                btn.style.background = "#0969da";
                            }}, 2000);
                        }}).catch(() => {{
                            input.select();
                            document.execCommand("copy");
                            btn.innerText = "✅ 已複製！";
                        }});
                    }}
                </script>
                """,
                height=110,
            )
    else:
        st.info("請先選擇教師與課程，再點選上方課表按鈕加入調代課單清單。")

    # ---------- 查詢已送出單號進度 & 匯出含簽名 Word ----------
    st.divider()
    with st.expander("🔍 查詢線上簽署進度 ＆ 匯出已簽署 Word 調代課單"):
        qc1, qc2 = st.columns([3, 1])
        with qc1:
            search_id = st.text_input("輸入單號（例如 SWAP-20261223-A1B2）", value=st.session_state.last_created_id)
        with qc2:
            st.markdown("<div style='height:28px;'></div>", unsafe_allow_html=True)
            do_search = st.button("查詢進度", use_container_width=True)

        if do_search and search_id.strip():
            try:
                recs = load_swap_records()
                found = [r for r in recs if str(r.get("單號", "")).strip() == search_id.strip()]
                if not found:
                    st.warning("查無此單號紀錄。")
                else:
                    signed_items = []
                    for r in found:
                        st.markdown(
                            f"- **原課**：{r.get('原日期')} ({r.get('原星期')}) {r.get('原節次')} {r.get('原班級')} {r.get('原科目')} "
                            f"→ **對方**：{r.get('對方教師')}｜**狀態**：`{r.get('狀態')}` {r.get('簽署時間') or ''}"
                        )
                        od_parts = [int(x) for x in str(r.get("原日期", "")).split("/") if x.isdigit()]
                        td_parts = [int(x) for x in str(r.get("目標日期", "")).split("/") if x.isdigit()]
                        od = date(od_parts[0], od_parts[1], od_parts[2]) if len(od_parts) == 3 else now_tw.date()
                        td = date(td_parts[0], td_parts[1], td_parts[2]) if len(td_parts) == 3 else now_tw.date()
                        signed_items.append({
                            "swap_type": "調課",
                            "force_swap": False,
                            "orig_date": od,
                            "orig_day": str(r.get("原星期", "")),
                            "orig_period": str(r.get("原節次", "")),
                            "orig_class": str(r.get("原班級", "")),
                            "orig_subject": str(r.get("原科目", "")),
                            "tgt_date": td,
                            "tgt_day": str(r.get("目標星期", "")),
                            "tgt_period": str(r.get("目標節次", "")),
                            "tgt_class": str(r.get("目標班級", "")),
                            "tgt_subject": str(r.get("目標科目", "")),
                            "sig_b64": str(r.get("簽名圖Base64", "")),
                        })
                    first_r = found[0]
                    s_parts = [int(x) for x in str(first_r.get("起日", "")).split("/") if x.isdigit()]
                    e_parts = [int(x) for x in str(first_r.get("迄日", "")).split("/") if x.isdigit()]
                    s_dt = date(s_parts[0], s_parts[1], s_parts[2]) if len(s_parts) == 3 else now_tw.date()
                    e_dt = date(e_parts[0], e_parts[1], e_parts[2]) if len(e_parts) == 3 else now_tw.date()

                    signed_docx = generate_swap_docx(
                        str(first_r.get("請假教師", "請假教師")),
                        str(first_r.get("假別", "事假")),
                        s_dt,
                        e_dt,
                        signed_items,
                        font_name=docx_font_choice,
                    )
                    st.download_button(
                        label="📥 匯出含簽名之 Word 調代課單",
                        data=signed_docx.getvalue(),
                        file_name=f"{first_r.get('請假教師', '教師')}_{search_id.strip()}_已簽署.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        type="primary",
                    )
            except Exception as e:
                st.error("查詢失敗，請確認 Secrets 與試算表連線設定。")
                st.code(str(e))

# ==================== 分頁 2：各科教師課表查詢（RWD 左右滑動） ====================
with tab_teacher:
    st.subheader("👨‍🏫 各科教師課表查詢")
    tc1, tc2 = st.columns([1, 2])
    with tc1:
        q_dept = st.selectbox("篩選科別", dept_list, index=0, key="q_dept")
    q_teachers = get_teachers_by_dept(df_total, q_dept)
    with tc2:
        q_teacher = st.selectbox("選擇教師", q_teachers, index=0, key="q_teacher")

    if q_teacher == "請選擇":
        st.info("👆 請先選擇教師。")
    else:
        render_teacher_summary(df_total, q_teacher)
        df_qt = df_total[df_total["教師姓名"] == q_teacher]
        st.markdown(f"#### {q_teacher} 老師 週課表")
        st.caption("📱 手機或小螢幕可左右滑動檢視完整週課表。")
        st.markdown(
            render_responsive_timetable_html(df_qt, mode="teacher"),
            unsafe_allow_html=True,
        )

# ==================== 分頁 3：各班級課表查詢（RWD 左右滑動） ====================
with tab_class:
    st.subheader("🏫 各班級課表查詢")
    q_class = st.selectbox("選擇班級", class_list, index=0, key="q_class")
    df_qc = df_total[df_total["班級名稱"] == q_class]
    st.markdown(f"#### {q_class} 週課表")
    st.caption("📱 手機或小螢幕可左右滑動檢視完整週課表。")
    st.markdown(
        render_responsive_timetable_html(df_qc, mode="class"),
        unsafe_allow_html=True,
    )

# ---------- 頁面底部警語與創作者聯絡資訊 ----------
st.markdown(
    """
    <div class='footer-warning'>
        ⚠️ 調代課僅供參考，正式課務與規定仍依教學組為準。<br>
        <span style='font-size:0.92em;font-weight:500;'>
            💡 本系統由衛生組基於資訊興趣開發，方便同仁輔助使用，非教學組官方系統。
        </span>
    </div>
    <div class='footer-credit'>
        創作者：<strong>余鼎元</strong> ｜ 有問題可以跟我聯絡：<a href='mailto:t1112@djsh.tc.edu.tw'>t1112@djsh.tc.edu.tw</a>
    </div>
    """,
    unsafe_allow_html=True,
)
