from datetime import date, datetime, time, timedelta, timezone
from email.header import Header
from email.mime.text import MIMEText
import hashlib
import html
import smtplib
from io import BytesIO
import posixpath
import re
import xml.etree.ElementTree as ET
import zipfile
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt
from google.oauth2.service_account import Credentials
import gspread
import pandas as pd
import streamlit as st
import base64
import hmac
import secrets
import struct
import threading
import zlib
import streamlit.components.v1 as components

st.set_page_config(
    page_title="臺中市立大甲高中 115-1 課表查詢與調代課系統",
    page_icon="📅",
    layout="wide",
)

# ====== Google 雲端試算表設定 ======
SHEET_ID = "18oVgJOtDWjAAFq2uWc-y8qDnzvnmz_NH64piQFgiJus"
SHEET_GID = "1611919041"
LOG_SHEET_NAME = "下載紀錄"
CONFIG_SHEET_NAME = "系統設定"
ACCOUNT_SHEET_NAME = "人事帳號"
AUDIT_SHEET_NAME = "課表異動紀錄"
TEACHER_SWAP_LOG_SHEET = "調代課紀錄"
FEEDBACK_SHEET_NAME = "意見回饋"
NOTIFY_SHEET_NAME = "調課通知"
LOGIN_LOG_SHEET_NAME = "登入紀錄"
LOGIN_GUARD_SHEET_NAME = "登入鎖定"
PERM_SHEET_NAME = "權限設定"
PERM_HEADERS = ["角色", "設定類型", "項目", "啟用", "更新時間"]

LOG_HEADERS = [
    "時間", "動作", "教師姓名", "假別", "節數",
    "起日", "迄日", "調代課明細", "來源IP", "裝置/瀏覽器資訊",
]
ACCOUNT_HEADERS = ["帳號", "密碼", "姓名", "角色", "建立時間", "職稱", "電子郵件"]

# ====== 權限階層設定（最高權限 > 高權限 > 教學組 > 網管 > 一般） ======
ROLE_HIERARCHY = ["最高權限", "高權限", "教學組", "網管", "一般"]
ROLE_LEVELS = {
    "最高權限": 5,
    "高權限": 4,
    "教學組": 3,
    "網管": 2,
    "一般": 1,
}

LOGIN_ALERT_TAB_NAME = "📧 登入異常 Email 通知設定"

ROLE_ADMIN_TABS = {
    "最高權限": [
        "📤 課表上傳與分析",
        "🔐 登入紀錄",
        "📥 下載紀錄查詢",
        "✏️ 變更課程／授課老師",
        "📝 課表異動紀錄",
        "⚙️ 系統功能開關",
        LOGIN_ALERT_TAB_NAME,
        "👥 帳號管理",
        "💬 意見回饋",
    ],
    "高權限": [
        "📤 課表上傳與分析",
        "🔐 登入紀錄",
        "📥 下載紀錄查詢",
        "✏️ 變更課程／授課老師",
        "📝 課表異動紀錄",
        "⚙️ 系統功能開關",
        "👥 帳號管理",
        "💬 意見回饋",
    ],
    "教學組": [
        "📤 課表上傳與分析",
        "📥 下載紀錄查詢",
        "✏️ 變更課程／授課老師",
        "📝 課表異動紀錄",
        "💬 意見回饋",
    ],
    "網管": [
        "🔐 登入紀錄",
        "⚙️ 系統功能開關",
        LOGIN_ALERT_TAB_NAME,
        "👥 帳號管理",
        "💬 意見回饋",
    ],
    "一般": [],
}


def normalize_role(raw_role: str) -> str:
    """將舊角色名稱向下相容轉換為新版五階層名稱"""
    r = str(raw_role or "").strip()
    legacy_map = {
        "最高權限": "最高權限",
        "最高管理員": "最高權限",
        "高權限": "高權限",
        "教學組": "教學組",
        "課務編輯": "教學組",
        "人事": "教學組",
        "網管": "網管",
        "一般": "一般",
        "一般老師": "一般",
        "教師": "一般",
    }
    return legacy_map.get(r, "一般")


ALL_ADMIN_FEATURES = [
    "📤 課表上傳與分析",
    "🔐 登入紀錄",
    "📥 下載紀錄查詢",
    "✏️ 變更課程／授課老師",
    "📝 課表異動紀錄",
    "⚙️ 系統功能開關",
    LOGIN_ALERT_TAB_NAME,
    "👥 帳號管理",
    "💬 意見回饋",
]
PERM_CONFIG_TAB_NAME = "🛡️ 權限開關設定"
DOWNSTREAM_ROLES = ["高權限", "教學組", "網管", "一般"]
MAIN_HOME_PAGE = "🏠 主查詢畫面"

DEFAULT_MANAGEABLE_ROLES = {
    "最高權限": ["一般", "網管", "教學組", "高權限", "最高權限"],
    "高權限": ["一般", "網管", "教學組"],
    "教學組": [],
    "網管": ["一般"],
    "一般": [],
}


@st.cache_data(ttl=15)
def load_role_permissions() -> dict:
    """讀取『權限設定』工作表；若尚無工作表則回傳預設權限"""
    tab_perms = {r: list(ROLE_ADMIN_TABS.get(r, [])) for r in ROLE_HIERARCHY}
    manage_perms = {r: list(DEFAULT_MANAGEABLE_ROLES.get(r, [])) for r in ROLE_HIERARCHY}
    try:
        ws = get_gsheet_workbook().worksheet(PERM_SHEET_NAME)
        records = ws.get_all_records()
        parsed_tabs = {r: [] for r in DOWNSTREAM_ROLES}
        parsed_mgr = {r: [] for r in DOWNSTREAM_ROLES}
        seen_tab_role = set()
        seen_tab_items = {r: set() for r in DOWNSTREAM_ROLES}
        seen_mgr_role = set()

        for row in records:
            r_name = normalize_role(row.get("角色", ""))
            if r_name not in DOWNSTREAM_ROLES:
                continue
            cfg_type = str(row.get("設定類型", "")).strip()
            item = str(row.get("項目", "")).strip()
            enabled = str(row.get("啟用", "")).strip().upper() == "ON"

            if cfg_type == "後台功能":
                seen_tab_role.add(r_name)
                seen_tab_items[r_name].add(item)
                if enabled and item in ALL_ADMIN_FEATURES and item not in parsed_tabs[r_name]:
                    parsed_tabs[r_name].append(item)
            elif cfg_type == "可管理階層":
                seen_mgr_role.add(r_name)
                item_norm = normalize_role(item)
                if (
                    enabled
                    and item_norm in ROLE_LEVELS
                    and ROLE_LEVELS[item_norm] < ROLE_LEVELS[r_name]
                    and item_norm not in parsed_mgr[r_name]
                ):
                    parsed_mgr[r_name].append(item_norm)

        for r_name in DOWNSTREAM_ROLES:
            if r_name in seen_tab_role:
                effective_tabs = set(parsed_tabs[r_name])
                for feat in ALL_ADMIN_FEATURES:
                    if feat not in seen_tab_items[r_name] and feat in ROLE_ADMIN_TABS.get(r_name, []):
                        effective_tabs.add(feat)
                tab_perms[r_name] = [f for f in ALL_ADMIN_FEATURES if f in effective_tabs]
            if r_name in seen_mgr_role:
                manage_perms[r_name] = [
                    x for x in ["一般", "網管", "教學組", "高權限"]
                    if x in parsed_mgr[r_name] and ROLE_LEVELS[x] < ROLE_LEVELS[r_name]
                ]
    except Exception:
        pass

    # 最高權限永遠保留全部功能與全部階層，避免誤鎖自己
    tab_perms["最高權限"] = list(ALL_ADMIN_FEATURES)
    manage_perms["最高權限"] = list(DEFAULT_MANAGEABLE_ROLES["最高權限"])
    return {"tabs": tab_perms, "manage_roles": manage_perms}


def save_role_permissions(
    tab_matrix: dict,
    manage_matrix: dict,
    operator_user: str = None,
    operator_role: str = None,
):
    """儲存向下權限開關矩陣（後端強制僅限『最高權限』）"""
    op_u = _clean_text(
        operator_user if operator_user is not None else st.session_state.get("auth_user", "")
    )
    op_r = normalize_role(
        operator_role if operator_role is not None else st.session_state.get("auth_role", "一般")
    )
    if not op_u or op_r != "最高權限":
        raise PermissionError("僅「最高權限」可變更各階層的權限開關")

    now_str = datetime.now(TW_TZ).strftime("%Y/%m/%d %H:%M:%S")
    rows = [PERM_HEADERS]
    for r_name in DOWNSTREAM_ROLES:
        enabled_tabs = tab_matrix.get(r_name, [])
        for feat in ALL_ADMIN_FEATURES:
            rows.append([r_name, "後台功能", feat, "ON" if feat in enabled_tabs else "OFF", now_str])

        enabled_mgr = manage_matrix.get(r_name, [])
        for sub_r in ["一般", "網管", "教學組", "高權限"]:
            if ROLE_LEVELS[sub_r] < ROLE_LEVELS[r_name]:
                rows.append([r_name, "可管理階層", sub_r, "ON" if sub_r in enabled_mgr else "OFF", now_str])

    ws = get_or_create_worksheet(get_gsheet_workbook(), PERM_SHEET_NAME, PERM_HEADERS)
    ws.clear()
    ws.append_rows(rows, value_input_option="RAW")
    load_role_permissions.clear()


def get_manageable_roles(operator_role: str) -> list:
    """依『權限設定』動態回傳允許新增／指派／管理的階層清單"""
    norm = normalize_role(operator_role)
    return list(load_role_permissions()["manage_roles"].get(norm, []))


def is_sha256_hash(val: str) -> bool:
    """檢查字串是否已為 64 碼 SHA-256 十六進位雜湊"""
    return bool(re.fullmatch(r"[0-9a-fA-F]{64}", str(val or "").strip()))
TEACHER_SWAP_HEADERS = [
    "時間", "職編", "教師姓名", "動作", "假別", "節數",
    "請假起日", "請假迄日", "調代課明細", "來源IP", "裝置摘要", "完整裝置資訊",
]
FEEDBACK_HEADERS = ["時間", "教師姓名/帳號", "問題分類", "意見內容", "來源IP"]
NOTIFY_HEADERS = [
    "通知時間", "被通知教師職編", "被通知教師姓名",
    "申請教師", "原課程", "調入/對調課程", "類型", "狀態",
]
LOGIN_LOG_HEADERS = [
    "登入時間", "帳號/職編", "姓名", "角色", "狀態",
    "來源IP", "裝置摘要", "完整裝置資訊",
]
LOGIN_GUARD_HEADERS = [
    "鎖定鍵", "錯誤時間戳記", "鎖定階層", "鎖定截止時間", "需驗證碼", "更新時間",
]
LOGIN_FAIL_WINDOW_SEC = 300   # 5 分鐘計算視窗
LOGIN_LOCK_THRESHOLD = 3      # 錯誤達 3 次鎖定帳號並啟用驗證碼
LOGIN_ALERT_COOLDOWN_SEC = 300  # 同 IP 持續超過 3 次錯誤時，每隔 5 分鐘再告警一次，避免洗信
_EMAIL_SIMPLE_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")

# 閒置自動登出秒數（5 分鐘 = 300 秒）
IDLE_TIMEOUT_SECONDS = 300
# ====================================

PERIODS = [
    "第一節", "第二節", "第三節", "第四節",
    "第五節", "第六節", "第七節", "第八節",
]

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
    "第一節": "一", "第二節": "二", "第三節": "三", "第四節": "四",
    "第五節": "五", "第六節": "六", "第七節": "七", "第八節": "八",
}
TW_TZ = timezone(timedelta(hours=8))


# ---------- 彈窗固定淺色高對比樣式 ----------
def apply_dialog_theme_force():
    dbg = "#ffffff"
    dsurf = "#f8fafc"
    dtxt = "#111827"
    dplaceholder = "#64748b"
    dbdr = "#cbd5e1"
    scheme = "light"

    st.markdown(
        f"""
        <style>
        /* 彈窗外框與底色 */
        div[role="dialog"],
        div[role="dialog"] > div,
        div[data-testid="stDialog"],
        div[data-testid="stDialog"] > div,
        div[data-testid="stModal"],
        div[data-testid="stModal"] > div,
        dialog {{
            color-scheme: {scheme} !important;
            background-color: {dbg} !important;
            color: {dtxt} !important;
        }}
        /* 彈窗一般文字（排除按鈕、警告框、課表卡片、午休橫幅） */
        div[role="dialog"] h1, div[role="dialog"] h2, div[role="dialog"] h3,
        div[role="dialog"] h4, div[role="dialog"] h5,
        div[role="dialog"] p, div[role="dialog"] label,
        div[role="dialog"] small, div[role="dialog"] strong, div[role="dialog"] b,
        div[role="dialog"] div[data-testid="stWidgetLabel"],
        div[role="dialog"] div[data-testid="stWidgetLabel"] *,
        div[role="dialog"] div[data-testid="stDateInput"] label,
        div[role="dialog"] div[data-testid="stDateInput"] label *,
        div[role="dialog"] div[data-testid="stCaptionContainer"],
        div[role="dialog"] div[data-testid="stCaptionContainer"] *,
        div[role="dialog"] div[data-testid="stCheckbox"] label *,
        div[role="dialog"] div[data-testid="stMarkdownContainer"] p,
        div[role="dialog"] div[data-testid="stMarkdownContainer"] span,
        div[role="dialog"] div[data-testid="stMarkdownContainer"] div,
        div[role="dialog"] div[data-testid="stMarkdownContainer"] b,
        div[role="dialog"] div[data-testid="stMarkdownContainer"] strong {{
            color: {dtxt} !important;
            -webkit-text-fill-color: {dtxt} !important;
        }}
        /* 彈窗內次要按鈕（未選取的調課／代課、一般操作按鈕）強制高對比 */
        div[role="dialog"] button[data-testid="baseButton-secondary"],
        div[role="dialog"] button[kind="secondary"] {{
            background-color: {dsurf} !important;
            color: {dtxt} !important;
            border: 1.5px solid {dbdr} !important;
        }}
        div[role="dialog"] button[data-testid="baseButton-secondary"] *,
        div[role="dialog"] button[kind="secondary"] * {{
            color: {dtxt} !important;
            -webkit-text-fill-color: {dtxt} !important;
        }}
        /* 彈窗內主要按鈕（目前選取的調課／代課、確認按鈕）固定藍底白字 */
        div[role="dialog"] button[data-testid="baseButton-primary"],
        div[role="dialog"] button[kind="primary"] {{
            background-color: #0969da !important;
            border-color: #0969da !important;
            color: #ffffff !important;
        }}
        div[role="dialog"] button[data-testid="baseButton-primary"] *,
        div[role="dialog"] button[kind="primary"] * {{
            color: #ffffff !important;
            -webkit-text-fill-color: #ffffff !important;
        }}
        /* 右上角預設關閉 X 按鈕確保清晰可見 */
        div[role="dialog"] button[aria-label="Close"],
        div[role="dialog"] button[aria-label="Close"] svg {{
            color: {dtxt} !important;
            fill: {dtxt} !important;
            background: transparent !important;
            opacity: 1 !important;
        }}
        /* 輸入框與下拉選單 */
        div[role="dialog"] input,
        div[role="dialog"] textarea,
        div[role="dialog"] div[data-baseweb="input"],
        div[role="dialog"] div[data-baseweb="base-input"],
        div[role="dialog"] div[data-baseweb="select"] > div,
        div[role="dialog"] div[data-baseweb="select"] span {{
            background-color: {dsurf} !important;
            color: {dtxt} !important;
            -webkit-text-fill-color: {dtxt} !important;
            border-color: {dbdr} !important;
        }}
        div[role="dialog"] input::placeholder,
        div[role="dialog"] textarea::placeholder {{
            color: {dplaceholder} !important;
            -webkit-text-fill-color: {dplaceholder} !important;
            opacity: 1 !important;
        }}
        /* 提示框 (st.error / st.warning / st.success / st.info) 固定淺色高對比 */
        div[role="dialog"] div[data-testid="stAlert"] {{
            background-color: {dsurf} !important;
            border: 1.5px solid {dbdr} !important;
            border-radius: 8px !important;
        }}
        div[role="dialog"] div[data-testid="stAlert"] * {{
            color: {dtxt} !important;
            -webkit-text-fill-color: {dtxt} !important;
        }}
        /* 課表卡片：各狀態底色與高對比文字 */
        div[role="dialog"] .tt-card * {{ background-color: transparent !important; }}
        div[role="dialog"] .tt-green {{ background-color: #dafbe1 !important; border: 1.5px solid #2da44e !important; color: #116329 !important; }}
        div[role="dialog"] .tt-green * {{ color: #116329 !important; -webkit-text-fill-color: #116329 !important; }}
        div[role="dialog"] .tt-red {{ background-color: #ffebe9 !important; border: 1.5px solid #cf222e !important; color: #82071e !important; }}
        div[role="dialog"] .tt-red * {{ color: #82071e !important; -webkit-text-fill-color: #82071e !important; }}
        div[role="dialog"] .tt-blue {{ background-color: #ddf4ff !important; border: 2px solid #0969da !important; color: #0550ae !important; }}
        div[role="dialog"] .tt-blue * {{ color: #0550ae !important; -webkit-text-fill-color: #0550ae !important; }}
        div[role="dialog"] .tt-done {{ background-color: #fbefff !important; border: 1.5px solid #8250df !important; color: #512a97 !important; }}
        div[role="dialog"] .tt-done * {{ color: #512a97 !important; -webkit-text-fill-color: #512a97 !important; }}
        div[role="dialog"] .tt-warn {{ background-color: #fff8c5 !important; border: 1.5px solid #bf8700 !important; color: #7d4e00 !important; }}
        div[role="dialog"] .tt-warn * {{ color: #7d4e00 !important; -webkit-text-fill-color: #7d4e00 !important; }}
        div[role="dialog"] .tt-banned {{ background-color: #eaeef2 !important; border: 1.5px solid #6e7781 !important; color: #424a53 !important; }}
        div[role="dialog"] .tt-banned * {{ color: #424a53 !important; -webkit-text-fill-color: #424a53 !important; }}
        div[role="dialog"] .tt-empty {{ background-color: #f8fafc !important; border: 1.5px dashed #94a3b8 !important; color: #475569 !important; }}
        div[role="dialog"] .tt-empty * {{ color: #475569 !important; -webkit-text-fill-color: #475569 !important; }}
        /* 午休橫幅 */
        div[role="dialog"] .noon-divider {{
            width: 100% !important;
            background-color: #1f2328 !important;
            color: #ffffff !important;
            -webkit-text-fill-color: #ffffff !important;
            text-align: center !important;
            padding: 6px 0 !important;
            border-radius: 6px !important;
            letter-spacing: 6px !important;
            font-weight: 700 !important;
        }}
        </style>
        """,
        unsafe_allow_html=True,
    )


# ---------- 密碼雜湊與裝置解析輔助函數 ----------
def get_greeting_by_time(name: str, now_dt: datetime = None, title: str = "教師") -> str:
    if now_dt is None:
        now_dt = datetime.now(TW_TZ)
    h = now_dt.hour
    if 5 <= h < 10:
        greet = "早安"
        wish = "祝您今天教學順心、充滿活力！"
    elif 10 <= h < 16:
        greet = "午安"
        wish = "記得適時休息、補充水分喔！"
    else:
        greet = "晚安"
        wish = "今天辛苦了，早點休息喔！"
    clean_n = str(name or "").replace("\u3000", "").strip()
    clean_t = str(title or "").replace("\u3000", "").strip() or "教師"
    if clean_n and clean_n not in ("最高管理員", "最高權限"):
        display = f"{clean_n}{clean_t}"
    else:
        display = clean_n or clean_t
    return f"{greet}，{display}！{wish}"


def get_user_display_title(
    df_all: pd.DataFrame,
    user_code: str = "",
    user_name: str = "",
    account_title: str = "",
) -> str:
    """職稱優先順序：1. 帳號管理填寫的職稱  2. 總課表 D 欄  3. 空白顯示「教師」"""
    acc_t = _clean_text(account_title)
    if acc_t:
        return acc_t
    if df_all is not None and len(df_all) > 0 and len(df_all.columns) >= 4:
        col_d = df_all.columns[3]  # 總課表 D 欄（0-based index 3）
        sub = pd.DataFrame()
        clean_code = _clean_text(user_code)
        clean_name = _clean_text(user_name)
        if clean_code and "教師代碼" in df_all.columns:
            sub = df_all[df_all["教師代碼"].astype(str).str.strip().str.lower() == clean_code.lower()]
        if len(sub) == 0 and clean_name and "教師姓名" in df_all.columns:
            sub = df_all[df_all["教師姓名"].astype(str).str.strip() == clean_name]
        if len(sub) > 0:
            for val in sub[col_d].tolist():
                raw_d = _clean_text(val)
                if raw_d and raw_d.lower() not in ("nan", "none") and raw_d not in ("-", "—"):
                    return raw_d
    return "教師"


def hash_password(raw_pwd: str) -> str:
    clean_pwd = str(raw_pwd).replace("\u3000", "").strip()
    return hashlib.sha256(f"djsh_salt_{clean_pwd}".encode("utf-8")).hexdigest()


def parse_device_summary(ua: str) -> str:
    if not ua or ua == "未知":
        return "未知裝置"
    os_name = "其他系統"
    if "Windows" in ua:
        os_name = "Windows"
    elif "iPhone" in ua:
        os_name = "iPhone"
    elif "iPad" in ua:
        os_name = "iPad"
    elif "Android" in ua:
        os_name = "Android"
    elif "Mac OS" in ua or "Macintosh" in ua:
        os_name = "Mac"
    elif "Linux" in ua:
        os_name = "Linux"

    browser = "其他瀏覽器"
    if "Edg/" in ua:
        browser = "Edge"
    elif "Chrome/" in ua and "Safari/" in ua:
        browser = "Chrome"
    elif "Safari/" in ua and "Chrome/" not in ua:
        browser = "Safari"
    elif "Firefox/" in ua:
        browser = "Firefox"
    elif "Line/" in ua:
        browser = "LINE內建"

    return f"{os_name} / {browser}"


# ---------- 純 Python PNG 圖形驗證碼（免 Pillow） ----------
_CAPTCHA_FONT_5X7 = {
    "0": ["01110", "10001", "10011", "10101", "11001", "10001", "01110"],
    "1": ["00100", "01100", "00100", "00100", "00100", "00100", "01110"],
    "2": ["01110", "10001", "00001", "00110", "01000", "10000", "11111"],
    "3": ["11110", "00001", "00001", "01110", "00001", "00001", "11110"],
    "4": ["00010", "00110", "01010", "10010", "11111", "00010", "00010"],
    "5": ["11111", "10000", "11110", "00001", "00001", "10001", "01110"],
    "6": ["01110", "10000", "11110", "10001", "10001", "10001", "01110"],
    "7": ["11111", "00001", "00010", "00100", "01000", "01000", "01000"],
    "8": ["01110", "10001", "10001", "01110", "10001", "10001", "01110"],
    "9": ["01110", "10001", "10001", "01111", "00001", "00010", "01100"],
}


def generate_captcha_code(length: int = 5) -> str:
    return "".join(secrets.choice("0123456789") for _ in range(length))


def render_captcha_png_base64(code: str, width: int = 190, height: int = 62) -> str:
    rng = secrets.SystemRandom()
    pixels = [bytearray([244, 247, 252] * width) for _ in range(height)]

    def _set_px(x: int, y: int, r: int, g: int, b: int):
        if 0 <= x < width and 0 <= y < height:
            i = x * 3
            pixels[y][i], pixels[y][i + 1], pixels[y][i + 2] = r, g, b

    # 干擾線
    for _ in range(5):
        y0 = rng.randint(5, height - 6)
        slope = rng.uniform(-0.25, 0.25)
        col = (rng.randint(130, 195), rng.randint(145, 205), rng.randint(165, 220))
        for x in range(width):
            yy = int(y0 + slope * x)
            _set_px(x, yy, *col)
            _set_px(x, yy + 1, *col)

    # 繪製縮放與上下錯位的數字
    scale = 4
    step_x = (width - 24) // max(len(code), 1)
    for idx, ch in enumerate(code):
        glyph = _CAPTCHA_FONT_5X7.get(ch)
        if not glyph:
            continue
        bx = 14 + idx * step_x + rng.randint(-2, 3)
        by = 14 + rng.randint(-4, 7)
        col = (rng.randint(15, 70), rng.randint(35, 95), rng.randint(85, 160))
        for ry, row_str in enumerate(glyph):
            for rx, bit in enumerate(row_str):
                if bit == "1":
                    for dy in range(scale):
                        for dx in range(scale):
                            _set_px(bx + rx * scale + dx, by + ry * scale + dy, *col)

    # 隨機噪點
    for _ in range(180):
        _set_px(
            rng.randint(0, width - 1),
            rng.randint(0, height - 1),
            rng.randint(100, 190),
            rng.randint(110, 200),
            rng.randint(130, 215),
        )

    def _chunk(ctype: bytes, data: bytes) -> bytes:
        return (
            struct.pack("!I", len(data))
            + ctype
            + data
            + struct.pack("!I", zlib.crc32(ctype + data) & 0xFFFFFFFF)
        )

    raw = b"".join(b"\x00" + bytes(row) for row in pixels)
    ihdr = struct.pack("!IIBBBBB", width, height, 8, 2, 0, 0, 0)
    png = (
        b"\x89PNG\r\n\x1a\n"
        + _chunk(b"IHDR", ihdr)
        + _chunk(b"IDAT", zlib.compress(raw, 9))
        + _chunk(b"IEND", b"")
    )
    return base64.b64encode(png).decode("ascii")


def _verify_captcha(user_input: str, expected_code: str) -> bool:
    clean_in = _clean_text(user_input)
    clean_exp = _clean_text(expected_code)
    if not clean_in or not clean_exp:
        return False
    return hmac.compare_digest(clean_in, clean_exp)


def _refresh_login_captcha():
    st.session_state["login_captcha_code"] = generate_captcha_code(5)
    st.session_state["login_captcha_ver"] = st.session_state.get("login_captcha_ver", 0) + 1


def _refresh_fp_captcha():
    st.session_state["fp_captcha_code"] = generate_captcha_code(5)
    st.session_state["fp_captcha_ver"] = st.session_state.get("fp_captcha_ver", 0) + 1


# ---------- 登入錯誤鎖定與驗證碼機制（伺服器端共享 + Google 試算表持久化，防刷新／無痕重置） ----------
@st.cache_resource
def _get_login_guard_store():
    return {
        "lock": threading.Lock(),
        "sheet_lock": threading.Lock(),
        "states": {},
        "loaded_from_sheet": False,
        "last_load_attempt_ts": 0.0,
    }


def _acct_guard_key(acct_key: str) -> str:
    return f"acct:{_clean_text(acct_key).lower()}"


def _ip_guard_key(client_ip: str) -> str:
    return f"ip:{_clean_text(client_ip) or '未知'}"


def _serialize_guard_row(gkey: str, state: dict) -> list:
    now_str = datetime.now(TW_TZ).strftime("%Y/%m/%d %H:%M:%S")
    fails_str = ",".join(f"{t:.3f}" for t in state.get("fails", []))
    return [
        gkey,
        fails_str,
        str(int(state.get("lock_level", 0))),
        f"{float(state.get('lock_until', 0.0)):.3f}",
        "1" if state.get("require_captcha") else "0",
        now_str,
    ]


def _ensure_guard_loaded():
    store = _get_login_guard_store()
    if store["loaded_from_sheet"]:
        return
    now_ts = datetime.now(TW_TZ).timestamp()
    if now_ts - store["last_load_attempt_ts"] < 30:
        return
    with store["sheet_lock"]:
        if store["loaded_from_sheet"]:
            return
        store["last_load_attempt_ts"] = datetime.now(TW_TZ).timestamp()
        try:
            sh = get_gsheet_workbook()
            try:
                ws = sh.worksheet(LOGIN_GUARD_SHEET_NAME)
            except gspread.WorksheetNotFound:
                store["loaded_from_sheet"] = True
                return
            rows = ws.get_all_values()
            start_idx = 1 if (rows and "鎖定鍵" in rows[0]) else 0
            loaded = {}
            cur_ts = datetime.now(TW_TZ).timestamp()
            for row in rows[start_idx:]:
                if not row or not _clean_text(row[0]):
                    continue
                gkey = _clean_text(row[0])
                fails_raw = _clean_text(row[1]) if len(row) > 1 else ""
                fails = []
                for part in fails_raw.split(","):
                    part = part.strip()
                    if not part:
                        continue
                    try:
                        ts = float(part)
                        if cur_ts - ts <= LOGIN_FAIL_WINDOW_SEC:
                            fails.append(ts)
                    except ValueError:
                        pass
                try:
                    lock_level = int(_clean_text(row[2])) if len(row) > 2 and _clean_text(row[2]) else 0
                except ValueError:
                    lock_level = 0
                try:
                    lock_until = float(_clean_text(row[3])) if len(row) > 3 and _clean_text(row[3]) else 0.0
                except ValueError:
                    lock_until = 0.0
                req_cap = (_clean_text(row[4]) == "1") if len(row) > 4 else False
                if lock_until > 0 and (cur_ts - lock_until) > 86400:
                    lock_level = 0
                    lock_until = 0.0
                if fails or lock_until > cur_ts or req_cap or lock_level > 0:
                    loaded[gkey] = {
                        "fails": fails,
                        "lock_level": lock_level,
                        "lock_until": lock_until,
                        "require_captcha": req_cap,
                    }
            with store["lock"]:
                for gkey, st_obj in loaded.items():
                    if gkey not in store["states"]:
                        store["states"][gkey] = st_obj
            store["loaded_from_sheet"] = True
        except Exception:
            pass


def _persist_guard_state(gkey: str, state):
    store = _get_login_guard_store()
    with store["sheet_lock"]:
        try:
            sh = get_gsheet_workbook()
            ws = get_or_create_worksheet(sh, LOGIN_GUARD_SHEET_NAME, LOGIN_GUARD_HEADERS)
            col_a = ws.col_values(1)
            start_idx = 1 if (col_a and "鎖定鍵" in col_a[0]) else 0
            found_row = None
            for idx in range(start_idx, len(col_a)):
                if _clean_text(col_a[idx]) == gkey:
                    found_row = idx + 1
                    break
            if state is None:
                if found_row is not None:
                    ws.delete_rows(found_row)
            else:
                row_vals = _serialize_guard_row(gkey, state)
                if found_row is not None:
                    ws.update(
                        values=[row_vals],
                        range_name=f"A{found_row}:F{found_row}",
                        value_input_option="RAW",
                    )
                else:
                    ws.append_row(row_vals, value_input_option="RAW")
        except Exception:
            pass


def get_login_lock_remaining(acct_key: str) -> int:
    _ensure_guard_loaded()
    store = _get_login_guard_store()
    with store["lock"]:
        state = store["states"].get(_acct_guard_key(acct_key))
        if not state:
            return 0
        lock_until = float(state.get("lock_until", 0.0))
        if lock_until:
            now_ts = datetime.now(TW_TZ).timestamp()
            if now_ts < lock_until:
                return int(lock_until - now_ts) + 1
    return 0


def is_captcha_required(acct_key: str = "", client_ip: str = "", always_on: bool = False) -> bool:
    if always_on:
        return True
    _ensure_guard_loaded()
    store = _get_login_guard_store()
    with store["lock"]:
        if client_ip:
            ip_state = store["states"].get(_ip_guard_key(client_ip))
            if ip_state and ip_state.get("require_captcha"):
                return True
        if _clean_text(acct_key):
            acct_state = store["states"].get(_acct_guard_key(acct_key))
            if acct_state and acct_state.get("require_captcha"):
                return True
    return False


def _parse_email_list(raw_val) -> tuple:
    """解析多筆 Email（支援逗號、分號、全形標點、空白、換行分隔），回傳 (合法清單, 格式錯誤清單)"""
    if raw_val is None:
        return [], []
    if isinstance(raw_val, (list, tuple)):
        tokens = []
        for item in raw_val:
            tokens.extend(re.split(r"[,;，；\s\u3000]+", str(item or "")))
    else:
        tokens = re.split(r"[,;，；\s\u3000]+", str(raw_val or ""))
    valid, invalid, seen = [], [], set()
    for tok in tokens:
        t = _clean_text(tok)
        if not t:
            continue
        if _EMAIL_SIMPLE_RE.match(t):
            if t.lower() not in seen:
                seen.add(t.lower())
                valid.append(t)
        else:
            invalid.append(t)
    return valid, invalid


def _get_smtp_config() -> dict:
    """安全讀取 st.secrets["smtp"]（未設定時回傳空 dict）"""
    try:
        if "smtp" in st.secrets:
            return dict(st.secrets["smtp"])
    except Exception:
        pass
    return {}


def _is_smtp_configured(smtp_cfg: dict = None) -> bool:
    cfg = smtp_cfg if smtp_cfg is not None else _get_smtp_config()
    host = _clean_text(cfg.get("host", "smtp.gmail.com"))
    user = _clean_text(cfg.get("user", ""))
    password = str(cfg.get("password", "")).strip()
    sender = _clean_text(cfg.get("sender", user))
    return bool(host and user and password and sender)


def _collect_security_alert_recipients(
    smtp_cfg: dict = None,
    override_netadmin_raw: str = None,
    override_superadmin_raw: str = None,
) -> tuple:
    """
    合併並去重所有資安通知收件人：
    1. 『系統設定』中的網管／最高權限通知信箱（或 UI 即時輸入值）
    2. 『人事帳號』工作表中角色為「網管」或「最高權限」的「電子郵件」欄
    3. st.secrets["smtp"]["alert_recipients"]（若有設定）
    回傳 (去重總清單, 來源明細 dict)
    """
    cfg = smtp_cfg if smtp_cfg is not None else _get_smtp_config()
    alert_cfg = load_security_alert_config()

    net_raw = alert_cfg.get("netadmin_raw", "") if override_netadmin_raw is None else override_netadmin_raw
    sup_raw = alert_cfg.get("superadmin_raw", "") if override_superadmin_raw is None else override_superadmin_raw

    net_list, _ = _parse_email_list(net_raw)
    sup_list, _ = _parse_email_list(sup_raw)
    sec_list, _ = _parse_email_list(cfg.get("alert_recipients", []))

    acc_list = []
    try:
        for acc in load_hr_accounts():
            r_norm = normalize_role(acc.get("角色", ""))
            if r_norm in ("網管", "最高權限"):
                raw_e = (
                    acc.get("電子郵件")
                    or acc.get("Email")
                    or acc.get("email")
                    or ""
                )
                valid_e, _ = _parse_email_list(raw_e)
                acc_list.extend(valid_e)
    except Exception:
        pass

    merged, seen = [], set()
    for grp in (net_list, sup_list, acc_list, sec_list):
        for addr in grp:
            key = addr.lower()
            if key not in seen:
                seen.add(key)
                merged.append(addr)

    detail = {
        "網管設定欄位": net_list,
        "最高權限設定欄位": sup_list,
        "人事帳號電子郵件": list(dict.fromkeys(acc_list)),
        "secrets備援": sec_list,
    }
    return merged, detail


def _send_smtp_alert(smtp_cfg: dict, recipients: list, subject: str, body: str) -> tuple:
    """實際透過 SMTP 寄送純文字通知信，回傳 (是否成功, 訊息)"""
    host = _clean_text(smtp_cfg.get("host", "smtp.gmail.com"))
    try:
        port = int(smtp_cfg.get("port", 465))
    except (TypeError, ValueError):
        return False, f"SMTP 連接埠設定無效：{smtp_cfg.get('port')}"
    user = _clean_text(smtp_cfg.get("user", ""))
    password = str(smtp_cfg.get("password", "")).strip()
    sender = _clean_text(smtp_cfg.get("sender", user))

    if not (host and user and password and sender):
        return False, "SMTP 寄件設定不完整（需包含 host、user、password、sender）"
    if not recipients:
        return False, "尚未填寫任何有效的通知收件信箱"

    msg = MIMEText(body, "plain", "utf-8")
    msg["Subject"] = str(Header(subject, "utf-8"))
    msg["From"] = sender
    msg["To"] = ", ".join(recipients)

    try:
        if port == 465:
            with smtplib.SMTP_SSL(host, port, timeout=12) as server:
                server.login(user, password)
                server.sendmail(sender, recipients, msg.as_string())
        else:
            with smtplib.SMTP(host, port, timeout=12) as server:
                server.ehlo()
                server.starttls()
                server.ehlo()
                server.login(user, password)
                server.sendmail(sender, recipients, msg.as_string())
        return True, f"已成功寄送至 {len(recipients)} 組信箱"
    except Exception as exc:
        return False, f"SMTP 寄信失敗：{exc}"


def _send_smtp_alert_worker(smtp_cfg: dict, recipients: list, subject: str, body: str):
    ok, msg = _send_smtp_alert(smtp_cfg, recipients, subject, body)
    if not ok:
        print(f"[SECURITY_ALERT_EMAIL_ERROR] {msg}")


def trigger_login_alert_email(
    trigger_reason: str,
    acct_key: str,
    client_ip: str,
    fail_detail: str,
    teacher_name: str = "",
):
    """在主執行緒讀取設定、收件人與裝置資訊後，於背景執行緒寄送資安通知信"""
    try:
        if not load_security_alert_config().get("enabled", True):
            return
    except Exception:
        return

    smtp_cfg = _get_smtp_config()
    if not _is_smtp_configured(smtp_cfg):
        return

    recipients, _ = _collect_security_alert_recipients(smtp_cfg)
    if not recipients:
        return

    _, ua = get_client_info()
    dev_summary = parse_device_summary(ua)
    now_str = datetime.now(TW_TZ).strftime("%Y/%m/%d %H:%M:%S")
    acct_disp = _clean_text(acct_key) or "（空白）"
    if _clean_text(teacher_name):
        acct_disp = f"{_clean_text(teacher_name)}（{acct_disp}）"

    subject = f"【課表系統資安通知】{trigger_reason}"
    body = (
        "網管與最高權限人員您好，\n\n"
        "系統偵測到異常登入失敗，詳細資訊如下：\n"
        f"• 觸發原因：{trigger_reason}\n"
        f"• 發生時間：{now_str}\n"
        f"• 嘗試帳號：{acct_disp}\n"
        f"• 來源 IP：{client_ip or '未知'}\n"
        f"• 裝置摘要：{dev_summary}\n"
        f"• 完整裝置：{ua[:200]}\n"
        f"• 系統處置：{fail_detail}\n\n"
        "（此信件由臺中市立大甲高中課表查詢與調代課系統自動發送）"
    )
    threading.Thread(
        target=_send_smtp_alert_worker,
        args=(smtp_cfg, recipients, subject, body),
        daemon=True,
    ).start()


def record_login_failure(
    acct_key: str, client_ip: str = "", teacher_name: str = ""
) -> str:
    _ensure_guard_loaded()
    store = _get_login_guard_store()
    now_ts = datetime.now(TW_TZ).timestamp()
    acct_k = _acct_guard_key(acct_key)
    clean_ip = _clean_text(client_ip)
    ip_k = _ip_guard_key(clean_ip) if clean_ip else ""
    is_real_ip = bool(clean_ip and clean_ip != "未知")
    acct_snap = None
    ip_snap = None
    acct_locked_now = False
    acct_lock_mins = 0
    ip_alert_now = False
    ip_recent_count = 0

    with store["lock"]:
        state = store["states"].setdefault(
            acct_k, {"fails": [], "lock_level": 0, "lock_until": 0.0, "require_captcha": False}
        )
        if state["lock_until"] > 0 and (now_ts - state["lock_until"]) > 86400:
            state["lock_level"] = 0
            state["lock_until"] = 0.0
        state["fails"] = [t for t in state["fails"] if now_ts - t <= LOGIN_FAIL_WINDOW_SEC]
        state["fails"].append(now_ts)

        if len(state["fails"]) >= LOGIN_LOCK_THRESHOLD:
            state["lock_level"] += 1
            acct_lock_mins = 5 * (3 ** (state["lock_level"] - 1))  # 5, 15, 45, 135...
            state["lock_until"] = now_ts + acct_lock_mins * 60
            state["fails"] = []
            state["require_captcha"] = True
            acct_locked_now = True
            hint = f"🔒 5 分鐘內已連續登入錯誤 {LOGIN_LOCK_THRESHOLD} 次，已暫時鎖定 {acct_lock_mins} 分鐘並啟用驗證碼，請稍後再試！"
        else:
            left = LOGIN_LOCK_THRESHOLD - len(state["fails"])
            hint = f"（5 分鐘內再錯誤 {left} 次將鎖定帳號並啟用驗證碼）"

        acct_snap = {
            "fails": list(state["fails"]),
            "lock_level": state["lock_level"],
            "lock_until": state["lock_until"],
            "require_captcha": state["require_captcha"],
        }

        # IP 維度僅觸發圖形驗證碼，不做硬性鎖定，避免誤鎖共用 Wi-Fi 的其他老師
        if ip_k:
            ip_state = store["states"].setdefault(
                ip_k, {"fails": [], "lock_level": 0, "lock_until": 0.0, "require_captcha": False}
            )
            ip_state["fails"] = [t for t in ip_state["fails"] if now_ts - t <= LOGIN_FAIL_WINDOW_SEC]
            if not ip_state["require_captcha"]:
                ip_state["fails"].append(now_ts)
                if len(ip_state["fails"]) >= LOGIN_LOCK_THRESHOLD:
                    ip_state["require_captcha"] = True
                    ip_state["fails"] = []
                    if not acct_locked_now:
                        hint += " 此來源已多次登入失敗，下次嘗試須輸入圖形驗證碼。"

            # 獨立統計真實來源 IP 於 5 分鐘視窗內的總失敗次數（含啟用驗證碼之後）
            if is_real_ip:
                ip_all_map = store.setdefault("ip_alert_fails", {})
                ip_last_map = store.setdefault("ip_last_alert_ts", {})
                recent_ts = [t for t in ip_all_map.get(ip_k, []) if now_ts - t <= LOGIN_FAIL_WINDOW_SEC]
                recent_ts.append(now_ts)
                ip_all_map[ip_k] = recent_ts
                ip_recent_count = len(recent_ts)
                if ip_recent_count >= LOGIN_LOCK_THRESHOLD:
                    last_sent = ip_last_map.get(ip_k, 0.0)
                    if now_ts - last_sent >= LOGIN_ALERT_COOLDOWN_SEC:
                        ip_last_map[ip_k] = now_ts
                        ip_alert_now = True

            ip_snap = {
                "fails": list(ip_state["fails"]),
                "lock_level": ip_state["lock_level"],
                "lock_until": ip_state["lock_until"],
                "require_captcha": ip_state["require_captcha"],
            }

    if acct_snap is not None:
        _persist_guard_state(acct_k, acct_snap)
    if ip_k and ip_snap is not None:
        _persist_guard_state(ip_k, ip_snap)

    reasons = []
    actions = []
    if acct_locked_now:
        reasons.append(f"帳號錯誤達 {LOGIN_LOCK_THRESHOLD} 次")
        actions.append(f"已鎖定帳號 {acct_lock_mins} 分鐘並啟用驗證碼")
    if ip_alert_now:
        reasons.append(f"同 IP（{clean_ip}）5 分鐘內錯誤達 {ip_recent_count} 次")
        actions.append("已啟用圖形驗證碼（未硬鎖共用 IP）")
    if reasons:
        trigger_login_alert_email(
            trigger_reason="、".join(reasons),
            acct_key=acct_key,
            client_ip=clean_ip,
            fail_detail="；".join(actions),
            teacher_name=teacher_name,
        )

    return hint


def clear_login_failure(acct_key: str, client_ip: str = ""):
    _ensure_guard_loaded()
    store = _get_login_guard_store()
    acct_k = _acct_guard_key(acct_key)
    ip_k = _ip_guard_key(client_ip) if client_ip else ""
    removed = []
    with store["lock"]:
        if store["states"].pop(acct_k, None) is not None:
            removed.append(acct_k)
        if ip_k and store["states"].pop(ip_k, None) is not None:
            removed.append(ip_k)
    for gkey in removed:
        _persist_guard_state(gkey, None)


def clear_auth_session():
    """清除登入狀態與暫存資料"""
    st.session_state.swap_cart = []
    st.session_state.selected_orig_lbl = "請選擇"
    st.session_state.last_teacher_a = "請選擇"
    st.session_state.swap_alert = None
    for k in (
        "auth_user", "auth_name", "auth_title", "auth_role", "preview_role",
        "swap_teacher_a", "q_teacher", "last_activity_ts",
        "active_admin_page", "perm_alert",
        "sys_cfg_alert", "login_alert_cfg_alert",
    ):
        st.session_state.pop(k, None)


def _reset_preview_role():
    """將預覽視角重設回最高權限（用於按鈕 on_click，避免 widget 實例化後修改 state 報錯）"""
    st.session_state["preview_role"] = "最高權限"


def _goto_perm_config_page():
    """於按鈕 on_click 切換至『權限開關設定』頁面"""
    st.session_state["active_admin_page"] = PERM_CONFIG_TAB_NAME


# ---------- Google 試算表輔助函數 ----------
def get_gsheet_workbook():
    scopes = ["https://www.googleapis.com/auth/spreadsheets"]
    creds = Credentials.from_service_account_info(
        st.secrets["gcp_service_account"], scopes=scopes
    )
    client = gspread.authorize(creds)
    return client.open_by_key(SHEET_ID)


def get_or_create_worksheet(sh, title: str, headers: list):
    try:
        return sh.worksheet(title)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=title, rows=200, cols=max(10, len(headers)))
        ws.append_row(headers)
        return ws


def get_worksheet_by_gid(sh, gid: str):
    for ws in sh.worksheets():
        if str(ws.id) == str(gid):
            return ws
    return sh.sheet1


def get_client_info():
    try:
        headers = st.context.headers
        ip = (
            headers.get("X-Forwarded-For", "").split(",")[0].strip()
            or headers.get("X-Real-Ip", "").strip()
            or "未知"
        )
        ua = headers.get("User-Agent", "未知")
        return ip, ua
    except Exception:
        return "未知", "未知"


def format_swap_summary(items: list) -> str:
    return " ; ".join(
        [
            f"{it['orig_date'].month}/{it['orig_date'].day}({it['orig_day']}){it['orig_period']} "
            f"{it['orig_class']}{it['orig_subject']} → "
            f"{it['tgt_date'].month}/{it['tgt_date'].day}({it['tgt_day']}){it['tgt_period']}"
            f"({it.get('tgt_teacher', '')})"
            for it in items
        ]
    )


def find_teacher_code_by_name(df_all: pd.DataFrame, teacher_name: str) -> str:
    if "教師代碼" not in df_all.columns or not teacher_name.strip():
        return ""
    sub = df_all[df_all["教師姓名"].str.strip() == teacher_name.strip()]
    if len(sub) > 0:
        return str(sub.iloc[0]["教師代碼"]).strip()
    return ""


def get_teacher_dept(df_all: pd.DataFrame, teacher_name: str) -> str:
    if "科別" not in df_all.columns or not teacher_name:
        return ""
    sub = df_all[df_all["教師姓名"] == teacher_name]
    if len(sub) == 0:
        return ""
    return str(sub.iloc[0].get("科別", "")).strip()


# ---------- 上傳課表解析與學年度寫入輔助函數 ----------
def _col_letters_to_idx(cell_ref: str) -> int:
    letters = "".join(ch for ch in cell_ref if ch.isalpha()).upper()
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return max(idx - 1, 0)


def _read_xlsx_fallback(uploaded_file) -> pd.DataFrame:
    """當環境尚未安裝 openpyxl 時，以 Python 內建 zipfile + ElementTree 讀取第一個工作表"""
    raw_bytes = (
        uploaded_file.getvalue()
        if hasattr(uploaded_file, "getvalue")
        else uploaded_file.read()
    )
    ns_main = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    ns_rel = {"r": "http://schemas.openxmlformats.org/package/2006/relationships"}
    rel_id_attr = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"

    with zipfile.ZipFile(BytesIO(raw_bytes), "r") as zf:
        names = set(zf.namelist())
        shared_strings = []
        if "xl/sharedStrings.xml" in names:
            ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in ss_root.findall("m:si", ns_main):
                # 排除注音標記 rPh，避免文字重複串接
                parts = []
                t_direct = si.find("m:t", ns_main)
                if t_direct is not None:
                    parts.append(t_direct.text or "")
                else:
                    for r_el in si.findall("m:r", ns_main):
                        rt = r_el.find("m:t", ns_main)
                        if rt is not None:
                            parts.append(rt.text or "")
                shared_strings.append("".join(parts))

        sheet_path = "xl/worksheets/sheet1.xml"
        if "xl/workbook.xml" in names and "xl/_rels/workbook.xml.rels" in names:
            wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
            first_sheet = wb_root.find(".//m:sheets/m:sheet", ns_main)
            if first_sheet is not None:
                rid = first_sheet.attrib.get(rel_id_attr, "")
                rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
                for rel in rels_root.findall("r:Relationship", ns_rel):
                    if rel.attrib.get("Id") == rid:
                        target = rel.attrib.get("Target", "")
                        if target.startswith("/"):
                            norm_target = target.lstrip("/")
                        else:
                            norm_target = posixpath.normpath(posixpath.join("xl", target))
                        if norm_target in names:
                            sheet_path = norm_target
                        break

        if sheet_path not in names:
            ws_candidates = sorted(
                n for n in names
                if n.startswith("xl/worksheets/sheet") and n.endswith(".xml")
            )
            if not ws_candidates:
                raise ValueError("Excel 檔案內找不到任何工作表")
            sheet_path = ws_candidates[0]

        ws_root = ET.fromstring(zf.read(sheet_path))
        parsed_rows = []
        max_col = 0
        for row_el in ws_root.findall(".//m:sheetData/m:row", ns_main):
            row_vals = {}
            for c_el in row_el.findall("m:c", ns_main):
                ref = c_el.attrib.get("r", "")
                c_idx = (
                    _col_letters_to_idx(ref)
                    if ref
                    else (max(row_vals.keys(), default=-1) + 1)
                )
                c_type = c_el.attrib.get("t", "")
                v_el = c_el.find("m:v", ns_main)
                val = ""
                if c_type == "s" and v_el is not None and v_el.text is not None:
                    s_i = int(v_el.text)
                    val = shared_strings[s_i] if 0 <= s_i < len(shared_strings) else ""
                elif c_type == "inlineStr":
                    is_el = c_el.find("m:is", ns_main)
                    if is_el is not None:
                        t_direct = is_el.find("m:t", ns_main)
                        if t_direct is not None:
                            val = t_direct.text or ""
                        else:
                            val = "".join(
                                (r_el.find("m:t", ns_main).text or "")
                                for r_el in is_el.findall("m:r", ns_main)
                                if r_el.find("m:t", ns_main) is not None
                            )
                elif c_type == "b" and v_el is not None and v_el.text is not None:
                    val = "TRUE" if v_el.text == "1" else "FALSE"
                elif v_el is not None and v_el.text is not None:
                    val = v_el.text
                row_vals[c_idx] = val
                if c_idx + 1 > max_col:
                    max_col = c_idx + 1
            if row_vals:
                parsed_rows.append(row_vals)

    if not parsed_rows:
        return pd.DataFrame()

    table = [[rd.get(i, "") for i in range(max_col)] for rd in parsed_rows]
    headers = [
        str(h).strip() if str(h).strip() else f"Unnamed: {i}"
        for i, h in enumerate(table[0])
    ]
    return pd.DataFrame(table[1:], columns=headers)


def parse_uploaded_timetable(uploaded_file, block_label: str, acad_year: str) -> pd.DataFrame:
    fname = uploaded_file.name.lower()
    if hasattr(uploaded_file, "seek"):
        uploaded_file.seek(0)
    if fname.endswith(".csv"):
        df = pd.read_csv(uploaded_file)
    elif fname.endswith(".xlsx"):
        try:
            df = pd.read_excel(uploaded_file)
        except (ImportError, ModuleNotFoundError):
            if hasattr(uploaded_file, "seek"):
                uploaded_file.seek(0)
            df = _read_xlsx_fallback(uploaded_file)
    else:
        try:
            df = pd.read_excel(uploaded_file)
        except (ImportError, ModuleNotFoundError) as exc:
            raise RuntimeError(
                "讀取舊版 .xls 需安裝 xlrd 套件（請在 requirements.txt 加入 xlrd），"
                "或請另存為 .xlsx / .csv 後再上傳。"
            ) from exc

    df.columns = [
        str(c).replace("\ufeff", "").replace("\n", "").strip()
        for c in df.columns
    ]
    df = df.dropna(how="all").copy()
    for col in df.columns:
        df[col] = df[col].fillna("").astype(str).str.strip()

    if "教師姓名" in df.columns:
        df["教師姓名"] = df["教師姓名"].apply(clean_teacher_name)

    df.insert(0, "來源區塊", block_label)
    df.insert(0, "學年度", acad_year.strip())
    return df


def write_timetable_to_gsheet_by_year(acad_year: str, df_merged: pd.DataFrame, mode: str = "replace") -> str:
    safe_year = re.sub(r'[\\/*?:\[\]]', '_', acad_year.strip())
    ws_title = f"課表_{safe_year}"
    sh = get_gsheet_workbook()

    headers = list(df_merged.columns)
    values = [headers] + df_merged.fillna("").astype(str).values.tolist()

    try:
        ws = sh.worksheet(ws_title)
        if mode == "replace":
            ws.clear()
            ws.update(values=values, range_name="A1")
        else:
            existing = ws.get_all_values()
            if not existing:
                ws.update(values=values, range_name="A1")
            else:
                ws.append_rows(df_merged.fillna("").astype(str).values.tolist())
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(
            title=ws_title,
            rows=max(200, len(values) + 20),
            cols=max(10, len(headers) + 2),
        )
        ws.update(values=values, range_name="A1")

    return ws_title


def build_categorized_excel_bytes(
    acad_year: str,
    df_merged: pd.DataFrame,
    block_dfs: dict,
) -> bytes:
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_merged.to_excel(writer, sheet_name=f"{acad_year}_全部課表"[:31], index=False)
        for label, bdf in block_dfs.items():
            if bdf is not None and len(bdf) > 0:
                bdf.to_excel(writer, sheet_name=label[:31], index=False)
    buf.seek(0)
    return buf.getvalue()


def build_categorized_csv_zip_bytes(
    acad_year: str,
    df_merged: pd.DataFrame,
    block_dfs: dict,
) -> bytes:
    """當環境尚未安裝 openpyxl 時，改匯出含全部與分區的 UTF-8-SIG CSV 壓縮檔"""
    buf = BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            f"{acad_year}_全部課表.csv",
            df_merged.to_csv(index=False).encode("utf-8-sig"),
        )
        for label, bdf in block_dfs.items():
            if bdf is not None and len(bdf) > 0:
                zf.writestr(
                    f"{label}.csv",
                    bdf.to_csv(index=False).encode("utf-8-sig"),
                )
    buf.seek(0)
    return buf.getvalue()


def send_swap_notifications(sh, applicant_name: str, items: list, df_all: pd.DataFrame):
    now_str = datetime.now(TW_TZ).strftime("%Y/%m/%d %H:%M:%S")
    rows_to_add = []
    for it in items:
        tgt_t = str(it.get("tgt_teacher", "")).strip()
        if not tgt_t or tgt_t == applicant_name.strip():
            continue
        tgt_code = find_teacher_code_by_name(df_all, tgt_t)
        orig_desc = (
            f"{it['orig_date'].month}/{it['orig_date'].day}({it['orig_day']}) "
            f"{it['orig_period']} {it['orig_class']} {it['orig_subject']}"
        )
        tgt_desc = (
            f"{it['tgt_date'].month}/{it['tgt_date'].day}({it['tgt_day']}) "
            f"{it['tgt_period']} {it['tgt_class']} {it['tgt_subject']}"
        )
        swap_kind = "強行調課" if it.get("force_swap", False) else it.get("swap_type", "調課")
        rows_to_add.append([
            now_str, tgt_code, tgt_t, applicant_name,
            orig_desc, tgt_desc, swap_kind, "已通知",
        ])

    try:
        accs = load_hr_accounts()
        cur_summary = format_swap_summary(items)
        for acc in accs:
            if normalize_role(acc.get("角色", "")) == "教學組":
                ed_code = str(acc.get("帳號", "")).strip()
                ed_name = str(acc.get("姓名", "")).strip() or "教學組"
                rows_to_add.append([
                    now_str, ed_code, ed_name, applicant_name,
                    f"共 {len(items)} 節調代課單", cur_summary[:120],
                    "教學組備查", "已通知",
                ])
    except Exception:
        pass

    if rows_to_add:
        ws_n = get_or_create_worksheet(sh, NOTIFY_SHEET_NAME, NOTIFY_HEADERS)
        ws_n.append_rows(rows_to_add)
        load_swap_notifications.clear()


@st.cache_data(ttl=15)
def load_swap_notifications():
    sh = get_gsheet_workbook()
    try:
        ws = sh.worksheet(NOTIFY_SHEET_NAME)
    except gspread.WorksheetNotFound:
        return []
    all_rows = ws.get_all_values()
    if not all_rows:
        return []
    first_row = [c.strip() for c in all_rows[0]]
    if "被通知教師職編" in first_row:
        headers = first_row
        data_rows = all_rows[1:]
    else:
        headers = NOTIFY_HEADERS
        data_rows = all_rows
    records = []
    for r in data_rows:
        if not any(cell.strip() for cell in r):
            continue
        padded = r + [""] * max(0, len(headers) - len(r))
        records.append({headers[i]: padded[i].strip() for i in range(len(headers))})
    return records


def update_notification_status(notify_time: str, tgt_code: str, orig_desc: str, new_status: str):
    sh = get_gsheet_workbook()
    ws = sh.worksheet(NOTIFY_SHEET_NAME)
    all_rows = ws.get_all_values()
    if not all_rows:
        return False
    start_idx = 1 if "被通知教師職編" in [c.strip() for c in all_rows[0]] else 0
    for i in range(start_idx, len(all_rows)):
        r = all_rows[i]
        if (
            len(r) >= 5
            and r[0].strip() == notify_time
            and r[1].strip().lower() == tgt_code.lower()
            and r[4].strip() == orig_desc
        ):
            ws.update_cell(i + 1, 8, new_status)
            load_swap_notifications.clear()
            return True
    return False


def delete_swap_notification(notify_time: str, tgt_code: str, orig_desc: str):
    sh = get_gsheet_workbook()
    ws = sh.worksheet(NOTIFY_SHEET_NAME)
    all_rows = ws.get_all_values()
    if not all_rows:
        return False
    start_idx = 1 if "被通知教師職編" in [c.strip() for c in all_rows[0]] else 0
    for i in range(start_idx, len(all_rows)):
        r = all_rows[i]
        if (
            len(r) >= 5
            and r[0].strip() == notify_time
            and r[1].strip().lower() == tgt_code.lower()
            and r[4].strip() == orig_desc
        ):
            ws.delete_rows(i + 1)
            load_swap_notifications.clear()
            return True
    return False


def log_download_event(
    action: str,
    teacher_name: str,
    leave_type: str,
    start_d: date,
    end_d: date,
    items: list,
    notify: bool = False,
):
    now_str = datetime.now(TW_TZ).strftime("%Y/%m/%d %H:%M:%S")
    ip, ua = get_client_info()
    dev_summary = parse_device_summary(ua)
    summary = format_swap_summary(items)

    try:
        sh = get_gsheet_workbook()
        ws = get_or_create_worksheet(sh, LOG_SHEET_NAME, LOG_HEADERS)
        ws.append_row([
            now_str, action, teacher_name, leave_type, len(items),
            start_d.strftime("%Y/%m/%d"), end_d.strftime("%Y/%m/%d"),
            summary, ip, ua[:200],
        ])
        load_download_logs.clear()

        owner_code = (
            find_teacher_code_by_name(df_total, teacher_name)
            or st.session_state.get("auth_user", "").strip()
        )
        if owner_code:
            ws_t = get_or_create_worksheet(sh, TEACHER_SWAP_LOG_SHEET, TEACHER_SWAP_HEADERS)
            ws_t.append_row([
                now_str, owner_code, teacher_name, action, leave_type, len(items),
                start_d.strftime("%Y/%m/%d"), end_d.strftime("%Y/%m/%d"),
                summary, ip, dev_summary, ua[:200],
            ])
            load_teacher_swap_logs.clear()

        if notify:
            send_swap_notifications(sh, teacher_name, items, df_total)
    except Exception:
        pass


def save_teacher_swap_record(
    user_code: str,
    teacher_name: str,
    leave_type: str,
    start_d: date,
    end_d: date,
    items: list,
    df_all: pd.DataFrame,
):
    sh = get_gsheet_workbook()
    ws_t = get_or_create_worksheet(sh, TEACHER_SWAP_LOG_SHEET, TEACHER_SWAP_HEADERS)
    now_str = datetime.now(TW_TZ).strftime("%Y/%m/%d %H:%M:%S")
    ip, ua = get_client_info()
    dev_summary = parse_device_summary(ua)
    summary = format_swap_summary(items)

    owner_code = find_teacher_code_by_name(df_all, teacher_name) or user_code.strip()
    ws_t.append_row([
        now_str, owner_code, teacher_name.strip(),
        "手動儲存調課紀錄", leave_type, len(items),
        start_d.strftime("%Y/%m/%d"), end_d.strftime("%Y/%m/%d"),
        summary, ip, dev_summary, ua[:200],
    ])
    load_teacher_swap_logs.clear()
    send_swap_notifications(sh, teacher_name, items, df_all)


@st.cache_data(ttl=15)
def load_teacher_swap_logs():
    sh = get_gsheet_workbook()
    try:
        ws = sh.worksheet(TEACHER_SWAP_LOG_SHEET)
    except gspread.WorksheetNotFound:
        return []
    all_rows = ws.get_all_values()
    if not all_rows:
        return []
    first_row = [c.strip() for c in all_rows[0]]
    if "職編" in first_row and "調代課明細" in first_row:
        headers = first_row
        data_rows = all_rows[1:]
    else:
        headers = TEACHER_SWAP_HEADERS
        data_rows = all_rows
    records = []
    for r in data_rows:
        if not any(cell.strip() for cell in r):
            continue
        padded = r + [""] * max(0, len(headers) - len(r))
        records.append({headers[i]: padded[i].strip() for i in range(len(headers))})
    return records


def delete_teacher_swap_log(rec_time: str, rec_code: str, rec_summary: str) -> bool:
    sh = get_gsheet_workbook()
    ws = sh.worksheet(TEACHER_SWAP_LOG_SHEET)
    all_rows = ws.get_all_values()
    if not all_rows:
        return False
    start_idx = 1 if "職編" in [c.strip() for c in all_rows[0]] else 0
    for i in range(start_idx, len(all_rows)):
        r = all_rows[i]
        if (
            len(r) >= 9
            and r[0].strip() == rec_time.strip()
            and r[1].strip().lower() == rec_code.strip().lower()
            and r[8].strip() == rec_summary.strip()
        ):
            ws.delete_rows(i + 1)
            load_teacher_swap_logs.clear()
            return True
    return False


def submit_feedback(user_label: str, category: str, message: str):
    sh = get_gsheet_workbook()
    ws_fb = get_or_create_worksheet(sh, FEEDBACK_SHEET_NAME, FEEDBACK_HEADERS)
    now_str = datetime.now(TW_TZ).strftime("%Y/%m/%d %H:%M:%S")
    ip, _ = get_client_info()
    ws_fb.append_row([
        now_str, user_label.strip() or "匿名教師", category, message.strip(), ip,
    ])
    load_feedbacks.clear()


@st.cache_data(ttl=15)
def load_feedbacks():
    sh = get_gsheet_workbook()
    try:
        ws = sh.worksheet(FEEDBACK_SHEET_NAME)
    except gspread.WorksheetNotFound:
        return []
    all_rows = ws.get_all_values()
    if not all_rows:
        return []
    first_row = [c.strip() for c in all_rows[0]]
    if "意見內容" in first_row:
        headers = first_row
        data_rows = all_rows[1:]
    else:
        headers = FEEDBACK_HEADERS
        data_rows = all_rows
    records = []
    for r in data_rows:
        if not any(cell.strip() for cell in r):
            continue
        padded = r + [""] * max(0, len(headers) - len(r))
        records.append({headers[i]: padded[i].strip() for i in range(len(headers))})
    return records


@st.cache_data(ttl=15)
def load_system_flags():
    defaults = {
        "enable_swap": True,
        "enable_teacher_query": True,
        "enable_class_query": True,
        "always_login_captcha": False,
        "enable_login_alert_email": True,
    }
    try:
        ws = get_gsheet_workbook().worksheet(CONFIG_SHEET_NAME)
        for r in ws.get_all_records():
            k = str(r.get("設定鍵", "")).strip()
            v = str(r.get("設定值", "")).strip().upper()
            if k in defaults:
                defaults[k] = (v == "ON")
    except Exception:
        pass
    return defaults


@st.cache_data(ttl=15)
def load_security_alert_config() -> dict:
    """讀取『系統設定』中的登入異常 Email 通知開關與收件信箱"""
    cfg = {
        "enabled": True,
        "netadmin_raw": "",
        "superadmin_raw": "",
    }
    try:
        ws = get_gsheet_workbook().worksheet(CONFIG_SHEET_NAME)
        for r in ws.get_all_records():
            k = str(r.get("設定鍵", "")).strip()
            v = str(r.get("設定值", "")).strip()
            if k == "enable_login_alert_email":
                cfg["enabled"] = (v.upper() == "ON")
            elif k == "alert_email_netadmin":
                cfg["netadmin_raw"] = v
            elif k == "alert_email_superadmin":
                cfg["superadmin_raw"] = v
    except Exception:
        pass
    return cfg


def _save_system_config_entries(updates: list):
    """部分更新『系統設定』工作表，保留其他設定鍵，避免兩頁各自儲存時互相覆蓋"""
    ws_cfg = get_or_create_worksheet(
        get_gsheet_workbook(),
        CONFIG_SHEET_NAME,
        ["設定鍵", "設定值", "說明"],
    )
    entries = {}
    try:
        all_rows = ws_cfg.get_all_values()
        if all_rows:
            first_row = [c.strip() for c in all_rows[0]]
            start_idx = 1 if "設定鍵" in first_row else 0
            k_idx = first_row.index("設定鍵") if "設定鍵" in first_row else 0
            v_idx = first_row.index("設定值") if "設定值" in first_row else 1
            d_idx = first_row.index("說明") if "說明" in first_row else 2
            for row in all_rows[start_idx:]:
                k = row[k_idx].strip() if len(row) > k_idx else ""
                if not k:
                    continue
                v = row[v_idx].strip() if len(row) > v_idx else ""
                d = row[d_idx].strip() if len(row) > d_idx else ""
                entries[k] = (v, d)
    except Exception:
        pass
    for k, v, d in updates:
        entries[str(k)] = (str(v), str(d))
    rows = [["設定鍵", "設定值", "說明"]]
    for k, (v, d) in entries.items():
        rows.append([k, v, d])
    ws_cfg.clear()
    ws_cfg.append_rows(rows, value_input_option="RAW")


def log_login_event(user_code: str, user_name: str, role: str, status: str = "成功"):
    now_str = datetime.now(TW_TZ).strftime("%Y/%m/%d %H:%M:%S")
    ip, ua = get_client_info()
    dev_summary = parse_device_summary(ua)
    try:
        sh = get_gsheet_workbook()
        ws = get_or_create_worksheet(sh, LOGIN_LOG_SHEET_NAME, LOGIN_LOG_HEADERS)
        ws.append_row([
            now_str, user_code.strip(), user_name.strip(), role.strip(),
            status, ip, dev_summary, ua[:200],
        ])
        load_login_logs.clear()
    except Exception:
        pass


@st.cache_data(ttl=15)
def load_login_logs():
    sh = get_gsheet_workbook()
    try:
        ws = sh.worksheet(LOGIN_LOG_SHEET_NAME)
    except gspread.WorksheetNotFound:
        return []
    all_rows = ws.get_all_values()
    if not all_rows:
        return []
    first_row = [c.strip() for c in all_rows[0]]
    if "登入時間" in first_row and "帳號/職編" in first_row:
        headers = first_row
        data_rows = all_rows[1:]
    else:
        headers = LOGIN_LOG_HEADERS
        data_rows = all_rows
    records = []
    for r in data_rows:
        if not any(cell.strip() for cell in r):
            continue
        padded = r + [""] * max(0, len(headers) - len(r))
        records.append({headers[i]: padded[i].strip() for i in range(len(headers))})
    return records


@st.cache_data(ttl=15)
def load_download_logs():
    ws = get_gsheet_workbook().worksheet(LOG_SHEET_NAME)
    all_rows = ws.get_all_values()
    if not all_rows:
        return []
    first_row = [c.strip() for c in all_rows[0]]
    if "時間" in first_row and "教師姓名" in first_row:
        headers = first_row
        data_rows = all_rows[1:]
    else:
        headers = LOG_HEADERS
        data_rows = all_rows
    records = []
    for r in data_rows:
        if not any(cell.strip() for cell in r):
            continue
        padded = r + [""] * max(0, len(headers) - len(r))
        records.append({headers[i]: padded[i] for i in range(len(headers))})
    return records


def _clean_header(val: str) -> str:
    return str(val or "").replace("\ufeff", "").replace("\u3000", "").replace("\n", "").strip()


def _clean_text(val: str) -> str:
    return str(val or "").replace("\u3000", "").strip()


def _verify_account_admin_permission(operator_user: str = None, operator_role: str = None):
    """後端強制驗證：確認操作者已登入且具備帳號管理／新增權限"""
    op_u = _clean_text(
        operator_user if operator_user is not None else st.session_state.get("auth_user", "")
    )
    if not op_u:
        raise PermissionError("請先登入有權限的帳號後再執行此操作")

    op_r = normalize_role(
        operator_role if operator_role is not None else st.session_state.get("auth_role", "一般")
    )
    if op_r != "最高權限" and "👥 帳號管理" not in load_role_permissions()["tabs"].get(op_r, []):
        raise PermissionError(f"權限不足：「{op_r}」目前未開放「帳號管理」功能")
    allowed = get_manageable_roles(op_r)
    if not allowed:
        raise PermissionError(f"權限不足：「{op_r}」無法新增或管理帳號")
    return op_u, op_r, allowed


@st.cache_data(ttl=15)
def load_hr_accounts():
    ws = get_gsheet_workbook().worksheet(ACCOUNT_SHEET_NAME)
    all_rows = ws.get_all_values()
    if not all_rows:
        return []
    first_row = [_clean_header(c) for c in all_rows[0]]
    if "帳號" in first_row and "密碼" in first_row:
        headers = first_row
        data_rows = all_rows[1:]
    else:
        headers = ACCOUNT_HEADERS
        data_rows = all_rows
    records = []
    for r in data_rows:
        if not any(_clean_text(cell) for cell in r):
            continue
        padded = r + [""] * max(0, len(headers) - len(r))
        records.append({headers[i]: _clean_text(padded[i]) for i in range(len(headers))})
    return records


def upsert_user_password(
    user_code: str, new_raw_pwd: str, user_name: str = "", default_role: str = "一般"
):
    sh = get_gsheet_workbook()
    ws_acc = get_or_create_worksheet(sh, ACCOUNT_SHEET_NAME, ACCOUNT_HEADERS)
    all_rows = ws_acc.get_all_values()
    target_u = _clean_text(user_code)
    clean_pwd = _clean_text(new_raw_pwd)
    if not clean_pwd:
        raise ValueError("新密碼不可為空")

    # 一律使用 SHA-256 加密儲存
    hashed_pwd = hash_password(clean_pwd)
    norm_role = normalize_role(default_role)
    now_str = datetime.now(TW_TZ).strftime("%Y/%m/%d %H:%M")

    headers, has_header = _ensure_account_title_col(ws_acc, all_rows)
    if has_header:
        acc_idx = headers.index("帳號") if "帳號" in headers else 0
        pwd_idx = headers.index("密碼") if "密碼" in headers else 1
        name_idx = headers.index("姓名") if "姓名" in headers else 2
        role_idx = headers.index("角色") if "角色" in headers else 3
        time_idx = headers.index("建立時間") if "建立時間" in headers else 4
        start_row_idx = 1
    else:
        acc_idx, pwd_idx, name_idx, role_idx, time_idx = 0, 1, 2, 3, 4
        start_row_idx = 0

    for i in range(start_row_idx, len(all_rows)):
        row = all_rows[i]
        if len(row) > acc_idx and _clean_text(row[acc_idx]).lower() == target_u.lower():
            ws_acc.update_cell(i + 1, pwd_idx + 1, hashed_pwd)
            if _clean_text(user_name) and (len(row) <= name_idx or not _clean_text(row[name_idx])):
                ws_acc.update_cell(i + 1, name_idx + 1, _clean_text(user_name))
            load_hr_accounts.clear()
            return "updated"

    new_row = [""] * len(headers)
    if acc_idx < len(new_row):
        new_row[acc_idx] = target_u
    if pwd_idx < len(new_row):
        new_row[pwd_idx] = hashed_pwd
    if name_idx < len(new_row):
        new_row[name_idx] = _clean_text(user_name)
    if role_idx < len(new_row):
        new_row[role_idx] = norm_role
    if time_idx < len(new_row):
        new_row[time_idx] = now_str

    ws_acc.append_row(new_row, value_input_option="RAW")
    load_hr_accounts.clear()
    return "inserted"


def _find_account_email_idx(headers: list) -> int:
    for cand in ("電子郵件", "Email", "email"):
        if cand in headers:
            return headers.index(cand)
    return -1


def _ensure_account_extra_cols(ws_acc, all_rows: list) -> tuple:
    """確保人事帳號工作表含「職稱」與「電子郵件」欄位；回傳 (headers, has_header)"""
    clean_first = [_clean_header(c) for c in all_rows[0]] if all_rows else []
    if clean_first and "帳號" in clean_first:
        headers = list(clean_first)
        missing = []
        if "職稱" not in headers:
            missing.append("職稱")
        if _find_account_email_idx(headers) < 0:
            missing.append("電子郵件")
        if missing:
            needed_cols = len(headers) + len(missing)
            try:
                if hasattr(ws_acc, "col_count") and ws_acc.col_count < needed_cols:
                    ws_acc.resize(cols=needed_cols)
            except Exception:
                pass
            for col_name in missing:
                headers.append(col_name)
                ws_acc.update_cell(1, len(headers), col_name)
        return headers, True
    return list(ACCOUNT_HEADERS), False


def _ensure_account_title_col(ws_acc, all_rows: list) -> tuple:
    """向下相容別名：確保含「職稱」與「電子郵件」欄位"""
    return _ensure_account_extra_cols(ws_acc, all_rows)


def create_new_account(
    user_code: str,
    raw_pwd: str,
    user_name: str = "",
    role: str = "一般",
    user_title: str = "",
    user_email: str = "",
    operator_user: str = None,
    operator_role: str = None,
):
    """新增帳號（後端強制驗證權限，密碼以 SHA-256 加密，防重複帳號）"""
    _, op_r, allowed = _verify_account_admin_permission(operator_user, operator_role)

    target_u = _clean_text(user_code)
    clean_pwd = _clean_text(raw_pwd)
    clean_name = _clean_text(user_name)
    clean_title = _clean_text(user_title)
    clean_email = _clean_text(user_email)
    norm_role = normalize_role(role)

    if norm_role not in allowed:
        raise PermissionError(f"權限不足：「{op_r}」不可建立「{norm_role}」階層帳號")
    if not target_u or not clean_pwd:
        raise ValueError("帳號與密碼皆不可為空")
    if len(clean_pwd) < 4:
        raise ValueError("密碼長度至少需 4 個字元")
    if clean_email and not _EMAIL_SIMPLE_RE.match(clean_email):
        raise ValueError(f"電子郵件格式不正確：{clean_email}")

    sh = get_gsheet_workbook()
    ws_acc = get_or_create_worksheet(sh, ACCOUNT_SHEET_NAME, ACCOUNT_HEADERS)
    all_rows = ws_acc.get_all_values()

    headers, has_header = _ensure_account_extra_cols(ws_acc, all_rows)
    if has_header:
        acc_idx = headers.index("帳號") if "帳號" in headers else 0
        pwd_idx = headers.index("密碼") if "密碼" in headers else 1
        name_idx = headers.index("姓名") if "姓名" in headers else 2
        role_idx = headers.index("角色") if "角色" in headers else 3
        time_idx = headers.index("建立時間") if "建立時間" in headers else 4
        title_idx = headers.index("職稱") if "職稱" in headers else 5
        email_idx = _find_account_email_idx(headers)
        if email_idx < 0:
            email_idx = 6
        start_row_idx = 1
    else:
        acc_idx, pwd_idx, name_idx, role_idx, time_idx, title_idx, email_idx = 0, 1, 2, 3, 4, 5, 6
        start_row_idx = 0

    for row in all_rows[start_row_idx:]:
        if len(row) > acc_idx and _clean_text(row[acc_idx]).lower() == target_u.lower():
            raise ValueError(f"帳號「{target_u}」已存在，請改用其他帳號或直接登入")

    hashed_pwd = hash_password(clean_pwd)
    now_str = datetime.now(TW_TZ).strftime("%Y/%m/%d %H:%M")
    new_row = [""] * len(headers)
    if acc_idx < len(new_row):
        new_row[acc_idx] = target_u
    if pwd_idx < len(new_row):
        new_row[pwd_idx] = hashed_pwd
    if name_idx < len(new_row):
        new_row[name_idx] = clean_name
    if role_idx < len(new_row):
        new_row[role_idx] = norm_role
    if time_idx < len(new_row):
        new_row[time_idx] = now_str
    if title_idx < len(new_row):
        new_row[title_idx] = clean_title
    if email_idx < len(new_row):
        new_row[email_idx] = clean_email

    ws_acc.append_row(new_row, value_input_option="RAW")
    load_hr_accounts.clear()


def update_user_account(
    orig_user_code: str,
    new_user_code: str = None,
    new_name: str = None,
    new_title: str = None,
    new_email: str = None,
    new_role: str = None,
    new_raw_pwd: str = "",
    operator_user: str = None,
    operator_role: str = None,
) -> bool:
    """完整編輯帳號（帳號／姓名／職稱／電子郵件／角色／選填重設密碼，後端強制驗證權限）"""
    op_u, op_r, allowed = _verify_account_admin_permission(operator_user, operator_role)
    orig_u = _clean_text(orig_user_code)
    target_new_u = _clean_text(new_user_code) if new_user_code is not None else orig_u
    if not target_new_u:
        raise ValueError("帳號不可為空")

    clean_pwd = _clean_text(new_raw_pwd)
    if clean_pwd and len(clean_pwd) < 4:
        raise ValueError("新密碼長度至少需 4 個字元")

    clean_email = _clean_text(new_email) if new_email is not None else None
    if clean_email and not _EMAIL_SIMPLE_RE.match(clean_email):
        raise ValueError(f"電子郵件格式不正確：{clean_email}")

    sh = get_gsheet_workbook()
    ws_acc = get_or_create_worksheet(sh, ACCOUNT_SHEET_NAME, ACCOUNT_HEADERS)
    all_rows = ws_acc.get_all_values()
    if not all_rows:
        return False

    headers, has_header = _ensure_account_extra_cols(ws_acc, all_rows)
    start_row_idx = 1 if has_header else 0
    acc_idx = headers.index("帳號") if "帳號" in headers else 0
    pwd_idx = headers.index("密碼") if "密碼" in headers else 1
    name_idx = headers.index("姓名") if "姓名" in headers else 2
    role_idx = headers.index("角色") if "角色" in headers else 3
    title_idx = headers.index("職稱") if "職稱" in headers else 5
    email_idx = _find_account_email_idx(headers)
    if email_idx < 0:
        email_idx = 6

    target_row_i = None
    for i in range(start_row_idx, len(all_rows)):
        row = all_rows[i]
        if len(row) > acc_idx and _clean_text(row[acc_idx]).lower() == orig_u.lower():
            target_row_i = i
            break
    if target_row_i is None:
        return False

    # 若修改帳號名稱，檢查是否與其他帳號重複
    if target_new_u.lower() != orig_u.lower():
        for i in range(start_row_idx, len(all_rows)):
            if i == target_row_i:
                continue
            row = all_rows[i]
            if len(row) > acc_idx and _clean_text(row[acc_idx]).lower() == target_new_u.lower():
                raise ValueError(f"帳號「{target_new_u}」已存在，請改用其他帳號")

    row = all_rows[target_row_i]
    cur_role = normalize_role(row[role_idx]) if len(row) > role_idx else "一般"
    is_self = (orig_u.lower() == op_u.lower())
    if not is_self and op_r != "最高權限" and (
        ROLE_LEVELS.get(cur_role, 1) >= ROLE_LEVELS.get(op_r, 1) or cur_role not in allowed
    ):
        raise PermissionError(f"權限不足：不可編輯「{cur_role}」階層帳號")

    norm_new_role = normalize_role(new_role) if new_role is not None else cur_role
    if is_self and norm_new_role != cur_role:
        raise PermissionError("不可調整自己帳號的權限階層")
    if not is_self and norm_new_role not in allowed:
        raise PermissionError(f"權限不足：「{op_r}」不可指派「{norm_new_role}」階層")

    row_num = target_row_i + 1
    ws_acc.update_cell(row_num, acc_idx + 1, target_new_u)
    if new_name is not None:
        ws_acc.update_cell(row_num, name_idx + 1, _clean_text(new_name))
    if new_title is not None:
        ws_acc.update_cell(row_num, title_idx + 1, _clean_text(new_title))
    if clean_email is not None:
        ws_acc.update_cell(row_num, email_idx + 1, clean_email)
    if not is_self:
        ws_acc.update_cell(row_num, role_idx + 1, norm_new_role)
    if clean_pwd:
        ws_acc.update_cell(row_num, pwd_idx + 1, hash_password(clean_pwd))

    load_hr_accounts.clear()
    return True


def update_account_role(
    user_code: str,
    new_role: str,
    operator_user: str = None,
    operator_role: str = None,
) -> bool:
    """更新指定帳號的權限階層（後端強制驗證權限）"""
    op_u, op_r, allowed = _verify_account_admin_permission(operator_user, operator_role)
    target_u = _clean_text(user_code)
    norm_new_role = normalize_role(new_role)

    if target_u.lower() == op_u.lower():
        raise PermissionError("不可調整自己帳號的權限階層")
    if norm_new_role not in allowed:
        raise PermissionError(f"權限不足：「{op_r}」不可指派「{norm_new_role}」階層")

    sh = get_gsheet_workbook()
    ws_acc = get_or_create_worksheet(sh, ACCOUNT_SHEET_NAME, ACCOUNT_HEADERS)
    all_rows = ws_acc.get_all_values()
    if not all_rows:
        return False

    clean_first = [_clean_header(c) for c in all_rows[0]]
    has_header = "帳號" in clean_first
    if has_header:
        acc_idx = clean_first.index("帳號")
        role_idx = clean_first.index("角色") if "角色" in clean_first else 3
        start_row_idx = 1
    else:
        acc_idx, role_idx = 0, 3
        start_row_idx = 0

    for i in range(start_row_idx, len(all_rows)):
        row = all_rows[i]
        if len(row) > acc_idx and _clean_text(row[acc_idx]).lower() == target_u.lower():
            cur_role = normalize_role(row[role_idx]) if len(row) > role_idx else "一般"
            if op_r != "最高權限" and (
                ROLE_LEVELS.get(cur_role, 1) >= ROLE_LEVELS.get(op_r, 1)
                or cur_role not in allowed
            ):
                raise PermissionError(f"權限不足：不可調整「{cur_role}」階層帳號")
            ws_acc.update_cell(i + 1, role_idx + 1, norm_new_role)
            load_hr_accounts.clear()
            return True
    return False


def delete_user_account(
    user_code: str,
    operator_user: str = None,
    operator_role: str = None,
) -> bool:
    """刪除指定帳號（後端強制驗證權限）"""
    op_u, op_r, allowed = _verify_account_admin_permission(operator_user, operator_role)
    target_u = _clean_text(user_code)

    if target_u.lower() == op_u.lower():
        raise PermissionError("不可刪除自己目前登入的帳號")

    sh = get_gsheet_workbook()
    ws_acc = sh.worksheet(ACCOUNT_SHEET_NAME)
    all_rows = ws_acc.get_all_values()
    if not all_rows:
        return False

    clean_first = [_clean_header(c) for c in all_rows[0]]
    has_header = "帳號" in clean_first
    if has_header:
        acc_idx = clean_first.index("帳號")
        role_idx = clean_first.index("角色") if "角色" in clean_first else 3
        start_row_idx = 1
    else:
        acc_idx, role_idx = 0, 3
        start_row_idx = 0

    for i in range(start_row_idx, len(all_rows)):
        row = all_rows[i]
        if len(row) > acc_idx and _clean_text(row[acc_idx]).lower() == target_u.lower():
            cur_role = normalize_role(row[role_idx]) if len(row) > role_idx else "一般"
            if op_r != "最高權限" and (
                ROLE_LEVELS.get(cur_role, 1) >= ROLE_LEVELS.get(op_r, 1)
                or cur_role not in allowed
            ):
                raise PermissionError(f"權限不足：不可刪除「{cur_role}」階層帳號")
            ws_acc.delete_rows(i + 1)
            load_hr_accounts.clear()
            return True
    return False


def migrate_plaintext_passwords_to_sha256(
    operator_user: str = None,
    operator_role: str = None,
) -> int:
    """將人事帳號工作表中尚未加密的舊明碼批次轉換為 SHA-256（僅限最高權限）"""
    _, op_r, _ = _verify_account_admin_permission(operator_user, operator_role)
    if op_r != "最高權限":
        raise PermissionError("僅「最高權限」可執行批次密碼加密轉換")

    sh = get_gsheet_workbook()
    ws_acc = get_or_create_worksheet(sh, ACCOUNT_SHEET_NAME, ACCOUNT_HEADERS)
    all_rows = ws_acc.get_all_values()
    if not all_rows:
        return 0

    clean_first = [_clean_header(c) for c in all_rows[0]]
    has_header = "帳號" in clean_first
    if has_header:
        acc_idx = clean_first.index("帳號")
        pwd_idx = clean_first.index("密碼") if "密碼" in clean_first else 1
        start_row_idx = 1
    else:
        acc_idx, pwd_idx = 0, 1
        start_row_idx = 0

    converted = 0
    for i in range(start_row_idx, len(all_rows)):
        row = all_rows[i]
        if len(row) > max(acc_idx, pwd_idx) and _clean_text(row[acc_idx]) and _clean_text(row[pwd_idx]):
            raw_p = _clean_text(row[pwd_idx])
            if not is_sha256_hash(raw_p):
                ws_acc.update_cell(i + 1, pwd_idx + 1, hash_password(raw_p))
                converted += 1
    if converted > 0:
        load_hr_accounts.clear()
    return converted

@st.cache_data(ttl=15)
def load_audit_logs():
    ws = get_gsheet_workbook().worksheet(AUDIT_SHEET_NAME)
    return ws.get_all_records()


DEFAULT_AUDIT_HEADERS = [
    "時間", "操作者", "來源IP", "班級名稱", "星期", "節次",
    "原科目", "新科目", "原教師", "新教師", "原教室/備註", "新教室/備註",
]

KPI_TARGET_MAP = {
    "download": ("累計下載／出單", LOG_SHEET_NAME, LOG_HEADERS),
    "audit": ("課表異動筆數", AUDIT_SHEET_NAME, DEFAULT_AUDIT_HEADERS),
    "notify": ("調課通知總數", NOTIFY_SHEET_NAME, NOTIFY_HEADERS),
    "feedback": ("意見回饋數", FEEDBACK_SHEET_NAME, FEEDBACK_HEADERS),
}


def _clear_kpi_cache(target_key: str):
    if target_key == "download":
        load_download_logs.clear()
    elif target_key == "audit":
        load_audit_logs.clear()
    elif target_key == "notify":
        load_swap_notifications.clear()
    elif target_key == "feedback":
        load_feedbacks.clear()


def clear_kpi_records(
    target_keys: list,
    operator_user: str = None,
    operator_role: str = None,
) -> dict:
    """清除指定 KPI 工作表資料列（保留標題列，後端強制驗證權限）"""
    op_u = _clean_text(
        operator_user if operator_user is not None else st.session_state.get("auth_user", "")
    )
    op_r = normalize_role(
        operator_role if operator_role is not None else st.session_state.get("auth_role", "一般")
    )
    if not op_u or ROLE_LEVELS.get(op_r, 1) < 4:
        raise PermissionError("權限不足：僅「最高權限」與「高權限」可清除 KPI 統計紀錄")

    sh = get_gsheet_workbook()
    results = {}
    for key in target_keys:
        if key not in KPI_TARGET_MAP:
            continue
        label, sheet_name, default_headers = KPI_TARGET_MAP[key]
        try:
            ws = sh.worksheet(sheet_name)
        except gspread.WorksheetNotFound:
            results[label] = 0
            continue
        all_rows = ws.get_all_values()
        if not all_rows:
            results[label] = 0
            continue
        first_row = [_clean_header(c) for c in all_rows[0]]
        if any(h in first_row for h in ("時間", "通知時間", "操作者", "意見內容")):
            header_row = all_rows[0]
            cleared_cnt = sum(1 for r in all_rows[1:] if any(_clean_text(c) for c in r))
        else:
            header_row = default_headers
            cleared_cnt = sum(1 for r in all_rows if any(_clean_text(c) for c in r))
        ws.clear()
        ws.update(values=[header_row], range_name="A1", value_input_option="RAW")
        _clear_kpi_cache(key)
        results[label] = cleared_cnt
    return results


@st.dialog("🧹 確認清除統計紀錄")
def confirm_clear_kpi_dialog(target_keys: list, user_now: str, role_now: str):
    labels = [KPI_TARGET_MAP[k][0] for k in target_keys if k in KPI_TARGET_MAP]
    st.warning(
        "即將清除以下紀錄（保留工作表標題列，**清除後無法復原**）：\n\n"
        + "\n".join(f"- **{lb}**" for lb in labels)
    )
    if "download" in target_keys:
        st.caption("ℹ️ 清除「累計下載／出單」只會清空『下載紀錄』，不會刪除教師個人的『調代課紀錄』。")
    c1, c2 = st.columns(2)
    with c1:
        if st.button("✅ 確認清除", type="primary", use_container_width=True, key="btn_confirm_kpi_clr"):
            try:
                res = clear_kpi_records(
                    target_keys,
                    operator_user=user_now,
                    operator_role=role_now,
                )
                detail = "、".join(f"{k} {v} 筆" for k, v in res.items())
                st.session_state["kpi_alert"] = ("success", f"✅ 已清除完成：{detail}")
            except Exception as e:
                st.session_state["kpi_alert"] = ("error", f"❌ 清除失敗：{e}")
            st.rerun()
    with c2:
        if st.button("取消", use_container_width=True, key="btn_cancel_kpi_clr"):
            st.rerun()


def update_timetable_cell(
    target_class: str,
    target_day: str,
    target_period: str,
    new_subject: str,
    new_teacher: str,
    new_room: str,
    operator: str,
):
    sh = get_gsheet_workbook()
    ws_main = get_worksheet_by_gid(sh, SHEET_GID)
    all_values = ws_main.get_all_values()
    if not all_values:
        raise ValueError("主課表為空")

    headers = [str(c).replace("\ufeff", "").replace("\n", "").strip() for c in all_values[0]]
    col_map = {h: i for i, h in enumerate(headers)}
    c_idx, d_idx, p_idx = col_map.get("班級名稱"), col_map.get("星期"), col_map.get("節次")
    s_idx, t_idx, r_idx = col_map.get("科目"), col_map.get("教師姓名"), col_map.get("教室/備註")

    if None in (c_idx, d_idx, p_idx, s_idx, t_idx):
        raise ValueError(f"主課表缺少必要欄位，目前欄位：{headers}")

    found_row_num = None
    old_subj = old_teacher = old_room = ""
    for r_i, row in enumerate(all_values[1:], start=2):
        rc = row[c_idx].strip() if c_idx < len(row) else ""
        rd = row[d_idx].strip() if d_idx < len(row) else ""
        rp = row[p_idx].strip() if p_idx < len(row) else ""
        if rc == target_class and rd == target_day and rp == target_period:
            found_row_num = r_i
            old_subj = row[s_idx].strip() if s_idx < len(row) else ""
            old_teacher = row[t_idx].strip() if t_idx < len(row) else ""
            old_room = row[r_idx].strip() if (r_idx is not None and r_idx < len(row)) else ""
            break

    if found_row_num is None:
        raise ValueError(f"找不到 {target_class} 星期{target_day} {target_period} 的資料列")

    ws_main.update_cell(found_row_num, s_idx + 1, new_subject.strip())
    ws_main.update_cell(found_row_num, t_idx + 1, new_teacher.strip())
    if r_idx is not None:
        ws_main.update_cell(found_row_num, r_idx + 1, new_room.strip())

    try:
        ws_audit = sh.worksheet(AUDIT_SHEET_NAME)
        ip, _ = get_client_info()
        now_str = datetime.now(TW_TZ).strftime("%Y/%m/%d %H:%M:%S")
        ws_audit.append_row([
            now_str, operator, ip, target_class, target_day, target_period,
            old_subj, new_subject.strip(), old_teacher, new_teacher.strip(),
            old_room, new_room.strip(),
        ])
        load_audit_logs.clear()
    except Exception:
        pass

    load_timetable_from_gsheet.clear()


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
    now_dt = datetime.now(TW_TZ)
    start_t = PERIOD_START_TIME.get(period_str, time(8, 0))
    lesson_dt = datetime.combine(lesson_date, start_t, tzinfo=TW_TZ)
    return lesson_dt < now_dt


def sort_swap_items(items: list) -> list:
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


# ---------- 先讀取課表資料 ----------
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

sys_flags = load_system_flags()

# ---------- 初始化 Session State ----------
for k, v in {
    "swap_cart": [],
    "swap_alert": None,
    "acc_alert": None,
    "pwd_alert": None,
    "kpi_alert": None,
    "selected_orig_lbl": "請選擇",
    "last_teacher_a": "請選擇",
    "login_captcha_code": "",
    "login_captcha_ver": 0,
    "fp_captcha_code": "",
    "fp_captcha_ver": 0,
    "force_acct_captcha": False,
    "login_auth_alert": None,
    "fp_alert": None,
    "idle_logout_msg": None,
    "perm_alert": None,
    "sys_cfg_alert": None,
    "login_alert_cfg_alert": None,
    "preview_role": "最高權限",
    "active_admin_page": MAIN_HOME_PAGE,
}.items():
    if k not in st.session_state:
        st.session_state[k] = v

# ---------- 閒置 5 分鐘自動登出檢查 ----------
if st.session_state.get("auth_user"):
    now_ts = datetime.now(TW_TZ).timestamp()
    last_ts = st.session_state.get("last_activity_ts", now_ts)
    if (now_ts - last_ts) >= IDLE_TIMEOUT_SECONDS:
        clear_auth_session()
        st.session_state.idle_logout_msg = "⏰ 系統偵測到您已閒置超過 5 分鐘，為保護帳號安全已自動登出，請重新登入。"
        st.rerun()
    else:
        st.session_state.last_activity_ts = now_ts

# ---------- 側邊欄：字體顯示設定 + 個人資訊／紀錄 ----------
with st.sidebar:
    st.header("🎨 顯示設定")
    font_choice = st.selectbox(
        "網頁字型",
        ["系統預設黑體", "微軟正黑體", "標楷體", "新細明體"],
        index=0,
    )
    font_size = st.slider("網頁字體大小 (px)", min_value=14, max_value=24, value=20)
    docx_font_choice = st.selectbox(
        "調代課單 Word 字型",
        ["標楷體", "微軟正黑體", "新細明體"],
        index=0,
    )

    if st.session_state.get("auth_user"):
        st.divider()
        with st.expander("👤 帳號資訊與個人紀錄", expanded=True):
            if st.session_state.pwd_alert:
                lv, msg = st.session_state.pwd_alert
                if lv == "success":
                    st.success(msg)
                else:
                    st.error(msg)
                st.session_state.pwd_alert = None

            disp_user = st.session_state.auth_user
            disp_name = st.session_state.get("auth_name", "").strip()
            disp_role = normalize_role(st.session_state.get("auth_role", "一般"))
            st.session_state.auth_role = disp_role

            if disp_role == "一般" and disp_name:
                st.success(f"已登入：**{disp_name}**（職編：{disp_user}｜階層：{disp_role}）")
            elif disp_name:
                st.success(f"已登入：**{disp_name}**（{disp_user}｜階層：{disp_role}）")
            else:
                st.success(f"已登入：**{disp_user}**（階層：{disp_role}）")
            disp_title = get_user_display_title(
                df_total,
                user_code=disp_user,
                user_name=disp_name,
                account_title=st.session_state.get("auth_title", ""),
            )
            st.caption(get_greeting_by_time(disp_name or disp_user, title=disp_title))
            st.caption("⏳ 閒置超過 5 分鐘將自動登出。")

            pwd_exp_title = "🔑 修改密碼（SHA-256 加密）" if disp_role == "最高權限" else "🔑 修改密碼"
            with st.expander(pwd_exp_title):
                with st.form("change_pwd_form", clear_on_submit=True):
                    ch_p1 = st.text_input("新密碼（至少 4 碼）", type="password")
                    ch_p2 = st.text_input("再次輸入新密碼", type="password")
                    pwd_submitted = st.form_submit_button("💾 儲存新密碼", type="primary", use_container_width=True)
                    if pwd_submitted:
                        clean_p1 = ch_p1.replace("\u3000", "").strip()
                        clean_p2 = ch_p2.replace("\u3000", "").strip()
                        if not clean_p1 or not clean_p2:
                            st.error("⚠️ 新密碼與確認密碼皆不可為空。")
                        elif len(clean_p1) < 4:
                            st.error("⚠️ 密碼長度至少需 4 個字元。")
                        elif clean_p1 != clean_p2:
                            st.error("⚠️ 兩次輸入的密碼不一致。")
                        else:
                            try:
                                upsert_user_password(
                                    disp_user,
                                    clean_p1,
                                    user_name=disp_name,
                                    default_role=disp_role,
                                )
                                st.session_state.pwd_alert = (
                                    "success",
                                    "✅ 密碼已透過 SHA-256 加密儲存！" if disp_role == "最高權限" else "✅ 密碼已更新！",
                                )
                                st.rerun()
                            except Exception as e:
                                st.session_state.pwd_alert = (
                                    "error",
                                    f"❌ 密碼儲存失敗：{e}",
                                )
                                st.rerun()

            with st.expander("📋 我的調代課紀錄（最近 5 筆）", expanded=True):
                try:
                    my_logs_sb = [
                        r for r in load_teacher_swap_logs()
                        if str(r.get("職編", "")).strip().lower() == disp_user.lower()
                    ]
                    if not my_logs_sb:
                        st.caption("目前尚無個人調代課紀錄。")
                    else:
                        for r in reversed(my_logs_sb[-5:]):
                            st.markdown(
                                f"- **{r.get('時間', '')[:10]}**｜{r.get('假別', '')} {r.get('節數', '')} 節  \n"
                                f"  <span style='font-size:0.85em;opacity:0.85;'>{html.escape(r.get('調代課明細', '')[:36])}...</span>",
                                unsafe_allow_html=True,
                            )
                except Exception:
                    st.caption("暫時無法讀取紀錄。")

            if st.button("登出", use_container_width=True):
                clear_auth_session()
                st.rerun()

        real_role_sb = normalize_role(st.session_state.get("auth_role", "一般"))
        st.session_state.auth_role = real_role_sb
        if real_role_sb == "最高權限":
            st.divider()
            st.markdown("### 👁️ 切換檢視視角")
            if st.session_state.get("preview_role") not in ROLE_HIERARCHY:
                st.session_state["preview_role"] = "最高權限"
            _cur_role = st.selectbox(
                "選擇模擬的權限階層",
                options=ROLE_HIERARCHY,
                format_func=lambda r: (
                    f"{r}（Lv.{ROLE_LEVELS[r]}｜預設）"
                    if r == "最高權限"
                    else f"{r}（Lv.{ROLE_LEVELS[r]}）"
                ),
                key="preview_role",
            )
            if _cur_role != "最高權限":
                st.warning(
                    f"目前為「**{_cur_role}（Lv.{ROLE_LEVELS[_cur_role]}）**」預覽視角（實際仍為最高權限）。"
                )
                st.button(
                    "↩️ 切回最高權限",
                    use_container_width=True,
                    key="btn_reset_preview_sb",
                    on_click=_reset_preview_role,
                )
        else:
            st.session_state.pop("preview_role", None)
            _cur_role = real_role_sb

        _perm_cfg_sb = load_role_permissions()
        _allowed_adm_sb = list(_perm_cfg_sb["tabs"].get(_cur_role, []))
        if _cur_role == "最高權限":
            _allowed_adm_sb.append(PERM_CONFIG_TAB_NAME)

        if _allowed_adm_sb:
            st.divider()
            st.markdown("### 🛠️ 管理後台")
            _nav_options = [MAIN_HOME_PAGE] + _allowed_adm_sb
            if st.session_state.get("active_admin_page") not in _nav_options:
                st.session_state["active_admin_page"] = MAIN_HOME_PAGE
            st.radio(
                "切換管理功能",
                options=_nav_options,
                key="active_admin_page",
                label_visibility="collapsed",
            )
        else:
            st.session_state["active_admin_page"] = MAIN_HOME_PAGE

FONT_CSS_MAP = {
    "系統預設黑體": "sans-serif",
    "微軟正黑體": '"Microsoft JhengHei", "微軟正黑體", sans-serif',
    "標楷體": '"DFKai-SB", "BiauKai", "標楷體", serif',
    "新細明體": '"PMingLiU", "新細明體", serif',
}

# ---------- 固定淺色配色 ----------
bg_app = "#f8fafc"
bg_sidebar = "#f1f5f9"
bg_surface = "#ffffff"
bg_surface_alt = "#fafbfc"
bg_hover = "#e2e8f0"
text_main = "#111827"
text_muted = "#374151"
border_col = "#cbd5e1"
tab_bg = "#f0f4f8"
tab_text = "#111827"
info_bg = "#f0f7ff"
info_border = "#0969da"
cart_bg = "#fff8e1"
cart_text = "#111827"
kpi_bg = "linear-gradient(135deg, #ffffff 0%, #f0f7ff 100%)"
btn_bg = "#ffffff"
btn_text = "#111827"
dialog_bg = "#ffffff"
footer_warn_bg = "#fff8c5"
footer_warn_border = "#bf8700"
footer_warn_text = "#7d4e00"
color_scheme_css = "light"
alert_css = """
    div[data-testid="stAlert"] p,
    div[data-testid="stAlert"] li,
    div[data-testid="stAlert"] span,
    div[data-testid="stAlert"] strong,
    div[data-testid="stAlert"] b {
        color: #111827 !important;
    }
    """

st.markdown(
    f"""
    <style>
    /* ===== 1. 全域背景與主文字 ===== */
    .stApp {{
        color-scheme: {color_scheme_css} !important;
        background-color: {bg_app} !important;
        color: {text_main} !important;
    }}
    section[data-testid="stSidebar"],
    section[data-testid="stSidebar"] > div {{
        background-color: {bg_sidebar} !important;
        color: {text_main} !important;
    }}
    html, body, [class*="css"] {{
        font-family: {FONT_CSS_MAP[font_choice]} !important;
        font-size: {font_size}px !important;
    }}

    /* ===== 2. 彈跳視窗 (st.dialog) 全層級固定淺色 ===== */
    div[role="dialog"],
    div[role="dialog"] > div,
    div[role="dialog"] > div > div,
    div[role="dialog"] section,
    div[role="dialog"] header,
    div[role="dialog"] main,
    div[role="dialog"] div[data-testid="stVerticalBlock"],
    div[role="dialog"] div[data-testid="stHorizontalBlock"],
    div[role="dialog"] div[data-testid="stElementContainer"],
    div[role="dialog"] div[data-testid="stMarkdown"],
    div[role="dialog"] div[data-testid="stMarkdownContainer"],
    div[data-testid="stDialog"],
    div[data-testid="stDialog"] > div,
    div[data-testid="stDialog"] > div > div,
    div[data-testid="stModal"],
    div[data-testid="stModal"] > div,
    div[data-baseweb="modal"],
    div[data-baseweb="modal"] > div {{
        color-scheme: {color_scheme_css} !important;
        background-color: {dialog_bg} !important;
        color: {text_main} !important;
    }}
    div[role="dialog"] h1,
    div[role="dialog"] h2,
    div[role="dialog"] h3,
    div[role="dialog"] h4,
    div[role="dialog"] h5,
    div[role="dialog"] p,
    div[role="dialog"] span,
    div[role="dialog"] label,
    div[role="dialog"] small,
    div[role="dialog"] strong,
    div[role="dialog"] b,
    div[role="dialog"] div[data-testid="stCaptionContainer"] *,
    div[role="dialog"] div[data-testid="stCheckbox"] label *,
    div[role="dialog"] div[data-testid="stRadio"] label *,
    div[role="dialog"] div[data-testid="stWidgetLabel"] *,
    div[role="dialog"] div[data-testid="stMarkdownContainer"] * {{
        color: {text_main} !important;
    }}
    div[role="dialog"] button[aria-label="Close"],
    div[role="dialog"] button[aria-label="Close"] svg {{
        color: {text_main} !important;
        fill: {text_main} !important;
        background: transparent !important;
    }}
    div[role="dialog"] input,
    div[role="dialog"] textarea,
    div[role="dialog"] div[data-baseweb="input"],
    div[role="dialog"] div[data-baseweb="base-input"],
    div[role="dialog"] div[data-baseweb="select"],
    div[role="dialog"] div[data-baseweb="select"] > div {{
        background-color: {bg_surface} !important;
        color: {text_main} !important;
        -webkit-text-fill-color: {text_main} !important;
        border-color: {border_col} !important;
    }}
    div[role="dialog"] .tt-card * {{ background-color: transparent !important; }}
    div[role="dialog"] .tt-green {{ background-color: #dafbe1 !important; border: 1.5px solid #2da44e !important; color: #116329 !important; }}
    div[role="dialog"] .tt-green * {{ color: #116329 !important; -webkit-text-fill-color: #116329 !important; }}
    div[role="dialog"] .tt-red {{ background-color: #ffebe9 !important; border: 1.5px solid #cf222e !important; color: #82071e !important; }}
    div[role="dialog"] .tt-red * {{ color: #82071e !important; -webkit-text-fill-color: #82071e !important; }}
    div[role="dialog"] .tt-blue {{ background-color: #ddf4ff !important; border: 2px solid #0969da !important; color: #0550ae !important; }}
    div[role="dialog"] .tt-blue * {{ color: #0550ae !important; -webkit-text-fill-color: #0550ae !important; }}
    div[role="dialog"] .tt-done {{ background-color: #fbefff !important; border: 1.5px solid #8250df !important; color: #512a97 !important; }}
    div[role="dialog"] .tt-done * {{ color: #512a97 !important; -webkit-text-fill-color: #512a97 !important; }}
    div[role="dialog"] .tt-warn {{ background-color: #fff8c5 !important; border: 1.5px solid #bf8700 !important; color: #7d4e00 !important; }}
    div[role="dialog"] .tt-warn * {{ color: #7d4e00 !important; -webkit-text-fill-color: #7d4e00 !important; }}
    div[role="dialog"] .tt-banned {{ background-color: #eaeef2 !important; border: 1.5px solid #6e7781 !important; color: #424a53 !important; }}
    div[role="dialog"] .tt-banned * {{ color: #424a53 !important; -webkit-text-fill-color: #424a53 !important; }}
    div[role="dialog"] .tt-empty {{ background-color: #f8fafc !important; border: 1.5px dashed #94a3b8 !important; color: #475569 !important; }}
    div[role="dialog"] .tt-empty * {{ color: #475569 !important; -webkit-text-fill-color: #475569 !important; }}

    /* ===== 3. 一般文字（主頁面 & 側邊欄） ===== */
    .stApp h1, .stApp h2, .stApp h3, .stApp h4, .stApp h5, .stApp h6,
    .stApp p, .stApp label, .stApp li, .stApp strong, .stApp b, .stApp em,
    .stApp div[data-testid="stCaptionContainer"] *,
    .stApp div[data-testid="stRadio"] label *,
    .stApp div[data-testid="stCheckbox"] label *,
    .stApp div[data-testid="stToggle"] label *,
    .stApp div[data-testid="stFileUploader"] label *,
    .stApp div[data-testid="stFileUploader"] section *,
    section[data-testid="stSidebar"] h1,
    section[data-testid="stSidebar"] h2,
    section[data-testid="stSidebar"] h3,
    section[data-testid="stSidebar"] label,
    section[data-testid="stSidebar"] p,
    section[data-testid="stSidebar"] span,
    section[data-testid="stSidebar"] strong {{
        color: {text_main} !important;
    }}

    /* ===== 3-1. 左側工具欄（Sidebar）文字大小同步跟隨滑桿 ===== */
    section[data-testid="stSidebar"] {{
        font-size: {font_size}px !important;
    }}
    section[data-testid="stSidebar"] p,
    section[data-testid="stSidebar"] li,
    section[data-testid="stSidebar"] label,
    section[data-testid="stSidebar"] label p,
    section[data-testid="stSidebar"] label span:not([data-testid="stIconMaterial"]),
    section[data-testid="stSidebar"] div[data-testid="stButton"] button,
    section[data-testid="stSidebar"] div[data-testid="stButton"] button p,
    section[data-testid="stSidebar"] div[data-testid="stFormSubmitButton"] button,
    section[data-testid="stSidebar"] div[data-testid="stFormSubmitButton"] button p,
    section[data-testid="stSidebar"] div[data-testid="stWidgetLabel"] p,
    section[data-testid="stSidebar"] div[data-testid="stWidgetLabel"] label,
    section[data-testid="stSidebar"] div[data-testid="stMarkdownContainer"] p,
    section[data-testid="stSidebar"] div[data-testid="stMarkdownContainer"] li,
    section[data-testid="stSidebar"] div[data-testid="stMarkdownContainer"] strong,
    section[data-testid="stSidebar"] div[data-testid="stAlert"] p,
    section[data-testid="stSidebar"] details[data-testid="stExpander"] > summary p,
    section[data-testid="stSidebar"] div[data-testid="stExpander"] > details > summary p,
    section[data-testid="stSidebar"] div[data-baseweb="select"] div,
    section[data-testid="stSidebar"] div[data-baseweb="select"] span,
    section[data-testid="stSidebar"] div[data-baseweb="input"] input,
    section[data-testid="stSidebar"] div[data-testid="stRadio"] label p,
    section[data-testid="stSidebar"] div[data-testid="stSlider"] div[data-testid="stTickBar"] span,
    section[data-testid="stSidebar"] div[data-testid="stThumbValue"] {{
        font-size: {font_size}px !important;
        line-height: 1.45 !important;
    }}
    section[data-testid="stSidebar"] h1 {{
        font-size: {int(font_size * 1.4)}px !important;
    }}
    section[data-testid="stSidebar"] h2 {{
        font-size: {int(font_size * 1.25)}px !important;
    }}
    section[data-testid="stSidebar"] h3 {{
        font-size: {int(font_size * 1.12)}px !important;
    }}
    section[data-testid="stSidebar"] div[data-testid="stCaptionContainer"] p,
    section[data-testid="stSidebar"] div[data-testid="stCaptionContainer"] span {{
        font-size: {max(12, int(font_size * 0.88))}px !important;
    }}
    div[data-baseweb="popover"] li[role="option"],
    div[data-baseweb="popover"] li[role="option"] * {{
        font-size: {font_size}px !important;
    }}

    /* ===== 4. Expander 折疊標題 ===== */
    details[data-testid="stExpander"] > summary,
    div[data-testid="stExpander"] > details > summary {{
        background-color: {bg_surface} !important;
        color: {text_main} !important;
        border: 1px solid {border_col} !important;
        border-radius: 8px !important;
    }}
    details[data-testid="stExpander"] > summary *,
    div[data-testid="stExpander"] > details > summary * {{
        color: {text_main} !important;
    }}

    /* ===== 5. 所有輸入框 & 下拉選單（含彈窗內的「選擇教師」）===== */
    div[data-testid="stTextInput"] input,
    div[data-testid="stTextArea"] textarea,
    div[data-testid="stDateInput"] input,
    div[data-baseweb="input"],
    div[data-baseweb="input"] input {{
        background-color: {bg_surface} !important;
        color: {text_main} !important;
        -webkit-text-fill-color: {text_main} !important;
        border-color: {border_col} !important;
    }}
    /* 側邊欄登入輸入框強制白底純黑字，避免任何主題/自動填入造成白底白字 */
    section[data-testid="stSidebar"] div[data-testid="stTextInput"] input,
    section[data-testid="stSidebar"] div[data-baseweb="input"],
    section[data-testid="stSidebar"] div[data-baseweb="base-input"] {{
        background-color: #ffffff !important;
        color: #111827 !important;
        -webkit-text-fill-color: #111827 !important;
        border-color: #cbd5e1 !important;
    }}
    div[data-baseweb="select"],
    div[data-baseweb="select"] > div,
    div[data-baseweb="select"] > div > div,
    div[data-baseweb="select"] input,
    div[data-baseweb="select"] span,
    div[data-baseweb="select"] div {{
        background-color: {bg_surface} !important;
        color: {text_main} !important;
        -webkit-text-fill-color: {text_main} !important;
        border-color: {border_col} !important;
    }}
    div[data-baseweb="select"] svg {{
        fill: {text_main} !important;
        color: {text_main} !important;
    }}
    div[data-baseweb="popover"],
    div[data-baseweb="popover"] > div,
    div[data-baseweb="menu"],
    ul[role="listbox"],
    div[role="listbox"],
    ul[role="listbox"] li,
    div[role="listbox"] li,
    li[role="option"],
    li[role="option"] * {{
        background-color: {bg_surface} !important;
        color: {text_main} !important;
        -webkit-text-fill-color: {text_main} !important;
    }}
    li[role="option"]:hover,
    li[role="option"]:hover *,
    li[role="option"][aria-selected="true"],
    li[role="option"][aria-selected="true"] * {{
        background-color: {bg_hover} !important;
        color: {text_main} !important;
    }}

    /* ===== 6. 按鈕與檔案上傳框 ===== */
    button[data-testid="baseButton-secondary"],
    button[kind="secondary"],
    div[data-testid="stFormSubmitButton"] button:not([kind="primary"]) {{
        background-color: {btn_bg} !important;
        color: {btn_text} !important;
        border: 1px solid {border_col} !important;
    }}
    button[data-testid="baseButton-secondary"] *,
    button[kind="secondary"] *,
    div[data-testid="stFormSubmitButton"] button:not([kind="primary"]) * {{
        color: {btn_text} !important;
    }}
    button[data-testid="baseButton-primary"],
    button[kind="primary"],
    div[data-testid="stFormSubmitButton"] button[kind="primary"] {{
        background-color: #0969da !important;
        border-color: #0969da !important;
        color: #ffffff !important;
    }}
    button[data-testid="baseButton-primary"] *,
    button[kind="primary"] *,
    div[data-testid="stFormSubmitButton"] button[kind="primary"] * {{
        color: #ffffff !important;
    }}
    div[data-testid="stFileUploaderDropzone"] {{
        background-color: {bg_surface} !important;
        border: 1.5px dashed {border_col} !important;
        color: {text_main} !important;
    }}

    /* ===== 7. st.success / st.info / st.warning / st.error 高對比（務必放在文字覆蓋規則之後） ===== */
    {alert_css}

    /* ===== 8. 狀態色塊卡片（固定淺色底 → 強制深色字） ===== */
    .tt-green, .tt-green * {{ color: #116329 !important; }}
    .tt-red, .tt-red * {{ color: #82071e !important; }}
    .tt-blue, .tt-blue * {{ color: #0550ae !important; }}
    .tt-done, .tt-done * {{ color: #512a97 !important; }}
    .tt-warn, .tt-warn * {{ color: #7d4e00 !important; }}
    .tt-banned, .tt-banned * {{ color: #424a53 !important; }}
    .hero-banner, .hero-banner *,
    .adm-header-box, .adm-header-box * {{ color: #ffffff !important; }}

    /* ===== 9. 調課 / 代課 醒目切換按鈕樣式 ===== */
    .swap-mode-banner {{
        font-size: 1.08em;
        font-weight: 800;
        color: {text_main} !important;
        margin: 10px 0 8px 0;
        letter-spacing: 0.5px;
    }}

    /* ===== 10. 版面與其他元件 ===== */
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
        box-shadow: 0 4px 12px rgba(9, 105, 218, 0.22);
    }}
    .hero-title {{
        font-size: 1.75em; font-weight: 800; letter-spacing: 1px; margin: 0; line-height: 1.3;
    }}
    .hero-sub {{ font-size: 0.92em; opacity: 0.9; margin-top: 4px; }}

    .login-gate-card {{
        background: {bg_surface};
        border: 1.5px solid {border_col};
        border-top: 5px solid #0969da;
        border-radius: 14px;
        padding: 40px 28px;
        margin: 26px auto;
        max-width: 680px;
        text-align: center;
        box-shadow: 0 8px 24px rgba(0,0,0,0.08);
    }}
    .login-gate-card h2 {{ color: {text_main} !important; margin-bottom: 10px; }}
    .login-gate-card p {{ color: {text_muted} !important; font-size: 1.05em; line-height: 1.7; }}

    .adm-header-box {{
        background: linear-gradient(135deg, #1e3a8a 0%, #2563eb 100%);
        color: #ffffff;
        padding: 16px 22px;
        border-radius: 12px;
        margin-bottom: 14px;
        box-shadow: 0 4px 14px rgba(37, 99, 235, 0.25);
    }}
    .adm-header-title {{ font-size: 1.45em; font-weight: 800; letter-spacing: 0.5px; }}
    .adm-header-sub {{ font-size: 0.92em; opacity: 0.92; margin-top: 4px; }}
    .kpi-card {{
        background: {kpi_bg};
        border: 1.5px solid {border_col};
        border-radius: 12px;
        padding: 16px 18px;
        margin-bottom: 14px;
        box-shadow: 0 2px 8px rgba(0,0,0,0.05);
    }}
    .kpi-label {{ color: {text_muted} !important; font-size: 0.9em; font-weight: 700; margin-bottom: 6px; }}
    .kpi-val {{ color: #0284c7 !important; font-size: 1.9em; font-weight: 800; line-height: 1.1; }}

    div[data-baseweb="tab-list"] {{
        gap: 14px !important;
        overflow-x: auto !important;
        flex-wrap: nowrap !important;
        padding: 8px 4px 12px 4px !important;
        -webkit-overflow-scrolling: touch;
    }}
    button[data-baseweb="tab"] {{
        min-height: 60px !important;
        padding: 12px 26px !important;
        border-radius: 12px !important;
        background-color: {tab_bg} !important;
        border: 2px solid {border_col} !important;
        color: {tab_text} !important;
        white-space: nowrap !important;
        transition: all 0.2s ease;
    }}
    button[data-baseweb="tab"] p,
    button[data-baseweb="tab"] div,
    button[data-baseweb="tab"] span {{
        font-size: 20px !important; font-weight: 800 !important; line-height: 1.3 !important; margin: 0 !important;
        color: {tab_text} !important;
    }}
    button[data-baseweb="tab"]:hover {{
        border-color: #0969da !important;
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
    div[data-baseweb="tab-highlight"] {{ display: none !important; }}

    .cart-card {{
        background: {cart_bg};
        color: {cart_text} !important;
        border: 1.5px solid #f59e0b;
        border-left: 6px solid #d97706;
        border-radius: 10px;
        padding: 12px 16px;
        margin-bottom: 8px;
        line-height: 1.6;
        box-shadow: 0 2px 6px rgba(217, 119, 6, 0.12);
    }}
    .cart-card b, .cart-card span {{ color: {cart_text} !important; }}
    .cart-tag-normal {{
        background: #0969da; color: #ffffff !important;
        padding: 2px 8px; border-radius: 6px; font-size: 0.85em; font-weight: 700; margin-right: 6px;
    }}
    .cart-tag-force {{
        background: #cf222e; color: #ffffff !important;
        padding: 2px 8px; border-radius: 6px; font-size: 0.85em; font-weight: 700; margin-right: 6px;
    }}
    .upload-block-card {{
        background: {bg_surface};
        border: 1.5px solid {border_col};
        border-top: 4px solid #0969da;
        border-radius: 10px;
        padding: 14px 16px;
        margin-bottom: 10px;
    }}
    .tt-table-wrap {{
        width: 100%; overflow-x: auto; -webkit-overflow-scrolling: touch;
        border-radius: 10px; border: 1px solid {border_col}; background: {bg_surface};
        box-shadow: 0 1px 4px rgba(0, 0, 0, 0.04);
    }}
    table.tt-grid {{
        width: 100%; min-width: 720px; border-collapse: collapse; table-layout: fixed;
        color: {text_main} !important;
    }}
    table.tt-grid th {{
        background: {tab_bg}; color: {text_main} !important; font-weight: 800;
        text-align: center; padding: 12px 6px; border: 1px solid {border_col}; font-size: 1.02em;
    }}
    table.tt-grid th.period-col {{ width: 86px; }}
    table.tt-grid td {{
        border: 1px solid {border_col}; padding: 10px 6px; text-align: center;
        vertical-align: middle; height: 92px; line-height: 1.4; color: {text_main} !important;
    }}
    table.tt-grid td.period-cell {{ background: {bg_surface_alt}; font-weight: 700; white-space: nowrap; color: {text_main} !important; }}
    table.tt-grid td.empty-cell {{ background: {bg_surface_alt}; color: {text_muted} !important; }}
    table.tt-grid tr.noon-row td {{
        background: #1f2328; color: #ffffff !important; font-weight: 700;
        font-size: 0.9em; height: 28px; padding: 4px; letter-spacing: 3px;
    }}
    .tt-card {{
        border-radius: 10px; padding: 12px 8px; margin-bottom: 6px; text-align: center;
        min-height: 98px; display: flex; flex-direction: column; justify-content: center; line-height: 1.4;
    }}
    .tt-empty {{ border: 1px dashed {border_col}; background-color: {bg_surface_alt}; color: {text_muted} !important; }}
    .tt-green {{ border: 1.5px solid #2da44e; background-color: #dafbe1; color: #116329 !important; }}
    .tt-red {{ border: 1.5px solid #cf222e; background-color: #ffebe9; color: #82071e !important; }}
    .tt-blue {{ border: 2px solid #0969da; background-color: #ddf4ff; color: #0550ae !important; }}
    .tt-done {{ border: 1.5px solid #8250df; background-color: #fbefff; color: #512a97 !important; }}
    .tt-warn {{ border: 1.5px solid #bf8700; background-color: #fff8c5; color: #7d4e00 !important; }}
    .tt-banned {{ border: 1.5px solid #6e7781; background-color: #eaeef2; color: #424a53 !important; }}
    .tt-normal {{ border: 1px solid {border_col}; background-color: {bg_surface}; color: {text_main} !important; }}
    .tt-normal * {{ color: {text_main} !important; }}
    .tt-subj {{ font-weight: 700; font-size: 1.08em; }}
    .tt-meta {{ font-size: 0.95em; margin-top: 3px; }}
    .tt-badge {{ font-size: 0.86em; margin-top: 4px; font-weight: 600; }}
    .noon-divider {{
        width: 100%;
        background: #1f2328 !important;
        color: #ffffff !important;
        -webkit-text-fill-color: #ffffff !important;
        font-size: 0.92em;
        font-weight: 700;
        text-align: center;
        padding: 6px 0;
        margin: 10px 0 12px 0;
        border-radius: 6px;
        letter-spacing: 6px;
        box-sizing: border-box;
    }}
    .teacher-info-box {{
        background: {info_bg}; color: {text_main} !important; border: 1px solid {border_col};
        border-left: 5px solid {info_border}; border-radius: 8px; padding: 10px 16px;
        margin: 8px 0 14px 0; font-size: 0.98em; line-height: 1.6;
    }}
    .teacher-info-box * {{ color: {text_main} !important; }}
    .footer-warning {{
        margin-top: 28px; padding: 14px 18px; background-color: {footer_warn_bg};
        border: 1.5px solid {footer_warn_border}; border-radius: 8px; text-align: center;
        font-weight: 700; font-size: 1.05em; color: {footer_warn_text} !important; line-height: 1.7;
    }}
    .footer-warning, .footer-warning * {{ color: {footer_warn_text} !important; }}
    .footer-credit {{ margin-top: 10px; padding: 10px 14px; text-align: center; font-size: 0.95em; color: {text_muted} !important; }}
    .footer-credit a {{ color: #0284c7 !important; text-decoration: none; font-weight: 600; }}
    .footer-credit a:hover {{ text-decoration: underline; }}
    @media (max-width: 768px) {{
        .block-container {{ padding-top: 0.8rem !important; padding-left: 0.6rem !important; padding-right: 0.6rem !important; max-width: 100% !important; }}
        .hero-title {{ font-size: 1.25em !important; }}
        button[data-baseweb="tab"] {{ min-height: 52px !important; padding: 10px 18px !important; }}
        button[data-baseweb="tab"] p, button[data-baseweb="tab"] div, button[data-baseweb="tab"] span {{ font-size: 17px !important; }}
    }}
    </style>
    """,
    unsafe_allow_html=True,
)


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
        f"<b>教師姓名：</b>{teacher_name}　｜　"
        f"<b>代碼：</b>{code}　｜　"
        f"<b>科別：</b>{dept}　｜　"
        f"<b>職稱/身分別：</b>{title}　｜　"
        f"<b>排課總時數：</b>{total_hours} 節　｜　"
        f"<b>超鐘數：</b>{overtime_hours} 節"
        f"{extra_html}"
        f"</div>",
        unsafe_allow_html=True,
    )


def render_responsive_timetable_html(df_sub: pd.DataFrame, mode: str = "teacher") -> str:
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
    for edge, spec in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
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
    cell, text, font_name="標楷體", size_pt=11, bold=False,
    align=WD_ALIGN_PARAGRAPH.CENTER, valign=WD_ALIGN_VERTICAL.CENTER,
    color_rgb=None, no_wrap=False,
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
    if no_wrap:
        tcPr = cell._tc.get_or_add_tcPr()
        if tcPr.find(qn("w:noWrap")) is None:
            tcPr.append(OxmlElement("w:noWrap"))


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
    teacher_name: str, leave_type: str, start_date: date, end_date: date,
    items: list, font_name: str = "標楷體",
) -> BytesIO:
    sorted_items = sort_swap_items(items)
    generated_at = datetime.now(TW_TZ).strftime("%Y/%m/%d %H:%M:%S")
    doc = Document()

    section = doc.sections[0]
    section.page_width = Cm(29.7)
    section.page_height = Cm(21.0)
    section.top_margin = Cm(0.7)
    section.bottom_margin = Cm(0.7)
    section.left_margin = Cm(0.9)
    section.right_margin = Cm(0.9)

    rows_per_page = 5
    pages = [
        sorted_items[i : i + rows_per_page]
        for i in range(0, max(len(sorted_items), 1), rows_per_page)
    ]

    roc_s_y = start_date.year - 1911
    roc_e_y = end_date.year - 1911

    col_widths = [
        1.1, 1.1, 1.3, 1.3, 2.4, 3.7, 2.1,
        1.1, 1.1, 1.3, 1.3, 2.4, 3.6, 3.9,
    ]
    THICK = {"val": "single", "sz": "18", "color": "000000"}

    for p_idx, page_items in enumerate(pages):
        if p_idx > 0:
            doc.add_page_break()

        p_title = doc.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_title.paragraph_format.space_before = Pt(0)
        p_title.paragraph_format.space_after = Pt(6)
        r_title = p_title.add_run("臺中市立大甲高級中等學校　教師調代課單")
        set_run_font(r_title, font_name=font_name, size_pt=20, bold=True)

        leave_checks = "　".join(
            [f"{'☑' if leave_type == lt else '□'}{lt}" for lt in ["事假", "病假", "公假", "其他"]]
        )
        p_info = doc.add_paragraph()
        p_info.paragraph_format.space_before = Pt(0)
        p_info.paragraph_format.space_after = Pt(3)
        r_info = p_info.add_run(f"姓名：{teacher_name}　　　假別：{leave_checks}____________")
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
        set_cell_text(c_orig_hdr, "原　課", font_name=font_name, size_pt=13, bold=True)
        c_new_hdr = table.cell(0, 6).merge(table.cell(0, 13))
        set_cell_text(c_new_hdr, "調代課程", font_name=font_name, size_pt=13, bold=True)
        table.rows[0].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        table.rows[0].height = Cm(0.75)

        headers = [
            "月", "日", "星期", "節次", "班級", "科目", "調代課",
            "月", "日", "星期", "節次", "班級", "科目", "任課教師簽章",
        ]
        for ci, h_text in enumerate(headers):
            is_sign_col = ci == 13
            set_cell_text(
                table.cell(1, ci), h_text, font_name=font_name,
                size_pt=10 if is_sign_col else 11, bold=True, no_wrap=is_sign_col,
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
                    set_cell_text(
                        table.cell(row_idx, 12), "空堂強行調課", font_name=font_name,
                        size_pt=7.5, align=WD_ALIGN_PARAGRAPH.RIGHT,
                        valign=WD_ALIGN_VERTICAL.BOTTOM, no_wrap=True,
                    )
                elif it.get("force_swap", False):
                    set_cell_text(table.cell(row_idx, 12), f"{tgt_subj}\n(強行)", font_name=font_name, size_pt=10)
                else:
                    set_cell_text(table.cell(row_idx, 12), tgt_subj, font_name=font_name, size_pt=11)
                set_cell_text(table.cell(row_idx, 13), "", font_name=font_name, size_pt=11)
            else:
                for ci in range(14):
                    val = "□調課\n□代課" if ci == 6 else ""
                    set_cell_text(table.cell(row_idx, ci), val, font_name=font_name, size_pt=10.5)

        c_foot = table.cell(7, 0).merge(table.cell(7, 13))
        set_cell_text(
            c_foot, "　□ 無課務問題　　　　　　　　教學組：",
            font_name=font_name, size_pt=12, align=WD_ALIGN_PARAGRAPH.LEFT,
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

        p_gen = doc.add_paragraph()
        p_gen.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p_gen.paragraph_format.space_before = Pt(4)
        p_gen.paragraph_format.space_after = Pt(0)
        r_gen = p_gen.add_run(f"檔案產出時間：{generated_at}")
        set_run_font(r_gen, font_name=font_name, size_pt=9.5)

    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


def build_printable_html(
    teacher_name: str, leave_type: str, start_date: date, end_date: date,
    items: list, font_name: str = "標楷體",
) -> str:
    sorted_items = sort_swap_items(items)
    generated_at = datetime.now(TW_TZ).strftime("%Y/%m/%d %H:%M:%S")
    rows_per_page = 5
    pages = [
        sorted_items[i : i + rows_per_page]
        for i in range(0, max(len(sorted_items), 1), rows_per_page)
    ]
    roc_s_y = start_date.year - 1911
    roc_e_y = end_date.year - 1911
    leave_checks = "　".join(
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
                    f"{subj_td}<td></td>"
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
                <h2>臺中市立大甲高級中等學校　教師調代課單</h2>
                <div class="meta">姓名：{html.escape(teacher_name)}　　　假別：{leave_checks}____________</div>
                <div class="meta">請假日期：自 {roc_s_y} 年 {start_date.month} 月 {start_date.day} 日 起至 {roc_e_y} 年 {end_date.month} 月 {end_date.day} 日 止</div>
                <table>
                    <thead>
                        <tr>
                            <th colspan="6" class="thick-r">原　課</th>
                            <th colspan="8" class="thick-l">調代課程</th>
                        </tr>
                        <tr>
                            <th style="width:4%">月</th><th style="width:4%">日</th><th style="width:5%">星期</th>
                            <th style="width:5%">節次</th><th style="width:9%">班級</th><th style="width:12%" class="thick-r">科目</th>
                            <th style="width:8%" class="thick-l">調代課</th>
                            <th style="width:4%">月</th><th style="width:4%">日</th><th style="width:5%">星期</th>
                            <th style="width:5%">節次</th><th style="width:9%">班級</th><th style="width:12%">科目</th>
                            <th style="width:14%;white-space:nowrap;">任課教師簽章</th>
                        </tr>
                    </thead>
                    <tbody>
                        {''.join(body_rows)}
                        <tr><td colspan="14" class="foot">　□ 無課務問題　　　　　　　　教學組：</td></tr>
                    </tbody>
                </table>
                <div class="notes">
                    <strong>注意事項：</strong><br>
                    1、事假、病假(三日內)及休假者，課務問題請自理，並請任課教師簽名。<br>
                    2、本單請與請假卡一併交至教學組，待課務事宜處理妥善後，本單由教學組留存。
                </div>
                <div class="gen-time">檔案產出時間：{generated_at}</div>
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
        .gen-time {{ text-align: right; font-size: 11px; margin-top: 6px; color: #333; }}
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


# ---------- 置頂標題橫幅與加寬版電子鐘 ----------
now_tw = datetime.now(TW_TZ)
st.markdown(
    """
    <div class="hero-banner">
        <div>
            <div class="hero-title">📅 臺中市立大甲高中 115-1 課表查詢與調代課系統</div>
            <div class="hero-sub">個人與班級課表檢視｜調代課單自動排序與產出（下載自動留存紀錄）</div>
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
            display: flex; align-items: center; justify-content: space-between;
            width: 100%; box-sizing: border-box;
            background: linear-gradient(135deg, #0b132b 0%, #1c2541 55%, #0f3460 100%);
            border: 1.5px solid rgba(56, 189, 248, 0.55);
            box-shadow: 0 0 18px rgba(56, 189, 248, 0.28), inset 0 0 12px rgba(14, 165, 233, 0.15);
            border-radius: 12px; padding: 12px 26px;
            font-family: 'Microsoft JhengHei', sans-serif;
        }
        .left-grp { display: flex; align-items: center; gap: 16px; }
        .pulse-dot {
            width: 12px; height: 12px; border-radius: 50%;
            background: #22d3ee; box-shadow: 0 0 10px #22d3ee, 0 0 20px #06b6d4;
            animation: pulse 1.2s infinite ease-in-out; flex-shrink: 0;
        }
        @keyframes pulse {
            0%, 100% { transform: scale(1); opacity: 1; }
            50% { transform: scale(1.35); opacity: 0.45; }
        }
        .date-box {
            color: #e2e8f0; font-size: 16px; font-weight: 700;
            letter-spacing: 1px; line-height: 1.3;
        }
        .date-tag { color: #38bdf8; font-size: 11px; letter-spacing: 2px; font-weight: 800; }
        .time-box {
            display: flex; align-items: baseline; gap: 6px;
            font-family: 'Orbitron', 'Courier New', monospace;
            color: #e0f2fe; text-shadow: 0 0 10px rgba(56, 189, 248, 0.85), 0 0 20px rgba(14, 165, 233, 0.55);
        }
        .hm { font-size: 30px; font-weight: 800; letter-spacing: 3px; }
        .sec {
            font-size: 16px; font-weight: 700; color: #38bdf8;
            background: rgba(56, 189, 248, 0.14); border: 1px solid rgba(56, 189, 248, 0.4);
            border-radius: 6px; padding: 2px 8px;
        }
    </style>
    <div class="clock-wrap">
        <div class="left-grp">
            <div class="pulse-dot"></div>
            <div class="date-box">
                <div class="date-tag">LIVE · TAIPEI TIME</div>
                <div id="c-date">----/--/--</div>
            </div>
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
    height=78,
)

# ==================== 未登入阻擋（畫面中央登入介面） ====================
if not st.session_state.get("auth_user"):
    st.markdown(
        f"""
        <style>
        .center-auth-header {{
            background: {bg_surface};
            border: 1.5px solid {border_col};
            border-top: 5px solid #0969da;
            border-radius: 14px;
            padding: 22px 24px 16px 24px;
            margin-top: 12px;
            margin-bottom: 14px;
            text-align: center;
            box-shadow: 0 6px 20px rgba(0, 0, 0, 0.08);
        }}
        .center-auth-header h2 {{
            margin: 0 0 6px 0;
            color: {text_main} !important;
        }}
        .center-auth-header p {{
            margin: 0;
            color: {text_muted} !important;
            font-size: 0.96em;
        }}
        </style>
        """,
        unsafe_allow_html=True,
    )

    _, center_col, _ = st.columns([1, 2, 1])
    with center_col:
        st.markdown(
            """
            <div class="center-auth-header">
                <h2>🔐 課表查詢與調代課系統登入</h2>
                <p>請輸入帳號與密碼登入系統；如需新增帳號，請由具「帳號管理」權限的管理員於後台建立</p>
            </div>
            """,
            unsafe_allow_html=True,
        )

        client_ip_now, _ = get_client_info()
        always_cap_on = sys_flags.get("always_login_captcha", False)
        show_login_captcha = (
            is_captcha_required("", client_ip_now, always_cap_on)
            or st.session_state.get("force_acct_captcha", False)
        )
        if show_login_captcha and not st.session_state.get("login_captcha_code"):
            st.session_state["login_captcha_code"] = generate_captcha_code(5)

        if st.session_state.idle_logout_msg:
            st.warning(st.session_state.idle_logout_msg)
            st.session_state.idle_logout_msg = None

        if st.session_state.get("login_auth_alert"):
            lv, msg = st.session_state.login_auth_alert
            if lv == "warning":
                st.warning(msg)
            elif lv == "success":
                st.success(msg)
            else:
                st.error(msg)
            st.session_state.login_auth_alert = None

        with st.form("center_login_form", clear_on_submit=False):
            in_user = st.text_input("帳號（老師請輸入職編／教師代碼）", key="center_login_user")
            in_pwd = st.text_input("密碼（老師首次登入預設與職編相同）", type="password", key="center_login_pwd")
            in_captcha = ""
            if show_login_captcha:
                cap_b64 = render_captcha_png_base64(st.session_state["login_captcha_code"])
                cc1, cc2 = st.columns([1.15, 1.35])
                with cc1:
                    st.markdown(
                        f'<img src="data:image/png;base64,{cap_b64}" alt="驗證碼" '
                        f'style="border-radius:8px;border:1px solid {border_col};height:58px;margin-top:8px;" />',
                        unsafe_allow_html=True,
                    )
                with cc2:
                    in_captcha = st.text_input(
                        "圖形驗證碼（5 碼數字）",
                        max_chars=5,
                        key=f"login_captcha_input_{st.session_state['login_captcha_ver']}",
                    )
            login_submitted = st.form_submit_button("🚀 登入系統", type="primary", use_container_width=True)

        if show_login_captcha:
            st.button("🔄 換一張驗證碼", key="btn_refresh_login_captcha", on_click=_refresh_login_captcha)

        if login_submitted:
            u = _clean_text(in_user)
            p = _clean_text(in_pwd)
            if not u or not p:
                st.warning("請輸入帳號與密碼。")
            else:
                rem_sec = get_login_lock_remaining(u)
                if rem_sec > 0:
                    rem_m, rem_s = divmod(rem_sec, 60)
                    st.error(f"🔒 此帳號目前鎖定中，請等待 **{rem_m} 分 {rem_s} 秒** 後再試。")
                elif is_captcha_required(u, client_ip_now, always_cap_on) and not show_login_captcha:
                    st.session_state["force_acct_captcha"] = True
                    _refresh_login_captcha()
                    st.session_state["login_auth_alert"] = (
                        "warning",
                        "🛡️ 此帳號先前多次登入失敗，為保護帳號安全，請先輸入圖形驗證碼後再登入。",
                    )
                    st.rerun()
                elif show_login_captcha and not _verify_captcha(in_captcha, st.session_state.get("login_captcha_code", "")):
                    _refresh_login_captcha()
                    st.session_state["login_auth_alert"] = (
                        "error",
                        "⚠️ 圖形驗證碼錯誤，已為您更換新驗證碼，請重新輸入。",
                    )
                    st.rerun()
                else:
                    def _match_hr_accounts(accs_list, u_val, p_val, h_val):
                        m_rows = []
                        m_plain = False
                        exists = False
                        for r in accs_list:
                            if _clean_text(r.get("帳號", "")).lower() == u_val.lower():
                                exists = True
                                stored_p = _clean_text(r.get("密碼", ""))
                                if is_sha256_hash(stored_p) and stored_p.lower() == h_val.lower():
                                    m_rows.append(r)
                                elif (not is_sha256_hash(stored_p)) and stored_p == p_val:
                                    m_rows.append(r)
                                    m_plain = True
                        return m_rows, m_plain, exists

                    matched = []
                    matched_is_plaintext = False
                    user_exists_in_sheet = False
                    sheet_err = None
                    try:
                        in_hash = hash_password(p)
                        accs = load_hr_accounts()
                        matched, matched_is_plaintext, user_exists_in_sheet = _match_hr_accounts(
                            accs, u, p, in_hash
                        )
                        # 若首次比對失敗，強制清快取重抓一次，避免剛改完試算表讀到舊快取
                        if not matched:
                            load_hr_accounts.clear()
                            accs = load_hr_accounts()
                            matched, matched_is_plaintext, user_exists_in_sheet = _match_hr_accounts(
                                accs, u, p, in_hash
                            )
                    except Exception as e:
                        sheet_err = str(e)

                    if sheet_err:
                        st.error(f"讀取『{ACCOUNT_SHEET_NAME}』失敗：{sheet_err}")
                    elif matched:
                        clear_login_failure(u, client_ip_now)
                        st.session_state["force_acct_captcha"] = False
                        st.session_state["login_captcha_code"] = ""
                        st.session_state["login_captcha_ver"] = 0
                        st.session_state["fp_captcha_code"] = ""
                        st.session_state["fp_captcha_ver"] = 0
                        acc_name = _clean_text(matched[0].get("姓名", ""))
                        if not acc_name and "教師代碼" in df_total.columns:
                            t_sub = df_total[df_total["教師代碼"].str.strip().str.lower() == u.lower()]
                            if len(t_sub) > 0:
                                acc_name = str(t_sub.iloc[0]["教師姓名"]).strip()

                        norm_role = normalize_role(matched[0].get("角色", "一般"))

                        # 若舊資料仍為明碼，登入成功後自動升級為 SHA-256 雜湊儲存
                        if matched_is_plaintext:
                            try:
                                upsert_user_password(u, p, user_name=acc_name, default_role=norm_role)
                            except Exception:
                                pass

                        acc_title = _clean_text(matched[0].get("職稱", ""))
                        resolved_title = get_user_display_title(
                            df_total,
                            user_code=u,
                            user_name=acc_name,
                            account_title=acc_title,
                        )
                        st.session_state.auth_user = u
                        st.session_state.auth_name = acc_name
                        st.session_state.auth_title = acc_title
                        st.session_state.auth_role = norm_role
                        st.session_state.last_activity_ts = datetime.now(TW_TZ).timestamp()
                        st.session_state.login_greeting = get_greeting_by_time(acc_name or u, title=resolved_title)
                        log_login_event(u, acc_name or u, norm_role, "成功")
                        if acc_name:
                            st.session_state["swap_dept_a"] = "全部科別"
                            st.session_state["swap_teacher_a"] = acc_name
                            st.session_state["q_dept"] = "全部科別"
                            st.session_state["q_teacher"] = acc_name
                        st.rerun()
                    elif user_exists_in_sheet:
                        _fail_name = next(
                            (_clean_text(r.get("姓名", "")) for r in accs if _clean_text(r.get("帳號", "")).lower() == u.lower()),
                            "",
                        )
                        hint = record_login_failure(u, client_ip_now, teacher_name=_fail_name)
                        log_login_event(u, _fail_name, "未知", "失敗(密碼不符)")
                        need_cap = is_captcha_required(u, client_ip_now, always_cap_on)
                        if show_login_captcha or need_cap:
                            _refresh_login_captcha()
                            st.session_state["force_acct_captcha"] = need_cap
                        st.session_state["login_auth_alert"] = ("error", f"帳號或密碼錯誤。{hint}")
                        st.rerun()
                    elif "教師代碼" in df_total.columns:
                        t_match = df_total[df_total["教師代碼"].str.strip().str.lower() == u.lower()]
                        if len(t_match) > 0 and p == u:
                            clear_login_failure(u, client_ip_now)
                            st.session_state["force_acct_captcha"] = False
                            st.session_state["login_captcha_code"] = ""
                            st.session_state["login_captcha_ver"] = 0
                            st.session_state["fp_captcha_code"] = ""
                            st.session_state["fp_captcha_ver"] = 0
                            t_name = str(t_match.iloc[0]["教師姓名"]).strip()
                            resolved_title = get_user_display_title(
                                df_total,
                                user_code=u,
                                user_name=t_name,
                                account_title="",
                            )
                            st.session_state.auth_user = u
                            st.session_state.auth_name = t_name
                            st.session_state.auth_title = ""
                            st.session_state.auth_role = "一般"
                            st.session_state.last_activity_ts = datetime.now(TW_TZ).timestamp()
                            st.session_state.login_greeting = get_greeting_by_time(t_name, title=resolved_title)
                            log_login_event(u, t_name, "一般", "成功")
                            st.session_state["swap_dept_a"] = "全部科別"
                            st.session_state["swap_teacher_a"] = t_name
                            st.session_state["q_dept"] = "全部科別"
                            st.session_state["q_teacher"] = t_name
                            st.rerun()
                        elif len(t_match) > 0:
                            _t_fail_name = str(t_match.iloc[0]["教師姓名"]).strip()
                            hint = record_login_failure(u, client_ip_now, teacher_name=_t_fail_name)
                            log_login_event(u, _t_fail_name, "一般", "失敗(密碼錯誤)")
                            need_cap = is_captcha_required(u, client_ip_now, always_cap_on)
                            if show_login_captcha or need_cap:
                                _refresh_login_captcha()
                                st.session_state["force_acct_captcha"] = need_cap
                            st.session_state["login_auth_alert"] = ("error", f"帳號或密碼錯誤。{hint}")
                            st.rerun()
                        else:
                            hint = record_login_failure(u, client_ip_now)
                            need_cap = is_captcha_required(u, client_ip_now, always_cap_on)
                            if show_login_captcha or need_cap:
                                _refresh_login_captcha()
                                st.session_state["force_acct_captcha"] = need_cap
                            st.session_state["login_auth_alert"] = ("error", f"帳號或密碼錯誤。{hint}")
                            st.rerun()
                    else:
                        hint = record_login_failure(u, client_ip_now)
                        need_cap = is_captcha_required(u, client_ip_now, always_cap_on)
                        if show_login_captcha or need_cap:
                            _refresh_login_captcha()
                            st.session_state["force_acct_captcha"] = need_cap
                        st.session_state["login_auth_alert"] = ("error", f"帳號或密碼錯誤。{hint}")
                        st.rerun()

        with st.expander("❓ 忘記密碼（重設為職編）"):
            st.caption("請輸入您的「職編」與「姓名」驗證，驗證成功將重設密碼為預設值（與職編相同）。")
            if st.session_state.get("fp_alert"):
                fp_lv, fp_msg = st.session_state.fp_alert
                if fp_lv == "success":
                    st.success(fp_msg)
                elif fp_lv == "warning":
                    st.warning(fp_msg)
                else:
                    st.error(fp_msg)
                st.session_state.fp_alert = None

            fp_code = st.text_input("職編（教師代碼）", key="center_fp_code")
            fp_name = st.text_input("教師姓名", key="center_fp_name")
            fp_show_cap = (
                is_captcha_required("", client_ip_now, always_cap_on)
                or st.session_state.get("force_acct_captcha", False)
            )
            fp_in_cap = ""
            if fp_show_cap:
                if not st.session_state.get("fp_captcha_code"):
                    st.session_state["fp_captcha_code"] = generate_captcha_code(5)
                fp_b64 = render_captcha_png_base64(st.session_state["fp_captcha_code"])
                fc1, fc2 = st.columns([1.15, 1.35])
                with fc1:
                    st.markdown(
                        f'<img src="data:image/png;base64,{fp_b64}" alt="驗證碼" '
                        f'style="border-radius:8px;border:1px solid {border_col};height:58px;margin-top:8px;" />',
                        unsafe_allow_html=True,
                    )
                with fc2:
                    fp_in_cap = st.text_input(
                        "圖形驗證碼（5 碼數字）",
                        max_chars=5,
                        key=f"fp_captcha_input_{st.session_state['fp_captcha_ver']}",
                    )
                st.button("🔄 換一張驗證碼", key="btn_refresh_fp_captcha", on_click=_refresh_fp_captcha)

            if st.button("🔄 重設為預設密碼", key="center_fp_btn", use_container_width=True):
                c_val, n_val = _clean_text(fp_code), _clean_text(fp_name)
                if not c_val or not n_val:
                    st.warning("請填寫職編與姓名。")
                elif get_login_lock_remaining(c_val) > 0:
                    rem_m, rem_s = divmod(get_login_lock_remaining(c_val), 60)
                    st.error(f"🔒 此帳號目前鎖定中，請等待 **{rem_m} 分 {rem_s} 秒** 後再試。")
                elif is_captcha_required(c_val, client_ip_now, always_cap_on) and not fp_show_cap:
                    st.session_state["force_acct_captcha"] = True
                    _refresh_fp_captcha()
                    st.session_state["fp_alert"] = ("warning", "🛡️ 此帳號多次驗證失敗，請先輸入圖形驗證碼後再重設。")
                    st.rerun()
                elif fp_show_cap and not _verify_captcha(fp_in_cap, st.session_state.get("fp_captcha_code", "")):
                    _refresh_fp_captcha()
                    st.session_state["fp_alert"] = ("error", "⚠️ 圖形驗證碼錯誤，已為您更換新驗證碼。")
                    st.rerun()
                elif "教師代碼" in df_total.columns:
                    check = df_total[
                        (df_total["教師代碼"].str.strip().str.lower() == c_val.lower())
                        & (df_total["教師姓名"].str.strip() == n_val)
                    ]
                    if len(check) > 0:
                        try:
                            upsert_user_password(c_val, c_val, n_val, "一般")
                            clear_login_failure(c_val, client_ip_now)
                            st.session_state["force_acct_captcha"] = False
                            st.session_state["login_captcha_code"] = ""
                            st.session_state["login_captcha_ver"] = 0
                            st.session_state["fp_captcha_code"] = ""
                            st.session_state["fp_captcha_ver"] = 0
                            st.session_state["fp_alert"] = ("success", "✅ 已重設為預設密碼（職編），請重新登入。")
                            st.rerun()
                        except Exception as e:
                            st.error(f"重設失敗：{e}")
                    else:
                        hint = record_login_failure(c_val, client_ip_now)
                        need_cap = is_captcha_required(c_val, client_ip_now, always_cap_on)
                        if fp_show_cap or need_cap:
                            _refresh_fp_captcha()
                            st.session_state["force_acct_captcha"] = need_cap
                        st.session_state["fp_alert"] = ("error", f"職編與姓名不符，請確認後再試。{hint}")
                        st.rerun()
                else:
                    st.error("目前課表資料未包含「教師代碼」欄位，請聯絡管理員重設密碼。")

    st.markdown(
        """
        <div class='footer-warning'>
            ⚠️ 調代課僅供參考，正式課務與規定仍依教學組為準。<br>
            <span style='font-size:0.92em;font-weight:500;'>
                💡 本系統由衛生組基於資訊興趣開發，方便同仁輔助使用，非教學組官方系統。
            </span>
        </div>
        <div class='footer-credit'>
            創作者：<strong>余鼎元</strong>　｜　有問題可以跟我聯絡：<a href='mailto:t1112@djsh.tc.edu.tw'>t1112@djsh.tc.edu.tw</a>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.stop()

# ==================== 前端閒置 5 分鐘自動重整觸發後端登出 ====================
components.html(
    f"""
    <script>
    (function() {{
        const TIMEOUT_MS = {IDLE_TIMEOUT_SECONDS * 1000};
        let idleTimer;
        function resetIdle() {{
            clearTimeout(idleTimer);
            idleTimer = setTimeout(function() {{
                try {{
                    window.parent.location.reload();
                }} catch (e) {{
                    window.location.reload();
                }}
            }}, TIMEOUT_MS);
        }}
        const events = ['mousemove', 'mousedown', 'keydown', 'scroll', 'touchstart', 'click'];
        events.forEach(function(evt) {{
            try {{
                window.parent.document.addEventListener(evt, resetIdle, {{ passive: true }});
            }} catch (e) {{
                document.addEventListener(evt, resetIdle, {{ passive: true }});
            }}
        }});
        resetIdle();
    }})();
    </script>
    """,
    height=0,
)

# ==================== 已登入：載入主系統 ====================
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
            f"⚠️ 重複選擇相同時間！您要調入/代課的 {item['tgt_date'].month}/{item['tgt_date'].day} "
            f"星期{item['tgt_day']} {item['tgt_period']} 已經被選過了，請變更其他時間！",
        )
        return False

    st.session_state.swap_cart.append(item)
    st.session_state.swap_cart = sort_swap_items(st.session_state.swap_cart)
    st.session_state.selected_orig_lbl = "請選擇"

    orig_past = is_lesson_in_past(item["orig_date"], item["orig_period"])
    tgt_past = is_lesson_in_past(item["tgt_date"], item["tgt_period"])
    past_note = "　⏰ **警告：您選擇了早於當下時間的課程！**" if (orig_past or tgt_past) else ""
    action_lbl = "代課" if item.get("swap_type") == "代課" else "調課"

    if (item["orig_period"] == "第八節") != (item["tgt_period"] == "第八節"):
        extra_msg = "（強行，Word 單將維持不勾選）" if item.get("force_swap", False) else ""
        st.session_state.swap_alert = (
            "warning",
            f"⚠️ 鐘點費不同，請注意！已將 星期{item['orig_day']} {item['orig_period']} "
            f"與 {item['tgt_date'].month}/{item['tgt_date'].day} 星期{item['tgt_day']} {item['tgt_period']} 加入清單並自動依日期排序。{extra_msg}{past_note}",
        )
    elif item.get("force_swap", False):
        st.session_state.swap_alert = (
            "warning",
            f"⚠️ 已強行加入{action_lbl}：{item['tgt_date'].month}/{item['tgt_date'].day} 星期{item['tgt_day']} {item['tgt_period']}（{item['tgt_subject'] or '無排課'}），"
            f"Word 單上將維持不勾選調課／代課。{past_note}",
        )
    elif orig_past or tgt_past:
        st.session_state.swap_alert = (
            "warning",
            f"⏰ **警告：您選擇了早於當下時間的課程！** 已加入{action_lbl}：{item['tgt_date'].month}/{item['tgt_date'].day} 星期{item['tgt_day']} {item['tgt_period']}（{item['tgt_subject']}），請確認是否為補填單據。",
        )
    else:
        st.session_state.swap_alert = (
            "success",
            f"✅ 已加入{action_lbl}：{item['tgt_date'].month}/{item['tgt_date'].day} 星期{item['tgt_day']} {item['tgt_period']}（{item['tgt_subject']}）！（已自動依日期排序）",
        )
    return True


def render_noon_line():
    st.markdown(
        "<div class='noon-divider'>午休時間</div>",
        unsafe_allow_html=True,
    )


@st.dialog("🔄 選擇對調／代課方式", width="large")
def show_swap_dialog(df_all, teacher_a, orig_row, orig_date, tgt_week_date):
    apply_dialog_theme_force()

    orig_day = orig_row["星期"]
    orig_period = orig_row["節次"]
    orig_class = orig_row["班級名稱"]
    orig_subject = orig_row["科目"]
    actual_orig_date = calc_date_in_week(orig_date, orig_day)
    orig_dept = get_teacher_dept(df_all, teacher_a)

    if is_lesson_in_past(actual_orig_date, orig_period):
        st.warning(
            f"⏰ **時間警告**：原課程（{actual_orig_date.month}/{actual_orig_date.day} 星期{orig_day} {orig_period}）**早於當下時間**，請確認是否要辦理補調課／補代課。"
        )
    if is_wed_afternoon_banned(orig_day, orig_period):
        st.warning(
            f"⛔ 注意：原課程（星期三 {orig_period}）屬於**禮拜三下午第 6、7 節禁調時段**，如仍需調整請使用下方「強行調課」按鈕。"
        )

    _dlg_txt_c = "#111827"
    st.markdown(
        f"<div style='color:{_dlg_txt_c} !important; -webkit-text-fill-color:{_dlg_txt_c} !important; font-size:1.15em; font-weight:700; margin-bottom:8px;'>"
        f"班級：<b style='color:{_dlg_txt_c} !important; -webkit-text-fill-color:{_dlg_txt_c} !important;'>{html.escape(orig_class)}</b>　｜　"
        f"原課程：<b style='color:{_dlg_txt_c} !important; -webkit-text-fill-color:{_dlg_txt_c} !important;'>{actual_orig_date.month}/{actual_orig_date.day} (星期{html.escape(orig_day)}) {html.escape(orig_period)} {html.escape(orig_subject)}</b>"
        + (f"　｜　科別：<b style='color:{_dlg_txt_c} !important; -webkit-text-fill-color:{_dlg_txt_c} !important;'>{html.escape(orig_dept)}</b>" if orig_dept else "")
        + "</div>",
        unsafe_allow_html=True,
    )

    mode_key = f"dlg_mode_btn_{orig_class}_{orig_day}_{orig_period}"
    if mode_key not in st.session_state:
        st.session_state[mode_key] = "調課"

    def _set_dlg_mode(new_mode: str):
        st.session_state[mode_key] = new_mode

    cur_mode = st.session_state[mode_key]
    st.markdown(
        f"<div class='swap-mode-banner' style='color:{_dlg_txt_c} !important;-webkit-text-fill-color:{_dlg_txt_c} !important;'>"
        f"👇 請先選擇處理方式（必選）｜目前選取："
        f"<span style='background:#0969da;color:#ffffff !important;-webkit-text-fill-color:#ffffff !important;padding:2px 10px;border-radius:6px;margin-left:4px;'>{cur_mode}</span>"
        f"</div>",
        unsafe_allow_html=True,
    )
    m_col1, m_col2, m_col3 = st.columns([2, 2, 1])
    with m_col1:
        st.button(
            "✅ 🔄 調課（與同班其他老師對調）" if cur_mode == "調課" else "🔄 調課（與同班其他老師對調）",
            type="primary" if cur_mode == "調課" else "secondary",
            use_container_width=True,
            key=f"{mode_key}_swap",
            on_click=_set_dlg_mode,
            args=("調課",),
        )
    with m_col2:
        st.button(
            "✅ 🙋 代課（直接選老師幫忙代課）" if cur_mode == "代課" else "🙋 代課（直接選老師幫忙代課）",
            type="primary" if cur_mode == "代課" else "secondary",
            use_container_width=True,
            key=f"{mode_key}_sub",
            on_click=_set_dlg_mode,
            args=("代課",),
        )
    with m_col3:
        if st.button(
            "✖️ 退出",
            use_container_width=True,
            key=f"{mode_key}_exit_top",
        ):
            st.session_state.selected_orig_lbl = "請選擇"
            st.rerun()

    if st.session_state[mode_key] == "調課":
        dc1, dc2 = st.columns([1.6, 2.4])
        with dc1:
            dlg_tgt_week = st.date_input(
                "📅 選擇要對調的目標週（可跨週）",
                value=tgt_week_date,
                key=f"dlg_week_{orig_class}_{orig_day}_{orig_period}",
            )
        with dc2:
            st.markdown(
                f"<div style='color:{_dlg_txt_c} !important; -webkit-text-fill-color:{_dlg_txt_c} !important; font-size:0.88em; line-height:1.5; padding-top:6px;'>"
                "🔵 原課程　🟢 可調課　🟡 第八節鐘點費不同　🚫 本人已有課（禁止調）　🔴 對方衝堂（可強行）　⬜ 無排課（可強行）　⛔ 週三 6、7 節禁調　⏰ 早於當下時間"
                "</div>",
                unsafe_allow_html=True,
            )

        df_cls = df_all[df_all["班級名稱"] == orig_class]

        hdr_cols = st.columns([0.85] + [2] * 5)
        hdr_cols[0].markdown(
            f"<div style='text-align:center;font-weight:700;color:{_dlg_txt_c} !important;-webkit-text-fill-color:{_dlg_txt_c} !important;'>節次</div>",
            unsafe_allow_html=True,
        )
        for di, d in enumerate(DAYS):
            d_date = calc_date_in_week(dlg_tgt_week, d)
            hdr_cols[di + 1].markdown(
                f"<div style='text-align:center;font-weight:700;color:{_dlg_txt_c} !important;-webkit-text-fill-color:{_dlg_txt_c} !important;'>"
                f"星期{d}<br>"
                f"<span style='font-weight:400;opacity:0.9;color:{_dlg_txt_c} !important;-webkit-text-fill-color:{_dlg_txt_c} !important;'>({d_date.month}/{d_date.day})</span>"
                f"</div>",
                unsafe_allow_html=True,
            )

        for p in PERIODS:
            if p == "第五節":
                render_noon_line()
            row_cols = st.columns([0.85] + [2] * 5)
            row_cols[0].markdown(
                f"<div style='padding-top:24px;font-weight:700;text-align:center;color:{_dlg_txt_c} !important;-webkit-text-fill-color:{_dlg_txt_c} !important;'>{p}</div>",
                unsafe_allow_html=True,
            )
            for di, d in enumerate(DAYS):
                cell_tgt_date = calc_date_in_week(dlg_tgt_week, d)
                cell_df = df_cls[(df_cls["星期"] == d) & (df_cls["節次"] == p)]
                diff_p8 = (orig_period == "第八節") != (p == "第八節")
                wed_banned = is_wed_afternoon_banned(d, p) or is_wed_afternoon_banned(orig_day, orig_period)
                tgt_dup = is_tgt_in_cart(cell_tgt_date, d, p)
                cell_past = is_lesson_in_past(cell_tgt_date, p)
                past_badge_html = "<div class='tt-badge'>⏰ 已過當下時間</div>" if cell_past else ""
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
                                p8_badge = "<div class='tt-badge'>⚠️ 鐘點費不同</div>" if diff_p8 else ""
                                dup_badge = "<div class='tt-badge'>⚠️ 已選過此時間</div>" if tgt_dup else ""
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
                        is_orig = cell_tgt_date == actual_orig_date and p == orig_period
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

    else:
        st.markdown(
            f"<div style='color:{_dlg_txt_c} !important; font-size:0.98em; font-weight:600; margin:6px 0 10px 0;'>"
            f"代課時段：<b>{actual_orig_date.month}/{actual_orig_date.day} (星期{html.escape(orig_day)}) {html.escape(orig_period)}</b>　｜　"
            f"班級：<b>{html.escape(orig_class)}</b>　｜　科目：<b>{html.escape(orig_subject)}</b>"
            + (f"（原科別：<b>{html.escape(orig_dept)}</b>）" if orig_dept else "")
            + "</div>",
            unsafe_allow_html=True,
        )

        sub_c1, sub_c2 = st.columns([1.4, 2])
        with sub_c1:
            filter_same_dept = st.checkbox(
                "優先只顯示同科別老師",
                value=bool(orig_dept),
                key=f"sub_same_dept_{orig_class}_{orig_day}_{orig_period}",
            )
        with sub_c2:
            sub_kw = st.text_input(
                "搜尋教師姓名或科別",
                placeholder="輸入姓名關鍵字...",
                key=f"sub_kw_{orig_class}_{orig_day}_{orig_period}",
            )

        all_other_teachers = sorted([
            t for t in df_all["教師姓名"].unique()
            if t and t != teacher_a and t != "(無指定教師/跑班)"
        ])

        candidates = []
        for t in all_other_teachers:
            t_dept = get_teacher_dept(df_all, t)
            is_same_dept = bool(orig_dept and t_dept == orig_dept)
            if filter_same_dept and orig_dept and not is_same_dept:
                continue
            if sub_kw.strip() and (sub_kw.strip() not in t and sub_kw.strip() not in t_dept):
                continue
            is_busy = len(find_teacher_lessons(df_all, t, orig_day, orig_period)) > 0
            candidates.append({
                "name": t,
                "dept": t_dept or "未標記科別",
                "same_dept": is_same_dept,
                "busy": is_busy,
            })

        candidates.sort(key=lambda x: (not x["same_dept"], x["busy"], x["dept"], x["name"]))

        if not candidates:
            st.info("目前篩選條件下找不到其他老師，請取消勾選「優先只顯示同科別老師」或清除搜尋關鍵字。")
        else:
            sel_opts = [
                f"{'🟢' if (c['same_dept'] and not c['busy']) else '🟡' if (not c['same_dept'] and not c['busy']) else '🔴'} "
                f"{c['name']}（{c['dept']}）"
                + ("｜該節空堂" if not c["busy"] else "｜⚠️ 該節已有課")
                + ("" if c["same_dept"] else "｜非同科")
                for c in candidates
            ]
            pick_idx = st.selectbox(
                "選擇要幫忙代課的老師：",
                range(len(candidates)),
                format_func=lambda i: sel_opts[i],
                key=f"sub_pick_sel_{orig_class}_{orig_day}_{orig_period}",
            )
            chosen = candidates[pick_idx]
            chosen_name = chosen["name"]
            chosen_dept = chosen["dept"]
            is_cross_dept = bool(orig_dept and not chosen["same_dept"])
            is_busy = chosen["busy"]

            if is_cross_dept and is_busy:
                st.warning(
                    f"⚠️ **非同科警語**：**{chosen_name}** 老師屬於「**{chosen_dept}**」，與原課程科別「**{orig_dept}**」不同！"
                )
                st.error(
                    f"🚫 **衝堂警告**：**{chosen_name}** 老師在 星期{orig_day} {orig_period} 已有排課！"
                )
                btn_label = "⚠️ 已知悉警語，仍強行選擇非同科代課"
                force_flag = True
            elif is_cross_dept:
                st.warning(
                    f"⚠️ **非同科警語**：**{chosen_name}** 老師屬於「**{chosen_dept}**」，與原課程科別「**{orig_dept}**」不同！代課通常建議同科別老師。"
                )
                btn_label = "⚠️ 已知悉非同科警語，仍選擇這位老師代課"
                force_flag = False
            elif is_busy:
                st.error(
                    f"🚫 **衝堂警告**：**{chosen_name}** 老師在 星期{orig_day} {orig_period} 已有排課！"
                )
                btn_label = "⚠️ 已知悉衝堂，仍強行選擇這位老師代課"
                force_flag = True
            else:
                st.success(
                    f"✅ **{chosen_name}** 老師為同科別（{chosen_dept}）且該節空堂，可直接安排代課！"
                )
                btn_label = "✅ 確認選擇這位老師代課"
                force_flag = False

            if st.button(btn_label, type="primary", use_container_width=True, key=f"sub_confirm_btn_{orig_class}_{orig_day}_{orig_period}_{chosen_name}"):
                subj_note = f"{orig_subject}(非同科代課)" if is_cross_dept else orig_subject
                try_add_swap({
                    "swap_type": "代課",
                    "force_swap": force_flag,
                    "orig_date": actual_orig_date,
                    "orig_day": orig_day,
                    "orig_period": orig_period,
                    "orig_class": orig_class,
                    "orig_subject": orig_subject,
                    "tgt_date": actual_orig_date,
                    "tgt_day": orig_day,
                    "tgt_period": orig_period,
                    "tgt_class": orig_class,
                    "tgt_subject": subj_note,
                    "tgt_teacher": chosen_name,
                })
                st.rerun()


    st.divider()
    _, exit_col, _ = st.columns([1.5, 1.5, 1.5])
    with exit_col:
        if st.button(
            "✖️ 取消並退出視窗",
            key=f"dlg_exit_{orig_class}_{orig_day}_{orig_period}",
            use_container_width=True,
        ):
            st.session_state.selected_orig_lbl = "請選擇"
            st.rerun()

@st.dialog("📩 是否通知被調課老師？")
def show_download_confirm_dialog(
    docx_bytes: bytes, docx_filename: str, form_teacher: str,
    leave_type: str, leave_start: date, leave_end: date, items: list,
):
    apply_dialog_theme_force()
    st.markdown("下載 Word 調代課單時，**是否要同時傳送通知給被調課老師與教學組？**")
    c1, c2 = st.columns(2)
    with c1:
        st.download_button(
            label="✅ 是，下載並通知對方",
            data=docx_bytes,
            file_name=docx_filename,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary",
            use_container_width=True,
            on_click=log_download_event,
            args=("下載Word調代課單(含通知)", form_teacher, leave_type, leave_start, leave_end, items, True),
        )
    with c2:
        st.download_button(
            label="❌ 否，僅下載不通知",
            data=docx_bytes,
            file_name=docx_filename,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
            on_click=log_download_event,
            args=("下載Word調代課單(未通知)", form_teacher, leave_type, leave_start, leave_end, items, False),
        )


# ---------- 登入時段問候語提示（置中浮動，2 秒後自動消失） ----------
if st.session_state.get("login_greeting"):
    _greet_msg = html.escape(st.session_state.pop("login_greeting"))
    _greet_bg = "#ffffff"
    _greet_txt = "#0f172a"
    _greet_bdr = "#0969da"
    st.markdown(
        f"""
        <style>
        @keyframes greetFadeOut {{
            0%   {{ opacity: 0; transform: translate(-50%, -50%) scale(0.92); }}
            12%  {{ opacity: 1; transform: translate(-50%, -50%) scale(1); }}
            80%  {{ opacity: 1; transform: translate(-50%, -50%) scale(1); }}
            100% {{ opacity: 0; transform: translate(-50%, -50%) scale(0.96); visibility: hidden; pointer-events: none; }}
        }}
        .center-greet-toast {{
            position: fixed;
            top: 50%;
            left: 50%;
            transform: translate(-50%, -50%);
            z-index: 999999;
            background: {_greet_bg};
            color: {_greet_txt};
            border: 2px solid {_greet_bdr};
            border-radius: 16px;
            padding: 22px 36px;
            font-size: 1.35em;
            font-weight: 800;
            text-align: center;
            box-shadow: 0 18px 42px rgba(0, 0, 0, 0.28);
            animation: greetFadeOut 2.2s ease-in-out forwards;
            pointer-events: none;
            white-space: nowrap;
            max-width: 92vw;
        }}
        </style>
        <div class="center-greet-toast">👋 {_greet_msg}</div>
        """,
        unsafe_allow_html=True,
    )

# ---------- 讀取目前登入者實際權限與預覽視角 ----------
real_role = normalize_role(st.session_state.get("auth_role", "一般"))
st.session_state.auth_role = real_role
if real_role == "最高權限":
    preview_role = st.session_state.get("preview_role", "最高權限")
    if preview_role not in ROLE_HIERARCHY:
        preview_role = "最高權限"
        st.session_state["preview_role"] = preview_role
    role = preview_role
else:
    role = real_role
is_previewing = real_role == "最高權限" and role != "最高權限"
role_level = ROLE_LEVELS.get(role, 1)
user_now = st.session_state.get("auth_user", "")
perm_cfg = load_role_permissions()
allowed_admin_tabs = list(perm_cfg["tabs"].get(role, []))
if role == "最高權限":
    allowed_admin_tabs.append(PERM_CONFIG_TAB_NAME)

if is_previewing:
    _pv_c1, _pv_c2 = st.columns([4.2, 1.2])
    with _pv_c1:
        st.info(
            f"👁️ 目前為 **「{role}（Lv.{role_level}）」預覽視角** — "
            "畫面選單、帳號可見範圍與管理操作皆依此階層模擬（實際登入權限仍為最高權限）。"
        )
    with _pv_c2:
        st.button(
            "↩️ 切回最高權限",
            key="btn_reset_preview_main",
            use_container_width=True,
            on_click=_reset_preview_role,
        )

active_page = st.session_state.get("active_admin_page", MAIN_HOME_PAGE)
if active_page not in [MAIN_HOME_PAGE] + allowed_admin_tabs:
    active_page = MAIN_HOME_PAGE
    st.session_state["active_admin_page"] = active_page

# ---------- 三大功能頁籤（主查詢畫面） ----------
if active_page == MAIN_HOME_PAGE:
    tab_swap, tab_teacher, tab_class = st.tabs([
        "🔄 調代課查詢及出單",
        "👨‍🏫 各科教師課表查詢",
        "🏫 各班級課表查詢",
    ])

    # ==================== 分頁 1：調代課查詢及出單 ====================
    with tab_swap:
        if not sys_flags["enable_swap"]:
            st.warning("🚧 「調代課查詢及出單」功能目前由管理員暫時關閉中。")
        else:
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
                if "swap_teacher_a" in st.session_state and st.session_state["swap_teacher_a"] not in teachers_a:
                    st.session_state["swap_teacher_a"] = "請選擇"
                teacher_a = st.selectbox("請假教師（原教師）", teachers_a, key="swap_teacher_a")
            with c_top3:
                orig_date = st.date_input("原課程所在週日期", value=now_tw.date(), key="swap_orig_date")
            with c_top4:
                tgt_week_date = st.date_input("目標調課預設週", value=now_tw.date(), key="swap_tgt_week_date")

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

                    st.markdown(f"#### 🗓️ **{teacher_a}** 老師 個人週課表（點選按鈕會跳出調課／代課視窗）")
                    st.caption("🟣 紫色：已加入清單　⛔ 灰色：週三下午 6、7 節禁調　⏰ 早於當下時間（點擊會跳出警告）")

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
                                f"<div style='text-align:center;font-weight:700;'>星期{d}<br><span style='font-weight:400;opacity:0.85;'>({d_date.month}/{d_date.day})</span></div>",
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

            # ---------- 待印清單 ----------
            st.divider()
            st.subheader(f"📋 調代課單待印清單（目前共 {len(st.session_state.swap_cart)} 筆）")
            st.caption("📌 系統會自動依「原課程日期與節次」由小到大排序。")

            if st.session_state.swap_cart:
                auto_start = min(it["orig_date"] for it in st.session_state.swap_cart)
                auto_end = max(it["orig_date"] for it in st.session_state.swap_cart)
            else:
                auto_start = orig_date
                auto_end = orig_date

            fc1, fc2, fc3, fc4 = st.columns([1.2, 1.5, 1, 1])
            with fc1:
                default_name = "" if teacher_a == "請選擇" else teacher_a
                form_teacher = st.text_input("請假教師姓名", value=default_name)
            with fc2:
                leave_type = st.radio("假別", ["事假", "病假", "公假", "其他"], horizontal=True)
            with fc3:
                leave_start = st.date_input("請假起日（已自動對應）", value=auto_start)
            with fc4:
                safe_end_val = auto_end if auto_end >= leave_start else leave_start
                leave_end = st.date_input(
                    "請假迄日（已自動對應）",
                    value=safe_end_val,
                    min_value=leave_start,
                )

            auth_n_now = st.session_state.get("auth_name", "").strip()
            is_for_other = bool(
                auth_n_now and form_teacher.strip() and form_teacher.strip() != auth_n_now
            )
            allow_output = True
            if is_for_other:
                st.warning(
                    f"⚠️ **代為產出提醒**：您目前登入的帳號是 **{auth_n_now}**，"
                    f"但調代課單上的請假教師是 **{form_teacher.strip()}**。"
                    "請確認是否為幫其他老師代為產出，以免姓名與科目不符！"
                )
                allow_output = st.checkbox(
                    f"我已確認是幫「{form_teacher.strip()}」老師代為產出此調代課單",
                    key="confirm_for_other_teacher",
                )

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
                            f"<b>　➔　調/代：</b>{item['tgt_date'].month}/{item['tgt_date'].day} ({item['tgt_day']}) "
                            f"{item['tgt_period']} {item['tgt_class']} {item['tgt_subject']}{tgt_t_str}"
                            f"</div>",
                            unsafe_allow_html=True,
                        )
                    with rc2:
                        st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
                        if st.button("🗑️ 移除", key=f"del_{idx}", use_container_width=True):
                            st.session_state.swap_cart.pop(idx)
                            st.rerun()

                if not allow_output:
                    st.info("👆 請先勾選上方確認方塊，再進行列印、下載或儲存。")
                else:
                    docx_buf = generate_swap_docx(
                        form_teacher or "請假教師", leave_type, leave_start, leave_end,
                        st.session_state.swap_cart, font_name=docx_font_choice,
                    )
                    docx_bytes = docx_buf.getvalue()
                    docx_filename = f"{form_teacher or '教師'}_教師調代課單_{now_tw.strftime('%Y%m%d')}.docx"

                    bc1, bc2, bc3, bc4 = st.columns([2, 2, 1.5, 0.8])
                    with bc1:
                        print_html = build_printable_html(
                            form_teacher or "請假教師", leave_type, leave_start, leave_end,
                            st.session_state.swap_cart, font_name=docx_font_choice,
                        )
                        components.html(print_html, height=56)
                    with bc2:
                        if st.button(
                            f"📄 下載 Word 單（{len(st.session_state.swap_cart)} 節）",
                            type="primary", use_container_width=True,
                        ):
                            show_download_confirm_dialog(
                                docx_bytes, docx_filename, form_teacher or "請假教師",
                                leave_type, leave_start, leave_end, st.session_state.swap_cart,
                            )
                    with bc3:
                        if st.button("💾 儲存並通知對方", use_container_width=True):
                            try:
                                save_teacher_swap_record(
                                    st.session_state.auth_user,
                                    form_teacher or st.session_state.get("auth_name", ""),
                                    leave_type, leave_start, leave_end,
                                    st.session_state.swap_cart, df_total,
                                )
                                st.success("✅ 已儲存並通知被調課老師與教學組！")
                            except Exception as e:
                                st.error(f"儲存失敗：{e}")
                    with bc4:
                        if st.button("🧹 清空", use_container_width=True):
                            st.session_state.swap_cart = []
                            st.rerun()
            else:
                st.info("請先選擇教師與課程，再點選上方課表按鈕加入調代課單清單。")

    # ==================== 分頁 2：各科教師課表查詢 ====================
    with tab_teacher:
        if not sys_flags["enable_teacher_query"]:
            st.warning("🚧 「各科教師課表查詢」功能目前由管理員暫時關閉中。")
        else:
            st.subheader("👨‍🏫 各科教師課表查詢")
            tc1, tc2 = st.columns([1, 2])
            with tc1:
                q_dept = st.selectbox("篩選科別", dept_list, index=0, key="q_dept")
            q_teachers = get_teachers_by_dept(df_total, q_dept)
            with tc2:
                if "q_teacher" in st.session_state and st.session_state["q_teacher"] not in q_teachers:
                    st.session_state["q_teacher"] = "請選擇"
                q_teacher = st.selectbox("選擇教師", q_teachers, key="q_teacher")

            if q_teacher == "請選擇":
                st.info("👆 請先選擇教師。")
            else:
                render_teacher_summary(df_total, q_teacher)

                try:
                    confirmed_n = [
                        n for n in load_swap_notifications()
                        if n.get("被通知教師姓名", "") == q_teacher
                        and n.get("狀態", "") == "已確認"
                    ]
                    if confirmed_n:
                        st.info(
                            "📌 **已確認的調代課異動（單次調課，不影響固定週課表）：**\n\n"
                            + "\n".join(
                                f"- 與 **{n.get('申請教師', '')}** 老師（{n.get('類型', '')}）：原課程 `{n.get('原課程', '')}` ➔ 調入/對調 `{n.get('調入/對調課程', '')}`"
                                for n in confirmed_n
                            )
                        )
                except Exception:
                    pass

                df_qt = df_total[df_total["教師姓名"] == q_teacher]
                st.markdown(f"#### {q_teacher} 老師 週課表")
                st.caption("📱 手機或小螢幕可左右滑動檢視完整週課表。")
                st.markdown(
                    render_responsive_timetable_html(df_qt, mode="teacher"),
                    unsafe_allow_html=True,
                )

    # ==================== 分頁 3：各班級課表查詢 ====================
    with tab_class:
        if not sys_flags["enable_class_query"]:
            st.warning("🚧 「各班級課表查詢」功能目前由管理員暫時關閉中。")
        else:
            st.subheader("🏫 各班級課表查詢")
            q_class = st.selectbox("選擇班級", class_list, index=0, key="q_class")
            df_qc = df_total[df_total["班級名稱"] == q_class]
            st.markdown(f"#### {q_class} 週課表")
            st.caption("📱 手機或小螢幕可左右滑動檢視完整週課表。")
            st.markdown(
                render_responsive_timetable_html(df_qc, mode="class"),
                unsafe_allow_html=True,
            )

    # ==================== 個人調代課紀錄與通知 ====================
    st.divider()
    me_code = st.session_state.get("auth_user", "").strip()
    me_name = st.session_state.get("auth_name", "").strip() or me_code
    with st.expander(f"🗂️ 我的調代課紀錄與通知（{me_name}｜{me_code}）", expanded=True):
        tab_my_rec, tab_my_notify = st.tabs(["📋 我申請的調代課紀錄", "📩 收到其他老師的調課通知"])
        with tab_my_rec:
            try:
                my_logs = load_teacher_swap_logs()
                if not my_logs:
                    st.info("目前尚無任何個人調代課紀錄。")
                else:
                    my_filtered = [
                        r for r in my_logs
                        if str(r.get("職編", "")).strip().lower() == me_code.lower()
                    ]
                    if not my_filtered:
                        st.info("目前尚無您的調代課紀錄。")
                    else:
                        for idx, r in enumerate(reversed(my_filtered)):
                            r_time = r.get("時間", "")
                            r_code = r.get("職編", "")
                            r_leave = r.get("假別", "")
                            r_cnt = r.get("節數", "")
                            r_start = r.get("請假起日", "")
                            r_end = r.get("請假迄日", "")
                            r_sum = r.get("調代課明細", "")
                            r_dev = r.get("裝置摘要", "")
                            r_ip = r.get("來源IP", "")

                            ci, cd = st.columns([5.2, 0.9])
                            with ci:
                                meta_extra = (
                                    f"｜{html.escape(r_dev)} ({html.escape(r_ip)})"
                                    if (r_dev or r_ip)
                                    else ""
                                )
                                st.markdown(
                                    f"<div class='cart-card'>"
                                    f"<b>{html.escape(r_time)}</b>｜{html.escape(r_leave)}（{html.escape(r_cnt)} 節）｜"
                                    f"{html.escape(r_start)}～{html.escape(r_end)}{meta_extra}<br>"
                                    f"{html.escape(r_sum)}"
                                    f"</div>",
                                    unsafe_allow_html=True,
                                )
                            with cd:
                                st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)
                                if st.button("🗑️ 刪除", key=f"del_my_rec_{idx}_{r_time}", use_container_width=True):
                                    if delete_teacher_swap_log(r_time, r_code, r_sum):
                                        st.success("已刪除該筆調代課紀錄。")
                                        st.rerun()
                                    else:
                                        st.error("刪除失敗，找不到對應資料列。")
            except Exception as e:
                st.warning(f"讀取『{TEACHER_SWAP_LOG_SHEET}』失敗：{e}")

        with tab_my_notify:
            try:
                all_notifs = load_swap_notifications()
                if not all_notifs:
                    st.info("目前尚未收到任何調課通知。")
                else:
                    my_notifs = [
                        n for n in all_notifs
                        if n.get("被通知教師職編", "").lower() == me_code.lower()
                        or n.get("被通知教師姓名", "") == me_name
                    ]
                    if not my_notifs:
                        st.info("目前尚未收到其他老師的調課通知。")
                    else:
                        for idx, n in enumerate(reversed(my_notifs)):
                            n_time = n.get("通知時間", "")
                            n_code = n.get("被通知教師職編", "")
                            n_app = n.get("申請教師", "")
                            n_orig = n.get("原課程", "")
                            n_tgt = n.get("調入/對調課程", "")
                            n_kind = n.get("類型", "")
                            n_status = n.get("狀態", "已通知")

                            c_info, c_ok, c_del = st.columns([4.4, 1.1, 0.9])
                            with c_info:
                                badge_color = "#1a7f37" if n_status == "已確認" else "#0969da"
                                st.markdown(
                                    f"<div class='cart-card'>"
                                    f"<span style='background:{badge_color};color:#fff;padding:2px 8px;border-radius:6px;font-size:0.85em;font-weight:700;margin-right:6px;'>{html.escape(n_status)}</span>"
                                    f"<b>申請人：</b>{html.escape(n_app)}（{html.escape(n_kind)}）｜"
                                    f"<span style='font-size:0.88em;opacity:0.85;'>{html.escape(n_time)}</span><br>"
                                    f"<b>原課程：</b>{html.escape(n_orig)} <b>➔ 調入/對調：</b>{html.escape(n_tgt)}"
                                    f"</div>",
                                    unsafe_allow_html=True,
                                )
                            with c_ok:
                                if n_status != "已確認":
                                    if st.button("✅ 確認調課", key=f"ok_notif_{idx}_{n_time}", use_container_width=True):
                                        update_notification_status(n_time, n_code, n_orig, "已確認")
                                        st.success("已確認！調課資訊已同步至您的課表提醒。")
                                        st.rerun()
                                else:
                                    st.caption("✔ 已同步")
                            with c_del:
                                if st.button("🗑️ 刪除", key=f"del_notif_{idx}_{n_time}", use_container_width=True):
                                    delete_swap_notification(n_time, n_code, n_orig)
                                    st.rerun()
            except Exception as e:
                st.warning(f"讀取『{NOTIFY_SHEET_NAME}』失敗：{e}")

# ==================== 管理後台區塊（由左側欄切換，權限動態開關控制） ====================
elif active_page in allowed_admin_tabs:
    st.markdown(
        f"""
        <div class='adm-header-box'>
            <div class='adm-header-title'>🛠️ 管理後台｜{html.escape(active_page)}</div>
            <div class='adm-header-sub'>目前登入：{html.escape(user_now)} ｜ 權限階層：<b>{html.escape(role)}（Lv.{role_level}）</b>{"（預覽視角｜實際：最高權限）" if is_previewing else ""}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if role_level >= 4:  # 最高權限、高權限 顯示 KPI 儀表板
        if st.session_state.get("kpi_alert"):
            _klv, _kmsg = st.session_state.pop("kpi_alert")
            if _klv == "success":
                st.success(_kmsg)
            else:
                st.error(_kmsg)
        try:
            _dl_cnt = len(load_download_logs())
            _au_cnt = len(load_audit_logs())
            _nt_cnt = len(load_swap_notifications())
            _fb_cnt = len(load_feedbacks())
        except Exception:
            _dl_cnt = _au_cnt = _nt_cnt = _fb_cnt = 0
        kc1, kc2, kc3, kc4 = st.columns(4)
        with kc1:
            st.markdown(f"<div class='kpi-card'><div class='kpi-label'>📥 累計下載／出單</div><div class='kpi-val'>{_dl_cnt}</div></div>", unsafe_allow_html=True)
            if st.button("🧹 清除下載", key="btn_clr_dl", use_container_width=True, disabled=(_dl_cnt == 0)):
                confirm_clear_kpi_dialog(["download"], user_now, role)
        with kc2:
            st.markdown(f"<div class='kpi-card'><div class='kpi-label'>📝 課表異動筆數</div><div class='kpi-val'>{_au_cnt}</div></div>", unsafe_allow_html=True)
            if st.button("🧹 清除異動", key="btn_clr_au", use_container_width=True, disabled=(_au_cnt == 0)):
                confirm_clear_kpi_dialog(["audit"], user_now, role)
        with kc3:
            st.markdown(f"<div class='kpi-card'><div class='kpi-label'>📩 調課通知總數</div><div class='kpi-val'>{_nt_cnt}</div></div>", unsafe_allow_html=True)
            if st.button("🧹 清除通知", key="btn_clr_nt", use_container_width=True, disabled=(_nt_cnt == 0)):
                confirm_clear_kpi_dialog(["notify"], user_now, role)
        with kc4:
            st.markdown(f"<div class='kpi-card'><div class='kpi-label'>💬 意見回饋數</div><div class='kpi-val'>{_fb_cnt}</div></div>", unsafe_allow_html=True)
            if st.button("🧹 清除回饋", key="btn_clr_fb", use_container_width=True, disabled=(_fb_cnt == 0)):
                confirm_clear_kpi_dialog(["feedback"], user_now, role)
        if (_dl_cnt + _au_cnt + _nt_cnt + _fb_cnt) > 0:
            if st.button("🗑️ 一鍵清除全部四項紀錄", key="btn_clr_all_kpi", use_container_width=True):
                confirm_clear_kpi_dialog(["download", "audit", "notify", "feedback"], user_now, role)

    if active_page == "📤 課表上傳與分析":
        st.markdown("#### 📤 分區上傳課表並依學年度寫入 Excel／雲端試算表")
        st.caption("支援 `.xlsx`、`.xls`、`.csv`。上傳後系統會自動分析欄位、補上「學年度」與「來源區塊」，可一鍵寫入 Google 試算表或匯出整合 Excel。")

        uc1, uc2 = st.columns([1.4, 2.6])
        with uc1:
            acad_year = st.text_input("學年度／學期（工作表名稱）", value="115-1", key="upload_acad_year")
        with uc2:
            write_mode = st.radio(
                "寫入 Google 試算表方式",
                ["覆蓋該學年度工作表（建議）", "附加在該學年度工作表後方"],
                horizontal=True,
                key="upload_write_mode",
            )

        st.markdown("##### 📂 課表分區上傳")
        u_col_t, u_col_g1 = st.columns(2)
        with u_col_t:
            st.markdown("<div class='upload-block-card'><b>👨‍🏫 教師課表區塊</b></div>", unsafe_allow_html=True)
            file_teacher = st.file_uploader(
                "上傳教師課表（Excel / CSV）",
                type=["xlsx", "xls", "csv"],
                key="up_teacher",
            )
        with u_col_g1:
            st.markdown("<div class='upload-block-card'><b>1️⃣ 高一課表區塊</b></div>", unsafe_allow_html=True)
            file_g1 = st.file_uploader(
                "上傳高一課表（Excel / CSV）",
                type=["xlsx", "xls", "csv"],
                key="up_g1",
            )

        u_col_g2, u_col_g3 = st.columns(2)
        with u_col_g2:
            st.markdown("<div class='upload-block-card'><b>2️⃣ 高二課表區塊</b></div>", unsafe_allow_html=True)
            file_g2 = st.file_uploader(
                "上傳高二課表（Excel / CSV）",
                type=["xlsx", "xls", "csv"],
                key="up_g2",
            )
        with u_col_g3:
            st.markdown("<div class='upload-block-card'><b>3️⃣ 高三課表區塊</b></div>", unsafe_allow_html=True)
            file_g3 = st.file_uploader(
                "上傳高三課表（Excel / CSV）",
                type=["xlsx", "xls", "csv"],
                key="up_g3",
            )

        block_files = {
            "教師課表": file_teacher,
            "高一課表": file_g1,
            "高二課表": file_g2,
            "高三課表": file_g3,
        }
        parsed_blocks = {}
        parse_errors = []

        for b_name, f_obj in block_files.items():
            if f_obj is not None:
                try:
                    parsed_blocks[b_name] = parse_uploaded_timetable(f_obj, b_name, acad_year)
                except Exception as e:
                    parse_errors.append(f"【{b_name}】解析失敗：{e}")

        for err in parse_errors:
            st.error(err)

        if parsed_blocks:
            st.divider()
            st.markdown(f"#### 🔍 課表分析預覽（學年度：`{acad_year}`）")
            m_cols = st.columns(len(parsed_blocks) + 1)
            total_rows = 0
            for idx, (b_name, bdf) in enumerate(parsed_blocks.items()):
                total_rows += len(bdf)
                m_cols[idx].metric(label=b_name, value=f"{len(bdf)} 筆")
            m_cols[-1].metric(label="合計", value=f"{total_rows} 筆")

            df_merged = pd.concat(list(parsed_blocks.values()), ignore_index=True)

            preview_tabs = st.tabs(["全部合併預覽"] + list(parsed_blocks.keys()))
            with preview_tabs[0]:
                st.dataframe(df_merged.head(100), use_container_width=True)
            for idx, (b_name, bdf) in enumerate(parsed_blocks.items()):
                with preview_tabs[idx + 1]:
                    st.dataframe(bdf.head(100), use_container_width=True)

            act_c1, act_c2 = st.columns(2)
            with act_c1:
                if st.button(
                    f"☁️ 依學年度寫入 Google 試算表（課表_{acad_year}）",
                    type="primary",
                    use_container_width=True,
                ):
                    if not acad_year.strip():
                        st.warning("請先填寫學年度／學期！")
                    else:
                        try:
                            mode_key = "replace" if "覆蓋" in write_mode else "append"
                            with st.spinner(f"正在寫入雲端試算表「課表_{acad_year}」..."):
                                ws_name = write_timetable_to_gsheet_by_year(
                                    acad_year, df_merged, mode=mode_key
                                )
                            st.success(
                                f"✅ 已成功將 {len(df_merged)} 筆課表資料寫入 Google 試算表分頁 **`{ws_name}`**！"
                            )
                        except Exception as e:
                            st.error(f"❌ 寫入 Google 試算表失敗：{e}")
            with act_c2:
                try:
                    excel_bytes = build_categorized_excel_bytes(
                        acad_year, df_merged, parsed_blocks
                    )
                    st.download_button(
                        label=f"📥 匯出整合 Excel（{acad_year}_分區課表.xlsx）",
                        data=excel_bytes,
                        file_name=f"{acad_year}_分區課表.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                    )
                except (ImportError, ModuleNotFoundError):
                    st.warning("目前環境尚未安裝 `openpyxl`，已自動切換為 CSV 壓縮檔匯出；加入 `requirements.txt` 後即可直接匯出 `.xlsx`。")
                    zip_bytes = build_categorized_csv_zip_bytes(
                        acad_year, df_merged, parsed_blocks
                    )
                    st.download_button(
                        label=f"📥 匯出分類 CSV 壓縮檔（{acad_year}_分區課表.zip）",
                        data=zip_bytes,
                        file_name=f"{acad_year}_分區課表.zip",
                        mime="application/zip",
                        use_container_width=True,
                    )
                except Exception as e:
                    st.error(f"產生 Excel 失敗：{e}")
        else:
            st.info("👆 請在上方任一區塊上傳課表檔案，系統將自動分析並顯示預覽。")

    elif active_page == "🔐 登入紀錄":
        st.markdown("#### 🔐 使用者登入來源紀錄（IP 與裝置）")
        try:
            l_logs = load_login_logs()
            if not l_logs:
                st.info("目前尚無任何登入紀錄。")
            else:
                df_ll = pd.DataFrame(l_logs)
                l_kw = st.text_input("關鍵字搜尋（帳號／姓名／IP／裝置）", key="login_log_kw")
                if l_kw.strip():
                    mask = (
                        df_ll.astype(str)
                        .apply(lambda col: col.str.contains(l_kw.strip(), case=False, na=False))
                        .any(axis=1)
                    )
                    df_ll = df_ll[mask]
                df_ll = df_ll.iloc[::-1].reset_index(drop=True)
                st.dataframe(df_ll, use_container_width=True)
                csv_ll = df_ll.to_csv(index=False).encode("utf-8-sig")
                st.download_button(
                    "📊 一鍵匯出登入紀錄 CSV",
                    data=csv_ll,
                    file_name=f"系統登入紀錄_{now_tw.strftime('%Y%m%d')}.csv",
                    mime="text/csv",
                )
        except Exception as e:
            st.warning(f"讀取『{LOGIN_LOG_SHEET_NAME}』失敗：{e}")

    elif active_page == "📥 下載紀錄查詢":
        try:
            logs = load_download_logs()
            if not logs:
                st.info("目前尚無任何下載紀錄。")
            else:
                df_logs = pd.DataFrame(logs)
                if "裝置/瀏覽器資訊" in df_logs.columns:
                    df_logs["裝置摘要"] = (
                        df_logs["裝置/瀏覽器資訊"].astype(str).apply(parse_device_summary)
                    )
                kw = st.text_input("關鍵字搜尋（教師姓名／IP／明細）", key="log_kw")
                if kw.strip():
                    mask = (
                        df_logs.astype(str)
                        .apply(lambda col: col.str.contains(kw.strip(), case=False, na=False))
                        .any(axis=1)
                    )
                    df_logs = df_logs[mask]
                df_logs = df_logs.iloc[::-1].reset_index(drop=True)
                st.dataframe(df_logs, use_container_width=True)
                csv_data = df_logs.to_csv(index=False).encode("utf-8-sig")
                st.download_button(
                    "📊 一鍵匯出下載紀錄 CSV",
                    data=csv_data,
                    file_name=f"調代課下載紀錄_{now_tw.strftime('%Y%m%d')}.csv",
                    mime="text/csv",
                )
        except Exception as e:
            st.warning(f"讀取『{LOG_SHEET_NAME}』失敗：{e}")

    elif active_page == "✏️ 變更課程／授課老師":
        st.markdown("#### ✏️ 變更課程內容名稱與授課老師")
        ec1, ec2, ec3 = st.columns([1.2, 1, 1])
        with ec1:
            ed_class = st.selectbox("選擇班級", class_list, key="ed_class")
        with ec2:
            ed_day = st.selectbox("選擇星期", DAYS, key="ed_day")
        with ec3:
            ed_period = st.selectbox("選擇節次", PERIODS, key="ed_period")

        cur_df = df_total[
            (df_total["班級名稱"] == ed_class)
            & (df_total["星期"] == ed_day)
            & (df_total["節次"] == ed_period)
        ]
        if len(cur_df) == 0:
            st.info("該時段目前無排課資料。")
        else:
            cur_row = cur_df.iloc[0]
            st.caption(
                f"目前資料：**科目**：{cur_row['科目']}　｜　"
                f"**授課老師**：{cur_row['教師姓名']}　｜　"
                f"**教室/備註**：{cur_row.get('教室/備註', '')}"
            )
            all_teachers_list = sorted(
                [t for t in df_total["教師姓名"].unique() if t and t != "(無指定教師/跑班)"]
            )
            default_t_idx = (
                all_teachers_list.index(cur_row["教師姓名"])
                if cur_row["教師姓名"] in all_teachers_list
                else 0
            )

            nc1, nc2, nc3 = st.columns([1.4, 1.4, 1.2])
            with nc1:
                new_subj = st.text_input("新課程內容（科目名稱）", value=cur_row["科目"], key=f"ns_{ed_class}_{ed_day}_{ed_period}")
            with nc2:
                new_t = st.selectbox("新授課老師", all_teachers_list, index=default_t_idx, key=f"nt_{ed_class}_{ed_day}_{ed_period}")
            with nc3:
                new_room = st.text_input("教室/備註", value=cur_row.get("教室/備註", ""), key=f"nr_{ed_class}_{ed_day}_{ed_period}")

            if st.button("💾 儲存變更並同步課表", type="primary"):
                try:
                    with st.spinner("正在寫入主課表並記錄異動..."):
                        update_timetable_cell(
                            ed_class, ed_day, ed_period,
                            new_subj, new_t, new_room, user_now,
                        )
                    st.success(f"✅ 已更新 {ed_class} 星期{ed_day} {ed_period}：{new_subj}（{new_t}）！")
                    st.rerun()
                except Exception as e:
                    st.error(f"更新失敗：{e}")

    elif active_page == "📝 課表異動紀錄":
        try:
            a_logs = load_audit_logs()
            if not a_logs:
                st.info("目前尚無任何課表異動紀錄。")
            else:
                df_al = pd.DataFrame(a_logs)
                if role == "教學組":
                    scope = st.radio("檢視範圍", ["只看我的異動", "查看全校異動"], horizontal=True)
                    if scope == "只看我的異動" and "操作者" in df_al.columns:
                        df_al = df_al[df_al["操作者"] == user_now]
                st.dataframe(df_al.iloc[::-1].reset_index(drop=True), use_container_width=True)
        except Exception as e:
            st.warning(f"讀取『{AUDIT_SHEET_NAME}』失敗：{e}")

    elif active_page == "⚙️ 系統功能開關":
        if st.session_state.get("sys_cfg_alert"):
            lv, msg = st.session_state.pop("sys_cfg_alert")
            if lv == "success":
                st.success(msg)
            else:
                st.error(msg)

        st.caption("切換開關後按「儲存功能開關設定」，所有使用者將在 15 秒內同步生效。（可見階層由「最高權限」於『🛡️ 權限開關設定』調整）")
        new_swap = st.toggle("啟用「調代課查詢及出單」", value=sys_flags["enable_swap"])
        new_teacher = st.toggle("啟用「各科教師課表查詢」", value=sys_flags["enable_teacher_query"])
        new_class = st.toggle("啟用「各班級課表查詢」", value=sys_flags["enable_class_query"])
        new_always_captcha = st.toggle(
            "登入頁面一開始即強制顯示圖形驗證碼（關閉時為錯誤 3 次後啟動）",
            value=sys_flags.get("always_login_captcha", False),
        )

        if st.button("💾 儲存功能開關設定", type="primary", use_container_width=True, key="btn_save_sys_flags"):
            cur_tabs = load_role_permissions()["tabs"].get(role, [])
            if role != "最高權限" and "⚙️ 系統功能開關" not in cur_tabs:
                st.error("❌ 您目前沒有「系統功能開關」的操作權限。")
            else:
                try:
                    _save_system_config_entries([
                        ("enable_swap", "ON" if new_swap else "OFF", "調代課查詢及出單"),
                        ("enable_teacher_query", "ON" if new_teacher else "OFF", "各科教師課表查詢"),
                        ("enable_class_query", "ON" if new_class else "OFF", "各班級課表查詢"),
                        ("always_login_captcha", "ON" if new_always_captcha else "OFF", "登入頁一開始即強制顯示圖形驗證碼"),
                    ])
                    load_system_flags.clear()
                    load_security_alert_config.clear()
                    st.session_state["sys_cfg_alert"] = ("success", "✅ 系統功能開關已更新，15 秒內全體同步生效！")
                    st.rerun()
                except Exception as e:
                    st.error(f"寫入『{CONFIG_SHEET_NAME}』失敗：{e}")

    elif active_page == LOGIN_ALERT_TAB_NAME:
        if st.session_state.get("login_alert_cfg_alert"):
            lv, msg = st.session_state.pop("login_alert_cfg_alert")
            if lv == "success":
                st.success(msg)
            else:
                st.error(msg)

        open_roles = [r for r in ROLE_HIERARCHY if LOGIN_ALERT_TAB_NAME in perm_cfg["tabs"].get(r, [])]
        st.caption(
            f"當單一帳號 5 分鐘內登入錯誤達 **{LOGIN_LOCK_THRESHOLD} 次**，或同一來源 IP 錯誤達 **{LOGIN_LOCK_THRESHOLD} 次以上**時，"
            f"立即寄信通知下方設定信箱與『{ACCOUNT_SHEET_NAME}』中「網管／最高權限」帳號填寫的電子郵件。"
            f"（同 IP 持續嘗試每 {LOGIN_ALERT_COOLDOWN_SEC // 60} 分鐘最多告警一次，避免洗爆信箱）"
        )
        if role == "最高權限":
            rc1, rc2 = st.columns([3.2, 1.4])
            with rc1:
                st.caption(f"目前開放顯示此頁面的角色：**{'、'.join(open_roles)}**（其餘角色不開放且不顯示於左側欄）。")
            with rc2:
                st.button(
                    "🎚️ 調整角色開關",
                    use_container_width=True,
                    key="btn_goto_perm_from_alert",
                    on_click=_goto_perm_config_page,
                )

        alert_cfg_cur = load_security_alert_config()
        new_alert_email_on = st.toggle(
            "啟用「帳號錯誤達 3 次／同 IP 錯誤 3 次以上」自動寄送 Email 通知",
            value=alert_cfg_cur.get("enabled", True),
            key="cfg_enable_login_alert_email",
        )
        em_c1, em_c2 = st.columns(2)
        with em_c1:
            new_netadmin_emails = st.text_area(
                "網管通知信箱（多組可用逗號、分號或換行分隔）",
                value=alert_cfg_cur.get("netadmin_raw", ""),
                placeholder="例如：netadmin@djsh.tc.edu.tw",
                height=96,
                key="cfg_alert_email_netadmin",
            )
        with em_c2:
            new_superadmin_emails = st.text_area(
                "最高權限人員通知信箱（多組可用逗號、分號或換行分隔）",
                value=alert_cfg_cur.get("superadmin_raw", ""),
                placeholder="例如：admin@djsh.tc.edu.tw",
                height=96,
                key="cfg_alert_email_superadmin",
            )

        smtp_cfg_now = _get_smtp_config()
        smtp_ready = _is_smtp_configured(smtp_cfg_now)
        merged_preview, merged_detail = _collect_security_alert_recipients(
            smtp_cfg_now,
            override_netadmin_raw=new_netadmin_emails,
            override_superadmin_raw=new_superadmin_emails,
        )
        if smtp_ready:
            st.success(f"✅ 已偵測到 SMTP 寄件設定（寄件帳號：`{_clean_text(smtp_cfg_now.get('user', ''))}`）。")
        else:
            st.warning("⚠️ 尚未偵測到 `st.secrets['smtp']` 寄件伺服器設定，通知信暫時無法實際寄出（請展開下方說明設定）。")

        if merged_preview:
            st.info(f"目前將收到異常通知的信箱（共 **{len(merged_preview)}** 組）：`{'`、`'.join(merged_preview)}`")
        else:
            st.caption("目前尚未填入任何通知收件信箱（可在上方兩欄填寫，或至『👥 帳號管理』為網管／最高權限帳號填入電子郵件）。")

        with st.expander("🛠️ SMTP 寄件伺服器設定說明（Streamlit secrets.toml 範例）"):
            st.markdown(
                "基於資安考量，寄件帳號與密碼請寫在 `.streamlit/secrets.toml`（或 Streamlit Cloud 的 App Settings → Secrets），"
                "切勿直接存於 Google 試算表。若使用 Gmail／Google Workspace，請先開啟兩步驟驗證並申請 **16 碼應用程式密碼（移除中間空白）**："
            )
            st.code(
                """[smtp]
host = "smtp.gmail.com"
port = 465
user = "寄件帳號@djsh.tc.edu.tw"
password = "16碼應用程式密碼(無空白)"
sender = "寄件帳號@djsh.tc.edu.tw"
# 可選：若留空，系統會自動抓取「登入異常 Email 通知設定」與「人事帳號」內填寫的信箱
alert_recipients = []""",
                language="toml",
            )

        btn_cfg_save, btn_cfg_test = st.columns([1.4, 1.0])
        with btn_cfg_save:
            save_alert_clicked = st.button("💾 儲存異常通知設定", type="primary", use_container_width=True, key="btn_save_login_alert_cfg")
        with btn_cfg_test:
            test_mail_clicked = st.button("📨 寄送測試通知信", use_container_width=True, key="btn_test_login_alert_mail")

        if save_alert_clicked or test_mail_clicked:
            cur_tabs = load_role_permissions()["tabs"].get(role, [])
            if role != "最高權限" and LOGIN_ALERT_TAB_NAME not in cur_tabs:
                st.error("❌ 您目前沒有「登入異常 Email 通知設定」的操作權限。")
            elif save_alert_clicked:
                valid_net, bad_net = _parse_email_list(new_netadmin_emails)
                valid_sup, bad_sup = _parse_email_list(new_superadmin_emails)
                if bad_net or bad_sup:
                    bad_parts = []
                    if bad_net:
                        bad_parts.append(f"網管信箱格式有誤：{', '.join(bad_net)}")
                    if bad_sup:
                        bad_parts.append(f"最高權限信箱格式有誤：{', '.join(bad_sup)}")
                    st.error("❌ 儲存前請修正以下 Email 格式：" + "；".join(bad_parts))
                else:
                    try:
                        _save_system_config_entries([
                            ("enable_login_alert_email", "ON" if new_alert_email_on else "OFF", "登入錯誤達3次或同IP錯誤3次以上寄信通知"),
                            ("alert_email_netadmin", ", ".join(valid_net), "網管人員通知信箱"),
                            ("alert_email_superadmin", ", ".join(valid_sup), "最高權限人員通知信箱"),
                        ])
                        load_system_flags.clear()
                        load_security_alert_config.clear()
                        st.session_state["login_alert_cfg_alert"] = ("success", "✅ 登入異常 Email 通知設定已更新！")
                        st.rerun()
                    except Exception as e:
                        st.error(f"寫入『{CONFIG_SHEET_NAME}』失敗：{e}")
            elif test_mail_clicked:
                _, bad_net_t = _parse_email_list(new_netadmin_emails)
                _, bad_sup_t = _parse_email_list(new_superadmin_emails)
                if bad_net_t or bad_sup_t:
                    st.error("❌ 請先修正欄位內格式不正確的 Email 再測試寄信。")
                elif not smtp_ready:
                    st.error("❌ 尚未設定 `st.secrets['smtp']`，請先展開上方說明完成 SMTP 設定。")
                elif not merged_preview:
                    st.warning("⚠️ 目前沒有任何可寄送的收件信箱，請先填入網管或最高權限通知信箱。")
                else:
                    with st.spinner("正在寄送測試通知信..."):
                        test_body = (
                            "這是一封來自「臺中市立大甲高中課表查詢與調代課系統」的測試通知信。\n\n"
                            f"• 測試操作者：{st.session_state.get('auth_name', '')}（{user_now}）\n"
                            f"• 測試時間：{datetime.now(TW_TZ).strftime('%Y/%m/%d %H:%M:%S')}\n"
                            f"• 收件人清單：{', '.join(merged_preview)}\n\n"
                            "若您收到此信，代表登入異常自動通知功能已正常運作！"
                        )
                        ok_t, msg_t = _send_smtp_alert(
                            smtp_cfg_now,
                            merged_preview,
                            "【課表系統資安通知】測試通知信",
                            test_body,
                        )
                    if ok_t:
                        st.success(f"✅ {msg_t}（{', '.join(merged_preview)}）。請記得按左側「儲存」保留最新欄位內容。")
                    else:
                        st.error(f"❌ {msg_t}")

    elif active_page == "👥 帳號管理":
        if st.session_state.acc_alert:
            lv, msg = st.session_state.acc_alert
            if lv == "success":
                st.success(msg)
            elif lv == "warning":
                st.warning(msg)
            else:
                st.error(msg)
            st.session_state.acc_alert = None

        manageable_roles = get_manageable_roles(role)
        accs = []
        accs_load_err = None
        try:
            accs = load_hr_accounts()
        except Exception as e:
            accs_load_err = e

        if not manageable_roles:
            st.info("ℹ️ 您目前未開放新增、調整或刪除帳號權限。")
        else:
            st.markdown("#### ➕ 新增帳號（密碼自動以 SHA-256 加密儲存）" if role == "最高權限" else "#### ➕ 新增帳號")
            st.caption("填入「網管」或「最高權限」帳號的電子郵件後，登入錯誤達 3 次或同 IP 錯誤 3 次以上時將自動寄信通知（也可於『📧 登入異常 Email 通知設定』集中設定）。")
            ac1, ac2, ac3 = st.columns([1.0, 1.0, 1.0])
            with ac1:
                new_acc_u = st.text_input("新帳號", key="new_acc_u")
            with ac2:
                new_acc_p = st.text_input("密碼（至少 4 碼）", type="password", key="new_acc_p")
            with ac3:
                new_acc_n = st.text_input("姓名", key="new_acc_n")
            ac4, ac5, ac6 = st.columns([1.0, 1.3, 1.0])
            with ac4:
                new_acc_t = st.text_input(
                    "職稱（選填）",
                    key="new_acc_t",
                )
            with ac5:
                new_acc_e = st.text_input(
                    "電子郵件（選填，網管／最高權限收通知用）",
                    placeholder="例如：admin@djsh.tc.edu.tw",
                    key="new_acc_e",
                )
            with ac6:
                new_acc_r = st.selectbox("權限階層", manageable_roles, key="new_acc_r")

            if st.button("➕ 新增帳號", type="primary"):
                if not _clean_text(new_acc_u) or not _clean_text(new_acc_p):
                    st.warning("⚠️ 請填寫「帳號」與「密碼」。")
                elif new_acc_r not in manageable_roles:
                    st.error("❌ 您沒有權限建立該階層帳號。")
                else:
                    try:
                        create_new_account(
                            new_acc_u,
                            new_acc_p,
                            user_name=new_acc_n,
                            role=new_acc_r,
                            user_title=new_acc_t,
                            user_email=new_acc_e,
                            operator_user=user_now,
                            operator_role=role,
                        )
                        pwd_note = "（密碼已 SHA-256 加密）" if role == "最高權限" else ""
                        title_note = f"｜職稱：{_clean_text(new_acc_t)}" if _clean_text(new_acc_t) else ""
                        email_note = f"｜信箱：{_clean_text(new_acc_e)}" if _clean_text(new_acc_e) else ""
                        st.session_state.acc_alert = (
                            "success",
                            f"✅ 已建立帳號：{_clean_text(new_acc_u)}｜階層：{new_acc_r}{title_note}{email_note}{pwd_note}",
                        )
                        st.rerun()
                    except Exception as e:
                        st.session_state.acc_alert = ("error", f"❌ 建立失敗：{e}")
                        st.rerun()

        if role == "最高權限":
            st.divider()
            legacy_plain_cnt = sum(
                1 for r in accs
                if _clean_text(r.get("帳號", ""))
                and _clean_text(r.get("密碼", ""))
                and not is_sha256_hash(_clean_text(r.get("密碼", "")))
            )
            c_mig1, c_mig2 = st.columns([1.8, 3.0])
            with c_mig1:
                if st.button("🔐 一鍵將舊明碼批次轉換為 SHA-256 加密", use_container_width=True):
                    try:
                        cnt = migrate_plaintext_passwords_to_sha256(
                            operator_user=user_now,
                            operator_role=role,
                        )
                        st.session_state.acc_alert = (
                            "success",
                            f"✅ 轉換完成！共將 {cnt} 筆舊明碼帳號升級為 SHA-256 加密。"
                            if cnt > 0
                            else "✅ 所有帳號皆已完成 SHA-256 加密，無需轉換。",
                        )
                        st.rerun()
                    except Exception as e:
                        st.session_state.acc_alert = ("error", f"❌ 轉換失敗：{e}")
                        st.rerun()
            with c_mig2:
                if accs_load_err is None and legacy_plain_cnt > 0:
                    status_hint = f"目前偵測到 **{legacy_plain_cnt}** 筆舊明碼帳號待轉換。"
                elif accs_load_err is None:
                    status_hint = "目前所有帳號皆已完成加密，無需轉換。"
                else:
                    status_hint = "目前暫時無法統計待轉換筆數。"
                st.caption(
                    f"說明：掃描『{ACCOUNT_SHEET_NAME}』工作表，將尚未加密（非 64 碼十六進位雜湊）的舊明碼密碼批次轉換為 "
                    "**SHA-256（加固定鹽值）單向雜湊**儲存。**使用者原本的登入密碼不會改變**，已加密過的帳號會自動略過且可重複執行；"
                    f"轉換後試算表內無法反查原始密碼（忘記密碼須由管理者重設）。{status_hint}"
                )

        if accs_load_err is not None:
            st.warning(f"讀取『{ACCOUNT_SHEET_NAME}』失敗：{accs_load_err}")
        elif accs:
            st.divider()
            st.markdown("#### 👥 現有帳號清單")

            # 嚴格過濾：非最高權限者不得看到高於自己階層的帳號（例如 Lv.3 看不到 Lv.4、Lv.5）
            visible_accs = []
            for r in accs:
                r_norm = normalize_role(r.get("角色", "一般"))
                r_lv = ROLE_LEVELS.get(r_norm, 1)
                if role == "最高權限" or r_lv <= role_level:
                    visible_accs.append(r)

            if not visible_accs:
                st.info("目前沒有符合您檢視權限的帳號資料。")
            else:
                display_rows = []
                for r in visible_accs:
                    u_item = _clean_text(r.get("帳號", ""))
                    p_item = _clean_text(r.get("密碼", ""))
                    n_item = _clean_text(r.get("姓名", ""))
                    title_item = _clean_text(r.get("職稱", ""))
                    email_item = _clean_text(
                        r.get("電子郵件") or r.get("Email") or r.get("email") or ""
                    )
                    r_norm = normalize_role(r.get("角色", "一般"))
                    t_item = _clean_text(r.get("建立時間", ""))
                    row_data = {
                        "帳號": u_item,
                        "姓名": n_item,
                        "職稱": title_item,
                        "電子郵件": email_item,
                        "權限階層": f"{r_norm} (Lv.{ROLE_LEVELS.get(r_norm, 1)})",
                    }
                    if role == "最高權限":
                        row_data["密碼加密狀態"] = (
                            "🔒 SHA-256 已加密" if is_sha256_hash(p_item) else "⚠️ 舊明碼"
                        )
                    row_data["建立時間"] = t_item
                    display_rows.append(row_data)
                st.dataframe(pd.DataFrame(display_rows), use_container_width=True)

            # 允許編輯自己（不可更改自身階層／刪除自己），以及權限低於自己的帳號（最高權限可管理全部）
            editable_accs = []
            if manageable_roles:
                for r in visible_accs:
                    u_item = _clean_text(r.get("帳號", ""))
                    r_norm = normalize_role(r.get("角色", "一般"))
                    if not u_item:
                        continue
                    is_self_item = (u_item.lower() == user_now.lower())
                    if is_self_item or role == "最高權限" or (
                        r_norm in manageable_roles and ROLE_LEVELS.get(r_norm, 1) < role_level
                    ):
                        editable_accs.append((u_item, r_norm, r, is_self_item))

            if editable_accs:
                st.markdown("#### ✏️ 編輯帳號／刪除帳號")
                ed_labels = [
                    f"{u_i}（{_clean_text(r_i.get('姓名', '')) or '未填姓名'}｜{role_i}{'｜目前登入' if self_i else ''}）"
                    for u_i, role_i, r_i, self_i in editable_accs
                ]
                pick_acc_idx = st.selectbox(
                    "選擇要編輯或刪除的帳號",
                    range(len(editable_accs)),
                    format_func=lambda i: ed_labels[i],
                    key="mgr_target_acc",
                )
                target_u, target_cur_role, target_row, target_is_self = editable_accs[pick_acc_idx]
                target_cur_name = _clean_text(target_row.get("姓名", ""))
                target_cur_title = _clean_text(target_row.get("職稱", ""))
                target_cur_email = _clean_text(
                    target_row.get("電子郵件") or target_row.get("Email") or target_row.get("email") or ""
                )

                with st.form(key=f"edit_acc_form_{target_u}", clear_on_submit=False):
                    ec1, ec2, ec3 = st.columns([1.2, 1.2, 1.2])
                    with ec1:
                        ed_new_u = st.text_input("帳號", value=target_u, key=f"ed_acc_u_{target_u}")
                    with ec2:
                        ed_new_n = st.text_input("姓名", value=target_cur_name, key=f"ed_acc_n_{target_u}")
                    with ec3:
                        ed_new_t = st.text_input(
                            "職稱（選填）",
                            value=target_cur_title,
                            key=f"ed_acc_t_{target_u}",
                        )
                    ec4, ec5 = st.columns([1.6, 1.2])
                    with ec4:
                        ed_new_e = st.text_input(
                            "電子郵件（選填，網管／最高權限收通知用）",
                            value=target_cur_email,
                            placeholder="例如：admin@djsh.tc.edu.tw",
                            key=f"ed_acc_e_{target_u}",
                        )
                    with ec5:
                        if target_is_self:
                            ed_new_r = st.selectbox(
                                "權限階層（不可調整自己）",
                                [target_cur_role],
                                index=0,
                                disabled=True,
                                key=f"ed_acc_r_{target_u}",
                            )
                        else:
                            default_role_idx = (
                                manageable_roles.index(target_cur_role)
                                if target_cur_role in manageable_roles
                                else 0
                            )
                            ed_new_r = st.selectbox(
                                "權限階層",
                                manageable_roles,
                                index=default_role_idx,
                                key=f"ed_acc_r_{target_u}",
                            )
                    ed_new_p = st.text_input(
                        "重設密碼（選填，留空則不修改；至少 4 碼）",
                        type="password",
                        key=f"ed_acc_p_{target_u}",
                    )
                    save_acc_submitted = st.form_submit_button(
                        "💾 儲存帳號變更",
                        type="primary",
                        use_container_width=True,
                    )

                if save_acc_submitted:
                    try:
                        updated = update_user_account(
                            orig_user_code=target_u,
                            new_user_code=ed_new_u,
                            new_name=ed_new_n,
                            new_title=ed_new_t,
                            new_email=ed_new_e,
                            new_role=target_cur_role if target_is_self else ed_new_r,
                            new_raw_pwd=ed_new_p,
                            operator_user=user_now,
                            operator_role=role,
                        )
                        if updated:
                            clean_new_u = _clean_text(ed_new_u)
                            clean_new_n = _clean_text(ed_new_n)
                            clean_new_t = _clean_text(ed_new_t)
                            if target_is_self:
                                st.session_state.auth_user = clean_new_u
                                st.session_state.auth_name = clean_new_n
                                st.session_state.auth_title = clean_new_t
                            pwd_changed_note = "（已更新密碼）" if _clean_text(ed_new_p) else ""
                            st.session_state.acc_alert = (
                                "success",
                                f"✅ 已儲存帳號「{clean_new_u}」變更{pwd_changed_note}。",
                            )
                        else:
                            st.session_state.acc_alert = ("warning", f"⚠️ 找不到帳號：{target_u}")
                    except Exception as e:
                        st.session_state.acc_alert = ("error", f"❌ 更新失敗：{e}")
                    st.rerun()

                if not target_is_self:
                    if st.button(f"🗑️ 刪除帳號「{target_u}」", key=f"btn_del_acc_{target_u}"):
                        try:
                            deleted = delete_user_account(
                                target_u,
                                operator_user=user_now,
                                operator_role=role,
                            )
                            st.session_state.acc_alert = (
                                ("success", f"🗑️ 已成功刪除帳號：{target_u}")
                                if deleted
                                else ("warning", f"⚠️ 找不到帳號：{target_u}")
                            )
                        except Exception as e:
                            st.session_state.acc_alert = ("error", f"❌ 刪除失敗：{e}")
                        st.rerun()
                else:
                    st.caption("ℹ️ 目前選取的是您登入中的帳號，可編輯帳號／姓名／職稱／密碼，但不可調整自身階層或刪除自己。")

    elif active_page == "💬 意見回饋":
        try:
            fbs = load_feedbacks()
            if not fbs:
                st.info("目前尚無任何意見回饋。")
            else:
                df_fb = pd.DataFrame(fbs).iloc[::-1].reset_index(drop=True)
                st.dataframe(df_fb, use_container_width=True)
                csv_fb = df_fb.to_csv(index=False).encode("utf-8-sig")
                st.download_button(
                    "📊 匯出意見回饋 CSV",
                    data=csv_fb,
                    file_name=f"系統意見回饋_{now_tw.strftime('%Y%m%d')}.csv",
                    mime="text/csv",
                )
        except Exception as e:
            st.warning(f"讀取『{FEEDBACK_SHEET_NAME}』失敗：{e}")

    elif active_page == PERM_CONFIG_TAB_NAME and role == "最高權限":
        if st.session_state.perm_alert:
            lv, msg = st.session_state.perm_alert
            if lv == "success":
                st.success(msg)
            else:
                st.error(msg)
            st.session_state.perm_alert = None

        st.caption(
            "使用開關設定向下各階層（高權限、教學組、網管、一般）的後台功能與「帳號管理」可控制階層。"
            "「最高權限」永遠保留所有權限且不可被關閉；儲存後所有使用者將於 15 秒內同步生效。"
        )
        new_tab_matrix = {}
        new_mgr_matrix = {}

        for target_role in DOWNSTREAM_ROLES:
            t_lv = ROLE_LEVELS[target_role]
            cur_tabs = perm_cfg["tabs"].get(target_role, [])
            cur_mgr = perm_cfg["manage_roles"].get(target_role, [])

            with st.expander(f"🎚️ {target_role}（Lv.{t_lv}）", expanded=True):
                st.markdown("**① 後台功能開關**")
                t_cols = st.columns(3)
                picked_tabs = []
                for idx, feat in enumerate(ALL_ADMIN_FEATURES):
                    with t_cols[idx % 3]:
                        if st.toggle(
                            feat,
                            value=(feat in cur_tabs),
                            key=f"perm_tab_{target_role}_{idx}",
                        ):
                            picked_tabs.append(feat)
                new_tab_matrix[target_role] = picked_tabs

                lower_roles = [r for r in ["教學組", "網管", "一般"] if ROLE_LEVELS[r] < t_lv]
                st.markdown("**② 「帳號管理」向下可管理階層開關**")
                if not lower_roles:
                    st.caption("此階層已是最低階層（Lv.1），依規定不可向下管理任何階層帳號。")
                    new_mgr_matrix[target_role] = []
                else:
                    m_cols = st.columns(len(lower_roles))
                    picked_mgr = []
                    for m_idx, sub_r in enumerate(lower_roles):
                        with m_cols[m_idx]:
                            if st.toggle(
                                f"可管理「{sub_r}」",
                                value=(sub_r in cur_mgr),
                                key=f"perm_mgr_{target_role}_{sub_r}",
                            ):
                                picked_mgr.append(sub_r)
                    new_mgr_matrix[target_role] = picked_mgr
                    if "👥 帳號管理" not in picked_tabs and picked_mgr:
                        st.caption("💡 提醒：上方「👥 帳號管理」目前為關閉狀態，開啟後此階層才會看到帳號管理選單。")

        if st.button("💾 儲存權限開關設定", type="primary", use_container_width=True, key="btn_save_role_perms"):
            try:
                save_role_permissions(
                    new_tab_matrix,
                    new_mgr_matrix,
                    operator_user=user_now,
                    operator_role=role,
                )
                st.session_state.perm_alert = ("success", "✅ 權限開關已寫入『權限設定』工作表，15 秒內全體同步生效！")
                st.rerun()
            except Exception as e:
                st.session_state.perm_alert = ("error", f"❌ 儲存權限設定失敗：{e}")
                st.rerun()

# ---------- 意見回饋／問題回報區 ----------
st.divider()
with st.expander("💬 意見回饋／使用遇到問題？點此留言給我"):
    _n = st.session_state.get("auth_name", "").strip()
    _u = st.session_state.get("auth_user", "").strip()
    default_fb_name = f"{_n} ({_u})" if _n else _u

    with st.form("feedback_form", clear_on_submit=True):
        fc1, fc2 = st.columns([1.2, 1.2])
        with fc1:
            fb_user = st.text_input("姓名／職編（選填，不填則為匿名）", value=default_fb_name)
        with fc2:
            fb_cat = st.selectbox(
                "問題分類",
                ["操作問題", "課表資料有誤", "調代課功能問題", "帳號／密碼問題", "功能建議", "其他"],
            )
        fb_msg = st.text_area(
            "請描述您遇到的困難或建議",
            placeholder="例如：某班級星期二的課表老師名稱不對、下載 Word 時出現問題...",
            height=110,
        )
        fb_submit = st.form_submit_button("📤 送出意見", type="primary")
        if fb_submit:
            if not fb_msg.strip():
                st.warning("⚠️ 請先輸入您的意見或問題描述再送出。")
            else:
                try:
                    submit_feedback(fb_user, fb_cat, fb_msg)
                    st.success("✅ 感謝您的回饋！留言已送出，我會盡快查看並處理。")
                except Exception as e:
                    st.error(f"❌ 送出失敗：{e}")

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
        創作者：<strong>余鼎元</strong>　｜　有問題可以跟我聯絡：<a href='mailto:t1112@djsh.tc.edu.tw'>t1112@djsh.tc.edu.tw</a>
    </div>
    """,
    unsafe_allow_html=True,
)
