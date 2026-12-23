from datetime import date, datetime, time, timedelta, timezone
import hashlib
import html
from io import BytesIO
import re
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

LOG_HEADERS = [
    "時間", "動作", "教師姓名", "假別", "節數",
    "起日", "迄日", "調代課明細", "來源IP", "裝置/瀏覽器資訊",
]
ACCOUNT_HEADERS = ["帳號", "密碼", "姓名", "角色", "建立時間"]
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


# ---------- 密碼雜湊與裝置解析輔助函數 ----------
def hash_password(raw_pwd: str) -> str:
    return hashlib.sha256(f"djsh_salt_{raw_pwd.strip()}".encode("utf-8")).hexdigest()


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


# ---------- Google 試算表輔助函數 ----------
def get_gsheet_workbook():
    scopes = ["https://www.googleapis.com/auth/spreadsheets"]
    creds = Credentials.from_service_account_info(
        st.secrets["gcp_service_account"], scopes=scopes
    )
    client = gspread.authorize(creds)
    return client.open_by_key(SHEET_ID)


def get_worksheet_by_gid(sh, gid: str):
    for ws in sh.worksheets():
        if str(ws.id) == str(gid):
            return ws
    return sh.sheet1


def get_client_info():
    """取得連線者的來源 IP 與裝置/瀏覽器資訊。"""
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


def log_download_event(
    action: str,
    teacher_name: str,
    leave_type: str,
    start_d: date,
    end_d: date,
    items: list,
):
    """將下載/列印紀錄寫入 Google 試算表『下載紀錄』工作表。"""
    try:
        sh = get_gsheet_workbook()
        ws = sh.worksheet(LOG_SHEET_NAME)
        now_str = datetime.now(TW_TZ).strftime("%Y/%m/%d %H:%M:%S")
        ip, ua = get_client_info()
        summary = " ; ".join(
            [
                f"{it['orig_date'].month}/{it['orig_date'].day}({it['orig_day']}){it['orig_period']} "
                f"{it['orig_class']}{it['orig_subject']} → "
                f"{it['tgt_date'].month}/{it['tgt_date'].day}({it['tgt_day']}){it['tgt_period']}"
                f"({it.get('tgt_teacher', '')})"
                for it in items
            ]
        )
        ws.append_row(
            [
                now_str,
                action,
                teacher_name,
                leave_type,
                len(items),
                start_d.strftime("%Y/%m/%d"),
                end_d.strftime("%Y/%m/%d"),
                summary,
                ip,
                ua[:200],
            ]
        )
        load_download_logs.clear()
    except Exception:
        pass


@st.cache_data(ttl=15)
def load_system_flags():
    """從 Google 試算表『系統設定』讀取各功能開關，預設全部開啟。"""
    defaults = {
        "enable_swap": True,
        "enable_teacher_query": True,
        "enable_class_query": True,
    }
    try:
        ws = get_gsheet_workbook().worksheet(CONFIG_SHEET_NAME)
        for r in ws.get_all_records():
            k = str(r.get("設定鍵", "")).strip()
            v = str(r.get("設定值", "ON")).strip().upper()
            if k in defaults:
                defaults[k] = v == "ON"
    except Exception:
        pass
    return defaults


@st.cache_data(ttl=15)
def load_download_logs():
    """安全讀取『下載紀錄』，自動相容無標題列或標題列被刪除的情況。"""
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


@st.cache_data(ttl=15)
def load_hr_accounts():
    """安全讀取『人事帳號』，自動相容標題列有空格或無標題列的情況。"""
    ws = get_gsheet_workbook().worksheet(ACCOUNT_SHEET_NAME)
    all_rows = ws.get_all_values()
    if not all_rows:
        return []
    first_row = [c.strip() for c in all_rows[0]]
    if "帳號" in first_row and "密碼" in first_row:
        headers = first_row
        data_rows = all_rows[1:]
    else:
        headers = ACCOUNT_HEADERS
        data_rows = all_rows

    records = []
    for r in data_rows:
        if not any(cell.strip() for cell in r):
            continue
        padded = r + [""] * max(0, len(headers) - len(r))
        records.append({headers[i]: padded[i].strip() for i in range(len(headers))})
    return records


def upsert_user_password(
    user_code: str, new_raw_pwd: str, user_name: str = "", default_role: str = "教師"
):
    """新增或更新使用者密碼（直接儲存明碼，方便試算表檢視與管理）。"""
    sh = get_gsheet_workbook()
    ws_acc = sh.worksheet(ACCOUNT_SHEET_NAME)
    all_rows = ws_acc.get_all_values()
    plain_pwd = new_raw_pwd.strip()
    now_str = datetime.now(TW_TZ).strftime("%Y/%m/%d %H:%M")

    for r_i, row in enumerate(all_rows[1:], start=2):
        if row and row[0].strip() == user_code.strip():
            ws_acc.update_cell(r_i, 2, plain_pwd)
            load_hr_accounts.clear()
            return
    ws_acc.append_row([user_code.strip(), plain_pwd, user_name.strip(), default_role, now_str])
    load_hr_accounts.clear()


@st.cache_data(ttl=15)
def load_audit_logs():
    ws = get_gsheet_workbook().worksheet(AUDIT_SHEET_NAME)
    return ws.get_all_records()


def update_timetable_cell(
    target_class: str,
    target_day: str,
    target_period: str,
    new_subject: str,
    new_teacher: str,
    new_room: str,
    operator: str,
):
    """更新主課表的科目、授課老師與教室/備註，並寫入異動稽核紀錄。"""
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


# ---------- 先讀取課表資料（側邊欄登入驗證職編時需要用到） ----------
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

# ---------- 側邊欄：字體自訂 + 登入（老師職編／管理後台） ----------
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
    with st.expander("🔐 登入（老師職編／管理後台）"):
        if not st.session_state.get("auth_user"):
            in_user = st.text_input("帳號（老師請輸入職編／教師代碼）", key="login_user")
            in_pwd = st.text_input("密碼（預設與職編相同）", type="password", key="login_pwd")
            if st.button("登入", use_container_width=True):
                u = in_user.strip()
                p = in_pwd.strip()
                admin_u = st.secrets.get("ADMIN_USERNAME", "t1112")
                admin_p = st.secrets.get("ADMIN_PASSWORD", "841020")

                if u == admin_u and p == admin_p:
                    st.session_state.auth_user = u
                    st.session_state.auth_name = "最高管理員"
                    st.session_state.auth_role = "最高管理員"
                    st.rerun()
                else:
                    matched = []
                    user_exists_in_sheet = False
                    sheet_err = None
                    try:
                        accs = load_hr_accounts()
                        in_hash = hash_password(p)
                        for r in accs:
                            if str(r.get("帳號", "")).strip() == u:
                                user_exists_in_sheet = True
                                stored_p = str(r.get("密碼", "")).strip()
                                if stored_p in (p, in_hash):
                                    matched.append(r)
                    except Exception as e:
                        sheet_err = str(e)

                    if sheet_err:
                        st.error(f"讀取『{ACCOUNT_SHEET_NAME}』失敗：{sheet_err}")
                    elif matched:
                        st.session_state.auth_user = u
                        acc_name = str(matched[0].get("姓名", "")).strip()
                        # 如果試算表沒填姓名，但主課表有這個教師代碼，就自動補上老師姓名
                        if not acc_name and "教師代碼" in df_total.columns:
                            t_sub = df_total[df_total["教師代碼"].str.strip() == u]
                            if len(t_sub) > 0:
                                acc_name = str(t_sub.iloc[0]["教師姓名"]).strip()
                        st.session_state.auth_name = acc_name
                        st.session_state.auth_role = str(
                            matched[0].get("角色", "人事")
                        ).strip() or "人事"
                        st.rerun()
                    elif user_exists_in_sheet:
                        st.error(f"找到帳號「{u}」，但密碼不符，請確認密碼。")
                    elif "教師代碼" in df_total.columns:
                        t_match = df_total[df_total["教師代碼"].str.strip() == u]
                        if len(t_match) > 0 and p == u:
                            st.session_state.auth_user = u
                            st.session_state.auth_name = str(t_match.iloc[0]["教師姓名"]).strip()
                            st.session_state.auth_role = "教師"
                            st.rerun()
                        elif len(t_match) > 0:
                            st.error("教師密碼錯誤（預設密碼與職編相同）。")
                        else:
                            st.error(f"查無帳號「{u}」（在『{ACCOUNT_SHEET_NAME}』與主課表『教師代碼』皆無此帳號）。")
                    else:
                        st.error("帳號或密碼錯誤")

            with st.popover("❓ 忘記密碼"):
                st.caption("請輸入您的「職編」與「姓名」驗證，驗證成功將重設密碼為預設值（與職編相同）。")
                fp_code = st.text_input("職編（教師代碼）", key="fp_code")
                fp_name = st.text_input("教師姓名", key="fp_name")
                if st.button("🔄 重設為預設密碼", key="fp_btn", use_container_width=True):
                    c_val, n_val = fp_code.strip(), fp_name.strip()
                    if not c_val or not n_val:
                        st.warning("請填寫職編與姓名。")
                    elif "教師代碼" in df_total.columns:
                        check = df_total[
                            (df_total["教師代碼"].str.strip() == c_val)
                            & (df_total["教師姓名"].str.strip() == n_val)
                        ]
                        if len(check) > 0:
                            try:
                                upsert_user_password(c_val, c_val, n_val, "教師")
                                st.success("✅ 已將密碼重設為您的職編！請重新登入。")
                            except Exception as e:
                                st.error(f"重設失敗：{e}")
                        else:
                            st.error("職編與姓名不符，請確認後再試。")
        else:
            disp_user = st.session_state.auth_user
            disp_name = st.session_state.get("auth_name", "").strip()
            disp_role = st.session_state.get("auth_role", "")
            if disp_role == "教師" and disp_name:
                st.success(f"已登入：**{disp_name}**（職編：{disp_user}｜{disp_role}）")
            elif disp_name:
                st.success(f"已登入：**{disp_name}**（{disp_user}｜{disp_role}）")
            else:
                st.success(f"已登入：**{disp_user}**（{disp_role}）")

            with st.popover("🔑 修改密碼"):
                ch_p1 = st.text_input("新密碼", type="password", key="ch_p1")
                ch_p2 = st.text_input("再次輸入新密碼", type="password", key="ch_p2")
                if st.button("儲存新密碼", use_container_width=True):
                    clean_p1 = ch_p1.replace("\u3000", "").strip()
                    clean_p2 = ch_p2.replace("\u3000", "").strip()
                    if not clean_p1 or not clean_p2:
                        st.error("⚠️ 新密碼與確認密碼皆不可為空（也不能只輸入空白）。")
                    elif clean_p1 != clean_p2:
                        st.error("兩次輸入的密碼不一致。")
                    else:
                        try:
                            upsert_user_password(
                                st.session_state.auth_user,
                                clean_p1,
                                user_name=disp_name,
                                default_role=disp_role,
                            )
                            st.success("✅ 密碼已更新！（試算表已同步為新密碼）")
                        except Exception as e:
                            st.error(f"更新失敗：{e}")
            if st.button("登出", use_container_width=True):
                st.session_state.pop("auth_user", None)
                st.session_state.pop("auth_name", None)
                st.session_state.pop("auth_role", None)
                st.rerun()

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

    /* ===== 放大頂部功能分頁標籤 ===== */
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

    /* ===== 待印清單卡片 ===== */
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

    /* ===== 響應式橫向捲動週課表 ===== */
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
    @media (max-width: 768px) {{
        .block-container {{
            padding-top: 0.8rem !important;
            padding-left: 0.6rem !important;
            padding-right: 0.6rem !important;
            max-width: 100% !important;
        }}
        .hero-title {{ font-size: 1.25em !important; }}
        button[data-baseweb="tab"] {{
            min-height: 52px !important;
            padding: 10px 18px !important;
        }}
        button[data-baseweb="tab"] p,
        button[data-baseweb="tab"] div,
        button[data-baseweb="tab"] span {{
            font-size: 17px !important;
        }}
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
    rFonts = rPr.find(qn("w
