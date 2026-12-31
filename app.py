from __future__ import annotations

import calendar
from datetime import date, datetime
import html
import time
import pandas as pd
import streamlit as st

from ekg_parser import (
    DEFAULT_WEEKDAY_DOCTORS,
    EXCEL_COLUMNS,
    MAX_UPLOAD_FILES,
    ParsedRecord,
    SubstituteDoctor,
    apply_order_date,
    build_excel_bytes,
    get_unique_default_doctors,
    parse_filenames,
    sanitize_download_filename,
    to_roc_date,
    validate_doctor_id,
    validate_doctor_name,
    validate_note,
)
from schedule_store import (
    ScheduleConflictError,
    ScheduleLoadResult,
    ScheduleStoreError,
    TAIPEI_TZ,
    authenticate_schedule_account,
    build_history_entry,
    delete_history_entries,
    expand_date_range,
    load_admin_password,
    load_schedule,
    load_schedule_users,
    save_schedule,
    serialize_schedule_json,
)

st.set_page_config(
    page_title="12 導程心電圖・門診報表產生器",
    page_icon="🫀",
    layout="wide",
    initial_sidebar_state="expanded",
)

CUSTOM_CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Noto+Sans+TC:wght@400;500;600;700&display=swap');

html, body, [class*="css"] {
    font-family: "Noto Sans TC", "Microsoft JhengHei", "PingFang TC", sans-serif;
}

.block-container {
    padding-top: 1.4rem;
    padding-bottom: 2.5rem;
    max-width: 1200px;
}

.medical-hero {
    background: linear-gradient(135deg, #0F766E 0%, #115E59 60%, #134E4A 100%);
    border-radius: 16px;
    padding: 1.5rem 2rem;
    color: #FFFFFF;
    position: relative;
    overflow: hidden;
    box-shadow: 0 8px 24px rgba(15, 118, 110, 0.16);
    margin-bottom: 1.25rem;
}

.medical-hero-badge {
    display: inline-flex;
    align-items: center;
    gap: 0.45rem;
    background: rgba(255, 255, 255, 0.14);
    border: 1px solid rgba(255, 255, 255, 0.24);
    color: #CCFBF1;
    font-size: 0.8rem;
    font-weight: 500;
    padding: 0.25rem 0.75rem;
    border-radius: 999px;
    margin-bottom: 0.65rem;
    letter-spacing: 0.03em;
}

.pulse-dot {
    width: 8px;
    height: 8px;
    border-radius: 50%;
    background-color: #FB7185;
    box-shadow: 0 0 0 3px rgba(251, 113, 133, 0.28);
    display: inline-block;
}

.medical-hero h1 {
    margin: 0;
    font-size: 1.7rem;
    font-weight: 700;
    color: #FFFFFF;
    letter-spacing: 0.02em;
    line-height: 1.3;
}

.medical-hero p {
    margin: 0.4rem 0 0 0;
    font-size: 0.93rem;
    color: #D1FAE5;
    opacity: 0.94;
}

.ekg-wave-bg {
    position: absolute;
    right: 1.2rem;
    top: 50%;
    transform: translateY(-50%);
    width: 240px;
    opacity: 0.24;
    pointer-events: none;
}

[data-testid="stFileUploader"] {
    background: #FFFFFF;
    border: 1.5px dashed #5EEAD4;
    border-radius: 14px;
    padding: 1rem 1.25rem;
    box-shadow: 0 2px 10px rgba(19, 42, 46, 0.04);
    transition: border-color 0.2s ease, box-shadow 0.2s ease;
}

[data-testid="stFileUploader"]:hover {
    border-color: #0F766E;
    box-shadow: 0 4px 16px rgba(15, 118, 110, 0.1);
}

[data-testid="stFileUploaderDropzone"] {
    background-color: #F8FCFC;
    border-radius: 10px;
}

.steps-grid {
    display: grid;
    grid-template-columns: repeat(3, minmax(0, 1fr));
    gap: 1rem;
    margin-top: 1.25rem;
}

.kpi-grid {
    display: grid;
    grid-template-columns: repeat(3, minmax(0, 1fr));
    gap: 1rem;
    margin: 1rem 0 1.2rem 0;
}

@media (max-width: 768px) {
    .steps-grid, .kpi-grid {
        grid-template-columns: 1fr;
    }
    .ekg-wave-bg {
        display: none;
    }
}

.step-card {
    background: #FFFFFF;
    border: 1px solid #D8E6E8;
    border-radius: 12px;
    padding: 1.1rem 1.2rem;
    box-shadow: 0 2px 8px rgba(19, 42, 46, 0.03);
}

.step-num {
    display: inline-flex;
    align-items: center;
    justify-content: center;
    width: 28px;
    height: 28px;
    border-radius: 8px;
    background: #E6F7F5;
    color: #0F766E;
    font-weight: 700;
    font-size: 0.88rem;
    margin-bottom: 0.6rem;
}

.step-title {
    font-size: 0.98rem;
    font-weight: 700;
    color: #132A2E;
    margin: 0 0 0.3rem 0;
}

.step-desc {
    font-size: 0.85rem;
    color: #4D6A70;
    margin: 0;
    line-height: 1.5;
}

.kpi-card {
    background: #FFFFFF;
    border: 1px solid #D8E6E8;
    border-radius: 12px;
    padding: 1rem 1.25rem;
    box-shadow: 0 2px 8px rgba(19, 42, 46, 0.04);
    border-left: 4px solid #0F766E;
}

.kpi-card.success { border-left-color: #059669; }
.kpi-card.warn { border-left-color: #E11D48; }
.kpi-card.amber { border-left-color: #D97706; }
.kpi-card.neutral { border-left-color: #94A3B8; }

.kpi-label {
    font-size: 0.82rem;
    font-weight: 600;
    color: #527277;
    margin-bottom: 0.25rem;
}

.kpi-value {
    font-size: 1.8rem;
    font-weight: 700;
    color: #132A2E;
    line-height: 1.15;
}

.kpi-sub {
    font-size: 0.78rem;
    color: #64748B;
    margin-top: 0.25rem;
}

/* 月曆按鈕排版微調：讓日期與醫師名分行清楚、高度整齊 */
.cal-grid-anchor + div [data-testid="stButton"] button,
[data-testid="stVerticalBlock"] .cal-day-wrap button {
    min-height: 62px;
    padding: 0.38rem 0.25rem;
    line-height: 1.45;
    white-space: pre-line;
}

.cal-range-hint {
    background: #E6F7F5;
    border: 1px solid #99F6E4;
    color: #0F524C;
    border-radius: 10px;
    padding: 0.55rem 0.9rem;
    font-size: 0.86rem;
    font-weight: 500;
    margin: 0.35rem 0 0.6rem 0;
}

.privacy-footer {
    margin-top: 2rem;
    padding-top: 0.9rem;
    border-top: 1px solid #D8E6E8;
    font-size: 0.8rem;
    color: #648287;
    display: flex;
    justify-content: space-between;
    flex-wrap: wrap;
    gap: 0.5rem;
}
</style>
"""

st.markdown(CUSTOM_CSS, unsafe_allow_html=True)

HERO_HTML = """
<div class="medical-hero">
    <div class="medical-hero-badge">
        <span class="pulse-dot"></span>
        心臟內科暨小兒心臟科・EKG 報表輔助工具
    </div>
    <h1>12 導程心電圖・門診報表產生器</h1>
    <p>批次解析 EKG PDF 執行日與病歷號，依「開單日」與「代班醫師年曆」自動帶入入賬醫師，一鍵產出 5 欄標準 Excel。</p>
    <svg class="ekg-wave-bg" viewBox="0 0 260 80" fill="none" xmlns="http://www.w3.org/2000/svg">
        <path d="M0 44 H42 L54 44 L62 32 L70 50 L82 10 L94 68 L104 38 L114 44 H168 L178 34 L186 48 L196 18 L206 62 L214 44 H260"
              stroke="#FFFFFF" stroke-width="3.2" stroke-linecap="round" stroke-linejoin="round"/>
        <circle cx="82" cy="10" r="4.5" fill="#FB7185"/>
    </svg>
</div>
"""

# ---------------------------------------------------------------------------
# Session State 初始化與代班年曆載入
# ---------------------------------------------------------------------------
today_taipei = datetime.now(TAIPEI_TZ).date()

if "active_page" not in st.session_state:
    st.session_state["active_page"] = "📄 報表產生器"
if "order_dates_by_key" not in st.session_state:
    st.session_state["order_dates_by_key"] = {}
if "editor_revision" not in st.session_state:
    st.session_state["editor_revision"] = 0
if "calendar_year" not in st.session_state:
    st.session_state["calendar_year"] = today_taipei.year
if "calendar_month" not in st.session_state:
    st.session_state["calendar_month"] = today_taipei.month
if "sub_start_date" not in st.session_state:
    st.session_state["sub_start_date"] = today_taipei
if "sub_end_date" not in st.session_state:
    st.session_state["sub_end_date"] = today_taipei
if "detail_year" not in st.session_state:
    st.session_state["detail_year"] = today_taipei.year
if "detail_month" not in st.session_state:
    st.session_state["detail_month"] = today_taipei.month
if "cal_range_anchor" not in st.session_state:
    st.session_state["cal_range_anchor"] = None
if "schedule_actor" not in st.session_state:
    st.session_state["schedule_actor"] = None
if "schedule_is_admin" not in st.session_state:
    st.session_state["schedule_is_admin"] = False
if "login_fail_count" not in st.session_state:
    st.session_state["login_fail_count"] = 0
if "login_lock_until" not in st.session_state:
    st.session_state["login_lock_until"] = 0.0
if "schedule_load_error" not in st.session_state:
    st.session_state["schedule_load_error"] = ""
if "history_table_ver" not in st.session_state:
    st.session_state["history_table_ver"] = 0


def _safe_secrets():
    try:
        return st.secrets
    except Exception:
        return None


def _reload_schedule() -> None:
    try:
        result = load_schedule(secrets=_safe_secrets())
        st.session_state["schedule_result"] = result
        st.session_state["schedule_load_error"] = ""
    except ScheduleStoreError as exc:
        st.session_state["schedule_load_error"] = str(exc)
        if "schedule_result" not in st.session_state:
            st.session_state["schedule_result"] = ScheduleLoadResult(
                substitutes={},
                sha=None,
                backend="local",
                target_label="未載入",
                updated_at="",
            )


if "schedule_result" not in st.session_state:
    _reload_schedule()

schedule_result: ScheduleLoadResult = st.session_state["schedule_result"]
substitutes_map: dict[str, SubstituteDoctor] = schedule_result.substitutes
schedule_users = load_schedule_users(secrets=_safe_secrets())
admin_password = load_admin_password(secrets=_safe_secrets())
auth_required = bool(schedule_users or admin_password)
site_auth_required = bool(auth_required or schedule_result.backend == "github")

# ---------------------------------------------------------------------------
# 全站登入驗證閘門（未登入前不渲染任何內部資訊、側邊欄、醫師名單或年曆）
# ---------------------------------------------------------------------------
if site_auth_required and not st.session_state["schedule_actor"]:
    st.markdown(
        """
        <style>
        [data-testid="stSidebar"], [data-testid="collapsedControl"] {
            display: none !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )
    st.markdown("<div style='height:40px'></div>", unsafe_allow_html=True)
    _, login_col, _ = st.columns([1.0, 1.8, 1.0])
    with login_col:
        with st.container(border=True):
            st.markdown("### 🔐 12 導程心電圖・門診報表系統")
            st.caption("本系統僅供院內授權人員使用，請先登入後再操作報表與代班年曆。")

            if schedule_result.backend == "github" and not auth_required:
                st.warning(
                    "🔒 雲端模式已啟用全站存取鎖定：請先於 Streamlit Cloud 的 Settings → Secrets "
                    "設定 `[schedule_users]` 或 `[schedule_admins]` 帳密後，即可登入使用。"
                )
            else:
                now_ts = time.time()
                lock_remain = int(st.session_state["login_lock_until"] - now_ts)
                if lock_remain > 0:
                    st.error(f"連續登入失敗次數過多，請於 {lock_remain} 秒後再試。")
                else:
                    with st.form("full_site_login_form", clear_on_submit=False):
                        login_user = st.text_input(
                            "員編／帳號",
                            placeholder="請輸入您的員編或管理員帳號",
                            max_chars=40,
                            key="login_username_input",
                        )
                        login_pwd = st.text_input(
                            "密碼",
                            type="password",
                            placeholder="請輸入密碼",
                            max_chars=64,
                            key="login_password_input",
                        )
                        submitted = st.form_submit_button(
                            "🔐 登入系統",
                            type="primary",
                            width="stretch",
                        )
                        if submitted:
                            identity = authenticate_schedule_account(
                                login_user,
                                login_pwd,
                                schedule_users,
                                fallback_admin_password=admin_password,
                            )
                            if identity is not None:
                                st.session_state["schedule_actor"] = identity.actor
                                st.session_state["schedule_is_admin"] = identity.is_admin
                                st.session_state["login_fail_count"] = 0
                                st.session_state["login_lock_until"] = 0.0
                                st.rerun()
                            else:
                                st.session_state["login_fail_count"] += 1
                                if st.session_state["login_fail_count"] >= 5:
                                    st.session_state["login_lock_until"] = time.time() + 60
                                    st.session_state["login_fail_count"] = 0
                                    st.error("連續登入失敗 5 次，已暫時鎖定 60 秒。")
                                else:
                                    st.error("帳號或密碼錯誤，請重新確認。")

            st.caption("🔒 登入後可同時使用「報表產生器」與「代班醫師年曆」，所有年曆異動皆自動留存紀錄。")
    st.stop()

is_admin_user = bool(st.session_state["schedule_is_admin"])
current_actor = st.session_state["schedule_actor"] or "未登入（本機測試）"
can_edit_schedule = True

st.markdown(HERO_HTML, unsafe_allow_html=True)

# ---------------------------------------------------------------------------
# 側邊欄：登入身分、選項、預設醫師表與同步狀態
# ---------------------------------------------------------------------------
with st.sidebar:
    if site_auth_required and st.session_state["schedule_actor"]:
        role_badge = "🛡️ 管理員" if is_admin_user else "👤 編輯人員"
        st.info(f"{role_badge}：**{st.session_state['schedule_actor']}**")
        if st.button("🔓 登出系統", width="stretch", key="sidebar_logout_btn"):
            st.session_state["schedule_actor"] = None
            st.session_state["schedule_is_admin"] = False
            st.rerun()
        st.divider()
    sort_option = st.selectbox(
        "輸出排序方式",
        options=[
            "依上傳順序",
            "依執行日與時間排序（由舊到新）",
            "依病歷號排序（由小到大）",
        ],
        index=0,
    )
    deduplicate = st.checkbox("自動略過重複上傳的檔名", value=True)

    st.divider()
    st.markdown("#### 👨‍⚕️ 預設入賬醫師編號")
    st.caption("依「開單日」星期幾套用；若年曆有填代班，將優先改用代班醫師")

    custom_doctor_map: dict[int, tuple[str, str, str]] = {}
    with st.expander("臨時調整預設醫師編號", expanded=False):
        for weekday, (label, doc_name, doc_id) in DEFAULT_WEEKDAY_DOCTORS.items():
            raw_id = st.text_input(
                f"{label}（{doc_name}）",
                value=doc_id,
                key=f"doc_id_{weekday}",
                max_chars=20,
            ).strip()
            if raw_id:
                try:
                    valid_id = validate_doctor_id(raw_id)
                except ValueError:
                    st.warning(f"{label} 編號格式不符，已維持預設值 {doc_id}")
                    valid_id = doc_id
            else:
                valid_id = doc_id
            custom_doctor_map[weekday] = (label, doc_name, valid_id)

    schedule_df = pd.DataFrame(
        [
            {"星期": label, "醫師": doc_name, "編號": doc_id}
            for _, (label, doc_name, doc_id) in custom_doctor_map.items()
        ]
    )
    st.dataframe(schedule_df, hide_index=True, width="stretch")

    st.divider()
    st.markdown("#### ☁️ 代班年曆儲存狀態")
    if schedule_result.backend == "github":
        st.success(f"雲端永久同步已啟用\n\n已設定 **{len(substitutes_map)}** 個代班日")
    else:
        st.warning(
            f"目前為本機儲存模式（已設定 **{len(substitutes_map)}** 個代班日）。\n\n"
            "若部署於 Streamlit Cloud，請設定 `GITHUB_TOKEN` 與 `GITHUB_REPO` Secrets 以永久保存。"
        )
    if st.session_state["schedule_load_error"]:
        st.error(st.session_state["schedule_load_error"])

# ---------------------------------------------------------------------------
# 主功能切換
# ---------------------------------------------------------------------------
PAGE_REPORT = "📄 報表產生器"
PAGE_CALENDAR = "📅 代班醫師年曆"

selected_page = st.segmented_control(
    "功能模式",
    options=[PAGE_REPORT, PAGE_CALENDAR],
    default=st.session_state["active_page"],
    label_visibility="collapsed",
    width="stretch",
)
if selected_page is not None:
    st.session_state["active_page"] = selected_page

active_page = st.session_state["active_page"]


def _sync_calendar_to_month(year: int, month: int) -> None:
    """切換年／月時，同步日曆、下方設定起訖日與代班明細月份。"""
    st.session_state["calendar_year"] = year
    st.session_state["calendar_month"] = month
    st.session_state["detail_year"] = year
    st.session_state["detail_month"] = month
    st.session_state["cal_range_anchor"] = None
    target_dt = (
        today_taipei
        if (year == today_taipei.year and month == today_taipei.month)
        else date(year, month, 1)
    )
    st.session_state["sub_start_date"] = target_dt
    st.session_state["sub_end_date"] = target_dt


def _on_prev_month() -> None:
    y, m = st.session_state["calendar_year"], st.session_state["calendar_month"]
    if m == 1:
        _sync_calendar_to_month(y - 1, 12)
    else:
        _sync_calendar_to_month(y, m - 1)


def _on_next_month() -> None:
    y, m = st.session_state["calendar_year"], st.session_state["calendar_month"]
    if m == 12:
        _sync_calendar_to_month(y + 1, 1)
    else:
        _sync_calendar_to_month(y, m + 1)


def _on_today_month() -> None:
    _sync_calendar_to_month(today_taipei.year, today_taipei.month)


def _on_cal_year_change() -> None:
    _sync_calendar_to_month(
        st.session_state["cal_year_select"],
        st.session_state["calendar_month"],
    )


def _on_cal_month_change() -> None:
    _sync_calendar_to_month(
        st.session_state["calendar_year"],
        st.session_state["cal_month_select"],
    )


def _on_day_click(clicked_dt: date, unique_docs: list[tuple[str, str]], subs: dict[str, SubstituteDoctor]) -> None:
    """兩段式點選日曆日期：第 1 次點選起點，第 2 次點選終點自動拉出多日區間。"""
    anchor: date | None = st.session_state.get("cal_range_anchor")
    if anchor is None:
        st.session_state["sub_start_date"] = clicked_dt
        st.session_state["sub_end_date"] = clicked_dt
        st.session_state["cal_range_anchor"] = clicked_dt
    else:
        start_d, end_d = (anchor, clicked_dt) if anchor <= clicked_dt else (clicked_dt, anchor)
        st.session_state["sub_start_date"] = start_d
        st.session_state["sub_end_date"] = end_d
        st.session_state["cal_range_anchor"] = None

    st.session_state["calendar_year"] = clicked_dt.year
    st.session_state["calendar_month"] = clicked_dt.month
    st.session_state["detail_year"] = clicked_dt.year
    st.session_state["detail_month"] = clicked_dt.month

    existing = subs.get(clicked_dt.isoformat())
    if existing is not None:
        st.session_state["sub_note_input"] = existing.note
        matched_opt = None
        for doc_name, doc_id in unique_docs:
            if doc_id == existing.doctor_id and doc_name == existing.doctor_name:
                matched_opt = f"{doc_name}（{doc_id}）"
                break
        if matched_opt:
            st.session_state["sub_doctor_choice"] = matched_opt
        else:
            st.session_state["sub_doctor_choice"] = "✏️ 自訂其他醫師"
            st.session_state["sub_custom_name"] = existing.doctor_name
            st.session_state["sub_custom_id"] = existing.doctor_id
    else:
        st.session_state["sub_note_input"] = ""


def _on_start_date_change() -> None:
    s: date = st.session_state["sub_start_date"]
    st.session_state["cal_range_anchor"] = None
    if st.session_state["sub_end_date"] < s:
        st.session_state["sub_end_date"] = s
    st.session_state["calendar_year"] = s.year
    st.session_state["calendar_month"] = s.month
    st.session_state["detail_year"] = s.year
    st.session_state["detail_month"] = s.month


def _on_end_date_change() -> None:
    e: date = st.session_state["sub_end_date"]
    st.session_state["cal_range_anchor"] = None
    if e < st.session_state["sub_start_date"]:
        st.session_state["sub_start_date"] = e
        st.session_state["calendar_year"] = e.year
        st.session_state["calendar_month"] = e.month
        st.session_state["detail_year"] = e.year
        st.session_state["detail_month"] = e.month


# ===========================================================================
# 頁面一：報表產生器
# ===========================================================================
if active_page == PAGE_REPORT:
    st.markdown("#### 📤 上傳 EKG PDF 檔案")
    uploaded_files = st.file_uploader(
        "可一次選取或拖曳多個 PDF 檔案至此處",
        type=["pdf"],
        accept_multiple_files=True,
        help="檔名範例：EK_00006679_[20261214163631]_____[]_.pdf（僅解析檔名，不讀取 PDF 內容）",
    )

    if not uploaded_files:
        st.markdown(
            """
            <div class="steps-grid">
                <div class="step-card">
                    <div class="step-num">1</div>
                    <p class="step-title">批次上傳 PDF</p>
                    <p class="step-desc">一次選取當日或多日的 EKG PDF 檔案，系統僅讀取檔名，絕不解析病歷內文。</p>
                </div>
                <div class="step-card">
                    <div class="step-num">2</div>
                    <p class="step-title">填寫開單日自動配對</p>
                    <p class="step-desc">於表格逐筆或批次填入開單日，系統自動依代班年曆與星期幾帶出入賬醫師編號。</p>
                </div>
                <div class="step-card">
                    <div class="step-num">3</div>
                    <p class="step-title">下載 5 欄標準 Excel</p>
                    <p class="step-desc">一鍵下載含「執行日、病歷號、開單日、入賬醫師、醫師姓名」的 .xlsx 報表。</p>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.markdown(
            """
            <div class="privacy-footer">
                <span>🔒 隱私保護：本工具僅解析檔案名稱，不會讀取或儲存 PDF 內的病患病歷內容。</span>
                <span>支援格式：EK_病歷號_[YYYYMMDDHHMMSS]...pdf</span>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.stop()

    if len(uploaded_files) > MAX_UPLOAD_FILES:
        st.warning(
            f"單次最多處理 {MAX_UPLOAD_FILES} 個檔案，已自動僅取前 {MAX_UPLOAD_FILES} 個檔案。"
        )
        uploaded_files = uploaded_files[:MAX_UPLOAD_FILES]

    filenames = [f.name for f in uploaded_files]
    if deduplicate:
        filenames = list(dict.fromkeys(filenames))

    base_records, errors = parse_filenames(filenames, doctor_map=custom_doctor_map)

    if sort_option == "依執行日與時間排序（由舊到新）":
        base_records.sort(key=lambda r: (r.timestamp, r.patient_id))
    elif sort_option == "依病歷號排序（由小到大）":
        base_records.sort(key=lambda r: (r.patient_id, r.timestamp))

    if not base_records:
        if errors:
            with st.expander(f"⚠️ 有 {len(errors)} 個檔案無法解析（點此展開明細）", expanded=True):
                st.dataframe(pd.DataFrame(errors, columns=["檔名", "原因"]), hide_index=True, width="stretch")
        st.error("沒有任何可匯出的有效資料，請確認上傳的 PDF 檔名格式是否正確。")
        st.stop()

    # 為每筆紀錄產生穩定鍵值，保存已填寫的開單日（預設空白）
    row_keys: list[str] = []
    seen_counts: dict[str, int] = {}
    for rec in base_records:
        cnt = seen_counts.get(rec.filename, 0)
        seen_counts[rec.filename] = cnt + 1
        row_keys.append(f"{rec.filename}#{cnt}")

    order_dates_store: dict[str, str] = st.session_state["order_dates_by_key"]
    for key in row_keys:
        order_dates_store.setdefault(key, "")

    # 批次設定開單日工具列
    with st.container(border=True):
        st.markdown("##### 🗓️ 批次填寫開單日（預設空白，可批次套用或於下方表格逐筆輸入）")
        col_date, col_b1, col_b2, col_b3, col_b4 = st.columns([1.4, 1.15, 1.15, 1.25, 0.95])
        with col_date:
            batch_date = st.date_input(
                "選擇批次開單日",
                value=today_taipei,
                label_visibility="collapsed",
                key="batch_order_date_picker",
            )
            batch_roc = to_roc_date(batch_date)
        with col_b1:
            if st.button(f"套用 {batch_roc} 至空白列", width="stretch"):
                for key in row_keys:
                    if not order_dates_store.get(key, "").strip():
                        order_dates_store[key] = batch_roc
                st.session_state["editor_revision"] += 1
                st.rerun()
        with col_b2:
            if st.button(f"全部套用 {batch_roc}", width="stretch"):
                for key in row_keys:
                    order_dates_store[key] = batch_roc
                st.session_state["editor_revision"] += 1
                st.rerun()
        with col_b3:
            if st.button("空白列帶入執行日", width="stretch"):
                for key, rec in zip(row_keys, base_records):
                    if not order_dates_store.get(key, "").strip():
                        order_dates_store[key] = rec.roc_date
                st.session_state["editor_revision"] += 1
                st.rerun()
        with col_b4:
            if st.button("清空全部", width="stretch"):
                for key in row_keys:
                    order_dates_store[key] = ""
                st.session_state["editor_revision"] += 1
                st.rerun()

    # 依開單日與代班年曆計算每列最終入賬醫師
    resolved_records: list[ParsedRecord] = [
        apply_order_date(
            rec,
            order_dates_store.get(key, ""),
            doctor_map=custom_doctor_map,
            substitutes=substitutes_map,
        )
        for key, rec in zip(row_keys, base_records)
    ]

    # 互動式編輯表格：編輯「開單日」即自動帶出入賬醫師
    st.markdown("#### ✏️ 填寫開單日與自動配對入賬醫師")
    st.caption("於「開單日」欄輸入民國 7 碼（如 `1151214`）或西元日期（如 `2026-12-14`），按 Enter 後即自動帶入入賬醫師。")

    editor_rows = []
    for rec in resolved_records:
        if rec.order_date_error:
            status_text = f"❌ {rec.order_date_error}"
            doc_display = ""
        elif not rec.order_roc_date:
            status_text = "⏳ 待填開單日"
            doc_display = ""
        elif rec.is_substitute:
            status_text = "🔄 已套用代班"
            doc_display = f"{rec.doctor_name}（代班）"
        else:
            status_text = "✅ 原值班醫師"
            doc_display = rec.doctor_name

        editor_rows.append(
            {
                "執行日": rec.roc_date,
                "病歷號": rec.patient_id,
                "開單日": rec.order_roc_date,
                "入賬醫師": rec.doctor_id,
                "對應醫師": doc_display,
                "狀態": status_text,
            }
        )

    editor_df = pd.DataFrame(editor_rows)
    edited_df = st.data_editor(
        editor_df,
        key=f"order_date_editor_{st.session_state['editor_revision']}",
        hide_index=True,
        width="stretch",
        disabled=["執行日", "病歷號", "入賬醫師", "對應醫師", "狀態"],
        column_config={
            "執行日": st.column_config.TextColumn("執行日", width="small"),
            "病歷號": st.column_config.TextColumn("病歷號", width="small"),
            "開單日": st.column_config.TextColumn(
                "開單日（可編輯）",
                help="輸入民國 7 碼（例如 1151214）或西元日期（例如 2026-12-14）",
                max_chars=20,
                width="medium",
            ),
            "入賬醫師": st.column_config.TextColumn("入賬醫師", width="small"),
            "對應醫師": st.column_config.TextColumn("對應醫師", width="medium"),
            "狀態": st.column_config.TextColumn("狀態", width="medium"),
        },
    )

    # 偵測表格變更並立即重算入賬醫師
    has_changes = False
    for idx, key in enumerate(row_keys):
        raw_val = edited_df.iloc[idx]["開單日"]
        new_val = "" if pd.isna(raw_val) else str(raw_val).strip()
        old_val = order_dates_store.get(key, "")
        if new_val != old_val:
            order_dates_store[key] = new_val
            has_changes = True

    if has_changes:
        st.rerun()

    # 統計摘要卡片（所有動態文字經 html.escape 保護）
    filled_count = sum(1 for r in resolved_records if r.order_roc_date and not r.order_date_error)
    sub_count = sum(1 for r in resolved_records if r.is_substitute)
    blank_count = sum(1 for r in resolved_records if not r.order_roc_date and not r.order_date_error)
    invalid_order_count = sum(1 for r in resolved_records if r.order_date_error)

    if invalid_order_count > 0 or errors:
        status_card_class = "warn"
    elif blank_count > 0:
        status_card_class = "amber"
    else:
        status_card_class = "success"

    sub_hint = f"其中 {sub_count} 筆套用代班醫師" if sub_count else "皆依原排班醫師帶入"
    issue_parts = []
    if blank_count:
        issue_parts.append(f"{blank_count} 筆待填開單日")
    if invalid_order_count:
        issue_parts.append(f"{invalid_order_count} 筆開單日錯誤")
    if errors:
        issue_parts.append(f"{len(errors)} 筆檔名不符")
    issue_hint = "、".join(issue_parts) if issue_parts else "全部資料皆已就緒"

    st.markdown(
        f"""
        <div class="kpi-grid">
            <div class="kpi-card">
                <div class="kpi-label">解析成功筆數</div>
                <div class="kpi-value">{len(resolved_records)}</div>
                <div class="kpi-sub">{html.escape("已自動去除重複檔名" if deduplicate else "保留全部上傳項目")}</div>
            </div>
            <div class="kpi-card success">
                <div class="kpi-label">已配對入賬醫師</div>
                <div class="kpi-value">{filled_count} / {len(resolved_records)}</div>
                <div class="kpi-sub">{html.escape(sub_hint)}</div>
            </div>
            <div class="kpi-card {status_card_class}">
                <div class="kpi-label">待處理項目</div>
                <div class="kpi-value">{blank_count + invalid_order_count + len(errors)}</div>
                <div class="kpi-sub">{html.escape(issue_hint)}</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if invalid_order_count:
        st.error(f"有 {invalid_order_count} 筆「開單日」格式錯誤，請修正上方紅叉標示列（錯誤列匯出時將留白）。")
    elif blank_count:
        st.info(f"尚有 {blank_count} 筆未填寫「開單日」，若直接下載 Excel，這些列的開單日與入賬醫師將維持空白。")

    if errors:
        with st.expander(f"⚠️ 有 {len(errors)} 個檔案無法解析（點此展開明細）", expanded=False):
            st.dataframe(pd.DataFrame(errors, columns=["檔名", "原因"]), hide_index=True, width="stretch")

    # 產生 Excel 並提供下載
    excel_bytes = build_excel_bytes(resolved_records)
    unique_exec_dates = sorted({r.roc_date for r in resolved_records})
    if len(unique_exec_dates) == 1:
        raw_output_name = f"EKG門診報表_{unique_exec_dates[0]}.xlsx"
    else:
        raw_output_name = f"EKG門診報表_{today_taipei.strftime('%Y%m%d')}.xlsx"
    output_filename = sanitize_download_filename(raw_output_name)

    st.download_button(
        label=f"📥 下載 Excel 報表（{output_filename}）",
        data=excel_bytes,
        file_name=output_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        width="stretch",
    )

    tab_excel, tab_detail = st.tabs(["📄 Excel 匯出預覽（5 欄）", "🔍 詳細核對檢視"])

    with tab_excel:
        export_df = pd.DataFrame(
            [
                [
                    r.roc_date,
                    r.patient_id,
                    "" if r.order_date_error else r.order_roc_date,
                    "" if r.order_date_error else r.doctor_id,
                    "" if r.order_date_error else r.doctor_name,
                ]
                for r in resolved_records
            ],
            columns=EXCEL_COLUMNS,
        )
        st.dataframe(export_df, hide_index=True, width="stretch")

    with tab_detail:
        detail_df = pd.DataFrame(
            [
                {
                    "執行日": r.roc_date,
                    "病歷號": r.patient_id,
                    "開單日": r.order_roc_date,
                    "開單星期": r.weekday_label,
                    "入賬醫師": r.doctor_id,
                    "對應醫師": r.doctor_name,
                    "代班": "是" if r.is_substitute else "否",
                    "原始檔名": r.filename,
                }
                for r in resolved_records
            ]
        )
        st.dataframe(detail_df, hide_index=True, width="stretch")

    st.markdown(
        """
        <div class="privacy-footer">
            <span>🔒 隱私保護：本工具僅解析檔案名稱，不會讀取或儲存 PDF 內的病患病歷內容。</span>
            <span>Excel 欄位：執行日、病歷號、開單日、入賬醫師、醫師姓名（全部文字格式，保留前導零並防公式注入）</span>
        </div>
        """,
        unsafe_allow_html=True,
    )

# ===========================================================================
# 頁面二：代班醫師年曆（永久保存）
# ===========================================================================
else:
    if schedule_result.backend != "github":
        st.warning(
            "💻 目前為本機檔案模式。若部署於 Streamlit Cloud，請於 Secrets 設定 GitHub 同步參數以永久保存。"
        )

    # 年份與月份切換列 + 同步／備份按鈕
    year_options = sorted(
        {
            *range(today_taipei.year - 2, today_taipei.year + 4),
            st.session_state["calendar_year"],
            st.session_state["detail_year"],
            *(int(d[:4]) for d in substitutes_map.keys()),
        }
    )

    nav_c1, nav_c2, nav_c3, nav_c4, nav_c5, nav_c6, nav_c7 = st.columns(
        [0.75, 1.25, 0.85, 0.75, 0.75, 0.85, 0.95]
    )
    with nav_c1:
        st.button("◀ 上月", width="stretch", on_click=_on_prev_month)
    with nav_c2:
        st.session_state["cal_year_select"] = st.session_state["calendar_year"]
        st.selectbox(
            "年份",
            options=year_options,
            key="cal_year_select",
            format_func=lambda y: f"{y} 年（民國 {y - 1911}）",
            label_visibility="collapsed",
            on_change=_on_cal_year_change,
        )
    with nav_c3:
        st.session_state["cal_month_select"] = st.session_state["calendar_month"]
        st.selectbox(
            "月份",
            options=list(range(1, 13)),
            key="cal_month_select",
            format_func=lambda m: f"{m} 月",
            label_visibility="collapsed",
            on_change=_on_cal_month_change,
        )
    with nav_c4:
        st.button("下月 ▶", width="stretch", on_click=_on_next_month)
    with nav_c5:
        st.button("本月", width="stretch", on_click=_on_today_month)
    with nav_c6:
        if st.button("🔄 同步", width="stretch"):
            _reload_schedule()
            st.toast("已完成年曆重新同步")
            st.rerun()
    with nav_c7:
        backup_json = serialize_schedule_json(
            substitutes_map,
            updated_at=schedule_result.updated_at or None,
            history=schedule_result.history,
        )
        st.download_button(
            label="📥 備份",
            data=backup_json.encode("utf-8"),
            file_name=f"substitute_schedule_{today_taipei.strftime('%Y%m%d')}.json",
            mime="application/json",
            width="stretch",
        )

    cal_year = st.session_state["calendar_year"]
    cal_month = st.session_state["calendar_month"]
    sel_start: date = st.session_state["sub_start_date"]
    sel_end: date = st.session_state["sub_end_date"]
    range_anchor: date | None = st.session_state["cal_range_anchor"]
    unique_docs = get_unique_default_doctors(custom_doctor_map)

    if range_anchor is not None:
        st.markdown(
            f'<div class="cal-range-hint">📌 已選取起始日：<strong>{range_anchor.isoformat()}</strong>'
            f"（民國 {html.escape(to_roc_date(range_anchor))}）— 請再點選「結束日期」即可一次選取連續多天（再點同一天則為單日）。</div>",
            unsafe_allow_html=True,
        )
    else:
        span_days = (sel_end - sel_start).days + 1
        span_text = (
            f"{sel_start.isoformat()}（單日）"
            if span_days == 1
            else f"{sel_start.isoformat()} ～ {sel_end.isoformat()}（共 {span_days} 天）"
        )
        st.caption(
            f"目前選取：{span_text}｜操作：點第 1 天設起點、點第 2 天拉出多日區間｜🟠 已設代班｜★ 今日"
        )

    # 互動式原生月曆（兩段點擊可選連續多天，日期與醫師名明確分行顯示）
    st.markdown('<div class="cal-grid-anchor"></div>', unsafe_allow_html=True)
    weekday_headers = ["週一", "週二", "週三", "週四", "週五", "週六", "週日"]
    hdr_cols = st.columns(7, gap="small")
    for idx, h_label in enumerate(weekday_headers):
        bg = "#FCE7F3" if idx >= 5 else "#E6F4F3"
        fg = "#9D174D" if idx >= 5 else "#0F524C"
        hdr_cols[idx].markdown(
            f'<div style="background:{bg};color:{fg};font-weight:700;font-size:0.85rem;'
            f'text-align:center;padding:0.42rem;border-radius:8px;margin-bottom:4px;">'
            f"{h_label}</div>",
            unsafe_allow_html=True,
        )

    cal_weeks = calendar.Calendar(firstweekday=0).monthdatescalendar(cal_year, cal_month)
    for week in cal_weeks:
        day_cols = st.columns(7, gap="small")
        for col_idx, day_dt in enumerate(week):
            if day_dt.month != cal_month:
                day_cols[col_idx].empty()
                continue

            iso_str = day_dt.isoformat()
            roc_str = to_roc_date(day_dt)
            _, default_name, default_id = custom_doctor_map[day_dt.weekday()]
            sub = substitutes_map.get(iso_str)
            is_selected = sel_start <= day_dt <= sel_end

            if sub is not None:
                btn_label = f"**{day_dt.day}** 🟠  \n代：{sub.doctor_name}"
                note_part = f"｜備註：{sub.note}" if sub.note else ""
                tooltip = (
                    f"民國 {roc_str}（{iso_str}）\n"
                    f"代班：{sub.doctor_name}（{sub.doctor_id}）\n"
                    f"原班：{default_name}（{default_id}）{note_part}"
                )
            else:
                today_mark = " ★" if day_dt == today_taipei else ""
                btn_label = f"**{day_dt.day}**{today_mark}  \n{default_name}"
                tooltip = f"民國 {roc_str}（{iso_str}）\n原班：{default_name}（{default_id}）"

            day_cols[col_idx].button(
                btn_label,
                key=f"cal_day_{iso_str}",
                type="primary" if is_selected else "secondary",
                width="stretch",
                help=tooltip,
                on_click=_on_day_click,
                args=(day_dt, unique_docs, substitutes_map),
            )

    st.markdown("")

    # 設定／清除代班醫師面板（與日曆完全雙向聯動）
    if can_edit_schedule:
        with st.container(border=True):
            st.markdown("##### ✏️ 設定或清除代班醫師（支援單日或連續多日區間）")
            f_col1, f_col2, f_col3 = st.columns([1.1, 1.1, 1.5])
            with f_col1:
                start_dt = st.date_input(
                    "起始日期",
                    key="sub_start_date",
                    on_change=_on_start_date_change,
                )
            with f_col2:
                end_dt = st.date_input(
                    "結束日期",
                    key="sub_end_date",
                    on_change=_on_end_date_change,
                )
            with f_col3:
                doc_options = [f"{name}（{doc_id}）" for name, doc_id in unique_docs] + ["✏️ 自訂其他醫師"]
                selected_doc_opt = st.selectbox("代班醫師", options=doc_options, key="sub_doctor_choice")

            custom_name = ""
            custom_id = ""
            if selected_doc_opt == "✏️ 自訂其他醫師":
                c_col1, c_col2 = st.columns(2)
                with c_col1:
                    custom_name = st.text_input(
                        "代班醫師姓名",
                        max_chars=30,
                        placeholder="例如：王大明",
                        key="sub_custom_name",
                    )
                with c_col2:
                    custom_id = st.text_input(
                        "代班醫師編號",
                        max_chars=20,
                        placeholder="例如：18001",
                        key="sub_custom_id",
                    )
            else:
                chosen_idx = doc_options.index(selected_doc_opt)
                custom_name, custom_id = unique_docs[chosen_idx]

            sub_note = st.text_input(
                "備註（選填，最多 60 字）",
                max_chars=60,
                placeholder="例如：原醫師休假、出國代班",
                key="sub_note_input",
            )

            btn_col1, btn_col2 = st.columns([1.4, 1.0])
            with btn_col1:
                if st.button("💾 儲存代班設定（永久保存）", type="primary", width="stretch"):
                    try:
                        date_list = expand_date_range(start_dt, end_dt)
                        valid_name = validate_doctor_name(custom_name)
                        valid_id = validate_doctor_id(custom_id)
                        valid_note = validate_note(sub_note)

                        updated_subs = dict(substitutes_map)
                        for iso_d in date_list:
                            updated_subs[iso_d] = SubstituteDoctor(
                                doctor_id=valid_id,
                                doctor_name=valid_name,
                                note=valid_note,
                            )

                        note_suffix = f"（備註：{valid_note}）" if valid_note else ""
                        history_entry = build_history_entry(
                            actor=current_actor,
                            action="設定代班",
                            date_list=date_list,
                            detail=f"改為 {valid_name}（{valid_id}）{note_suffix}",
                        )
                        commit_msg = (
                            f"[{current_actor}] Set substitute {valid_id} for {date_list[0]}"
                            if len(date_list) == 1
                            else f"[{current_actor}] Set substitute {valid_id} for {date_list[0]}..{date_list[-1]}"
                        )
                        new_result = save_schedule(
                            updated_subs,
                            secrets=_safe_secrets(),
                            expected_sha=schedule_result.sha,
                            commit_message=commit_msg,
                            history=schedule_result.history,
                            new_history_entry=history_entry,
                        )
                        st.session_state["schedule_result"] = new_result
                        st.session_state["cal_range_anchor"] = None
                        st.success(f"已永久儲存 {len(date_list)} 天代班設定（{valid_name} / {valid_id}）。")
                        st.rerun()
                    except ScheduleConflictError as exc:
                        st.error(str(exc))
                    except (ValueError, ScheduleStoreError) as exc:
                        st.error(str(exc))

            with btn_col2:
                if st.button("🗑️ 清除此區間代班（恢復原醫師）", width="stretch"):
                    try:
                        date_list = expand_date_range(start_dt, end_dt)
                        updated_subs = dict(substitutes_map)
                        removed_dates: list[str] = []
                        for iso_d in date_list:
                            if iso_d in updated_subs:
                                del updated_subs[iso_d]
                                removed_dates.append(iso_d)

                        if not removed_dates:
                            st.info("此日期區間內目前沒有代班設定。")
                        else:
                            history_entry = build_history_entry(
                                actor=current_actor,
                                action="清除代班",
                                date_list=removed_dates,
                                detail=f"恢復原值班醫師（共清除 {len(removed_dates)} 天）",
                            )
                            commit_msg = (
                                f"[{current_actor}] Clear substitute for {removed_dates[0]}"
                                if len(removed_dates) == 1
                                else f"[{current_actor}] Clear substitute for {removed_dates[0]}..{removed_dates[-1]}"
                            )
                            new_result = save_schedule(
                                updated_subs,
                                secrets=_safe_secrets(),
                                expected_sha=schedule_result.sha,
                                commit_message=commit_msg,
                                history=schedule_result.history,
                                new_history_entry=history_entry,
                            )
                            st.session_state["schedule_result"] = new_result
                            st.session_state["cal_range_anchor"] = None
                            st.success(f"已清除 {len(removed_dates)} 天代班設定，並恢復為原值班醫師。")
                            st.rerun()
                    except ScheduleConflictError as exc:
                        st.error(str(exc))
                    except (ValueError, ScheduleStoreError) as exc:
                        st.error(str(exc))

    # 已設定代班明細（以年、月下拉選單篩選）
    st.markdown("#### 📋 已設定代班明細")
    det_c1, det_c2, _ = st.columns([1.2, 0.9, 2.5])
    with det_c1:
        detail_year = st.selectbox(
            "查詢年份",
            options=year_options,
            key="detail_year",
            format_func=lambda y: f"{y} 年（民國 {y - 1911}）",
        )
    with det_c2:
        detail_month = st.selectbox(
            "查詢月份",
            options=list(range(1, 13)),
            key="detail_month",
            format_func=lambda m: f"{m} 月",
        )

    month_prefix = f"{detail_year:04d}-{detail_month:02d}-"
    filtered_items = [
        (iso_d, entry)
        for iso_d, entry in sorted(substitutes_map.items())
        if iso_d.startswith(month_prefix)
    ]

    if not filtered_items:
        st.info(
            f"{detail_year} 年 {detail_month} 月目前沒有特別設定代班醫師，將全部依預設星期分配表帶入原醫師。"
        )
    else:
        rows = []
        for iso_d, entry in filtered_items:
            d_obj = date.fromisoformat(iso_d)
            w_label, orig_name, orig_id = custom_doctor_map[d_obj.weekday()]
            rows.append(
                {
                    "西元日期": iso_d,
                    "民國日期": to_roc_date(d_obj),
                    "星期": w_label,
                    "原值班醫師": f"{orig_name}（{orig_id}）",
                    "代班醫師": entry.doctor_name,
                    "代班編號": entry.doctor_id,
                    "備註": entry.note,
                }
            )
        st.dataframe(pd.DataFrame(rows), hide_index=True, width="stretch")

    # 唯讀異動紀錄（一般人員僅可檢視；僅 [schedule_admins] 管理員可勾選刪除指定紀錄或全部清空）
    st.markdown("#### 🕒 行事曆異動紀錄")
    if not schedule_result.history:
        st.caption("目前尚無修改紀錄；未來每次設定或清除代班皆會自動記錄修改人員與時間。")
    else:
        history_rows = [
            {
                "異動時間": h.timestamp,
                "修改人員": h.actor,
                "動作": h.action,
                "日期區間": h.date_range,
                "內容明細": h.detail,
            }
            for h in schedule_result.history
        ]
        history_df = pd.DataFrame(history_rows)

        if is_admin_user:
            st.caption("🛡️ 管理員模式：可直接勾選表格左側核取方塊，刪除指定的單筆或多筆異動紀錄（不影響已設定的代班日期）。")
            history_event = st.dataframe(
                history_df,
                hide_index=True,
                width="stretch",
                on_select="rerun",
                selection_mode="multi-row",
                key=f"admin_history_table_{st.session_state['history_table_ver']}",
            )
            selected_rows: list[int] = list(history_event.selection.rows) if history_event and history_event.selection else []

            adm_c1, adm_c2 = st.columns([1.6, 1.4])
            with adm_c1:
                del_label = (
                    f"🗑️ 刪除已勾選的 {len(selected_rows)} 筆紀錄"
                    if selected_rows
                    else "🗑️ 刪除已勾選紀錄（請先於上方勾選）"
                )
                if st.button(
                    del_label,
                    type="primary" if selected_rows else "secondary",
                    disabled=not selected_rows,
                    width="stretch",
                    key="admin_delete_selected_history_btn",
                ):
                    try:
                        remaining_history, deleted_count = delete_history_entries(
                            schedule_result.history,
                            selected_rows,
                        )
                        if deleted_count > 0:
                            new_result = save_schedule(
                                substitutes_map,
                                secrets=_safe_secrets(),
                                expected_sha=schedule_result.sha,
                                commit_message=f"[{current_actor}] Delete {deleted_count} audit history entries",
                                history=remaining_history,
                                new_history_entry=None,
                            )
                            st.session_state["schedule_result"] = new_result
                            st.session_state["history_table_ver"] += 1
                            st.success(f"已刪除 {deleted_count} 筆異動紀錄。")
                            st.rerun()
                    except ScheduleConflictError as exc:
                        st.error(str(exc))
                    except ScheduleStoreError as exc:
                        st.error(str(exc))

            with adm_c2:
                with st.expander("🧹 清空全部異動紀錄", expanded=False):
                    confirm_clear = st.checkbox(
                        "確認清空全部異動紀錄",
                        key="confirm_clear_history_cb",
                    )
                    if st.button(
                        "確認全部清空",
                        type="secondary",
                        disabled=not confirm_clear,
                        width="stretch",
                        key="admin_clear_history_btn",
                    ):
                        try:
                            new_result = save_schedule(
                                substitutes_map,
                                secrets=_safe_secrets(),
                                expected_sha=schedule_result.sha,
                                commit_message=f"[{current_actor}] Clear audit history",
                                history=[],
                                new_history_entry=None,
                            )
                            st.session_state["schedule_result"] = new_result
                            st.session_state["confirm_clear_history_cb"] = False
                            st.session_state["history_table_ver"] += 1
                            st.success("已清空全部網頁異動紀錄。")
                            st.rerun()
                        except ScheduleConflictError as exc:
                            st.error(str(exc))
                        except ScheduleStoreError as exc:
                            st.error(str(exc))
        else:
            st.dataframe(history_df, hide_index=True, width="stretch")

    st.markdown(
        """
        <div class="privacy-footer">
            <span>🔒 資安防護：所有年曆輸入皆經格式驗證與保護，憑證與人員帳號僅由雲端 Secrets 安全讀取。</span>
            <span>代班優先規則：開單日若於年曆有填代班，即改用代班醫師編號；未填則維持原值班醫師。</span>
        </div>
        """,
        unsafe_allow_html=True,
    )
