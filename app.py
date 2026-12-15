from __future__ import annotations

from datetime import datetime
import pandas as pd
import streamlit as st

from ekg_parser import (
    DEFAULT_WEEKDAY_DOCTORS,
    EXCEL_COLUMNS,
    build_excel_bytes,
    parse_filenames,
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

/* 主內容區間距優化 */
.block-container {
    padding-top: 1.5rem;
    padding-bottom: 2.5rem;
    max-width: 1180px;
}

/* 醫院頁首橫幅 */
.medical-hero {
    background: linear-gradient(135deg, #0F766E 0%, #115E59 60%, #134E4A 100%);
    border-radius: 16px;
    padding: 1.6rem 2rem;
    color: #FFFFFF;
    position: relative;
    overflow: hidden;
    box-shadow: 0 8px 24px rgba(15, 118, 110, 0.16);
    margin-bottom: 1.5rem;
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
    margin-bottom: 0.7rem;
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
    font-size: 1.75rem;
    font-weight: 700;
    color: #FFFFFF;
    letter-spacing: 0.02em;
    line-height: 1.3;
}

.medical-hero p {
    margin: 0.45rem 0 0 0;
    font-size: 0.95rem;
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

/* 側邊欄醫療標題卡 */
.sidebar-brand {
    background: #FFFFFF;
    border: 1px solid #D1E3E5;
    border-left: 4px solid #0F766E;
    border-radius: 10px;
    padding: 0.85rem 1rem;
    margin-bottom: 1rem;
}

.sidebar-brand-title {
    font-size: 0.95rem;
    font-weight: 700;
    color: #0F766E;
    margin: 0;
}

.sidebar-brand-sub {
    font-size: 0.78rem;
    color: #527277;
    margin: 0.2rem 0 0 0;
}

/* 上傳區塊美化 */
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

/* 3 步驟導引卡片 */
.steps-grid {
    display: grid;
    grid-template-columns: repeat(3, minmax(0, 1fr));
    gap: 1rem;
    margin-top: 1.25rem;
}

@media (max-width: 768px) {
    .steps-grid {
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
    padding: 1.15rem 1.25rem;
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
    margin-bottom: 0.65rem;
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

/* KPI 數據卡片 */
.kpi-grid {
    display: grid;
    grid-template-columns: repeat(3, minmax(0, 1fr));
    gap: 1rem;
    margin: 1.15rem 0 1.25rem 0;
}

@media (max-width: 768px) {
    .kpi-grid {
        grid-template-columns: 1fr;
    }
}

.kpi-card {
    background: #FFFFFF;
    border: 1px solid #D8E6E8;
    border-radius: 12px;
    padding: 1rem 1.25rem;
    box-shadow: 0 2px 8px rgba(19, 42, 46, 0.04);
    border-left: 4px solid #0F766E;
}

.kpi-card.success {
    border-left-color: #059669;
}

.kpi-card.warn {
    border-left-color: #E11D48;
}

.kpi-card.neutral {
    border-left-color: #94A3B8;
}

.kpi-label {
    font-size: 0.82rem;
    font-weight: 600;
    color: #527277;
    margin-bottom: 0.25rem;
}

.kpi-value {
    font-size: 1.85rem;
    font-weight: 700;
    color: #132A2E;
    line-height: 1.15;
}

.kpi-sub {
    font-size: 0.78rem;
    color: #64748B;
    margin-top: 0.25rem;
}

/* 下載按鈕強化 */
[data-testid="stDownloadButton"] > button {
    border-radius: 10px;
    padding: 0.65rem 1.25rem;
    font-weight: 600;
    font-size: 1rem;
    box-shadow: 0 4px 12px rgba(15, 118, 110, 0.2);
}

/* 頁尾隱私說明 */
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

# 頁首橫幅（含 EKG 心電圖波形 SVG）
HERO_HTML = """
<div class="medical-hero">
    <div class="medical-hero-badge">
        <span class="pulse-dot"></span>
        心臟內科暨小兒心臟科・EKG 報表輔助工具
    </div>
    <h1>12 導程心電圖・門診報表產生器</h1>
    <p>批次上傳 EKG PDF 檔案，自動解析民國執行日、病歷號與值班入賬醫師，一鍵產出標準 Excel 報表。</p>
    <svg class="ekg-wave-bg" viewBox="0 0 260 80" fill="none" xmlns="http://www.w3.org/2000/svg">
        <path d="M0 44 H42 L54 44 L62 32 L70 50 L82 10 L94 68 L104 38 L114 44 H168 L178 34 L186 48 L196 18 L206 62 L214 44 H260"
              stroke="#FFFFFF" stroke-width="3.2" stroke-linecap="round" stroke-linejoin="round"/>
        <circle cx="82" cy="10" r="4.5" fill="#FB7185"/>
    </svg>
</div>
"""
st.markdown(HERO_HTML, unsafe_allow_html=True)

# 側邊欄：醫師分配表與選項
with st.sidebar:
    st.markdown(
        """
        <div class="sidebar-brand">
            <p class="sidebar-brand-title">🏥 報表參數與醫師對照表</p>
            <p class="sidebar-brand-sub">依 12 導程心電圖醫師分配表設定</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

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
    st.markdown("#### 👨‍⚕️ 每日入賬醫師編號")
    st.caption("週六、週日已自動套用分配表反黑編號")

    custom_doctor_map: dict[int, tuple[str, str, str]] = {}
    with st.expander("臨時調整醫師編號", expanded=False):
        for weekday, (label, doc_name, doc_id) in DEFAULT_WEEKDAY_DOCTORS.items():
            new_id = st.text_input(
                f"{label}（{doc_name}）",
                value=doc_id,
                key=f"doc_id_{weekday}",
            ).strip()
            custom_doctor_map[weekday] = (label, doc_name, new_id or doc_id)

    schedule_df = pd.DataFrame(
        [
            {"星期": label, "醫師": doc_name, "編號": doc_id}
            for _, (label, doc_name, doc_id) in custom_doctor_map.items()
        ]
    )
    st.dataframe(schedule_df, hide_index=True, use_container_width=True)

# 主畫面：檔案上傳
st.markdown("#### 📤 上傳 EKG PDF 檔案")
uploaded_files = st.file_uploader(
    "可一次選取或拖曳多個 PDF 檔案至此處",
    type=["pdf"],
    accept_multiple_files=True,
    help="檔名範例：EK_00006679_[20261214163631]_____[]_.pdf",
)

if not uploaded_files:
    st.markdown(
        """
        <div class="steps-grid">
            <div class="step-card">
                <div class="step-num">1</div>
                <p class="step-title">批次上傳 PDF</p>
                <p class="step-desc">一次選取當日或多日的 EKG PDF 檔案，系統僅讀取檔名進行解析。</p>
            </div>
            <div class="step-card">
                <div class="step-num">2</div>
                <p class="step-title">自動轉換與配對</p>
                <p class="step-desc">自動將西元日期轉為民國年、保留病歷號前導零，並依星期幾帶入入賬醫師編號。</p>
            </div>
            <div class="step-card">
                <div class="step-num">3</div>
                <p class="step-title">下載標準 Excel</p>
                <p class="step-desc">確認預覽無誤後，一鍵下載含「執行日、病歷號、入賬醫師」的 .xlsx 報表。</p>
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

filenames = [f.name for f in uploaded_files]
if deduplicate:
    filenames = list(dict.fromkeys(filenames))

records, errors = parse_filenames(filenames, doctor_map=custom_doctor_map)

# 排序處理
if sort_option == "依執行日與時間排序（由舊到新）":
    records.sort(key=lambda r: (r.timestamp, r.patient_id))
elif sort_option == "依病歷號排序（由小到大）":
    records.sort(key=lambda r: (r.patient_id, r.timestamp))

# 卡片式統計摘要
error_card_class = "warn" if errors else "neutral"
error_hint = "請檢查下方異常檔名清單" if errors else "全部檔名格式皆正常"
unique_dates = sorted({r.roc_date for r in records})
date_hint = (
    f"執行日：{unique_dates[0]}"
    if len(unique_dates) == 1
    else f"涵蓋 {len(unique_dates)} 個執行日"
    if unique_dates
    else "尚無有效日期"
)

st.markdown(
    f"""
    <div class="kpi-grid">
        <div class="kpi-card">
            <div class="kpi-label">上傳檔案數</div>
            <div class="kpi-value">{len(filenames)}</div>
            <div class="kpi-sub">{"已自動去除重複檔名" if deduplicate else "保留全部上傳項目"}</div>
        </div>
        <div class="kpi-card success">
            <div class="kpi-label">解析成功</div>
            <div class="kpi-value">{len(records)}</div>
            <div class="kpi-sub">{date_hint}</div>
        </div>
        <div class="kpi-card {error_card_class}">
            <div class="kpi-label">格式不符</div>
            <div class="kpi-value">{len(errors)}</div>
            <div class="kpi-sub">{error_hint}</div>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

if errors:
    with st.expander(f"⚠️ 有 {len(errors)} 個檔案無法解析（點此展開明細）", expanded=True):
        err_df = pd.DataFrame(errors, columns=["檔名", "原因"])
        st.dataframe(err_df, hide_index=True, use_container_width=True)

if not records:
    st.error("沒有任何可匯出的有效資料，請確認上傳的 PDF 檔名格式是否正確。")
    st.stop()

# 產生 Excel 並提供下載
excel_bytes = build_excel_bytes(records)
if len(unique_dates) == 1:
    output_filename = f"EKG門診報表_{unique_dates[0]}.xlsx"
else:
    output_filename = f"EKG門診報表_{datetime.now().strftime('%Y%m%d')}.xlsx"

st.download_button(
    label=f"📥 下載 Excel 報表（{output_filename}）",
    data=excel_bytes,
    file_name=output_filename,
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    type="primary",
    use_container_width=True,
)

# 預覽結果
tab_excel, tab_detail = st.tabs(["📄 Excel 匯出預覽（3 欄）", "🔍 詳細核對檢視"])

with tab_excel:
    export_df = pd.DataFrame(
        [[r.roc_date, r.patient_id, r.doctor_id] for r in records],
        columns=EXCEL_COLUMNS,
    )
    st.dataframe(export_df, hide_index=True, use_container_width=True)

with tab_detail:
    detail_df = pd.DataFrame(
        [
            {
                "執行日": r.roc_date,
                "西元日期": r.gregorian_date,
                "星期": r.weekday_label,
                "病歷號": r.patient_id,
                "入賬醫師": r.doctor_id,
                "對應醫師": r.doctor_name,
                "原始檔名": r.filename,
            }
            for r in records
        ]
    )
    st.dataframe(detail_df, hide_index=True, use_container_width=True)

st.markdown(
    """
    <div class="privacy-footer">
        <span>🔒 隱私保護：本工具僅解析檔案名稱，不會讀取或儲存 PDF 內的病患病歷內容。</span>
        <span>Excel 欄位：執行日、病歷號、入賬醫師（保留文字前導零）</span>
    </div>
    """,
    unsafe_allow_html=True,
)
