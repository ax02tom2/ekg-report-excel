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
    page_title="EKG 門診報表 Excel 產生器",
    page_icon="📊",
    layout="wide",
)

st.title("📊 EKG 門診報表 Excel 產生器")
st.caption(
    "上傳多個 EKG PDF 檔案，自動由檔名解析「執行日（民國年）」、「病歷號」與「入賬醫師」，一鍵匯出 Excel。"
)

# 側邊欄：醫師分配表與選項
with st.sidebar:
    st.header("⚙️ 設定")
    sort_option = st.selectbox(
        "排序方式",
        options=[
            "依上傳順序",
            "依執行日與時間排序（由舊到新）",
            "依病歷號排序（由小到大）",
        ],
        index=0,
    )
    deduplicate = st.checkbox("自動略過重複的檔名", value=True)

    st.divider()
    st.subheader("👨‍⚕️ 入賬醫師對照表")
    st.caption("預設依醫師分配表（週六、週日皆採反黑編號）")

    custom_doctor_map: dict[int, tuple[str, str, str]] = {}
    with st.expander("查看 / 臨時調整醫師編號", expanded=False):
        for weekday, (label, doc_name, doc_id) in DEFAULT_WEEKDAY_DOCTORS.items():
            new_id = st.text_input(
                f"{label}（{doc_name}）",
                value=doc_id,
                key=f"doc_id_{weekday}",
            ).strip()
            custom_doctor_map[weekday] = (label, doc_name, new_id or doc_id)

    # 精簡顯示目前生效的對照表
    schedule_df = pd.DataFrame(
        [
            {"星期": label, "醫師": doc_name, "入賬醫師編號": doc_id}
            for _, (label, doc_name, doc_id) in custom_doctor_map.items()
        ]
    )
    st.dataframe(schedule_df, hide_index=True, use_container_width=True)

# 主畫面：檔案上傳
uploaded_files = st.file_uploader(
    "請拖曳或選擇多個 PDF 檔案",
    type=["pdf"],
    accept_multiple_files=True,
    help="檔名範例：EK_00006679_[20261214163631]_____[]_.pdf",
)

if not uploaded_files:
    st.info("👆 請先上傳一個或多個 PDF 檔案，系統會自動解析檔名並產生 Excel 報表。")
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

# 顯示摘要指標
col1, col2, col3 = st.columns(3)
col1.metric("上傳檔案數", len(filenames))
col2.metric("解析成功", len(records))
col3.metric("格式不符", len(errors))

if errors:
    with st.expander(f"⚠️ 有 {len(errors)} 個檔案無法解析（點此查看）", expanded=True):
        err_df = pd.DataFrame(errors, columns=["檔名", "原因"])
        st.dataframe(err_df, hide_index=True, use_container_width=True)

if not records:
    st.error("沒有任何可匯出的有效資料，請確認上傳的 PDF 檔名格式是否正確。")
    st.stop()

# 產生 Excel 並提供下載
excel_bytes = build_excel_bytes(records)
unique_dates = sorted({r.roc_date for r in records})
if len(unique_dates) == 1:
    output_filename = f"EKG門診報表_{unique_dates[0]}.xlsx"
else:
    output_filename = f"EKG門診報表_{datetime.now().strftime('%Y%m%d')}.xlsx"

st.download_button(
    label=f"📥 下載 Excel（{output_filename}）",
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
