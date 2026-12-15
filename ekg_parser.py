from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from io import BytesIO
from pathlib import PurePath
import re
from typing import Iterable, Mapping

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# 依「12 導程心電圖報告心臟內科暨小兒心臟科醫師分配表」設定
# Python datetime.weekday(): 0=星期一, 1=星期二, ..., 5=星期六, 6=星期日
# 週六與週日皆採用反黑編號（自 112 年 07 月 01 日起）
DEFAULT_WEEKDAY_DOCTORS: dict[int, tuple[str, str, str]] = {
    0: ("星期一", "宋立勤", "10204"),
    1: ("星期二", "高白風", "12318"),
    2: ("星期三", "林中行", "16187"),
    3: ("星期四", "邱淳志", "17257"),
    4: ("星期五", "李文興", "17546"),
    5: ("星期六", "邱寬饒", "17588"),
    6: ("星期日", "李文興", "17546"),
}

# 範例檔名：EK_00006679_[20261214163631]_____[]_.pdf
FILENAME_PATTERN = re.compile(
    r"^[^_]+_(?P<patient_id>\d+)_\[(?P<date>\d{8})(?P<time>\d{0,6})\]",
    re.IGNORECASE,
)

EXCEL_COLUMNS = ["執行日", "病歷號", "入賬醫師"]


@dataclass(frozen=True)
class ParsedRecord:
    """單一 PDF 檔名解析後的資料列。"""

    filename: str
    roc_date: str
    patient_id: str
    doctor_id: str
    weekday_label: str
    doctor_name: str
    gregorian_date: str
    timestamp: str


def to_roc_date(dt: datetime) -> str:
    """將西元 datetime 轉換為民國年格式（例如 2026-12-14 -> 1151214）。"""
    roc_year = dt.year - 1911
    if roc_year <= 0:
        raise ValueError(f"無法轉換為民國年：{dt.strftime('%Y-%m-%d')}")
    return f"{roc_year:03d}{dt.month:02d}{dt.day:02d}"


def parse_pdf_filename(
    filename: str,
    doctor_map: Mapping[int, tuple[str, str, str]] | None = None,
) -> ParsedRecord:
    """解析 EKG PDF 檔名，回傳執行日（民國年）、病歷號與入賬醫師編號。"""
    active_map = doctor_map or DEFAULT_WEEKDAY_DOCTORS
    basename = PurePath(filename).name

    match = FILENAME_PATTERN.search(basename)
    if not match:
        raise ValueError(
            f"檔名格式不符，預期類似 EK_00006679_[20261214163631]_____[]_.pdf：{basename}"
        )

    patient_id = match.group("patient_id")
    date_str = match.group("date")
    time_str = match.group("time") or ""

    try:
        dt = datetime.strptime(date_str, "%Y%m%d")
    except ValueError as exc:
        raise ValueError(f"檔名中的日期無效 ({date_str})：{basename}") from exc

    roc_date = to_roc_date(dt)
    weekday = dt.weekday()
    weekday_label, doctor_name, doctor_id = active_map[weekday]

    return ParsedRecord(
        filename=basename,
        roc_date=roc_date,
        patient_id=patient_id,
        doctor_id=doctor_id,
        weekday_label=weekday_label,
        doctor_name=doctor_name,
        gregorian_date=dt.strftime("%Y-%m-%d"),
        timestamp=f"{date_str}{time_str}",
    )


def parse_filenames(
    filenames: Iterable[str],
    doctor_map: Mapping[int, tuple[str, str, str]] | None = None,
) -> tuple[list[ParsedRecord], list[tuple[str, str]]]:
    """批次解析多個檔名，回傳 (成功清單, 失敗清單[(檔名, 錯誤訊息)])。"""
    records: list[ParsedRecord] = []
    errors: list[tuple[str, str]] = []

    for name in filenames:
        try:
            records.append(parse_pdf_filename(name, doctor_map=doctor_map))
        except ValueError as exc:
            errors.append((PurePath(name).name, str(exc)))

    return records, errors


def build_excel_bytes(records: Iterable[ParsedRecord]) -> bytes:
    """依指定樣式產生 Excel (.xlsx) 二進位內容，保留前導零。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "EKG門診報表"

    thin_side = Side(style="thin", color="BFBFBF")
    cell_border = Border(
        left=thin_side,
        right=thin_side,
        top=thin_side,
        bottom=thin_side,
    )
    header_font = Font(name="新細明體", size=11, bold=True)
    body_font = Font(name="新細明體", size=11)
    header_fill = PatternFill(
        start_color="F2F2F2", end_color="F2F2F2", fill_type="solid"
    )
    center_align = Alignment(horizontal="center", vertical="center")
    left_align = Alignment(horizontal="left", vertical="center")

    # 標題列（僅保留：執行日、病歷號、入賬醫師）
    ws.append(EXCEL_COLUMNS)
    ws.row_dimensions[1].height = 22
    for col_idx in range(1, len(EXCEL_COLUMNS) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center_align
        cell.border = cell_border

    # 資料列（全部設為文字格式 '@'，確保病歷號前導零不遺失）
    row_idx = 2
    for rec in records:
        values = [rec.roc_date, rec.patient_id, rec.doctor_id]
        for col_idx, val in enumerate(values, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=str(val))
            cell.font = body_font
            cell.number_format = "@"
            cell.alignment = left_align
            cell.border = cell_border
        ws.row_dimensions[row_idx].height = 20
        row_idx += 1

    # 欄寬、篩選與凍結首列
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 14
    ws.freeze_panes = "A2"
    if row_idx > 2:
        ws.auto_filter.ref = f"A1:C{row_idx - 1}"
    else:
        ws.auto_filter.ref = "A1:C1"

    output = BytesIO()
    wb.save(output)
    return output.getvalue()
