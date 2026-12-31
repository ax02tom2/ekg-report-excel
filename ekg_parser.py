from __future__ import annotations

from dataclasses import dataclass, replace
from datetime import date, datetime
from io import BytesIO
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

EXCEL_COLUMNS = ["執行日", "病歷號", "開單日", "入賬醫師", "醫師姓名"]

MAX_FILENAME_LENGTH = 255
MAX_UPLOAD_FILES = 500
MIN_VALID_YEAR = 1912
MAX_VALID_YEAR = 2100

_CONTROL_CHARS_RE = re.compile(r"[\x00-\x1f\x7f]")
_DOCTOR_ID_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9_-]{0,19}$")
_FORBIDDEN_NAME_CHARS_RE = re.compile(r"[<>&\"'\\/\x00-\x1f\x7f]")
_EXCEL_FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r", "\n")


@dataclass(frozen=True)
class SubstituteDoctor:
    """單一代班醫師設定。"""

    doctor_id: str
    doctor_name: str
    note: str = ""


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
    exec_weekday_label: str = ""
    order_roc_date: str = ""
    order_gregorian_date: str = ""
    is_substitute: bool = False
    order_date_error: str = ""


def get_unique_default_doctors(
    doctor_map: Mapping[int, tuple[str, str, str]] | None = None,
) -> list[tuple[str, str]]:
    """回傳去重後的預設醫師清單 [(醫師姓名, 醫師編號), ...]。"""
    active_map = doctor_map or DEFAULT_WEEKDAY_DOCTORS
    seen: set[str] = set()
    result: list[tuple[str, str]] = []
    for weekday in sorted(active_map.keys()):
        _, doc_name, doc_id = active_map[weekday]
        if doc_id not in seen:
            seen.add(doc_id)
            result.append((doc_name, doc_id))
    return result


def validate_doctor_id(doctor_id: str) -> str:
    """驗證醫師編號格式，避免空白、過長或 Excel 公式注入字元。"""
    cleaned = doctor_id.strip()
    if not cleaned:
        raise ValueError("醫師編號不可為空白")
    if not _DOCTOR_ID_RE.fullmatch(cleaned):
        raise ValueError("醫師編號僅能包含英數字、底線或連字號（且不可為符號開頭，最多 20 字）")
    return cleaned


def validate_doctor_name(doctor_name: str) -> str:
    """驗證醫師姓名格式，避免控制字元、HTML 特殊符號或公式開頭。"""
    cleaned = doctor_name.strip()
    if not cleaned:
        raise ValueError("醫師姓名不可為空白")
    if len(cleaned) > 30:
        raise ValueError("醫師姓名長度不可超過 30 字")
    if _FORBIDDEN_NAME_CHARS_RE.search(cleaned):
        raise ValueError("醫師姓名包含不允許的特殊符號或控制字元")
    if cleaned.startswith(_EXCEL_FORMULA_PREFIXES):
        raise ValueError("醫師姓名不可為公式符號開頭")
    return cleaned


def validate_note(note: str) -> str:
    """驗證代班備註格式。"""
    cleaned = note.strip()
    if len(cleaned) > 60:
        raise ValueError("備註長度不可超過 60 字")
    if _CONTROL_CHARS_RE.search(cleaned) or "<" in cleaned or ">" in cleaned:
        raise ValueError("備註不可包含控制字元或 < > 符號")
    return cleaned


def sanitize_excel_cell(value: str) -> str:
    """清除控制字元並防範 Excel 公式注入（CSV/Spreadsheet Formula Injection）。"""
    cleaned = _CONTROL_CHARS_RE.sub("", str(value))
    if cleaned and cleaned[0] in _EXCEL_FORMULA_PREFIXES:
        return "'" + cleaned
    return cleaned


def sanitize_download_filename(name: str, fallback: str = "EKG門診報表.xlsx") -> str:
    """確保匯出檔名僅含安全字元，避免路徑遍歷或標頭注入。"""
    base = re.split(r"[/\\]", name)[-1]
    base = _CONTROL_CHARS_RE.sub("", base).strip()
    base = re.sub(r'[<>:"|?*]', "_", base)
    if not base or base in {".", ".."}:
        return fallback
    if not base.lower().endswith(".xlsx"):
        base += ".xlsx"
    return base[:120]


def to_roc_date(dt: date | datetime) -> str:
    """將西元 date/datetime 轉換為民國年格式（例如 2026-12-14 -> 1151214）。"""
    if isinstance(dt, datetime):
        dt = dt.date()
    if dt.year < MIN_VALID_YEAR or dt.year > MAX_VALID_YEAR:
        raise ValueError(f"日期年份超出支援範圍 ({MIN_VALID_YEAR}~{MAX_VALID_YEAR})：{dt.isoformat()}")
    roc_year = dt.year - 1911
    return f"{roc_year:03d}{dt.month:02d}{dt.day:02d}"


def parse_order_date(raw: str | date | datetime | None) -> tuple[date | None, str]:
    """解析開單日，支援空白、民國年（1151214 / 115/12/14）與西元年（2026-12-14 / 20261214）。

    回傳 (西元 date 或 None, 民國 7 碼字串或空字串)。
    """
    if raw is None:
        return None, ""
    if isinstance(raw, datetime):
        d = raw.date()
        return d, to_roc_date(d)
    if isinstance(raw, date):
        return raw, to_roc_date(raw)

    text = str(raw).strip()
    if not text:
        return None, ""
    if len(text) > 20 or _CONTROL_CHARS_RE.search(text):
        raise ValueError("開單日格式無效")

    # 帶分隔符格式：YYYY-MM-DD / YYYY/MM/DD / YYY/MM/DD / YYY-MM-DD / YYY.MM.DD
    sep_match = re.fullmatch(r"(\d{2,4})[-/.](\d{1,2})[-/.](\d{1,2})", text)
    if sep_match:
        year_raw, month_raw, day_raw = (int(g) for g in sep_match.groups())
        year = year_raw if year_raw >= 1912 else year_raw + 1911
        try:
            d = date(year, month_raw, day_raw)
        except ValueError as exc:
            raise ValueError(f"無效的開單日期：{text}") from exc
        return d, to_roc_date(d)

    # 純數字格式：8 碼西元（20261214）或 6~7 碼民國（1151214 / 991214）
    if re.fullmatch(r"\d{8}", text):
        try:
            d = datetime.strptime(text, "%Y%m%d").date()
        except ValueError as exc:
            raise ValueError(f"無效的開單日期：{text}") from exc
        return d, to_roc_date(d)

    if re.fullmatch(r"\d{6,7}", text):
        roc_year = int(text[:-4])
        month = int(text[-4:-2])
        day = int(text[-2:])
        try:
            d = date(roc_year + 1911, month, day)
        except ValueError as exc:
            raise ValueError(f"無效的民國開單日期：{text}") from exc
        return d, to_roc_date(d)

    raise ValueError(f"開單日格式不符（請輸入如 1151214 或 2026-12-14）：{text}")


def resolve_doctor_for_date(
    target_date: date | None,
    doctor_map: Mapping[int, tuple[str, str, str]] | None = None,
    substitutes: Mapping[str, SubstituteDoctor] | None = None,
) -> tuple[str, str, str, bool]:
    """依指定日期查詢入賬醫師（優先套用代班年曆，否則依星期幾帶入原醫師）。

    回傳 (星期標籤, 醫師姓名, 醫師編號, 是否為代班)。
    """
    if target_date is None:
        return "", "", "", False

    active_map = doctor_map or DEFAULT_WEEKDAY_DOCTORS
    weekday = target_date.weekday()
    weekday_label, default_name, default_id = active_map[weekday]

    if substitutes:
        sub = substitutes.get(target_date.isoformat())
        if sub is not None:
            return weekday_label, sub.doctor_name, sub.doctor_id, True

    return weekday_label, default_name, default_id, False


def _extract_safe_basename(filename: str) -> str:
    """擷取純檔名並進行基本安全檢查。"""
    if not isinstance(filename, str):
        raise ValueError("檔名型別無效")
    if _CONTROL_CHARS_RE.search(filename):
        raise ValueError("檔名包含不允許的控制字元")
    basename = re.split(r"[/\\]", filename)[-1].strip()
    if not basename or basename in {".", ".."}:
        raise ValueError("檔名不可為空")
    if len(basename) > MAX_FILENAME_LENGTH:
        raise ValueError(f"檔名過長（超過 {MAX_FILENAME_LENGTH} 字元）")
    if not basename.lower().endswith(".pdf"):
        raise ValueError(f"僅支援 PDF 檔案：{basename}")
    return basename


def parse_pdf_filename(
    filename: str,
    doctor_map: Mapping[int, tuple[str, str, str]] | None = None,
    order_date: str | date | datetime | None = None,
    substitutes: Mapping[str, SubstituteDoctor] | None = None,
) -> ParsedRecord:
    """解析 EKG PDF 檔名，取得執行日（民國年）、病歷號；若有開單日則同步計算入賬醫師。"""
    active_map = doctor_map or DEFAULT_WEEKDAY_DOCTORS
    basename = _extract_safe_basename(filename)

    match = FILENAME_PATTERN.search(basename)
    if not match:
        raise ValueError(
            f"檔名格式不符，預期類似 EK_00006679_[20261214163631]_____[]_.pdf：{basename}"
        )

    patient_id = match.group("patient_id")
    date_str = match.group("date")
    time_str = match.group("time") or ""

    try:
        exec_dt = datetime.strptime(date_str, "%Y%m%d").date()
    except ValueError as exc:
        raise ValueError(f"檔名中的日期無效 ({date_str})：{basename}") from exc

    exec_roc_date = to_roc_date(exec_dt)
    exec_weekday_label = active_map[exec_dt.weekday()][0]

    parsed_order_date, order_roc_date = parse_order_date(order_date)
    order_weekday_label, doctor_name, doctor_id, is_sub = resolve_doctor_for_date(
        parsed_order_date,
        doctor_map=active_map,
        substitutes=substitutes,
    )

    return ParsedRecord(
        filename=basename,
        roc_date=exec_roc_date,
        patient_id=patient_id,
        doctor_id=doctor_id,
        weekday_label=order_weekday_label,
        doctor_name=doctor_name,
        gregorian_date=exec_dt.isoformat(),
        timestamp=f"{date_str}{time_str}",
        exec_weekday_label=exec_weekday_label,
        order_roc_date=order_roc_date,
        order_gregorian_date=parsed_order_date.isoformat() if parsed_order_date else "",
        is_substitute=is_sub,
        order_date_error="",
    )


def apply_order_date(
    record: ParsedRecord,
    order_date_input: str | date | datetime | None,
    doctor_map: Mapping[int, tuple[str, str, str]] | None = None,
    substitutes: Mapping[str, SubstituteDoctor] | None = None,
) -> ParsedRecord:
    """為已解析紀錄套用開單日，並重新計算入賬醫師（含代班優先規則）。"""
    try:
        parsed_date, order_roc = parse_order_date(order_date_input)
    except ValueError as exc:
        raw_display = "" if order_date_input is None else str(order_date_input).strip()
        return replace(
            record,
            order_roc_date=raw_display,
            order_gregorian_date="",
            weekday_label="",
            doctor_id="",
            doctor_name="",
            is_substitute=False,
            order_date_error=str(exc),
        )

    order_weekday_label, doctor_name, doctor_id, is_sub = resolve_doctor_for_date(
        parsed_date,
        doctor_map=doctor_map,
        substitutes=substitutes,
    )
    return replace(
        record,
        order_roc_date=order_roc,
        order_gregorian_date=parsed_date.isoformat() if parsed_date else "",
        weekday_label=order_weekday_label,
        doctor_id=doctor_id,
        doctor_name=doctor_name,
        is_substitute=is_sub,
        order_date_error="",
    )


def parse_filenames(
    filenames: Iterable[str],
    doctor_map: Mapping[int, tuple[str, str, str]] | None = None,
    order_date: str | date | datetime | None = None,
    substitutes: Mapping[str, SubstituteDoctor] | None = None,
) -> tuple[list[ParsedRecord], list[tuple[str, str]]]:
    """批次解析多個檔名，回傳 (成功清單, 失敗清單[(檔名, 錯誤訊息)])。"""
    records: list[ParsedRecord] = []
    errors: list[tuple[str, str]] = []

    for name in filenames:
        try:
            records.append(
                parse_pdf_filename(
                    name,
                    doctor_map=doctor_map,
                    order_date=order_date,
                    substitutes=substitutes,
                )
            )
        except ValueError as exc:
            safe_name = re.split(r"[/\\]", str(name))[-1][:MAX_FILENAME_LENGTH]
            errors.append((safe_name, str(exc)))

    return records, errors


def build_excel_bytes(records: Iterable[ParsedRecord]) -> bytes:
    """依指定樣式產生 5 欄 Excel (.xlsx) 二進位內容，保留前導零並防範公式注入。"""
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

    # 標題列：執行日、病歷號、開單日、入賬醫師（編號）、醫師姓名
    ws.append(EXCEL_COLUMNS)
    ws.row_dimensions[1].height = 22
    for col_idx in range(1, len(EXCEL_COLUMNS) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center_align
        cell.border = cell_border

    # 資料列（全部設為文字格式 '@'，確保病歷號前導零不遺失且防公式注入）
    row_idx = 2
    for rec in records:
        safe_order_date = "" if rec.order_date_error else rec.order_roc_date
        safe_doctor_id = "" if rec.order_date_error else rec.doctor_id
        safe_doctor_name = "" if rec.order_date_error else rec.doctor_name
        values = [
            sanitize_excel_cell(rec.roc_date),
            sanitize_excel_cell(rec.patient_id),
            sanitize_excel_cell(safe_order_date),
            sanitize_excel_cell(safe_doctor_id),
            sanitize_excel_cell(safe_doctor_name),
        ]
        for col_idx, val in enumerate(values, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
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
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 14
    ws.freeze_panes = "A2"
    if row_idx > 2:
        ws.auto_filter.ref = f"A1:E{row_idx - 1}"
    else:
        ws.auto_filter.ref = "A1:E1"

    output = BytesIO()
    wb.save(output)
    return output.getvalue()
