from __future__ import annotations

import base64
from dataclasses import dataclass
from datetime import date, datetime, timedelta, timezone
import hmac
import json
import os
from pathlib import Path
import re
import tempfile
from typing import Any, Iterable, Mapping
from urllib.error import HTTPError, URLError
from urllib.parse import quote
from urllib.request import Request, urlopen

from ekg_parser import (
    MAX_VALID_YEAR,
    MIN_VALID_YEAR,
    SubstituteDoctor,
    validate_doctor_id,
    validate_doctor_name,
    validate_note,
)

TAIPEI_TZ = timezone(timedelta(hours=8))

DEFAULT_SCHEDULE_REL_PATH = "data/substitute_schedule.json"
DEFAULT_GITHUB_BRANCH = "main"
GITHUB_API_BASE = "https://api.github.com"

MAX_SCHEDULE_ENTRIES = 2000
MAX_HISTORY_ENTRIES = 200
MAX_BATCH_RANGE_DAYS = 90
MAX_REMOTE_BYTES = 2 * 1024 * 1024  # 2 MB
REQUEST_TIMEOUT_SECONDS = 15

_REPO_RE = re.compile(r"^[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+$")
_BRANCH_RE = re.compile(r"^[A-Za-z0-9._/-]+$")
_ISO_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
_CONTROL_OR_TAG_RE = re.compile(r"[\x00-\x1f\x7f<>]")


class ScheduleStoreError(RuntimeError):
    """代班年曆讀寫發生錯誤（內容已去除敏感資訊，可安全顯示於介面）。"""


class ScheduleConflictError(ScheduleStoreError):
    """遠端檔案已被其他使用者更新，發生版本衝突。"""


@dataclass(frozen=True)
class GitHubConfig:
    """GitHub Contents API 連線設定（來源僅限 Streamlit Secrets 或環境變數）。"""

    token: str
    repo: str
    branch: str = DEFAULT_GITHUB_BRANCH
    file_path: str = DEFAULT_SCHEDULE_REL_PATH


@dataclass(frozen=True)
class ScheduleUser:
    """代班年曆可編輯人員設定（來源僅限 Streamlit Secrets）。"""

    username: str
    display_name: str
    password: str
    is_admin: bool = False


@dataclass(frozen=True)
class AuthIdentity:
    """登入驗證通過後的使用者身分與權限。"""

    actor: str
    is_admin: bool = False


@dataclass(frozen=True)
class HistoryEntry:
    """單筆代班年曆異動稽核紀錄（唯讀留存）。"""

    timestamp: str
    actor: str
    action: str
    date_range: str
    detail: str


@dataclass(frozen=True)
class ScheduleLoadResult:
    """載入代班年曆的回傳結果。"""

    substitutes: dict[str, SubstituteDoctor]
    sha: str | None
    backend: str  # "github" | "local"
    target_label: str
    updated_at: str = ""
    history: tuple[HistoryEntry, ...] = ()


def _clean_text(value: Any, max_len: int) -> str:
    cleaned = _CONTROL_OR_TAG_RE.sub("", str(value or "")).strip()
    return cleaned[:max_len]


def validate_github_repo(repo: str) -> str:
    cleaned = repo.strip()
    if not _REPO_RE.fullmatch(cleaned):
        raise ValueError("GITHUB_REPO 格式無效，預期為 owner/repo")
    return cleaned


def validate_github_branch(branch: str) -> str:
    cleaned = branch.strip()
    if not cleaned or ".." in cleaned or cleaned.startswith("/") or cleaned.endswith("/"):
        raise ValueError("GITHUB_BRANCH 格式無效")
    if not _BRANCH_RE.fullmatch(cleaned):
        raise ValueError("GITHUB_BRANCH 包含不允許的字元")
    return cleaned


def validate_schedule_rel_path(rel_path: str) -> str:
    """驗證年曆檔案相對路徑，防止 Path Traversal（..、絕對路徑、反斜線）。"""
    cleaned = rel_path.strip()
    if not cleaned or cleaned.startswith("/") or "\\" in cleaned:
        raise ValueError("GITHUB_SCHEDULE_PATH 必須為相對路徑且不可含反斜線")
    parts = cleaned.split("/")
    if any(part in {"", ".", ".."} for part in parts):
        raise ValueError("GITHUB_SCHEDULE_PATH 不可包含空段、. 或 ..")
    if not cleaned.lower().endswith(".json"):
        raise ValueError("GITHUB_SCHEDULE_PATH 必須為 .json 檔案")
    if len(cleaned) > 200:
        raise ValueError("GITHUB_SCHEDULE_PATH 過長")
    return cleaned


def validate_iso_date(date_str: str) -> date:
    """嚴格驗證 YYYY-MM-DD 格式與年份區間。"""
    cleaned = str(date_str).strip()
    if not _ISO_DATE_RE.fullmatch(cleaned):
        raise ValueError(f"日期格式無效（預期 YYYY-MM-DD）：{cleaned}")
    try:
        parsed = date.fromisoformat(cleaned)
    except ValueError as exc:
        raise ValueError(f"無效的日曆日期：{cleaned}") from exc
    if parsed.year < MIN_VALID_YEAR or parsed.year > MAX_VALID_YEAR:
        raise ValueError(f"日期年份超出範圍：{cleaned}")
    return parsed


def validate_substitutes_map(
    raw_map: Mapping[str, Any],
) -> dict[str, SubstituteDoctor]:
    """驗證並正規化整份代班年曆資料。"""
    if not isinstance(raw_map, Mapping):
        raise ValueError("代班資料格式錯誤，預期為物件對應表")
    if len(raw_map) > MAX_SCHEDULE_ENTRIES:
        raise ValueError(f"代班資料筆數超過上限（最多 {MAX_SCHEDULE_ENTRIES} 筆）")

    normalized: dict[str, SubstituteDoctor] = {}
    for date_key, item in raw_map.items():
        parsed_date = validate_iso_date(str(date_key))
        iso_key = parsed_date.isoformat()

        if isinstance(item, SubstituteDoctor):
            doc_id = validate_doctor_id(item.doctor_id)
            doc_name = validate_doctor_name(item.doctor_name)
            note = validate_note(item.note)
        elif isinstance(item, Mapping):
            doc_id = validate_doctor_id(str(item.get("doctor_id", "")))
            doc_name = validate_doctor_name(str(item.get("doctor_name", "")))
            note = validate_note(str(item.get("note", "")))
        else:
            raise ValueError(f"{iso_key} 的代班資料結構無效")

        normalized[iso_key] = SubstituteDoctor(
            doctor_id=doc_id,
            doctor_name=doc_name,
            note=note,
        )

    return dict(sorted(normalized.items()))


def validate_history_list(raw_history: Any) -> list[HistoryEntry]:
    """驗證並正規化異動稽核紀錄清單（最多保留 MAX_HISTORY_ENTRIES 筆）。"""
    if not raw_history:
        return []
    if not isinstance(raw_history, list):
        return []

    entries: list[HistoryEntry] = []
    for item in raw_history[:MAX_HISTORY_ENTRIES]:
        if isinstance(item, HistoryEntry):
            entries.append(
                HistoryEntry(
                    timestamp=_clean_text(item.timestamp, 32),
                    actor=_clean_text(item.actor, 40) or "未命名",
                    action=_clean_text(item.action, 24),
                    date_range=_clean_text(item.date_range, 48),
                    detail=_clean_text(item.detail, 140),
                )
            )
        elif isinstance(item, Mapping):
            entries.append(
                HistoryEntry(
                    timestamp=_clean_text(item.get("timestamp", ""), 32),
                    actor=_clean_text(item.get("actor", ""), 40) or "未命名",
                    action=_clean_text(item.get("action", ""), 24),
                    date_range=_clean_text(item.get("date_range", ""), 48),
                    detail=_clean_text(item.get("detail", ""), 140),
                )
            )
    return entries


def build_history_entry(
    *,
    actor: str,
    action: str,
    date_list: list[str],
    detail: str,
) -> HistoryEntry:
    """建立一筆帶台灣時間戳記的異動紀錄。"""
    now_str = datetime.now(TAIPEI_TZ).strftime("%Y-%m-%d %H:%M:%S")
    if len(date_list) == 1:
        date_range = date_list[0]
    else:
        date_range = f"{date_list[0]} ~ {date_list[-1]}（{len(date_list)}天）"
    return HistoryEntry(
        timestamp=now_str,
        actor=_clean_text(actor, 40) or "未命名",
        action=_clean_text(action, 24),
        date_range=_clean_text(date_range, 48),
        detail=_clean_text(detail, 140),
    )


def delete_history_entries(
    history: Iterable[HistoryEntry],
    indices_to_delete: Iterable[int],
) -> tuple[list[HistoryEntry], int]:
    """依 0-based 索引移除指定的異動紀錄，回傳 (剩餘紀錄清單, 實際移除筆數)。"""
    items = list(history)
    valid_indices = {
        idx
        for idx in indices_to_delete
        if isinstance(idx, int) and not isinstance(idx, bool) and 0 <= idx < len(items)
    }
    if not valid_indices:
        return items, 0
    remaining = [entry for idx, entry in enumerate(items) if idx not in valid_indices]
    return remaining, len(valid_indices)


def serialize_schedule_json(
    substitutes: Mapping[str, SubstituteDoctor],
    updated_at: str | None = None,
    history: Iterable[HistoryEntry] | None = None,
) -> str:
    """將代班年曆與異動紀錄序列化為格式化 JSON 字串。"""
    validated = validate_substitutes_map(substitutes)
    validated_history = validate_history_list(list(history) if history else [])
    timestamp = updated_at or datetime.now(TAIPEI_TZ).isoformat(timespec="seconds")
    payload = {
        "version": 2,
        "updated_at": timestamp,
        "substitutes": {
            iso_date: {
                "doctor_id": entry.doctor_id,
                "doctor_name": entry.doctor_name,
                "note": entry.note,
            }
            for iso_date, entry in validated.items()
        },
        "history": [
            {
                "timestamp": h.timestamp,
                "actor": h.actor,
                "action": h.action,
                "date_range": h.date_range,
                "detail": h.detail,
            }
            for h in validated_history
        ],
    }
    return json.dumps(payload, ensure_ascii=False, indent=2) + "\n"


def parse_schedule_json(
    raw_text: str,
) -> tuple[dict[str, SubstituteDoctor], str, list[HistoryEntry]]:
    """解析並驗證 JSON 文字，回傳 (代班對應表, updated_at, 異動紀錄清單)。"""
    if len(raw_text.encode("utf-8")) > MAX_REMOTE_BYTES:
        raise ValueError("年曆檔案大小超過安全上限")
    try:
        data = json.loads(raw_text)
    except json.JSONDecodeError as exc:
        raise ValueError("年曆 JSON 格式損毀，無法解析") from exc

    if not isinstance(data, dict):
        raise ValueError("年曆 JSON 根節點必須為物件")

    raw_subs = data.get("substitutes", {})
    if raw_subs is None:
        raw_subs = {}
    substitutes = validate_substitutes_map(raw_subs)
    updated_at = str(data.get("updated_at", ""))[:40]
    history = validate_history_list(data.get("history", []))
    return substitutes, updated_at, history


def verify_admin_password(provided: str, expected: str | None) -> bool:
    """使用常數時間比對驗證管理密碼，防止時序攻擊。"""
    if not expected:
        return True
    if not provided:
        return False
    return hmac.compare_digest(provided.encode("utf-8"), expected.encode("utf-8"))


def _parse_user_section(
    raw_section: Any,
    *,
    is_admin: bool,
) -> dict[str, ScheduleUser]:
    if not isinstance(raw_section, Mapping):
        return {}
    parsed: dict[str, ScheduleUser] = {}
    for raw_key, raw_val in raw_section.items():
        username = _clean_text(raw_key, 40)
        if not username:
            continue
        if isinstance(raw_val, Mapping):
            pwd = str(raw_val.get("password", "")).strip()
            name = _clean_text(raw_val.get("name", ""), 40)
            display = f"{name}（{username}）" if name and name != username else username
        else:
            pwd = str(raw_val or "").strip()
            display = username
        if pwd:
            parsed[username] = ScheduleUser(
                username=username,
                display_name=display,
                password=pwd,
                is_admin=is_admin,
            )
    return parsed


def _read_secrets_section(secrets: Mapping[str, Any] | None, section_name: str) -> Any:
    if secrets is None:
        return None
    try:
        raw = secrets.get(section_name) if hasattr(secrets, "get") else None
        if raw is None and section_name in secrets:
            raw = secrets[section_name]
        return raw
    except Exception:
        return None


def load_schedule_users(secrets: Mapping[str, Any] | None = None) -> dict[str, ScheduleUser]:
    """從 Streamlit Secrets 載入一般編輯人員 [schedule_users] 與管理員 [schedule_admins]。

    支援兩種格式：
      1) 精簡格式（員編 = 密碼）：
         [schedule_users]
         "A12345" = "A12345"
         [schedule_admins]
         "admin" = "強密碼"
      2) 完整格式（含顯示姓名）：
         [schedule_users.A12345]
         name = "林護理師"
         password = "密碼"
    """
    users = _parse_user_section(_read_secrets_section(secrets, "schedule_users"), is_admin=False)
    admins = _parse_user_section(_read_secrets_section(secrets, "schedule_admins"), is_admin=True)
    # 若同一帳號同時列於兩處，以管理員權限為準
    users.update(admins)
    return users


def authenticate_schedule_account(
    username: str,
    password: str,
    users: Mapping[str, ScheduleUser],
    fallback_admin_password: str | None = None,
) -> AuthIdentity | None:
    """驗證編輯人員／管理員身分，成功回傳 AuthIdentity，失敗回傳 None。

    一律以常數時間比對，不洩漏帳號是否存在或角色資訊。
    """
    clean_user = _clean_text(username, 40)
    clean_pwd = str(password or "").strip()

    if users:
        if not clean_user or not clean_pwd:
            return None
        matched: AuthIdentity | None = None
        for uname, user_obj in users.items():
            user_ok = hmac.compare_digest(clean_user.encode("utf-8"), uname.encode("utf-8"))
            pwd_ok = hmac.compare_digest(clean_pwd.encode("utf-8"), user_obj.password.encode("utf-8"))
            if user_ok and pwd_ok:
                matched = AuthIdentity(actor=user_obj.display_name, is_admin=user_obj.is_admin)
        return matched

    if fallback_admin_password:
        if not clean_user or not verify_admin_password(clean_pwd, fallback_admin_password):
            return None
        return AuthIdentity(actor=clean_user, is_admin=True)

    return AuthIdentity(actor=clean_user or "未設定帳號", is_admin=False)


def authenticate_schedule_user(
    username: str,
    password: str,
    users: Mapping[str, ScheduleUser],
    fallback_admin_password: str | None = None,
) -> str | None:
    """相容舊介面：驗證通過回傳顯示名稱，失敗回傳 None。"""
    identity = authenticate_schedule_account(
        username,
        password,
        users,
        fallback_admin_password=fallback_admin_password,
    )
    return identity.actor if identity is not None else None


def expand_date_range(start_date: date, end_date: date) -> list[str]:
    """展開起訖日期為 ISO 字串清單，並限制單次批次上限。"""
    if end_date < start_date:
        raise ValueError("結束日期不可早於起始日期")
    delta_days = (end_date - start_date).days + 1
    if delta_days > MAX_BATCH_RANGE_DAYS:
        raise ValueError(f"單次批次設定不可超過 {MAX_BATCH_RANGE_DAYS} 天")
    return [(start_date + timedelta(days=i)).isoformat() for i in range(delta_days)]


def _read_secret(secrets: Mapping[str, Any] | None, key: str) -> str:
    """安全讀取單一設定值（先查 Streamlit Secrets，再查環境變數）。"""
    if secrets is not None:
        try:
            if key in secrets and secrets[key] is not None:
                return str(secrets[key]).strip()
        except Exception:
            pass
    return os.environ.get(key, "").strip()


def load_github_config(secrets: Mapping[str, Any] | None = None) -> GitHubConfig | None:
    """讀取並驗證 GitHub 雲端儲存設定；未設定 Token 或 Repo 時回傳 None。"""
    token = _read_secret(secrets, "GITHUB_TOKEN")
    repo = _read_secret(secrets, "GITHUB_REPO")
    if not token or not repo:
        return None

    branch = _read_secret(secrets, "GITHUB_BRANCH") or DEFAULT_GITHUB_BRANCH
    file_path = _read_secret(secrets, "GITHUB_SCHEDULE_PATH") or DEFAULT_SCHEDULE_REL_PATH

    return GitHubConfig(
        token=token,
        repo=validate_github_repo(repo),
        branch=validate_github_branch(branch),
        file_path=validate_schedule_rel_path(file_path),
    )


def load_admin_password(secrets: Mapping[str, Any] | None = None) -> str | None:
    """讀取選配的單一代班年曆管理密碼；未設定時回傳 None。"""
    pwd = _read_secret(secrets, "SCHEDULE_ADMIN_PASSWORD")
    return pwd or None


def _build_github_contents_url(cfg: GitHubConfig, include_ref: bool = False) -> str:
    """組裝固定指向 api.github.com 的安全 URL（防止 SSRF）。"""
    encoded_path = "/".join(quote(seg, safe="") for seg in cfg.file_path.split("/"))
    url = f"{GITHUB_API_BASE}/repos/{cfg.repo}/contents/{encoded_path}"
    if include_ref:
        url += f"?ref={quote(cfg.branch, safe='')}"
    return url


def _github_headers(token: str) -> dict[str, str]:
    return {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
        "User-Agent": "ekg-report-excel-streamlit",
        "Content-Type": "application/json",
    }


def _resolve_local_file(base_dir: Path, rel_path: str = DEFAULT_SCHEDULE_REL_PATH) -> Path:
    """解析本機儲存檔案路徑並驗證其嚴格位於專案目錄內（防 Path Traversal）。"""
    safe_rel = validate_schedule_rel_path(rel_path)
    root = base_dir.resolve()
    target = (root / safe_rel).resolve()
    try:
        target.relative_to(root)
    except ValueError as exc:
        raise ScheduleStoreError("本機年曆路徑超出專案允許範圍") from exc
    return target


def load_schedule(
    secrets: Mapping[str, Any] | None = None,
    local_base_dir: Path | None = None,
) -> ScheduleLoadResult:
    """載入代班年曆與異動紀錄：優先使用 GitHub 雲端儲存，未設定時退回本機 JSON。"""
    try:
        cfg = load_github_config(secrets)
    except ValueError as exc:
        raise ScheduleStoreError(f"GitHub Secrets 設定格式有誤：{exc}") from exc

    if cfg is not None:
        return _load_from_github(cfg)

    base_dir = local_base_dir or Path(__file__).resolve().parent
    return _load_from_local(base_dir)


def save_schedule(
    substitutes: Mapping[str, SubstituteDoctor],
    *,
    secrets: Mapping[str, Any] | None = None,
    expected_sha: str | None = None,
    commit_message: str = "Update substitute doctor schedule",
    local_base_dir: Path | None = None,
    history: Iterable[HistoryEntry] | None = None,
    new_history_entry: HistoryEntry | None = None,
) -> ScheduleLoadResult:
    """永久保存代班年曆與異動紀錄：優先寫入 GitHub Repo，未設定時寫入本機 JSON。"""
    validated = validate_substitutes_map(substitutes)
    merged_history = validate_history_list(list(history) if history else [])
    if new_history_entry is not None:
        merged_history = [new_history_entry, *merged_history][:MAX_HISTORY_ENTRIES]

    try:
        cfg = load_github_config(secrets)
    except ValueError as exc:
        raise ScheduleStoreError(f"GitHub Secrets 設定格式有誤：{exc}") from exc

    if cfg is not None:
        return _save_to_github(
            cfg,
            validated,
            expected_sha=expected_sha,
            commit_message=commit_message,
            history=merged_history,
        )

    base_dir = local_base_dir or Path(__file__).resolve().parent
    return _save_to_local(base_dir, validated, history=merged_history)


def _load_from_github(cfg: GitHubConfig) -> ScheduleLoadResult:
    url = _build_github_contents_url(cfg, include_ref=True)
    req = Request(url, headers=_github_headers(cfg.token), method="GET")
    try:
        with urlopen(req, timeout=REQUEST_TIMEOUT_SECONDS) as resp:
            raw_bytes = resp.read(MAX_REMOTE_BYTES + 1)
            if len(raw_bytes) > MAX_REMOTE_BYTES:
                raise ScheduleStoreError("雲端年曆檔案過大，已拒絕載入")
            payload = json.loads(raw_bytes.decode("utf-8"))
    except HTTPError as exc:
        if exc.code == 404:
            return ScheduleLoadResult(
                substitutes={},
                sha=None,
                backend="github",
                target_label=f"{cfg.repo} ({cfg.branch}:{cfg.file_path})",
                updated_at="",
                history=(),
            )
        if exc.code in {401, 403}:
            raise ScheduleStoreError("GitHub 權限驗證失敗，請檢查 Secrets 中的 GITHUB_TOKEN 權限與有效期限。") from None
        raise ScheduleStoreError(f"無法從 GitHub 讀取年曆資料（HTTP {exc.code}）。") from None
    except URLError:
        raise ScheduleStoreError("連線至 GitHub 失敗，請稍後再試或檢查網路狀態。") from None
    except json.JSONDecodeError:
        raise ScheduleStoreError("GitHub 回傳的回應格式無法解析。") from None

    encoded_content = payload.get("content", "")
    sha = payload.get("sha")
    if not encoded_content:
        return ScheduleLoadResult(
            substitutes={},
            sha=str(sha) if sha else None,
            backend="github",
            target_label=f"{cfg.repo} ({cfg.branch}:{cfg.file_path})",
            updated_at="",
            history=(),
        )

    try:
        decoded_text = base64.b64decode(encoded_content).decode("utf-8")
        substitutes, updated_at, history = parse_schedule_json(decoded_text)
    except Exception as exc:
        raise ScheduleStoreError(f"雲端年曆內容格式無效：{exc}") from None

    return ScheduleLoadResult(
        substitutes=substitutes,
        sha=str(sha) if sha else None,
        backend="github",
        target_label=f"{cfg.repo} ({cfg.branch}:{cfg.file_path})",
        updated_at=updated_at,
        history=tuple(history),
    )


def _save_to_github(
    cfg: GitHubConfig,
    substitutes: Mapping[str, SubstituteDoctor],
    *,
    expected_sha: str | None,
    commit_message: str,
    history: list[HistoryEntry],
) -> ScheduleLoadResult:
    now_iso = datetime.now(TAIPEI_TZ).isoformat(timespec="seconds")
    json_text = serialize_schedule_json(substitutes, updated_at=now_iso, history=history)
    encoded_b64 = base64.b64encode(json_text.encode("utf-8")).decode("ascii")

    safe_commit_msg = re.sub(r"[\x00-\x1f\x7f]", " ", commit_message).strip()[:120]
    if not safe_commit_msg:
        safe_commit_msg = "Update substitute doctor schedule"

    body: dict[str, Any] = {
        "message": safe_commit_msg,
        "content": encoded_b64,
        "branch": cfg.branch,
    }
    if expected_sha:
        body["sha"] = expected_sha

    url = _build_github_contents_url(cfg, include_ref=False)
    req = Request(
        url,
        data=json.dumps(body).encode("utf-8"),
        headers=_github_headers(cfg.token),
        method="PUT",
    )

    try:
        with urlopen(req, timeout=REQUEST_TIMEOUT_SECONDS) as resp:
            raw_bytes = resp.read(MAX_REMOTE_BYTES + 1)
            payload = json.loads(raw_bytes.decode("utf-8"))
    except HTTPError as exc:
        if exc.code in {409, 422}:
            raise ScheduleConflictError(
                "雲端年曆已被其他同仁更新，請先點選「🔄 同步」載入最新版本後再儲存。"
            ) from None
        if exc.code in {401, 403}:
            raise ScheduleStoreError(
                "GitHub 寫入權限不足，請確認 GITHUB_TOKEN 具備該 Repo 的 Contents Read & Write 權限。"
            ) from None
        raise ScheduleStoreError(f"儲存至 GitHub 失敗（HTTP {exc.code}）。") from None
    except URLError:
        raise ScheduleStoreError("連線至 GitHub 失敗，未能儲存代班年曆，請稍後再試。") from None
    except json.JSONDecodeError:
        raise ScheduleStoreError("GitHub 寫入回應格式異常。") from None

    new_sha = payload.get("content", {}).get("sha")
    return ScheduleLoadResult(
        substitutes=dict(substitutes),
        sha=str(new_sha) if new_sha else expected_sha,
        backend="github",
        target_label=f"{cfg.repo} ({cfg.branch}:{cfg.file_path})",
        updated_at=now_iso,
        history=tuple(history),
    )


def _load_from_local(base_dir: Path) -> ScheduleLoadResult:
    target = _resolve_local_file(base_dir)
    if not target.exists():
        return ScheduleLoadResult(
            substitutes={},
            sha=None,
            backend="local",
            target_label=DEFAULT_SCHEDULE_REL_PATH,
            updated_at="",
            history=(),
        )

    try:
        raw_text = target.read_text(encoding="utf-8")
        substitutes, updated_at, history = parse_schedule_json(raw_text)
    except Exception as exc:
        raise ScheduleStoreError(f"本機年曆檔案讀取失敗：{exc}") from None

    return ScheduleLoadResult(
        substitutes=substitutes,
        sha=None,
        backend="local",
        target_label=DEFAULT_SCHEDULE_REL_PATH,
        updated_at=updated_at,
        history=tuple(history),
    )


def _save_to_local(
    base_dir: Path,
    substitutes: Mapping[str, SubstituteDoctor],
    *,
    history: list[HistoryEntry],
) -> ScheduleLoadResult:
    target = _resolve_local_file(base_dir)
    target.parent.mkdir(parents=True, exist_ok=True)

    now_iso = datetime.now(TAIPEI_TZ).isoformat(timespec="seconds")
    json_text = serialize_schedule_json(substitutes, updated_at=now_iso, history=history)

    # 原子性寫入，避免中斷造成檔案損毀
    fd, tmp_name = tempfile.mkstemp(prefix=".sub_sched_", suffix=".tmp", dir=str(target.parent))
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as tmp_file:
            tmp_file.write(json_text)
        os.replace(tmp_name, target)
    except Exception as exc:
        if os.path.exists(tmp_name):
            os.unlink(tmp_name)
        raise ScheduleStoreError(f"本機年曆寫入失敗：{exc}") from None

    return ScheduleLoadResult(
        substitutes=dict(substitutes),
        sha=None,
        backend="local",
        target_label=DEFAULT_SCHEDULE_REL_PATH,
        updated_at=now_iso,
        history=tuple(history),
    )
