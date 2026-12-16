"""Cloud Explorer 사용자 이름 인증(당일 1회 세션) 및 관리자 전용 암호화 접속 로그 모듈."""
from __future__ import annotations

import base64
from datetime import datetime
import hashlib
import hmac
import json
import os
import socket
import tempfile
from typing import Optional

from cryptography.fernet import Fernet, InvalidToken

DEFAULT_ALLOWED_USERS: tuple[str, ...] = ("신보성", "이재능", "남봉현", "남달우", "박진우", "김종헌", "나종성")
ADMIN_USERS: tuple[str, ...] = ("신보성", "남봉현")
ADMIN_USER: str = "신보성"

_APP_DATA_DIR_NAME = "CloudExplorer"
_SESSION_FILE_NAME = "auth_session.json"
_AUDIT_LOG_FILE_NAME = "access_audit.log.enc"
_USERS_FILE_NAME = "allowed_users.enc"

# 내부 서명 및 Fernet 암호화 키 유도 시드 (로그/세션 변조 방지)
_INTERNAL_SEED = b"ROC_CloudExplorer_v1_AuditKey_2026_ShinBosung_AdminOnly"


def _get_data_dir() -> str:
    base = os.environ.get("LOCALAPPDATA") or tempfile.gettempdir()
    path = os.path.join(base, _APP_DATA_DIR_NAME)
    os.makedirs(path, exist_ok=True)
    return path


def get_session_path() -> str:
    return os.path.join(_get_data_dir(), _SESSION_FILE_NAME)


def get_audit_log_path() -> str:
    return os.path.join(_get_data_dir(), _AUDIT_LOG_FILE_NAME)


def get_users_file_path() -> str:
    return os.path.join(_get_data_dir(), _USERS_FILE_NAME)


def _get_fernet() -> Fernet:
    digest = hashlib.sha256(_INTERNAL_SEED).digest()
    return Fernet(base64.urlsafe_b64encode(digest))


def _sign_session(user: str, date_str: str) -> str:
    msg = f"{user}|{date_str}|{socket.gethostname()}".encode("utf-8")
    return hmac.new(_INTERNAL_SEED, msg, hashlib.sha256).hexdigest()


def normalize_name(name: str) -> str:
    return (name or "").strip()


def _save_users_encrypted(users: list[str]) -> None:
    cleaned: list[str] = list(ADMIN_USERS)
    for u in users:
        nu = normalize_name(u)
        if nu and nu not in cleaned:
            cleaned.append(nu)
    raw = json.dumps({"users": cleaned}, ensure_ascii=False).encode("utf-8")
    token = _get_fernet().encrypt(raw).decode("ascii")
    path = get_users_file_path()
    tmp_path = f"{path}.tmp"
    with open(tmp_path, "w", encoding="utf-8") as fh:
        fh.write(token)
    os.replace(tmp_path, path)


def get_allowed_users() -> list[str]:
    """암호화된 승인 사용자 목록을 반환한다. 파일이 없거나 손상되면 기본 목록으로 초기화한다."""
    path = get_users_file_path()
    if not os.path.isfile(path):
        try:
            _save_users_encrypted(list(DEFAULT_ALLOWED_USERS))
        except Exception:
            pass
        return list(DEFAULT_ALLOWED_USERS)
    try:
        with open(path, "r", encoding="utf-8") as fh:
            token = fh.read().strip()
        raw = _get_fernet().decrypt(token.encode("ascii"))
        obj = json.loads(raw.decode("utf-8"))
        users = obj.get("users") if isinstance(obj, dict) else None
        if not isinstance(users, list):
            return list(DEFAULT_ALLOWED_USERS)
        cleaned: list[str] = list(ADMIN_USERS)
        for u in users:
            nu = normalize_name(str(u))
            if nu and nu not in cleaned:
                cleaned.append(nu)
        return cleaned
    except Exception:
        return list(DEFAULT_ALLOWED_USERS)


def add_allowed_user_for_admin(requester: str, new_user: str) -> list[str]:
    """관리자(신보성·남봉현) 권한으로 승인 사용자를 추가하고 암호화 저장한다."""
    if not is_admin_user(requester):
        raise PermissionError(f"접근 거부: 사용자 관리는 관리자({', '.join(ADMIN_USERS)})만 가능합니다.")
    clean = normalize_name(new_user)
    if not clean:
        raise ValueError("추가할 사용자 이름을 입력해 주세요.")
    users = get_allowed_users()
    if clean in users:
        raise ValueError(f"'{clean}'은(는) 이미 등록된 사용자입니다.")
    users.append(clean)
    _save_users_encrypted(users)
    append_audit_log(requester, "사용자 추가", f"승인 사용자 등록: {clean}")
    return get_allowed_users()


def remove_allowed_user_for_admin(requester: str, target_user: str) -> list[str]:
    """관리자(신보성·남봉현) 권한으로 승인 사용자를 삭제하고 암호화 저장한다 (관리자 계정은 삭제 불가)."""
    if not is_admin_user(requester):
        raise PermissionError(f"접근 거부: 사용자 관리는 관리자({', '.join(ADMIN_USERS)})만 가능합니다.")
    clean = normalize_name(target_user)
    if is_admin_user(clean):
        raise ValueError(f"관리자({clean})는 삭제할 수 없습니다.")
    users = get_allowed_users()
    if clean not in users:
        raise ValueError(f"'{clean}'은(는) 등록된 사용자가 아닙니다.")
    users = [u for u in users if u != clean]
    _save_users_encrypted(users)
    append_audit_log(requester, "사용자 삭제", f"승인 사용자 해제: {clean}")
    return get_allowed_users()


def is_allowed_user(name: str) -> bool:
    return normalize_name(name) in get_allowed_users()


def is_admin_user(name: str) -> bool:
    return normalize_name(name) in ADMIN_USERS


def today_str() -> str:
    return datetime.now().strftime("%Y-%m-%d")


def load_today_session() -> Optional[str]:
    """당일(YYYY-MM-DD)에 유효하게 인증된 사용자 이름을 반환한다. 없거나 만료/변조 시 None."""
    path = get_session_path()
    if not os.path.isfile(path):
        return None
    try:
        with open(path, "r", encoding="utf-8") as fh:
            data = json.load(fh)
        user = normalize_name(str(data.get("user") or ""))
        date_val = str(data.get("date") or "").strip()
        sig = str(data.get("sig") or "").strip()
        if not is_allowed_user(user):
            return None
        if date_val != today_str():
            return None
        expected_sig = _sign_session(user, date_val)
        if not hmac.compare_digest(sig, expected_sig):
            return None
        return user
    except Exception:
        return None


def save_today_session(user: str) -> None:
    """당일(YYYY-MM-DD) 인증 세션을 서명하여 저장한다."""
    clean_user = normalize_name(user)
    if not is_allowed_user(clean_user):
        raise ValueError(f"허용되지 않은 사용자: {clean_user}")
    date_val = today_str()
    payload = {
        "user": clean_user,
        "date": date_val,
        "sig": _sign_session(clean_user, date_val),
    }
    path = get_session_path()
    tmp_path = f"{path}.tmp"
    with open(tmp_path, "w", encoding="utf-8") as fh:
        json.dump(payload, fh, ensure_ascii=False, indent=2)
    os.replace(tmp_path, path)


def clear_session() -> None:
    """저장된 당일 인증 세션을 삭제한다 (사용자 전환용)."""
    path = get_session_path()
    try:
        if os.path.isfile(path):
            os.remove(path)
    except OSError:
        pass


def append_audit_log(user: str, action: str, detail: str = "") -> None:
    """접속 및 주요 작업 이력을 Fernet으로 암호화해 로그 파일에 한 줄 추가한다."""
    record = {
        "ts": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "user": normalize_name(user) or "(미입력)",
        "host": socket.gethostname(),
        "action": (action or "").strip(),
        "detail": (detail or "").strip(),
    }
    try:
        raw = json.dumps(record, ensure_ascii=False).encode("utf-8")
        token = _get_fernet().encrypt(raw).decode("ascii")
        path = get_audit_log_path()
        with open(path, "a", encoding="utf-8") as fh:
            fh.write(token + "\n")
    except Exception:
        pass


def read_audit_logs_for_admin(requester: str) -> list[dict]:
    """관리자(신보성·남봉현) 권한을 확인한 뒤 암호화된 접속 로그를 복호화해 반환한다."""
    if not is_admin_user(requester):
        raise PermissionError(f"접근 거부: 로그 파일은 관리자({', '.join(ADMIN_USERS)})만 열람할 수 있습니다.")

    path = get_audit_log_path()
    if not os.path.isfile(path):
        return []

    fernet = _get_fernet()
    records: list[dict] = []
    with open(path, "r", encoding="utf-8") as fh:
        for line in fh:
            token = line.strip()
            if not token:
                continue
            try:
                raw = fernet.decrypt(token.encode("ascii"))
                obj = json.loads(raw.decode("utf-8"))
                if isinstance(obj, dict):
                    records.append(obj)
            except (InvalidToken, ValueError, TypeError):
                continue
    return records
