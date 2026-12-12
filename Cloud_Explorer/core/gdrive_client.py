"""Google Drive API v3 HTTP/2 멀티스트림 고속 클라이언트 (OAuth 2.0 5TB 표준 + 서비스 계정 폴백)."""
from __future__ import annotations

from collections import deque
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
import glob
import io
import json
import mimetypes
import os
import random
import shutil
import ssl
import sys
import tempfile
import threading
import time
from typing import Callable, Optional
import uuid

import httpx

from core.archive_utils import create_fast_zip, extract_zip_safe
from core.workers import TaskCancelledError

APP_CACHE_NAME = "CloudExplorer"
FOLDER_MIME = "application/vnd.google-apps.folder"
SCOPES = ["https://www.googleapis.com/auth/drive"]

# HTTP/2 고속 전송 튜닝 상수
SMALL_FILE_THRESHOLD = 5 * 1024 * 1024       # 5MB 미만: 단일 HTTP/2 Multipart 요청
UPLOAD_CHUNK_SIZE = 32 * 1024 * 1024         # 5MB 이상: 32MB 청크 Resumable 업로드
MULTISTREAM_DL_THRESHOLD = 16 * 1024 * 1024  # 16MB 이상 단일 파일: 6조각 멀티스트림 병렬 다운로드
MULTISTREAM_PARTS = 6
MAX_UPLOAD_WORKERS = 10                      # HTTP/2 멀티플렉싱 병렬 업로드 수
MAX_FOLDER_WORKERS = 8                       # 병렬 폴더 생성 수
MAX_DOWNLOAD_WORKERS = 6                     # 병렬 다중 파일 다운로드 수

DRIVE_FILES_URL = "https://www.googleapis.com/drive/v3/files"
DRIVE_UPLOAD_URL = "https://www.googleapis.com/upload/drive/v3/files"

# Google Workspace 문서(Docs/Sheets/Slides 등) 내보내기 매핑
GOOGLE_EXPORT_MAP: dict[str, tuple[str, str]] = {
    "application/vnd.google-apps.document": (
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        ".docx",
    ),
    "application/vnd.google-apps.spreadsheet": (
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        ".xlsx",
    ),
    "application/vnd.google-apps.presentation": (
        "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        ".pptx",
    ),
    "application/vnd.google-apps.drawing": ("application/pdf", ".pdf"),
}


class _SpeedMeter:
    """최근 3초 슬라이딩 윈도우 기반으로 실제 순간 속도(MB/s 및 개/초)를 측정한다."""

    def __init__(self, window_sec: float = 3.0):
        self._window = window_sec
        self._samples: deque[tuple[float, int, int]] = deque()
        self._start = time.monotonic()

    def add(self, bytes_delta: int = 0, files_delta: int = 0) -> None:
        now = time.monotonic()
        self._samples.append((now, bytes_delta, files_delta))
        cutoff = now - self._window
        while self._samples and self._samples[0][0] < cutoff:
            self._samples.popleft()

    def current_rates(self) -> tuple[float, float]:
        """(최근 3초 MB/s, 최근 3초 파일/초) 반환."""
        now = time.monotonic()
        cutoff = now - self._window
        while self._samples and self._samples[0][0] < cutoff:
            self._samples.popleft()
        if not self._samples:
            return 0.0, 0.0
        span = max(0.25, min(self._window, now - self._start))
        b_sum = sum(s[1] for s in self._samples)
        f_sum = sum(s[2] for s in self._samples)
        return (b_sum / (1024 * 1024)) / span, f_sum / span


def format_size(size_bytes: int) -> str:
    """바이트 크기를 읽기 쉬운 문자열로 변환한다."""
    if size_bytes < 0:
        return "-"
    if size_bytes < 1024:
        return f"{size_bytes} B"
    if size_bytes < 1024 * 1024:
        return f"{size_bytes / 1024:.1f} KB"
    if size_bytes < 1024 * 1024 * 1024:
        return f"{size_bytes / (1024 * 1024):.2f} MB"
    if size_bytes < 1024 * 1024 * 1024 * 1024:
        return f"{size_bytes / (1024 * 1024 * 1024):.2f} GB"
    return f"{size_bytes / (1024 * 1024 * 1024 * 1024):.2f} TB"


def sanitize_filename(name: str) -> str:
    """Windows 파일명으로 사용할 수 없는 문자를 안전하게 치환한다."""
    invalid = '<>:"/\\|?*'
    cleaned = "".join("_" if ch in invalid else ch for ch in name).strip()
    return cleaned or "unnamed"


def is_dir_writable(dir_path: str) -> bool:
    """Windows ACL/UAC를 포함해 실제로 해당 폴더에 파일을 쓸 수 있는지 정확히 검사한다."""
    if not dir_path or not os.path.isdir(dir_path):
        return False
    probe = os.path.join(dir_path, f".~ce_write_probe_{os.getpid()}")
    try:
        with open(probe, "wb") as fh:
            fh.write(b"")
        return True
    except OSError:
        return False
    finally:
        try:
            if os.path.exists(probe):
                os.remove(probe)
        except OSError:
            pass


def _is_retryable_status(status_code: int, body_text: str = "") -> bool:
    if status_code in (408, 429, 500, 502, 503, 504):
        return True
    if status_code == 403:
        low = body_text.lower()
        if any(k in low for k in ("ratelimit", "userratelimit", "quota", "backend", "limitexceeded")):
            return True
    return False


def _is_retryable_http_error(exc: Exception) -> bool:
    from googleapiclient.errors import HttpError

    if not isinstance(exc, HttpError):
        return False
    status = getattr(exc.resp, "status", None)
    return _is_retryable_status(int(status or 0), str(exc))


@dataclass
class DriveEntry:
    id: str
    name: str
    mime_type: str
    size_bytes: int = 0
    modified_time: str = ""

    @property
    def is_folder(self) -> bool:
        return self.mime_type == FOLDER_MIME

    @property
    def is_google_doc(self) -> bool:
        return self.mime_type in GOOGLE_EXPORT_MAP

    @property
    def is_zip(self) -> bool:
        return (not self.is_folder) and self.name.lower().endswith(".zip")

    @property
    def size_text(self) -> str:
        if self.is_folder:
            return "-"
        if self.is_google_doc and self.size_bytes == 0:
            return "Google 문서"
        return format_size(self.size_bytes)

    @property
    def kind_text(self) -> str:
        if self.is_folder:
            return "폴더"
        if self.mime_type == "application/vnd.google-apps.document":
            return "Google 문서"
        if self.mime_type == "application/vnd.google-apps.spreadsheet":
            return "Google 시트"
        if self.mime_type == "application/vnd.google-apps.presentation":
            return "Google 슬라이드"
        ext = os.path.splitext(self.name)[1].upper().lstrip(".")
        return f"{ext} 파일" if ext else "파일"


def _search_dirs() -> list[str]:
    dirs: list[str] = []
    if getattr(sys, "frozen", False):
        dirs.append(os.path.dirname(os.path.abspath(sys.executable)))
    dirs.append(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    dirs.append(os.getcwd())
    unique: list[str] = []
    for d in dirs:
        if d and d not in unique:
            unique.append(d)
    return unique


def find_default_key_path() -> Optional[str]:
    for d in _search_dirs():
        p = os.path.join(d, "gdrive_key.json")
        if os.path.isfile(p):
            return p
    return None


def find_oauth_client_path() -> Optional[str]:
    for d in _search_dirs():
        p = os.path.join(d, "gdrive_oauth.json")
        if os.path.isfile(p):
            return p
        matches = sorted(glob.glob(os.path.join(d, "client_secret_*.json")))
        if matches:
            return matches[0]
    return None


def get_token_path() -> str:
    for d in _search_dirs():
        p = os.path.join(d, "gdrive_token.json")
        if os.path.isfile(p):
            return p
    return os.path.join(_search_dirs()[0], "gdrive_token.json")


def get_cache_dir() -> str:
    base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    cache_dir = os.path.join(base, APP_CACHE_NAME, "gdrive_cache")
    os.makedirs(cache_dir, exist_ok=True)
    return cache_dir


class GoogleDriveClient:
    """Google Drive v3 HTTP/2 멀티스트림 고속 클라이언트."""

    def __init__(self, key_path: Optional[str] = None):
        self.auth_mode: str = "unknown"
        self._tls = threading.local()
        self._cred_lock = threading.Lock()
        self._creds = None

        creds = self._load_oauth_credentials()
        if creds is not None:
            self.auth_mode = "oauth"
            self._creds = creds
        else:
            sa_path = key_path or find_default_key_path()
            if sa_path and os.path.isfile(sa_path):
                from google.oauth2.service_account import Credentials as SaCredentials

                self._creds = SaCredentials.from_service_account_file(sa_path, scopes=SCOPES)
                self.auth_mode = "service_account"
            else:
                raise FileNotFoundError(
                    "구글 드라이브 인증 파일(gdrive_token.json 또는 gdrive_oauth.json)을 찾을 수 없습니다.\n"
                    "프로그램과 같은 폴더에 인증 파일을 넣어 주세요."
                )

        # 스레드별 독립 HTTP/2 클라이언트 보관용 (Windows Winsock WinError 10035 소켓 경합 원천 차단)
        self._http_clients_lock = threading.Lock()
        self._http_clients: list[httpx.Client] = []

    @property
    def _http(self) -> httpx.Client:
        """스레드마다 독립된 httpx.Client(HTTP/2)를 반환해 Windows 멀티스레드 소켓 경합(WinError 10035)을 방지한다."""
        client = getattr(self._tls, "http", None)
        if client is None or client.is_closed:
            client = httpx.Client(
                http2=True,
                timeout=httpx.Timeout(120.0, connect=30.0),
                limits=httpx.Limits(max_connections=8, max_keepalive_connections=4),
                follow_redirects=False,
            )
            self._tls.http = client
            with self._http_clients_lock:
                self._http_clients.append(client)
        return client

    def _get_bearer_token(self) -> str:
        """스레드 안전하게 유효한 OAuth/서비스 계정 Access Token을 반환한다."""
        with self._cred_lock:
            if not self._creds.valid or not self._creds.token:
                from google.auth.transport.requests import Request

                self._creds.refresh(Request())
                if self.auth_mode == "oauth":
                    token_path = get_token_path()
                    try:
                        with open(token_path, "w", encoding="utf-8") as f:
                            f.write(self._creds.to_json())
                    except OSError:
                        pass
            return str(self._creds.token)

    def _auth_headers(self, extra: Optional[dict[str, str]] = None) -> dict[str, str]:
        headers = {"Authorization": f"Bearer {self._get_bearer_token()}"}
        if extra:
            headers.update(extra)
        return headers

    @property
    def _service(self):
        """메타데이터 API(검색/목록/Google 문서 내보내기)용 스레드별 독립 서비스."""
        svc = getattr(self._tls, "service", None)
        if svc is None:
            import google_auth_httplib2
            import httplib2
            from googleapiclient.discovery import build

            http = httplib2.Http(timeout=120)
            if hasattr(http, "redirect_codes"):
                http.redirect_codes = set(http.redirect_codes) - {308}
            authed_http = google_auth_httplib2.AuthorizedHttp(self._creds, http=http)
            svc = build("drive", "v3", http=authed_http, cache_discovery=False)
            self._tls.service = svc
        return svc

    def _reset_thread_service(self) -> None:
        self._tls.service = None
        client = getattr(self._tls, "http", None)
        if client is not None:
            try:
                client.close()
            except Exception:
                pass
            self._tls.http = None

    def _call_with_retry(self, fn: Callable[[], object], max_attempts: int = 5):
        """SSL/네트워크 일시 끊김 및 Google Rate Limit(403/429/5xx)을 지수 백오프로 자동 재시도한다."""
        last_exc: Optional[Exception] = None
        for attempt in range(max_attempts):
            try:
                return fn()
            except TaskCancelledError:
                raise
            except (
                ssl.SSLError,
                ConnectionResetError,
                BrokenPipeError,
                TimeoutError,
                httpx.TransportError,
                OSError,
            ) as exc:
                last_exc = exc
                self._reset_thread_service()
                if attempt + 1 >= max_attempts:
                    raise
                time.sleep(min(8.0, 0.4 * (2**attempt)) + random.uniform(0.0, 0.3))
            except Exception as exc:
                if _is_retryable_http_error(exc) and attempt + 1 < max_attempts:
                    last_exc = exc
                    time.sleep(min(10.0, 0.6 * (2**attempt)) + random.uniform(0.0, 0.4))
                    continue
                raise
        assert last_exc is not None
        raise last_exc

    @staticmethod
    def _load_oauth_credentials():
        from google.auth.transport.requests import Request
        from google.oauth2.credentials import Credentials as UserCredentials

        token_path = get_token_path()
        oauth_path = find_oauth_client_path()
        creds = None

        if os.path.isfile(token_path):
            try:
                creds = UserCredentials.from_authorized_user_file(token_path, SCOPES)
            except Exception:
                creds = None

        if creds and creds.valid:
            return creds

        if creds and creds.expired and creds.refresh_token:
            try:
                creds.refresh(Request())
                with open(token_path, "w", encoding="utf-8") as f:
                    f.write(creds.to_json())
                return creds
            except Exception:
                creds = None

        if oauth_path and os.path.isfile(oauth_path):
            from google_auth_oauthlib.flow import InstalledAppFlow

            flow = InstalledAppFlow.from_client_secrets_file(oauth_path, SCOPES)
            creds = flow.run_local_server(port=0)
            with open(token_path, "w", encoding="utf-8") as f:
                f.write(creds.to_json())
            return creds

        return None

    # ---------------- 메타데이터 조회/관리 ----------------
    def get_account_info(self) -> dict[str, object]:
        res = self._call_with_retry(
            lambda: self._service.about()
            .get(fields="user(emailAddress,displayName),storageQuota(limit,usage)")
            .execute()
        )
        user = res.get("user", {})
        quota = res.get("storageQuota", {})
        return {
            "email": user.get("emailAddress", ""),
            "name": user.get("displayName", ""),
            "usage": int(quota.get("usage", 0) or 0),
            "limit": int(quota.get("limit", 0) or 0),
        }

    def list_shared_roots(self) -> list[DriveEntry]:
        if self.auth_mode == "oauth":
            return self.list_folder("root")

        res = self._call_with_retry(
            lambda: self._service.files()
            .list(
                q=f"mimeType = '{FOLDER_MIME}' and trashed = false and sharedWithMe = true",
                fields="files(id, name, mimeType, modifiedTime)",
                orderBy="name",
                pageSize=100,
                supportsAllDrives=True,
                includeItemsFromAllDrives=True,
            )
            .execute()
        )
        return [
            DriveEntry(
                id=f["id"],
                name=f["name"],
                mime_type=f["mimeType"],
                size_bytes=0,
                modified_time=f.get("modifiedTime", "")[:16].replace("T", " "),
            )
            for f in res.get("files", [])
        ]

    def list_folder(self, folder_id: str) -> list[DriveEntry]:
        entries: list[DriveEntry] = []
        page_token: Optional[str] = None
        while True:
            tok = page_token
            res = self._call_with_retry(
                lambda pt=tok: self._service.files()
                .list(
                    q=f"'{folder_id}' in parents and trashed = false",
                    fields="nextPageToken, files(id, name, mimeType, size, modifiedTime)",
                    orderBy="folder,name",
                    pageSize=500,
                    pageToken=pt,
                    supportsAllDrives=True,
                    includeItemsFromAllDrives=True,
                )
                .execute()
            )
            for f in res.get("files", []):
                entries.append(
                    DriveEntry(
                        id=f["id"],
                        name=f["name"],
                        mime_type=f["mimeType"],
                        size_bytes=int(f.get("size", 0) or 0),
                        modified_time=f.get("modifiedTime", "")[:16].replace("T", " "),
                    )
                )
            page_token = res.get("nextPageToken")
            if not page_token:
                break
        entries.sort(key=lambda e: (not e.is_folder, e.name.lower()))
        return entries

    def _list_folder_children_map(self, folder_id: str) -> tuple[dict[str, str], dict[str, str]]:
        folders: dict[str, str] = {}
        files: dict[str, str] = {}
        page_token: Optional[str] = None
        while True:
            tok = page_token
            res = self._call_with_retry(
                lambda pt=tok: self._service.files()
                .list(
                    q=f"'{folder_id}' in parents and trashed = false",
                    fields="nextPageToken, files(id, name, mimeType)",
                    pageSize=1000,
                    pageToken=pt,
                    supportsAllDrives=True,
                    includeItemsFromAllDrives=True,
                )
                .execute()
            )
            for f in res.get("files", []):
                if f["mimeType"] == FOLDER_MIME:
                    folders[f["name"]] = f["id"]
                else:
                    files[f["name"]] = f["id"]
            page_token = res.get("nextPageToken")
            if not page_token:
                break
        return folders, files

    def search_files(self, keyword: str) -> list[DriveEntry]:
        escaped = keyword.replace("\\", "\\\\").replace("'", "\\'")
        res = self._call_with_retry(
            lambda: self._service.files()
            .list(
                q=f"name contains '{escaped}' and trashed = false",
                fields="files(id, name, mimeType, size, modifiedTime)",
                orderBy="folder,name",
                pageSize=200,
                supportsAllDrives=True,
                includeItemsFromAllDrives=True,
            )
            .execute()
        )
        entries = [
            DriveEntry(
                id=f["id"],
                name=f["name"],
                mime_type=f["mimeType"],
                size_bytes=int(f.get("size", 0) or 0),
                modified_time=f.get("modifiedTime", "")[:16].replace("T", " "),
            )
            for f in res.get("files", [])
        ]
        entries.sort(key=lambda e: (not e.is_folder, e.name.lower()))
        return entries

    def _create_folder_raw(self, name: str, parent_id: str) -> str:
        """HTTP/2로 폴더를 초고속 생성한다."""
        payload = {"name": name, "mimeType": FOLDER_MIME, "parents": [parent_id]}

        def _req() -> str:
            resp = self._http.post(
                f"{DRIVE_FILES_URL}?supportsAllDrives=true&fields=id",
                headers=self._auth_headers({"Content-Type": "application/json; charset=UTF-8"}),
                json=payload,
            )
            if _is_retryable_status(resp.status_code, resp.text):
                raise ConnectionResetError(f"HTTP {resp.status_code}: {resp.text[:200]}")
            if resp.status_code >= 400:
                raise RuntimeError(f"폴더 생성 실패 (HTTP {resp.status_code}): {resp.text[:300]}")
            return resp.json()["id"]

        return self._call_with_retry(_req, max_attempts=5)

    def create_folder(self, name: str, parent_id: str) -> str:
        escaped = name.replace("\\", "\\\\").replace("'", "\\'")
        existing = self._call_with_retry(
            lambda: self._service.files()
            .list(
                q=f"'{parent_id}' in parents and name = '{escaped}' and mimeType = '{FOLDER_MIME}' and trashed = false",
                fields="files(id)",
                pageSize=1,
                supportsAllDrives=True,
                includeItemsFromAllDrives=True,
            )
            .execute()
        ).get("files", [])
        if existing:
            return existing[0]["id"]
        return self._create_folder_raw(name, parent_id)

    def rename_entry(self, file_id: str, new_name: str) -> None:
        self._call_with_retry(
            lambda: self._service.files()
            .update(fileId=file_id, body={"name": new_name}, supportsAllDrives=True)
            .execute()
        )

    def trash_entries(self, entries: list[DriveEntry]) -> int:
        count = 0
        for e in entries:
            fid = e.id
            self._call_with_retry(
                lambda file_id=fid: self._service.files()
                .update(fileId=file_id, body={"trashed": True}, supportsAllDrives=True)
                .execute()
            )
            count += 1
        return count

    # ---------------- 다운로드 (HTTP/2 멀티스트림 직통 저장) ----------------
    def _export_filename(self, entry: DriveEntry) -> str:
        safe = sanitize_filename(entry.name)
        if entry.mime_type in GOOGLE_EXPORT_MAP:
            _, ext = GOOGLE_EXPORT_MAP[entry.mime_type]
            if not safe.lower().endswith(ext):
                safe += ext
        return safe

    def get_cached_path(self, entry: DriveEntry) -> Optional[str]:
        if entry.is_folder:
            return None
        safe_name = self._export_filename(entry)
        local_path = os.path.join(get_cache_dir(), f"{entry.id[:12]}_{safe_name}")
        if os.path.isfile(local_path):
            if entry.is_google_doc or entry.size_bytes <= 0 or os.path.getsize(local_path) == entry.size_bytes:
                return local_path
        return None

    def _download_range_chunk(
        self,
        url: str,
        start: int,
        end: int,
        out_path: str,
        bytes_cb: Optional[Callable[[int], None]] = None,
        cancel_event: Optional[threading.Event] = None,
    ) -> None:
        """대용량 파일의 한 구간(start~end)을 HTTP/2 스트리밍으로 받아 지정 오프셋에 기록한다."""

        def _fetch() -> None:
            pos = start
            headers = self._auth_headers({"Range": f"bytes={pos}-{end}"})
            with self._http.stream("GET", url, headers=headers) as resp:
                if _is_retryable_status(resp.status_code):
                    raise ConnectionResetError(f"HTTP {resp.status_code}")
                if resp.status_code not in (200, 206):
                    body = resp.read().decode("utf-8", errors="ignore")
                    raise RuntimeError(f"다운로드 실패 (HTTP {resp.status_code}): {body[:300]}")
                with open(out_path, "r+b") as fh:
                    fh.seek(pos)
                    for chunk in resp.iter_bytes(chunk_size=1024 * 1024):
                        if cancel_event and cancel_event.is_set():
                            raise TaskCancelledError()
                        if not chunk:
                            continue
                        fh.write(chunk)
                        pos += len(chunk)
                        if bytes_cb:
                            bytes_cb(len(chunk))

        self._call_with_retry(_fetch, max_attempts=5)

    def download_file_direct(
        self,
        entry: DriveEntry,
        target_path: str,
        progress_cb: Optional[Callable[[int, str], None]] = None,
        bytes_cb: Optional[Callable[[int], None]] = None,
        cancel_event: Optional[threading.Event] = None,
    ) -> str:
        """단일 파일을 C: 캐시를 거치지 않고 대상 경로(target_path)로 HTTP/2 고속 직통 다운로드한다.

        - 16MB 이상 일반 파일: 6조각 멀티스트림 병렬 Range 다운로드 (3~6배 고속)
        - 16MB 미만 일반 파일: HTTP/2 단일 스트림 직통 저장
        - Google 문서: export_media 변환 저장
        """
        if cancel_event and cancel_event.is_set():
            raise TaskCancelledError()

        os.makedirs(os.path.dirname(os.path.abspath(target_path)), exist_ok=True)
        final_target = target_path
        tmp_path = f"{final_target}.{threading.get_ident()}.cepart"

        # Google Workspace 문서(Docs/Sheets/Slides)는 export_media 사용
        if entry.mime_type in GOOGLE_EXPORT_MAP:
            export_mime, _ = GOOGLE_EXPORT_MAP[entry.mime_type]
            url = f"{DRIVE_FILES_URL}/{entry.id}/export?mimeType={export_mime}"
            meter = _SpeedMeter()
            downloaded = 0

            def _do_export() -> None:
                nonlocal downloaded
                downloaded = 0
                with self._http.stream("GET", url, headers=self._auth_headers()) as resp:
                    if _is_retryable_status(resp.status_code):
                        raise ConnectionResetError(f"HTTP {resp.status_code}")
                    if resp.status_code >= 400:
                        raise RuntimeError(f"Google 문서 내보내기 실패 (HTTP {resp.status_code})")
                    with open(tmp_path, "wb") as fh:
                        for chunk in resp.iter_bytes(chunk_size=512 * 1024):
                            if cancel_event and cancel_event.is_set():
                                raise TaskCancelledError()
                            if chunk:
                                fh.write(chunk)
                                n = len(chunk)
                                downloaded += n
                                meter.add(bytes_delta=n)
                                if bytes_cb:
                                    bytes_cb(n)
                                if progress_cb:
                                    spd, _ = meter.current_rates()
                                    progress_cb(50, f"문서 변환 다운로드 중: {entry.name} ({format_size(downloaded)} · {spd:.1f} MB/s)")

            try:
                self._call_with_retry(_do_export, max_attempts=4)
                final_target = self._safe_replace(tmp_path, final_target)
                if progress_cb:
                    progress_cb(100, f"다운로드 완료: {os.path.basename(final_target)}")
                return final_target
            except Exception:
                self._cleanup_file(tmp_path)
                raise

        url = f"{DRIVE_FILES_URL}/{entry.id}?alt=media&supportsAllDrives=true"
        total_size = entry.size_bytes

        # 16MB 이상 대용량 파일: 6조각 멀티스트림 병렬 다운로드!
        if total_size >= MULTISTREAM_DL_THRESHOLD:
            meter = _SpeedMeter()
            done_bytes = 0
            lock = threading.Lock()
            last_rep = 0.0

            def _on_part_bytes(delta: int) -> None:
                nonlocal done_bytes, last_rep
                if bytes_cb:
                    bytes_cb(delta)
                if progress_cb:
                    with lock:
                        done_bytes += delta
                        meter.add(bytes_delta=delta)
                        now = time.monotonic()
                        if now - last_rep >= 0.12 or done_bytes >= total_size:
                            last_rep = now
                            spd, _ = meter.current_rates()
                            pct = min(99 if done_bytes < total_size else 100, int((done_bytes / max(1, total_size)) * 100))
                            progress_cb(
                                pct,
                                f"다운로드 중 · {format_size(done_bytes)} / {format_size(total_size)} ({pct}%) · {spd:.1f} MB/s — {entry.name}",
                            )

            try:
                # 대상 파일 크기를 미리 할당 (Windows에서 랜덤 오프셋 병렬 쓰기 최적화)
                with open(tmp_path, "wb") as fh:
                    fh.truncate(total_size)

                part_size = (total_size + MULTISTREAM_PARTS - 1) // MULTISTREAM_PARTS
                ranges: list[tuple[int, int]] = []
                for i in range(MULTISTREAM_PARTS):
                    s = i * part_size
                    if s >= total_size:
                        break
                    e = min(total_size - 1, s + part_size - 1)
                    ranges.append((s, e))

                with ThreadPoolExecutor(max_workers=len(ranges)) as pool:
                    futs = [
                        pool.submit(
                            self._download_range_chunk,
                            url,
                            s,
                            e,
                            tmp_path,
                            _on_part_bytes,
                            cancel_event,
                        )
                        for s, e in ranges
                    ]
                    for fut in as_completed(futs):
                        fut.result()

                final_target = self._safe_replace(tmp_path, final_target)
                if progress_cb:
                    progress_cb(100, f"다운로드 완료: {os.path.basename(final_target)}")
                return final_target
            except Exception:
                self._cleanup_file(tmp_path)
                raise

        # 16MB 미만 소용량/중용량 파일: HTTP/2 단일 스트림 직통 저장
        meter = _SpeedMeter()

        def _do_single_dl() -> None:
            done_b = 0
            last_rep = 0.0
            with self._http.stream("GET", url, headers=self._auth_headers()) as resp:
                if _is_retryable_status(resp.status_code):
                    raise ConnectionResetError(f"HTTP {resp.status_code}")
                if resp.status_code >= 400:
                    body = resp.read().decode("utf-8", errors="ignore")
                    raise RuntimeError(f"다운로드 실패 (HTTP {resp.status_code}): {body[:300]}")
                with open(tmp_path, "wb") as fh:
                    for chunk in resp.iter_bytes(chunk_size=1024 * 1024):
                        if cancel_event and cancel_event.is_set():
                            raise TaskCancelledError()
                        if not chunk:
                            continue
                        fh.write(chunk)
                        n = len(chunk)
                        done_b += n
                        meter.add(bytes_delta=n)
                        if bytes_cb:
                            bytes_cb(n)
                        if progress_cb and total_size > 0:
                            now = time.monotonic()
                            if now - last_rep >= 0.12 or done_b >= total_size:
                                last_rep = now
                                spd, _ = meter.current_rates()
                                pct = min(100, int((done_b / max(1, total_size)) * 100))
                                progress_cb(
                                    pct,
                                    f"다운로드 중 · {format_size(done_b)} / {format_size(total_size)} ({pct}%) · {spd:.1f} MB/s — {entry.name}",
                                )

        try:
            self._call_with_retry(_do_single_dl, max_attempts=5)
            final_target = self._safe_replace(tmp_path, final_target)
            if progress_cb:
                progress_cb(100, f"다운로드 완료: {os.path.basename(final_target)}")
            return final_target
        except Exception:
            self._cleanup_file(tmp_path)
            raise

    @staticmethod
    def _cleanup_file(path: str) -> None:
        if os.path.isfile(path):
            try:
                os.remove(path)
            except OSError:
                pass

    @staticmethod
    def _safe_replace(tmp_path: str, target_path: str) -> str:
        """임시 파일을 최종 경로로 교체한다. 잠겨 있으면 자동으로 '파일명 (1).ext'로 저장한다."""
        try:
            os.replace(tmp_path, target_path)
            return target_path
        except PermissionError:
            base, ext = os.path.splitext(target_path)
            for n in range(1, 100):
                alt = f"{base} ({n}){ext}"
                try:
                    os.replace(tmp_path, alt)
                    return alt
                except PermissionError:
                    continue
            raise PermissionError(
                f"폴더에 파일을 저장할 권한이 없습니다: {os.path.dirname(target_path)}\n"
                "Windows 보호 폴더가 아닌 '다운로드'나 '바탕화면' 폴더에 저장해 주세요."
            )

    def download_file_to_cache(
        self,
        entry: DriveEntry,
        progress_cb: Optional[Callable[[int, str], None]] = None,
        cancel_event: Optional[threading.Event] = None,
    ) -> str:
        """더블클릭 미리보기 / 외부 드래그용 캐시 다운로드."""
        cached = self.get_cached_path(entry)
        if cached:
            if progress_cb:
                progress_cb(100, f"캐시 파일 사용: {entry.name}")
            return cached
        safe_name = self._export_filename(entry)
        local_path = os.path.join(get_cache_dir(), f"{entry.id[:12]}_{safe_name}")
        return self.download_file_direct(entry, local_path, progress_cb=progress_cb, cancel_event=cancel_event)

    def download_entries_to_dir(
        self,
        entries: list[DriveEntry],
        dest_dir: str,
        progress_cb: Optional[Callable[[int, str], None]] = None,
        cancel_event: Optional[threading.Event] = None,
    ) -> list[str]:
        """선택한 파일/폴더들을 대상 폴더로 C: 캐시 없이 HTTP/2 고속 병렬 직통 다운로드한다.

        - 단일 파일: 바이트 기준 % + 실시간 MB/s
        - 다중 파일(2개 이상): 파일 개수 기준 % + 실시간 MB/s · 개/초 (개수와 % 100% 일치!)
        """
        os.makedirs(dest_dir, exist_ok=True)
        tasks: list[tuple[DriveEntry, str]] = []
        scanned_folders = 0

        def _collect(items: list[DriveEntry], cur_dir: str) -> None:
            nonlocal scanned_folders
            for item in items:
                if cancel_event and cancel_event.is_set():
                    raise TaskCancelledError()
                if item.is_folder:
                    scanned_folders += 1
                    sub_dir = os.path.join(cur_dir, sanitize_filename(item.name))
                    os.makedirs(sub_dir, exist_ok=True)
                    if progress_cb:
                        progress_cb(0, f"다운로드 목록 확인 중... ({scanned_folders}개 폴더, {len(tasks):,}개 파일)")
                    children = self.list_folder(item.id)
                    _collect(children, sub_dir)
                else:
                    out_name = self._export_filename(item)
                    tasks.append((item, os.path.join(cur_dir, out_name)))

        if progress_cb:
            progress_cb(0, "다운로드 목록 준비 중...")
        _collect(entries, dest_dir)

        total_files = len(tasks)
        if total_files == 0:
            if progress_cb:
                progress_cb(100, "빈 폴더가 생성되었습니다.")
            return []

        # 단일 파일이면 멀티스트림 직통 다운로드의 바이트 기준 진행률을 그대로 전달
        if total_files == 1:
            e, p = tasks[0]
            saved = self.download_file_direct(e, p, progress_cb=progress_cb, cancel_event=cancel_event)
            return [saved]

        total_bytes = sum(max(0, e.size_bytes) for e, _ in tasks)
        done_bytes = 0
        done_files = 0
        meter = _SpeedMeter()
        last_report = 0.0
        lock = threading.Lock()
        saved_paths: list[str] = []

        def _report(current_name: str, force: bool = False) -> None:
            nonlocal last_report
            if not progress_cb:
                return
            now = time.monotonic()
            if not force and (now - last_report) < 0.15:
                return
            last_report = now
            mb_s, f_s = meter.current_rates()
            # 다중 파일: 파일 개수와 %를 정확히 일치시킴!
            pct = int((done_files / max(1, total_files)) * 100)
            if done_files < total_files:
                pct = min(99, pct)
            speed_txt = f"{mb_s:.1f} MB/s" if mb_s >= 0.5 else f"{mb_s:.1f} MB/s · {f_s:.1f}개/초"
            progress_cb(
                pct,
                f"다운로드 중 · {done_files:,} / {total_files:,}개 ({pct}%) · "
                f"{format_size(done_bytes)} / {format_size(total_bytes)} · {speed_txt} — {current_name}",
            )

        def _download_one(entry: DriveEntry, target_path: str) -> str:
            nonlocal done_bytes, done_files
            if cancel_event and cancel_event.is_set():
                raise TaskCancelledError()

            def _on_bytes(delta: int) -> None:
                nonlocal done_bytes
                with lock:
                    done_bytes += delta
                    meter.add(bytes_delta=delta)
                    _report(entry.name)

            saved = self.download_file_direct(entry, target_path, bytes_cb=_on_bytes, cancel_event=cancel_event)
            with lock:
                done_files += 1
                meter.add(files_delta=1)
                _report(entry.name, force=(done_files == total_files))
            return saved

        workers = min(MAX_DOWNLOAD_WORKERS, max(1, total_files))
        with ThreadPoolExecutor(max_workers=workers) as pool:
            futs = [pool.submit(_download_one, e, p) for e, p in tasks]
            for fut in as_completed(futs):
                saved_paths.append(fut.result())

        if progress_cb:
            progress_cb(100, f"✅ {len(saved_paths):,}개 파일 다운로드 완료 ({format_size(done_bytes)})")
        return saved_paths

    def download_and_extract_zip(
        self,
        entry: DriveEntry,
        dest_dir: str,
        progress_cb: Optional[Callable[[int, str], None]] = None,
        cancel_event: Optional[threading.Event] = None,
    ) -> tuple[str, int]:
        """구글 드라이브의 ZIP 파일을 고속 다운로드한 뒤 대상 PC 폴더에 자동 압축 해제하고 임시 ZIP을 정리한다."""
        os.makedirs(dest_dir, exist_ok=True)
        tmp_zip = os.path.join(dest_dir, f".~ce_dl_{uuid.uuid4().hex[:8]}_{sanitize_filename(entry.name)}")
        try:
            def _dl_cb(pct: int, msg: str) -> None:
                if progress_cb:
                    progress_cb(int(pct * 0.7), msg)

            self.download_file_direct(entry, tmp_zip, progress_cb=_dl_cb, cancel_event=cancel_event)

            def _ex_cb(pct: int, msg: str) -> None:
                if progress_cb:
                    progress_cb(70 + int(pct * 0.3), msg)

            out_dir, extracted = extract_zip_safe(tmp_zip, dest_dir, progress_cb=_ex_cb, cancel_event=cancel_event)
            if progress_cb:
                progress_cb(100, f"✅ 압축 해제 완료 ({extracted:,}개 파일) → {out_dir}")
            return out_dir, extracted
        finally:
            self._cleanup_file(tmp_zip)

    def extract_zip_in_cloud(
        self,
        entry: DriveEntry,
        parent_folder_id: str,
        progress_cb: Optional[Callable[[int, str], None]] = None,
        cancel_event: Optional[threading.Event] = None,
    ) -> tuple[str, int]:
        """구글 드라이브의 ZIP 파일을 임시 다운로드 -> 압축 해제 -> 현재 구글 드라이브 폴더에 바로 풀어 업로드한다."""
        tmp_work = tempfile.mkdtemp(prefix="ce_cloud_unzip_")
        tmp_zip = os.path.join(tmp_work, sanitize_filename(entry.name))
        extract_root = os.path.join(tmp_work, "extracted")
        os.makedirs(extract_root, exist_ok=True)
        try:
            def _dl_cb(pct: int, msg: str) -> None:
                if progress_cb:
                    progress_cb(int(pct * 0.2), f"[1/3 다운로드] {msg}")

            self.download_file_direct(entry, tmp_zip, progress_cb=_dl_cb, cancel_event=cancel_event)

            def _ex_cb(pct: int, msg: str) -> None:
                if progress_cb:
                    progress_cb(20 + int(pct * 0.15), f"[2/3 압축 해제] {msg}")

            out_dir, extracted = extract_zip_safe(tmp_zip, extract_root, progress_cb=_ex_cb, cancel_event=cancel_event)
            self._cleanup_file(tmp_zip)

            def _up_cb(pct: int, msg: str) -> None:
                if progress_cb:
                    progress_cb(35 + int(pct * 0.65), f"[3/3 클라우드 반영] {msg}")

            uploaded = self.upload_paths([out_dir], parent_folder_id, progress_cb=_up_cb, cancel_event=cancel_event)
            folder_name = os.path.basename(os.path.normpath(out_dir))
            if progress_cb:
                progress_cb(100, f"✅ 클라우드에 압축 풀기 완료: '{folder_name}' ({uploaded:,}개 파일)")
            return folder_name, uploaded
        finally:
            shutil.rmtree(tmp_work, ignore_errors=True)

    # ---------------- 업로드 (HTTP/2 Multipart + 32MB Resumable) ----------------
    def upload_file(
        self,
        local_path: str,
        folder_id: str,
        filename: Optional[str] = None,
        progress_cb: Optional[Callable[[int, str], None]] = None,
        existing_file_id: Optional[str] = None,
        skip_lookup: bool = False,
        bytes_cb: Optional[Callable[[int], None]] = None,
        cancel_event: Optional[threading.Event] = None,
    ) -> str:
        """단일 로컬 파일을 HTTP/2로 고속 업로드한다 (5MB 미만: Multipart / 5MB 이상: 32MB Resumable)."""
        if cancel_event and cancel_event.is_set():
            raise TaskCancelledError()

        target_name = filename or os.path.basename(local_path)
        file_size = os.path.getsize(local_path)
        mime_type = mimetypes.guess_type(local_path)[0] or "application/octet-stream"

        resolved_existing_id = existing_file_id
        if resolved_existing_id is None and not skip_lookup:
            escaped = target_name.replace("\\", "\\\\").replace("'", "\\'")
            found = self._call_with_retry(
                lambda: self._service.files()
                .list(
                    q=f"'{folder_id}' in parents and name = '{escaped}' and trashed = false",
                    fields="files(id)",
                    pageSize=1,
                    supportsAllDrives=True,
                    includeItemsFromAllDrives=True,
                )
                .execute()
            ).get("files", [])
            if found:
                resolved_existing_id = found[0]["id"]

        # 5MB 미만: HTTP/2 Multipart 단일 요청 (왕복 1회!)
        if file_size < SMALL_FILE_THRESHOLD:
            def _do_multipart() -> str:
                if cancel_event and cancel_event.is_set():
                    raise TaskCancelledError()
                boundary = f"ce_{uuid.uuid4().hex}"
                meta = {"name": target_name} if resolved_existing_id else {"name": target_name, "parents": [folder_id]}
                meta_bytes = json.dumps(meta, ensure_ascii=False).encode("utf-8")
                with open(local_path, "rb") as fh:
                    file_bytes = fh.read()
                body = (
                    f"--{boundary}\r\n"
                    f"Content-Type: application/json; charset=UTF-8\r\n\r\n"
                ).encode("utf-8") + meta_bytes + (
                    f"\r\n--{boundary}\r\n"
                    f"Content-Type: {mime_type}\r\n\r\n"
                ).encode("utf-8") + file_bytes + f"\r\n--{boundary}--\r\n".encode("utf-8")

                headers = self._auth_headers({"Content-Type": f"multipart/related; boundary={boundary}"})
                if resolved_existing_id:
                    url = f"{DRIVE_UPLOAD_URL}/{resolved_existing_id}?uploadType=multipart&supportsAllDrives=true&fields=id"
                    resp = self._http.patch(url, headers=headers, content=body)
                else:
                    url = f"{DRIVE_UPLOAD_URL}?uploadType=multipart&supportsAllDrives=true&fields=id"
                    resp = self._http.post(url, headers=headers, content=body)

                if _is_retryable_status(resp.status_code, resp.text):
                    raise ConnectionResetError(f"HTTP {resp.status_code}: {resp.text[:200]}")
                if resp.status_code >= 400:
                    raise RuntimeError(f"업로드 실패 (HTTP {resp.status_code}): {resp.text[:300]}")
                if bytes_cb:
                    bytes_cb(file_size)
                if progress_cb:
                    progress_cb(100, f"업로드 완료: {target_name}")
                return resp.json().get("id", resolved_existing_id or "")

            return self._call_with_retry(_do_multipart, max_attempts=5)

        # 5MB 이상 대용량: HTTP/2 32MB 청크 Resumable 업로드
        def _do_resumable() -> str:
            if cancel_event and cancel_event.is_set():
                raise TaskCancelledError()
            meta = {"name": target_name} if resolved_existing_id else {"name": target_name, "parents": [folder_id]}
            init_headers = self._auth_headers(
                {
                    "Content-Type": "application/json; charset=UTF-8",
                    "X-Upload-Content-Type": mime_type,
                    "X-Upload-Content-Length": str(file_size),
                }
            )
            if resolved_existing_id:
                init_url = f"{DRIVE_UPLOAD_URL}/{resolved_existing_id}?uploadType=resumable&supportsAllDrives=true&fields=id"
                init_resp = self._http.patch(init_url, headers=init_headers, json=meta)
            else:
                init_url = f"{DRIVE_UPLOAD_URL}?uploadType=resumable&supportsAllDrives=true&fields=id"
                init_resp = self._http.post(init_url, headers=init_headers, json=meta)

            if _is_retryable_status(init_resp.status_code, init_resp.text):
                raise ConnectionResetError(f"HTTP {init_resp.status_code}: {init_resp.text[:200]}")
            if init_resp.status_code >= 400:
                raise RuntimeError(f"업로드 세션 시작 실패 (HTTP {init_resp.status_code}): {init_resp.text[:300]}")
            upload_uri = init_resp.headers.get("Location")
            if not upload_uri:
                raise RuntimeError("구글 드라이브에서 업로드 세션 URL(Location)을 받지 못했습니다.")

            meter = _SpeedMeter()
            offset = 0
            with open(local_path, "rb") as fh:
                while offset < file_size:
                    if cancel_event and cancel_event.is_set():
                        raise TaskCancelledError()
                    fh.seek(offset)
                    chunk = fh.read(UPLOAD_CHUNK_SIZE)
                    if not chunk:
                        break
                    end = offset + len(chunk) - 1
                    put_headers = {
                        "Content-Length": str(len(chunk)),
                        "Content-Range": f"bytes {offset}-{end}/{file_size}",
                        "Content-Type": mime_type,
                    }
                    resp = self._http.put(upload_uri, headers=put_headers, content=chunk)
                    if resp.status_code in (200, 201):
                        n = len(chunk)
                        offset += n
                        meter.add(bytes_delta=n)
                        if bytes_cb:
                            bytes_cb(n)
                        if progress_cb:
                            spd, _ = meter.current_rates()
                            progress_cb(100, f"업로드 완료 · {format_size(file_size)} ({spd:.1f} MB/s) — {target_name}")
                        return resp.json().get("id", resolved_existing_id or "")
                    if resp.status_code == 308:
                        n = len(chunk)
                        offset += n
                        meter.add(bytes_delta=n)
                        if bytes_cb:
                            bytes_cb(n)
                        if progress_cb:
                            spd, _ = meter.current_rates()
                            pct = min(99, int((offset / max(1, file_size)) * 100))
                            progress_cb(
                                pct,
                                f"업로드 중 · {format_size(offset)} / {format_size(file_size)} ({pct}%) · {spd:.1f} MB/s — {target_name}",
                            )
                        continue
                    if _is_retryable_status(resp.status_code, resp.text):
                        raise ConnectionResetError(f"HTTP {resp.status_code}: {resp.text[:200]}")
                    raise RuntimeError(f"청크 업로드 실패 (HTTP {resp.status_code}): {resp.text[:300]}")
            return resolved_existing_id or ""

        return self._call_with_retry(_do_resumable, max_attempts=5)

    def upload_paths_as_zip(
        self,
        local_paths: list[str],
        folder_id: str,
        zip_name: str,
        compress: bool = False,
        progress_cb: Optional[Callable[[int, str], None]] = None,
        cancel_event: Optional[threading.Event] = None,
    ) -> int:
        """대량 파일/폴더를 임시 ZIP 1개로 초고속 묶기(0~20%) 후 HTTP/2 단일 스트리밍 업로드(20~100%)한다."""
        if not zip_name.lower().endswith(".zip"):
            zip_name += ".zip"
        tmp_zip = os.path.join(tempfile.gettempdir(), f"ce_up_{uuid.uuid4().hex[:8]}_{sanitize_filename(zip_name)}")
        try:
            def _zip_cb(pct: int, msg: str) -> None:
                if progress_cb:
                    progress_cb(int(pct * 0.2), msg)

            _, file_cnt, zip_size = create_fast_zip(
                local_paths,
                tmp_zip,
                compress=compress,
                progress_cb=_zip_cb,
                cancel_event=cancel_event,
            )

            def _up_cb(pct: int, msg: str) -> None:
                if progress_cb:
                    progress_cb(20 + int(pct * 0.8), msg)

            self.upload_file(
                tmp_zip,
                folder_id,
                filename=zip_name,
                progress_cb=_up_cb,
                cancel_event=cancel_event,
            )
            if progress_cb:
                progress_cb(100, f"✅ ZIP 초고속 업로드 완료: {zip_name} ({file_cnt:,}개 파일 · {format_size(zip_size)})")
            return 1
        finally:
            self._cleanup_file(tmp_zip)

    def upload_paths(
        self,
        local_paths: list[str],
        folder_id: str,
        progress_cb: Optional[Callable[[int, str], None]] = None,
        cancel_event: Optional[threading.Event] = None,
    ) -> int:
        """여러 파일 및 폴더를 HTTP/2 병렬 폴더 생성 + 병렬 업로드로 전송한다.

        - 단일 파일: 바이트 기준 % + 실시간 MB/s
        - 다중 파일(2개 이상): 파일 개수 기준 % + 실시간 MB/s · 개/초 (개수와 % 100% 일치!)
        """
        if progress_cb:
            progress_cb(0, "로컬 파일 및 폴더 목록 스캔 중...")

        dirs_by_depth: dict[int, list[tuple[str, str, str]]] = {}
        local_files: list[tuple[str, str, int]] = []
        total_dirs = 0

        for raw_p in local_paths:
            if cancel_event and cancel_event.is_set():
                raise TaskCancelledError()
            norm_p = os.path.normpath(raw_p)
            if os.path.isfile(norm_p):
                try:
                    sz = os.path.getsize(norm_p)
                except OSError:
                    sz = 0
                local_files.append((norm_p, "", sz))
            elif os.path.isdir(norm_p):
                top_name = os.path.basename(norm_p)
                dirs_by_depth.setdefault(0, []).append(("", top_name, top_name))
                total_dirs += 1
                for cur_root, subdirs, filenames in os.walk(norm_p):
                    if cancel_event and cancel_event.is_set():
                        raise TaskCancelledError()
                    rel_from_top = os.path.relpath(cur_root, norm_p)
                    cur_key = top_name if rel_from_top == "." else f"{top_name}/{rel_from_top.replace(os.sep, '/')}"
                    depth = cur_key.count("/") + 1
                    subdirs.sort()
                    for sd in subdirs:
                        child_key = f"{cur_key}/{sd}"
                        dirs_by_depth.setdefault(depth, []).append((cur_key, sd, child_key))
                        total_dirs += 1
                    for fn in sorted(filenames):
                        full_f = os.path.join(cur_root, fn)
                        if os.path.isfile(full_f):
                            try:
                                sz = os.path.getsize(full_f)
                            except OSError:
                                sz = 0
                            local_files.append((full_f, cur_key, sz))

        total_files = len(local_files)
        total_bytes = sum(sz for _, _, sz in local_files)

        # 단일 파일이고 폴더가 없으면 바이트 기준 진행률 그대로 전달
        if total_dirs == 0 and total_files == 1:
            lf, _, _ = local_files[0]
            self.upload_file(lf, folder_id, progress_cb=progress_cb, cancel_event=cancel_event)
            return 1

        root_existing_folders, root_existing_files = self._list_folder_children_map(folder_id)
        folder_map: dict[str, tuple[str, bool]] = {"": (folder_id, False)}
        existing_cache: dict[str, tuple[dict[str, str], dict[str, str]]] = {
            folder_id: (root_existing_folders, root_existing_files)
        }
        cache_lock = threading.Lock()

        def _get_existing_for_folder(fid: str, is_new: bool) -> tuple[dict[str, str], dict[str, str]]:
            if is_new:
                return {}, {}
            with cache_lock:
                cached = existing_cache.get(fid)
            if cached is not None:
                return cached
            f_map, file_map = self._list_folder_children_map(fid)
            with cache_lock:
                existing_cache[fid] = (f_map, file_map)
            return f_map, file_map

        # 깊이별 병렬 폴더 생성 (최대 8스레드, HTTP/2)
        created_dirs = 0
        if total_dirs > 0:
            if progress_cb:
                progress_cb(0, f"폴더 생성 중 · 0 / {total_dirs:,}개 폴더 (대기 파일 {total_files:,}개)")
            for depth in sorted(dirs_by_depth.keys()):
                level_items = dirs_by_depth[depth]

                def _ensure_dir(item: tuple[str, str, str]) -> tuple[str, str, bool]:
                    if cancel_event and cancel_event.is_set():
                        raise TaskCancelledError()
                    parent_key, dname, rkey = item
                    parent_fid, parent_is_new = folder_map[parent_key]
                    if parent_is_new:
                        return rkey, self._create_folder_raw(dname, parent_fid), True
                    ex_folders, _ = _get_existing_for_folder(parent_fid, False)
                    if dname in ex_folders:
                        return rkey, ex_folders[dname], False
                    return rkey, self._create_folder_raw(dname, parent_fid), True

                workers = min(MAX_FOLDER_WORKERS, max(1, len(level_items)))
                with ThreadPoolExecutor(max_workers=workers) as pool:
                    futs = [pool.submit(_ensure_dir, it) for it in level_items]
                    for fut in as_completed(futs):
                        rkey, new_fid, is_new = fut.result()
                        folder_map[rkey] = (new_fid, is_new)
                        created_dirs += 1
                        if progress_cb and (created_dirs % 5 == 0 or created_dirs == total_dirs):
                            pct = int((created_dirs / max(1, total_dirs)) * 100)
                            progress_cb(
                                0,
                                f"폴더 생성 중 · {created_dirs:,} / {total_dirs:,}개 ({pct}%) · 업로드 대기 {total_files:,}개 파일",
                            )

        if total_files == 0:
            if progress_cb:
                progress_cb(100, f"{created_dirs:,}개 폴더 생성 완료")
            return 0

        # HTTP/2 병렬 파일 업로드 (파일 개수와 % 100% 일치!)
        done_bytes = 0
        done_files = 0
        meter = _SpeedMeter()
        last_report = 0.0
        prog_lock = threading.Lock()

        def _report(current_name: str, force: bool = False) -> None:
            nonlocal last_report
            if not progress_cb:
                return
            now = time.monotonic()
            if not force and (now - last_report) < 0.15:
                return
            last_report = now
            mb_s, f_s = meter.current_rates()
            pct = int((done_files / max(1, total_files)) * 100)
            if done_files < total_files:
                pct = min(99, pct)
            speed_txt = f"{mb_s:.1f} MB/s · {f_s:.1f}개/초"
            progress_cb(
                pct,
                f"업로드 중 · {done_files:,} / {total_files:,}개 ({pct}%) · "
                f"{format_size(done_bytes)} / {format_size(total_bytes)} · {speed_txt} — {current_name}",
            )

        def _upload_one(local_file: str, parent_key: str) -> None:
            nonlocal done_bytes, done_files
            if cancel_event and cancel_event.is_set():
                raise TaskCancelledError()
            target_fid, is_new_folder = folder_map[parent_key]
            fname = os.path.basename(local_file)
            existing_id: Optional[str] = None
            if not is_new_folder:
                _, ex_files = _get_existing_for_folder(target_fid, False)
                existing_id = ex_files.get(fname)

            def _on_bytes(delta: int) -> None:
                nonlocal done_bytes
                with prog_lock:
                    done_bytes += delta
                    meter.add(bytes_delta=delta)
                    _report(fname)

            self.upload_file(
                local_file,
                target_fid,
                filename=fname,
                existing_file_id=existing_id,
                skip_lookup=True,
                bytes_cb=_on_bytes,
                cancel_event=cancel_event,
            )
            with prog_lock:
                done_files += 1
                meter.add(files_delta=1)
                _report(fname, force=(done_files == total_files))

        workers = min(MAX_UPLOAD_WORKERS, max(1, total_files))
        with ThreadPoolExecutor(max_workers=workers) as pool:
            futs = [pool.submit(_upload_one, lf, pk) for lf, pk, _ in local_files]
            for fut in as_completed(futs):
                fut.result()

        if progress_cb:
            progress_cb(100, f"✅ {done_files:,}개 파일 업로드 완료 ({format_size(done_bytes)})")
        return done_files

    def get_parent_folder_id(self, file_id: str) -> Optional[str]:
        """파일/폴더 ID의 첫 번째 상위(부모) 폴더 ID를 조회한다."""
        if not file_id:
            return None
        try:
            meta = self._call_with_retry(
                lambda: self._service.files()
                .get(fileId=file_id, fields="parents", supportsAllDrives=True)
                .execute()
            )
            parents = meta.get("parents") or []
            return parents[0] if parents else None
        except Exception:
            return None

    def ensure_subfolder_path(self, root_folder_id: str, rel_sub_dir: str) -> str:
        """root_folder_id 아래에 rel_sub_dir(예: 'sub/dir') 경로가 존재하도록 보장하고 최종 폴더 ID를 반환한다."""
        norm = (rel_sub_dir or "").replace("\\", "/").strip("/")
        if not norm or norm == ".":
            return root_folder_id
        cur_id = root_folder_id
        for part in norm.split("/"):
            part = part.strip()
            if not part or part == ".":
                continue
            escaped = part.replace("\\", "\\\\").replace("'", "\\'")
            found = self._call_with_retry(
                lambda cid=cur_id, esc=escaped: self._service.files()
                .list(
                    q=(
                        f"'{cid}' in parents and name = '{esc}' "
                        f"and mimeType = '{FOLDER_MIME}' and trashed = false"
                    ),
                    fields="files(id)",
                    pageSize=1,
                    supportsAllDrives=True,
                    includeItemsFromAllDrives=True,
                )
                .execute()
            ).get("files", [])
            if found:
                cur_id = found[0]["id"]
            else:
                cur_id = self.create_folder(part, cur_id)
        return cur_id

    def upload_files_to_folder_with_relpaths(
        self,
        file_items: list[tuple[str, str]],
        root_folder_id: str,
        progress_cb: Optional[Callable[[int, str], None]] = None,
    ) -> int:
        """(local_file_path, rel_sub_dir) 목록을 root_folder_id 아래 동일 상대 경로에 업로드(덮어쓰기)한다."""
        valid_items = [(lf, rel) for lf, rel in file_items if lf and os.path.isfile(lf)]
        if not valid_items:
            return 0
        folder_cache: dict[str, str] = {"": root_folder_id}
        total = len(valid_items)
        uploaded = 0
        for idx, (local_file, rel_sub_dir) in enumerate(valid_items, start=1):
            norm_rel = (rel_sub_dir or "").replace("\\", "/").strip("/")
            if norm_rel == ".":
                norm_rel = ""
            if norm_rel not in folder_cache:
                folder_cache[norm_rel] = self.ensure_subfolder_path(root_folder_id, norm_rel)
            target_fid = folder_cache[norm_rel]
            fname = os.path.basename(local_file)
            if progress_cb:
                pct = int(((idx - 1) / max(1, total)) * 100)
                progress_cb(pct, f"구글 드라이브 업로드 중 ({idx}/{total}): {fname}")
            self.upload_file(local_file, target_fid, filename=fname, skip_lookup=False)
            uploaded += 1
        if progress_cb:
            progress_cb(100, f"구글 드라이브 업로드 완료 ({uploaded}/{total}개)")
        return uploaded
