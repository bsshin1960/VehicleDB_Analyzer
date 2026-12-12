"""초고속 ZIP 묶음 및 안전 압축 해제 유틸리티 (한글 파일명 자동 보정 + Zip64 지원)."""
from __future__ import annotations

import os
import threading
import zipfile
from typing import Callable, Optional

from core.workers import TaskCancelledError


def _decode_zip_name(info: zipfile.ZipInfo) -> str:
    """Windows CP949 / UTF-8 한글 파일명이 깨지지 않도록 안전하게 디코딩한다."""
    if info.flag_bits & 0x800:
        return info.filename
    try:
        raw = info.filename.encode("cp437")
    except UnicodeEncodeError:
        return info.filename
    for enc in ("utf-8", "cp949", "euc-kr"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return info.filename


def create_fast_zip(
    source_paths: list[str],
    zip_path: str,
    compress: bool = False,
    progress_cb: Optional[Callable[[int, str], None]] = None,
    cancel_event: Optional[threading.Event] = None,
) -> tuple[str, int, int]:
    """선택한 파일/폴더들을 초고속으로 ZIP 파일 1개로 묶는다.

    compress=False(기본): ZIP_STORED(무압축 고속 묶기)로 수천 개 파일(660MB+)도 수 초 만에 묶는다.
    반환값: (zip_path, file_count, zip_size_bytes)
    """
    entries: list[tuple[str, str]] = []  # (abs_path, arcname)
    for raw_p in source_paths:
        if cancel_event and cancel_event.is_set():
            raise TaskCancelledError()
        norm_p = os.path.normpath(raw_p)
        if os.path.isfile(norm_p):
            entries.append((norm_p, os.path.basename(norm_p)))
        elif os.path.isdir(norm_p):
            base_parent = os.path.dirname(norm_p)
            for cur_root, _dirs, files in os.walk(norm_p):
                if cancel_event and cancel_event.is_set():
                    raise TaskCancelledError()
                for fn in files:
                    full = os.path.join(cur_root, fn)
                    if os.path.isfile(full):
                        arc = os.path.relpath(full, base_parent).replace("\\", "/")
                        entries.append((full, arc))

    total = len(entries)
    if progress_cb:
        progress_cb(0, f"압축 묶음 준비 중 ({total:,}개 파일)...")

    compression = zipfile.ZIP_DEFLATED if compress else zipfile.ZIP_STORED
    kwargs = {"compresslevel": 1} if compress else {}
    os.makedirs(os.path.dirname(os.path.abspath(zip_path)), exist_ok=True)

    try:
        with zipfile.ZipFile(zip_path, "w", compression=compression, allowZip64=True, **kwargs) as zf:
            for idx, (full_path, arcname) in enumerate(entries, start=1):
                if cancel_event and cancel_event.is_set():
                    raise TaskCancelledError()
                zf.write(full_path, arcname)
                if progress_cb and (idx % 50 == 0 or idx == total):
                    pct = int((idx / max(1, total)) * 100)
                    progress_cb(pct, f"ZIP 묶는 중 · {idx:,} / {total:,}개 ({pct}%)")
    except Exception:
        if os.path.isfile(zip_path):
            try:
                os.remove(zip_path)
            except OSError:
                pass
        raise

    zip_size = os.path.getsize(zip_path)
    return zip_path, total, zip_size


def extract_zip_safe(
    zip_path: str,
    dest_dir: str,
    progress_cb: Optional[Callable[[int, str], None]] = None,
    cancel_event: Optional[threading.Event] = None,
) -> tuple[str, int]:
    """ZIP 파일을 한글 깨짐 없이 안전하게 압축 해제한다.

    ZIP 내부에 최상위 단일 폴더가 있으면 dest_dir에 바로 풀고,
    루트에 여러 파일이 섞여 있으면 ZIP 이름의 하위 폴더를 만들어 깔끔하게 푼다.
    반환값: (실제 해제된 기준 폴더 경로, 해제된 파일 수)
    """
    if not os.path.isfile(zip_path):
        raise FileNotFoundError(f"압축 파일을 찾을 수 없습니다: {zip_path}")

    with zipfile.ZipFile(zip_path, "r") as zf:
        infos = zf.infolist()
        if not infos:
            return dest_dir, 0

        decoded_names = [_decode_zip_name(info) for info in infos]
        top_levels = {name.split("/")[0] for name in decoded_names if name.strip("/")}
        has_single_root_dir = len(top_levels) == 1 and any(
            "/" in name.strip("/") or info.is_dir()
            for name, info in zip(decoded_names, infos)
        )

        if has_single_root_dir:
            target_root = dest_dir
            output_dir = os.path.join(dest_dir, next(iter(top_levels)))
        else:
            stem = os.path.splitext(os.path.basename(zip_path))[0]
            target_root = os.path.join(dest_dir, stem)
            output_dir = target_root

        os.makedirs(target_root, exist_ok=True)
        real_root = os.path.realpath(target_root)

        file_infos = [(info, name) for info, name in zip(infos, decoded_names) if not info.is_dir()]
        total = len(file_infos)
        extracted = 0

        for idx, (info, decoded) in enumerate(file_infos, start=1):
            if cancel_event and cancel_event.is_set():
                raise TaskCancelledError()
            rel_parts = [p for p in decoded.replace("\\", "/").split("/") if p and p not in (".", "..")]
            if not rel_parts:
                continue
            out_path = os.path.join(target_root, *rel_parts)
            if not os.path.realpath(out_path).startswith(real_root):
                continue
            os.makedirs(os.path.dirname(out_path), exist_ok=True)
            with zf.open(info, "r") as src, open(out_path, "wb") as dst:
                while True:
                    buf = src.read(1024 * 1024)
                    if not buf:
                        break
                    dst.write(buf)
            extracted += 1
            if progress_cb and (idx % 20 == 0 or idx == total):
                pct = int((idx / max(1, total)) * 100)
                progress_cb(pct, f"압축 해제 중 · {idx:,} / {total:,}개 ({pct}%)")

    return output_dir, extracted
