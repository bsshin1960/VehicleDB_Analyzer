"""Cloud Explorer 실행 진입점 (GUI 모드 + 헤드리스 업로드 CLI 모드)."""
from __future__ import annotations

import argparse
import json
import os
import sys


def _run_headless_upload(manifest_path: str) -> int:
    """VehicleDB_Analyzer 변환 결과를 원본 구글 드라이브 폴더에 헤드리스로 업로드한다."""
    result_path = ""
    try:
        with open(manifest_path, "r", encoding="utf-8") as fh:
            manifest = json.load(fh)
        drive_folder_id = str(manifest.get("drive_folder_id") or "").strip()
        local_root = str(manifest.get("local_root") or "").strip()
        files = list(manifest.get("files") or [])
        result_path = str(manifest.get("result_path") or "").strip()

        if not drive_folder_id:
            raise ValueError("drive_folder_id가 비어 있습니다.")

        from core.gdrive_client import GoogleDriveClient

        client = GoogleDriveClient()
        file_items: list[tuple[str, str]] = []
        norm_root = os.path.abspath(local_root) if local_root else ""
        for fpath in files:
            if not fpath or not os.path.isfile(fpath):
                continue
            rel_sub = ""
            if norm_root:
                try:
                    rel = os.path.relpath(os.path.dirname(os.path.abspath(fpath)), norm_root)
                    if rel and rel != "." and not rel.startswith(".."):
                        rel_sub = rel.replace("\\", "/")
                except ValueError:
                    rel_sub = ""
            file_items.append((fpath, rel_sub))

        uploaded = client.upload_files_to_folder_with_relpaths(file_items, drive_folder_id)
        if result_path:
            with open(result_path, "w", encoding="utf-8") as fh:
                json.dump({"ok": True, "uploaded": uploaded, "error": ""}, fh, ensure_ascii=False)
        return 0
    except Exception as exc:
        if result_path:
            try:
                with open(result_path, "w", encoding="utf-8") as fh:
                    json.dump({"ok": False, "uploaded": 0, "error": str(exc)}, fh, ensure_ascii=False)
            except Exception:
                pass
        return 1


def main() -> int:
    parser = argparse.ArgumentParser(add_help=False)
    parser.add_argument("--select-output", dest="select_output", default=None)
    parser.add_argument("--upload-manifest", dest="upload_manifest", default=None)
    args, qt_args = parser.parse_known_args()

    if args.upload_manifest:
        return _run_headless_upload(args.upload_manifest)

    from PySide6.QtWidgets import QApplication

    from ui.main_window import CloudExplorerWindow

    app = QApplication([sys.argv[0], *qt_args])
    app.setApplicationName("Cloud Explorer")
    app.setStyle("Fusion")
    window = CloudExplorerWindow(select_output_path=args.select_output)
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
