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

    from PySide6.QtNetwork import QLocalServer, QLocalSocket
    from PySide6.QtWidgets import QApplication, QSystemTrayIcon

    from core.auth_audit import append_audit_log, load_today_session
    from ui.auth_dialogs import UserLoginDialog
    from ui.main_window import CloudExplorerWindow

    server_name = "ROC_CloudExplorer_SingleInstance_v1"

    app = QApplication([sys.argv[0], *qt_args])
    app.setApplicationName("Cloud Explorer")
    app.setStyle("Fusion")

    # 1. 단일 인스턴스 확인: 이미 실행 중이면 기존 창을 0.1초 만에 복원하고 새 프로세스 종료
    probe = QLocalSocket()
    probe.connectToServer(server_name)
    if probe.waitForConnected(300):
        msg = json.dumps(
            {"cmd": "show", "select_output": args.select_output},
            ensure_ascii=False,
        ).encode("utf-8")
        probe.write(msg)
        probe.flush()
        probe.waitForBytesWritten(500)
        probe.disconnectFromServer()
        return 0

    # 2. 하루 1회 이름 인증 (당일 세션 유효 시 자동 통과)
    current_user = load_today_session()
    if current_user:
        append_audit_log(current_user, "자동 로그인", "당일 세션 유지")
    else:
        login_dlg = UserLoginDialog()
        if login_dlg.exec() != UserLoginDialog.DialogCode.Accepted or not login_dlg.authenticated_user:
            return 0
        current_user = login_dlg.authenticated_user

    if QSystemTrayIcon.isSystemTrayAvailable():
        app.setQuitOnLastWindowClosed(False)

    window = CloudExplorerWindow(
        current_user=current_user,
        select_output_path=args.select_output,
    )

    # 3. 단일 인스턴스 IPC 서버 시작 (후속 실행 시 기존 창 즉시 복원)
    QLocalServer.removeServer(server_name)
    ipc_server = QLocalServer(window)

    def _on_ipc_connection() -> None:
        while ipc_server.hasPendingConnections():
            sock = ipc_server.nextPendingConnection()
            if sock is None:
                continue
            sock.waitForReadyRead(300)
            raw = bytes(sock.readAll()).decode("utf-8", errors="ignore").strip()
            sock.disconnectFromServer()
            sock.deleteLater()
            sel_out = None
            if raw:
                try:
                    data = json.loads(raw)
                    sel_out = data.get("select_output")
                except Exception:
                    pass
            window.show_and_activate(select_output_path=sel_out)

    ipc_server.newConnection.connect(_on_ipc_connection)
    ipc_server.listen(server_name)

    window.show()
    exit_code = app.exec()
    ipc_server.close()
    return exit_code


if __name__ == "__main__":
    raise SystemExit(main())
