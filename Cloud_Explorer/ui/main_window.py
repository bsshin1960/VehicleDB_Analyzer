"""메인 윈도우: 초보자 친화적 듀얼 탐색기 (왼쪽: 내 PC / 오른쪽: 구글 드라이브)."""
from __future__ import annotations

import json
import os
import tempfile
import time
from typing import Optional

from PySide6.QtCore import Qt
from PySide6.QtGui import QAction, QCloseEvent, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QApplication,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QMainWindow,
    QMenu,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QSplitter,
    QStyle,
    QSystemTrayIcon,
    QVBoxLayout,
    QWidget,
)

from core.archive_utils import extract_zip_safe
from core.auth_audit import (
    ADMIN_USER,
    ADMIN_USERS,
    append_audit_log,
    clear_session,
    is_admin_user,
    load_today_session,
)
from core.gdrive_client import (
    FOLDER_MIME,
    DriveEntry,
    GoogleDriveClient,
    format_size,
    is_dir_writable,
    sanitize_filename,
)
from core.workers import TaskWorker
from ui.auth_dialogs import AdminAuditLogDialog, UserLoginDialog
from ui.drive_pane import DriveExplorerPane
from ui.local_pane import LocalExplorerPane

APP_STYLESHEET = """
QMainWindow, QWidget {
    background-color: #F6F8FB;
    color: #1E293B;
    font-family: "Malgun Gothic", "Segoe UI", sans-serif;
    font-size: 9.5pt;
}
#HeaderBar {
    background-color: #0D2137;
    border-radius: 10px;
}
#HeaderTitle {
    color: #FFFFFF;
    font-size: 13pt;
    font-weight: 700;
    background: transparent;
}
#HeaderSub {
    color: #93C5FD;
    font-size: 9pt;
    background: transparent;
}
#AccountBadge {
    color: #E2E8F0;
    background-color: #1B3654;
    border: 1px solid #2C4E73;
    border-radius: 6px;
    padding: 4px 10px;
    font-weight: 600;
}
#QuotaBar {
    background-color: #1B3654;
    border: none;
    border-radius: 4px;
    height: 8px;
}
#QuotaBar::chunk {
    background-color: #00A8E8;
    border-radius: 4px;
}
#GuideBanner {
    background-color: #EFF6FF;
    border: 1px solid #BFDBFE;
    border-radius: 8px;
    color: #1E40AF;
    padding: 7px 12px;
    font-size: 9pt;
}
#WarnBanner {
    background-color: #FEF3C7;
    border: 1px solid #F59E0B;
    border-radius: 6px;
    color: #92400E;
    padding: 6px 10px;
    font-size: 8.6pt;
    font-weight: 600;
}
#PaneCard {
    background-color: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 10px;
}
#PaneTitle {
    font-size: 11pt;
    font-weight: 700;
    color: #0F172A;
    background: transparent;
}
#MutedLabel {
    color: #64748B;
    font-size: 8.8pt;
    background: transparent;
}
QLineEdit {
    background-color: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 6px;
    padding: 5px 8px;
}
QLineEdit:focus {
    border: 1px solid #2563EB;
}
QPushButton {
    background-color: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 6px;
    padding: 5px 10px;
    font-weight: 600;
    color: #1E293B;
}
QPushButton:hover {
    background-color: #F1F5F9;
    border-color: #94A3B8;
}
QPushButton:disabled {
    background-color: #F1F5F9;
    color: #94A3B8;
    border-color: #E2E8F0;
}
#QuickBtn {
    background-color: #F8FAFC;
    border: 1px solid #E2E8F0;
    padding: 4px 9px;
    font-size: 8.8pt;
}
#QuickBtn:hover {
    background-color: #E0F2FE;
    border-color: #7DD3FC;
    color: #0369A1;
}
#SelectBtn {
    background-color: #2563EB;
    color: #FFFFFF;
    border: 1px solid #1D4ED8;
    padding: 4px 12px;
    font-size: 8.8pt;
    font-weight: 700;
}
#SelectBtn:hover {
    background-color: #1D4ED8;
    border-color: #1E40AF;
}
#SelectBtn:disabled {
    background-color: #CBD5E1;
    color: #F8FAFC;
    border-color: #CBD5E1;
}
#TogglePaneBtn {
    background-color: #1B3654;
    color: #FFFFFF;
    border: 1px solid #3B628F;
    padding: 5px 11px;
}
#TogglePaneBtn:hover {
    background-color: #26486E;
}
#UploadBigBtn {
    background-color: #2563EB;
    color: #FFFFFF;
    border: none;
    border-radius: 8px;
    padding: 12px 10px;
    font-size: 9.8pt;
    font-weight: 700;
}
#UploadBigBtn:hover {
    background-color: #1D4ED8;
}
#UploadBigBtn:disabled {
    background-color: #CBD5E1;
    color: #F8FAFC;
}
#DownloadBigBtn {
    background-color: #0D9488;
    color: #FFFFFF;
    border: none;
    border-radius: 8px;
    padding: 12px 10px;
    font-size: 9.8pt;
    font-weight: 700;
}
#DownloadBigBtn:hover {
    background-color: #0F766E;
}
#DownloadBigBtn:disabled {
    background-color: #CBD5E1;
    color: #F8FAFC;
}
QTableWidget {
    background-color: #FFFFFF;
    alternate-background-color: #F8FAFC;
    border: 1px solid #E2E8F0;
    border-radius: 6px;
    selection-background-color: #DBEAFE;
    selection-color: #0F172A;
    outline: 0;
}
QTableWidget[dropActive="true"] {
    border: 2px dashed #2563EB;
    background-color: #EFF6FF;
}
QHeaderView::section {
    background-color: #F1F5F9;
    color: #334155;
    font-weight: 700;
    border: none;
    border-bottom: 1px solid #E2E8F0;
    padding: 6px;
}
#StatusFooter {
    background-color: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 8px;
}
"""


class CloudExplorerWindow(QMainWindow):
    """내 PC ↔ 구글 드라이브 간편 업로드/다운로드 메인 창."""

    def __init__(self, current_user: str = "", select_output_path: Optional[str] = None):
        super().__init__()
        self.setWindowTitle("Cloud Explorer")
        self.resize(1360, 800)
        self.setStyleSheet(APP_STYLESHEET)

        self._current_user: str = current_user
        self._really_quit: bool = False
        self._tray_notified: bool = False
        self._tray: Optional[QSystemTrayIcon] = None
        self._act_tray_logs: Optional[QAction] = None

        self._select_output_path: str = select_output_path or os.path.join(
            tempfile.gettempdir(), "VehicleDB_Analyzer_cloud_selection.json"
        )
        self._client: Optional[GoogleDriveClient] = None
        self._worker: Optional[TaskWorker] = None
        self._info_worker: Optional[TaskWorker] = None
        self._stack: list[tuple[Optional[str], str]] = [(None, "내 드라이브")]
        self._in_search_mode: bool = False

        self._build_ui()
        self._setup_tray()
        self._refresh_user_ui()
        self._connect_signals()
        self._connect_and_load()

    def _build_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(12, 12, 12, 10)
        root.setSpacing(10)

        # 1. 상단 헤더 (Cloud Explorer 제목만 표시)
        header = QFrame()
        header.setObjectName("HeaderBar")
        h_lay = QHBoxLayout(header)
        h_lay.setContentsMargins(16, 10, 16, 10)
        h_lay.setSpacing(12)

        lbl_title = QLabel("Cloud Explorer")
        lbl_title.setObjectName("HeaderTitle")
        h_lay.addWidget(lbl_title)
        h_lay.addStretch(1)

        self.btn_admin_logs = QPushButton("⚙ 관리자")
        self.btn_admin_logs.setObjectName("TogglePaneBtn")
        self.btn_admin_logs.setToolTip(f"관리자({', '.join(ADMIN_USERS)}) 전용: 사용 이력 관리 및 승인 사용자 권한 추가·삭제")
        self.btn_admin_logs.clicked.connect(self._open_admin_logs_silent)
        h_lay.addWidget(self.btn_admin_logs)

        root.addWidget(header)

        # 2. 중앙 듀얼 탐색기 영역
        body_row = QHBoxLayout()
        body_row.setSpacing(10)

        self.splitter = QSplitter(Qt.Orientation.Horizontal)
        self.splitter.setHandleWidth(6)

        # 왼쪽 카드: 내 PC
        self.local_card = QFrame()
        self.local_card.setObjectName("PaneCard")
        l_card_lay = QVBoxLayout(self.local_card)
        l_card_lay.setContentsMargins(12, 10, 12, 12)
        self.local_pane = LocalExplorerPane()
        l_card_lay.addWidget(self.local_pane)

        # 가운데 전송 컨트롤 패널
        self.center_panel = QWidget()
        self.center_panel.setFixedWidth(122)
        c_lay = QVBoxLayout(self.center_panel)
        c_lay.setContentsMargins(2, 0, 2, 0)
        c_lay.setSpacing(12)
        c_lay.addStretch(1)

        self.btn_big_upload = QPushButton("업로드 ➔")
        self.btn_big_upload.setObjectName("UploadBigBtn")
        self.btn_big_upload.setToolTip("왼쪽에서 선택한 PC 파일/폴더를 오른쪽 구글 드라이브로 업로드")
        self.btn_big_upload.setEnabled(False)
        c_lay.addWidget(self.btn_big_upload)

        self.btn_big_download = QPushButton("⬅ 다운로드")
        self.btn_big_download.setObjectName("DownloadBigBtn")
        self.btn_big_download.setToolTip("오른쪽에서 선택한 구글 드라이브 파일/폴더를 왼쪽 PC 폴더로 다운로드")
        self.btn_big_download.setEnabled(False)
        c_lay.addWidget(self.btn_big_download)
        c_lay.addStretch(1)

        # 오른쪽 카드: 구글 드라이브
        self.drive_card = QFrame()
        self.drive_card.setObjectName("PaneCard")
        r_card_lay = QVBoxLayout(self.drive_card)
        r_card_lay.setContentsMargins(12, 10, 12, 12)
        self.drive_pane = DriveExplorerPane()
        r_card_lay.addWidget(self.drive_pane)

        self.splitter.addWidget(self.local_card)
        self.splitter.addWidget(self.center_panel)
        self.splitter.addWidget(self.drive_card)
        self.splitter.setStretchFactor(0, 5)
        self.splitter.setStretchFactor(1, 0)
        self.splitter.setStretchFactor(2, 6)
        self.splitter.setCollapsible(1, False)

        body_row.addWidget(self.splitter)
        root.addLayout(body_row, stretch=1)

        # 4. 하단 상태 표시줄
        footer = QFrame()
        footer.setObjectName("StatusFooter")
        f_lay = QHBoxLayout(footer)
        f_lay.setContentsMargins(12, 7, 12, 7)
        f_lay.setSpacing(10)

        self.status_lbl = QLabel("구글 드라이브 연결 준비 중...")
        f_lay.addWidget(self.status_lbl, stretch=1)

        self.progress = QProgressBar()
        self.progress.setFixedWidth(240)
        self.progress.setVisible(False)
        f_lay.addWidget(self.progress)

        self.btn_cancel_task = QPushButton("취소")
        self.btn_cancel_task.setFixedWidth(64)
        self.btn_cancel_task.setVisible(False)
        self.btn_cancel_task.clicked.connect(self._cancel_current_task)
        f_lay.addWidget(self.btn_cancel_task)

        root.addWidget(footer)

    def _connect_signals(self) -> None:
        # 내 PC 패널 시그널
        self.local_pane.upload_requested.connect(self._upload_local_paths)
        self.local_pane.upload_as_zip_requested.connect(self._upload_local_paths_as_zip)
        self.local_pane.extract_local_zip_requested.connect(self._extract_local_zip)
        self.local_pane.drive_drop_received.connect(self._download_selected_to_dir)
        self.local_pane.selection_changed.connect(self._update_transfer_buttons)

        # 중앙 버튼
        self.btn_big_upload.clicked.connect(self._on_big_upload_clicked)
        self.btn_big_download.clicked.connect(self._on_big_download_clicked)

        # 구글 드라이브 패널 시그널
        self.drive_pane.navigate_up_requested.connect(self._go_up)
        self.drive_pane.navigate_root_requested.connect(self._go_root)
        self.drive_pane.folder_opened.connect(self._open_drive_folder)
        self.drive_pane.file_open_requested.connect(self._open_drive_file)
        self.drive_pane.refresh_requested.connect(self._reload_drive)
        self.drive_pane.new_folder_requested.connect(self._create_drive_folder)
        self.drive_pane.upload_button_requested.connect(self._upload_via_file_dialog)
        self.drive_pane.download_button_requested.connect(self._download_via_dialog)
        self.drive_pane.select_button_requested.connect(self._select_for_analyzer)
        self.drive_pane.rename_requested.connect(self._rename_drive_entry)
        self.drive_pane.delete_requested.connect(self._trash_drive_entries)
        self.drive_pane.extract_zip_in_cloud_requested.connect(self._extract_drive_zip_in_cloud)
        self.drive_pane.search_global_requested.connect(self._search_drive_global)
        self.drive_pane.paths_dropped.connect(self._upload_local_paths)
        self.drive_pane.selection_changed.connect(self._update_transfer_buttons)
        self.drive_pane.set_external_drag_preparer(self._prepare_external_drag_files)

    def _toggle_local_pane(self, hidden: bool) -> None:
        self.local_card.setVisible(not hidden)
        self.center_panel.setVisible(not hidden)
        self.btn_toggle_local.setText("내 PC 창 보이기" if hidden else "내 PC 창 숨기기")

    # ---------- 사용자 인증 / 관리자 로그 / 시스템 트레이 ----------
    def _setup_tray(self) -> None:
        if not QSystemTrayIcon.isSystemTrayAvailable():
            return
        tray_icon = self.style().standardIcon(QStyle.StandardPixmap.SP_DriveNetIcon)
        self.setWindowIcon(tray_icon)
        self._tray = QSystemTrayIcon(tray_icon, self)
        self._tray.setToolTip("Cloud Explorer (클릭하여 열기)")

        menu = QMenu(self)
        act_open = QAction("Cloud Explorer 열기", self)
        act_open.triggered.connect(lambda: self.show_and_activate())
        menu.addAction(act_open)

        self._act_tray_logs = QAction("⚙ 관리자 메뉴 (로그 / 사용자 관리)", self)
        self._act_tray_logs.triggered.connect(self._open_admin_logs_silent)
        menu.addAction(self._act_tray_logs)

        menu.addSeparator()
        act_quit = QAction("완전 종료", self)
        act_quit.triggered.connect(self._quit_app)
        menu.addAction(act_quit)

        self._tray.setContextMenu(menu)
        self._tray.activated.connect(self._on_tray_activated)
        self._tray.show()

        # 관리자 전용 단축키 및 사용자 전환 단축키
        self._sc_admin = QShortcut(QKeySequence("Ctrl+Shift+L"), self)
        self._sc_admin.activated.connect(self._open_admin_logs_silent)
        self._sc_switch = QShortcut(QKeySequence("Ctrl+Shift+U"), self)
        self._sc_switch.activated.connect(self._switch_user)

    def _on_tray_activated(self, reason: QSystemTrayIcon.ActivationReason) -> None:
        if reason in (
            QSystemTrayIcon.ActivationReason.Trigger,
            QSystemTrayIcon.ActivationReason.DoubleClick,
        ):
            self.show_and_activate()

    def _refresh_user_ui(self) -> None:
        is_admin = is_admin_user(self._current_user)
        self.setWindowTitle("Cloud Explorer")
        self.btn_admin_logs.setVisible(is_admin)
        if self._act_tray_logs is not None:
            self._act_tray_logs.setVisible(is_admin)

    def _ensure_today_auth(self) -> bool:
        """자정이 지나 날짜가 바뀐 경우 당일 1회 재인증을 수행한다."""
        valid_user = load_today_session()
        if valid_user:
            if valid_user != self._current_user:
                self._current_user = valid_user
                self._refresh_user_ui()
            return True
        dlg = UserLoginDialog(
            self,
            subtitle="날짜가 변경되어 오늘 1회 사용자 인증이 필요합니다.\n승인된 이름을 입력해 주세요.",
        )
        if dlg.exec() == UserLoginDialog.DialogCode.Accepted and dlg.authenticated_user:
            self._current_user = dlg.authenticated_user
            self._refresh_user_ui()
            return True
        return False

    def show_and_activate(self, select_output_path: Optional[str] = None) -> None:
        """램 상주(트레이/최소화) 상태의 기존 창을 재인증 없이 즉시 복원한다."""
        if select_output_path:
            self._select_output_path = select_output_path
        self.showNormal()
        self.raise_()
        self.activateWindow()
        append_audit_log(self._current_user, "창 복원", "램 상주 단일 인스턴스 즉시 활성화")

    def _open_admin_logs_silent(self) -> None:
        """관리자(신보성) 로그인 상태일 때만 조용히 관리자 창을 연다 (일반 사용자는 무반응)."""
        if not is_admin_user(self._current_user):
            return
        dlg = AdminAuditLogDialog(self._current_user, self)
        dlg.exec()

    def _switch_user(self) -> None:
        prev_user = self._current_user
        dlg = UserLoginDialog(
            self,
            subtitle="전환할 승인 사용자 이름을 입력해 주세요.\n인증 성공 시 당일 세션이 새 사용자로 변경됩니다.",
        )
        if dlg.exec() == UserLoginDialog.DialogCode.Accepted and dlg.authenticated_user:
            self._current_user = dlg.authenticated_user
            self._refresh_user_ui()
            append_audit_log(self._current_user, "사용자 전환", f"{prev_user} → {self._current_user}")
            self.status_lbl.setText(f"👤 사용자 전환 완료: {self._current_user}")

    def _quit_app(self) -> None:
        append_audit_log(self._current_user, "완전 종료", "트레이 메뉴에서 종료")
        clear_session()
        self._really_quit = True
        if self._tray is not None:
            self._tray.hide()
        QApplication.instance().quit()

    def closeEvent(self, event: QCloseEvent) -> None:
        if not self._really_quit and self._tray is not None and self._tray.isVisible():
            event.ignore()
            self.hide()
            if not self._tray_notified:
                self._tray_notified = True
                self._tray.showMessage(
                    "Cloud Explorer",
                    "트레이에서 대기 중입니다. 다시 실행하거나 트레이 아이콘을 클릭하면 즉시 열립니다.\n(완전 종료: 트레이 아이콘 우클릭 → 완전 종료)",
                    QSystemTrayIcon.MessageIcon.Information,
                    3000,
                )
            return
        super().closeEvent(event)

    def _current_folder_id(self) -> Optional[str]:
        fid = self._stack[-1][0]
        if fid is None and self._client is not None and self._client.auth_mode == "oauth":
            return "root"
        return fid

    def _is_busy(self) -> bool:
        return self._worker is not None and self._worker.isRunning()

    def _set_busy(self, busy: bool, msg: str = "") -> None:
        in_folder = self._current_folder_id() is not None and not self._in_search_mode
        self.drive_pane.set_busy(busy, in_folder=in_folder)
        if not busy:
            self.drive_pane.set_path_text(self._build_path_text(), can_go_up=len(self._stack) > 1 or self._in_search_mode)
        self._update_transfer_buttons()
        if msg:
            self.status_lbl.setText(msg)

    def _build_path_text(self) -> str:
        if self._in_search_mode:
            return "🔍 드라이브 전체 검색 결과"
        return " / ".join(name for _, name in self._stack)

    def _update_transfer_buttons(self) -> None:
        busy = self._is_busy()
        can_upload = (
            not busy
            and self._client is not None
            and self._current_folder_id() is not None
            and not self._in_search_mode
            and len(self.local_pane.selected_paths()) > 0
        )
        can_download = (
            not busy
            and self._client is not None
            and self.local_pane.can_receive_download()
            and len(self.drive_pane.selected_entries()) > 0
        )
        self.btn_big_upload.setEnabled(can_upload)
        self.btn_big_download.setEnabled(can_download)

    def _connect_and_load(self) -> None:
        try:
            self._client = GoogleDriveClient()
        except Exception as exc:
            QMessageBox.critical(
                self,
                "구글 드라이브 연결 실패",
                f"구글 드라이브에 연결할 수 없습니다.\n\n{exc}",
            )
            self.status_lbl.setText("❌ 구글 드라이브 연결 실패")
            return

        self._load_account_info()
        self._reload_drive()

    def _load_account_info(self) -> None:
        if self._client is None:
            return
        self._info_worker = TaskWorker(self._client.get_account_info)
        self._info_worker.finished_ok.connect(self._on_account_info_loaded)
        self._info_worker.start()

    def _on_account_info_loaded(self, info: dict) -> None:
        email = info.get("email") or "rocautosystem@gmail.com"
        self.drive_pane.title_lbl.setText(f"☁️ 구글 드라이브 ({email})")

    def _reload_drive(self) -> None:
        if self._client is None or self._is_busy():
            return
        self._in_search_mode = False
        folder_id = self._current_folder_id()
        self.drive_pane.set_path_text(self._build_path_text(), can_go_up=len(self._stack) > 1)
        self._set_busy(True, "구글 드라이브 폴더 목록 불러오는 중...")
        self.progress.setRange(0, 0)
        self.progress.setVisible(True)

        fn = (
            self._client.list_shared_roots
            if folder_id is None
            else (lambda fid=folder_id: self._client.list_folder(fid))
        )
        self._worker = TaskWorker(fn)
        self._worker.finished_ok.connect(self._on_drive_list_loaded)
        self._worker.failed.connect(self._on_error)
        self._worker.start()

    def _on_drive_list_loaded(self, entries: list[DriveEntry]) -> None:
        self.progress.setVisible(False)
        self.progress.setRange(0, 100)
        self.drive_pane.set_entries(entries, clear_filter=not self._in_search_mode)
        self._set_busy(False, f"준비 완료 — 드라이브 항목 {len(entries)}개")

    def _open_drive_folder(self, entry: DriveEntry) -> None:
        if self._is_busy():
            return
        self._in_search_mode = False
        self._stack.append((entry.id, entry.name))
        self._reload_drive()

    def _go_up(self) -> None:
        if self._is_busy():
            return
        if self._in_search_mode:
            self._in_search_mode = False
            self._reload_drive()
            return
        if len(self._stack) > 1:
            self._stack.pop()
            self._reload_drive()

    def _go_root(self) -> None:
        if self._is_busy():
            return
        self._in_search_mode = False
        self._stack = [(None, "내 드라이브")]
        self._reload_drive()

    def _search_drive_global(self, keyword: str) -> None:
        if self._client is None or self._is_busy():
            return
        self._in_search_mode = True
        self._set_busy(True, f"구글 드라이브 전체 검색 중: '{keyword}'...")
        self.progress.setRange(0, 0)
        self.progress.setVisible(True)
        self._worker = TaskWorker(self._client.search_files, keyword)
        self._worker.finished_ok.connect(self._on_drive_list_loaded)
        self._worker.failed.connect(self._on_error)
        self._worker.start()

    def _create_drive_folder(self) -> None:
        folder_id = self._current_folder_id()
        if not folder_id or self._client is None or self._is_busy():
            return
        name, ok = QInputDialog.getText(self, "새 폴더 만들기", "구글 드라이브에 만들 새 폴더 이름:")
        if not ok or not name.strip():
            return
        self._set_busy(True, f"폴더 생성 중: {name.strip()}...")
        self.progress.setRange(0, 0)
        self.progress.setVisible(True)
        self._worker = TaskWorker(self._client.create_folder, name.strip(), folder_id)
        self._worker.finished_ok.connect(lambda _fid: self._reload_drive())
        self._worker.failed.connect(self._on_error)
        self._worker.start()

    def _rename_drive_entry(self, entry: DriveEntry) -> None:
        if self._client is None or self._is_busy():
            return
        new_name, ok = QInputDialog.getText(self, "이름 바꾸기", "새 이름:", text=entry.name)
        if not ok or not new_name.strip() or new_name.strip() == entry.name:
            return
        self._set_busy(True, f"이름 변경 중: {entry.name} → {new_name.strip()}...")
        self.progress.setRange(0, 0)
        self.progress.setVisible(True)
        self._worker = TaskWorker(self._client.rename_entry, entry.id, new_name.strip())
        self._worker.finished_ok.connect(lambda _: self._reload_drive())
        self._worker.failed.connect(self._on_error)
        self._worker.start()

    def _trash_drive_entries(self, entries: list[DriveEntry]) -> None:
        if not entries or self._client is None or self._is_busy():
            return
        names_preview = "\n".join(f"• {e.name}" for e in entries[:5])
        if len(entries) > 5:
            names_preview += f"\n... 외 {len(entries) - 5}개"
        ans = QMessageBox.question(
            self,
            "휴지통으로 이동",
            f"선택한 {len(entries)}개 항목을 구글 드라이브 휴지통으로 이동할까요?\n(휴지통에서 나중에 복구할 수 있습니다)\n\n{names_preview}",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if ans != QMessageBox.StandardButton.Yes:
            return
        self._set_busy(True, f"{len(entries)}개 항목 삭제(휴지통 이동) 중...")
        append_audit_log(
            self._current_user,
            "삭제(휴지통)",
            f"{len(entries)}개 항목: " + ", ".join(e.name for e in entries[:5]),
        )
        self.progress.setRange(0, 0)
        self.progress.setVisible(True)
        self._worker = TaskWorker(self._client.trash_entries, entries)
        self._worker.finished_ok.connect(lambda _: self._reload_drive())
        self._worker.failed.connect(self._on_error)
        self._worker.start()

    # ---------- 업로드 ----------
    def _on_big_upload_clicked(self) -> None:
        paths = self.local_pane.selected_paths()
        if paths:
            self._upload_local_paths(paths)

    def _upload_via_file_dialog(self) -> None:
        if not self._current_folder_id():
            return
        paths, _ = QFileDialog.getOpenFileNames(
            self,
            "구글 드라이브에 업로드할 파일 선택",
            self.local_pane.current_dir or os.path.expanduser("~"),
            "모든 파일 (*.*)",
        )
        if paths:
            self._upload_local_paths(paths)

    @staticmethod
    def _quick_count_files(local_paths: list[str], limit: int = 51) -> int:
        """업로드 대상에 폴더가 있을 때 파일이 limit개 이상인지 빠르게(최대 limit까지만) 카운트한다."""
        count = 0
        for p in local_paths:
            if os.path.isfile(p):
                count += 1
                if count >= limit:
                    return count
            elif os.path.isdir(p):
                for _r, _ds, fs in os.walk(p):
                    count += len(fs)
                    if count >= limit:
                        return count
        return count

    @staticmethod
    def _default_zip_name(local_paths: list[str]) -> str:
        if len(local_paths) == 1:
            base = os.path.basename(os.path.normpath(local_paths[0]))
            stem = os.path.splitext(base)[0] if os.path.isfile(local_paths[0]) else base
            return f"{stem}.zip"
        return "묶음파일.zip"

    def _upload_local_paths(self, local_paths: list[str]) -> None:
        if self._in_search_mode:
            QMessageBox.information(self, "업로드 안내", "검색 화면에서는 업로드할 수 없습니다.\n먼저 업로드할 드라이브 폴더로 이동해 주세요.")
            return
        folder_id = self._current_folder_id()
        if not folder_id or self._client is None or self._is_busy():
            return

        # 폴더 포함 & 파일 50개 이상이면 초고속 ZIP 묶음 업로드 선택 창 제공
        has_dir = any(os.path.isdir(p) for p in local_paths)
        if has_dir and self._quick_count_files(local_paths, limit=50) >= 50:
            default_zip = self._default_zip_name(local_paths)
            msg = QMessageBox(self)
            msg.setIcon(QMessageBox.Icon.Question)
            msg.setWindowTitle("초고속 ZIP 묶음 업로드 제안")
            msg.setText("파일이 많은 폴더(50개 이상)를 업로드하려고 합니다.")
            msg.setInformativeText(
                f"• [ZIP으로 묶어 초고속 업로드]: '{default_zip}' 파일 1개로 묶어 올립니다. (30~50배 빠름)\n"
                "  → 나중에 구글 드라이브에서 우클릭 [압축 풀기]로 바로 해제할 수 있습니다.\n"
                "• [폴더 그대로 업로드]: 모든 개별 파일을 그대로 올립니다."
            )
            btn_zip = msg.addButton("ZIP으로 묶어 초고속 업로드 (권장)", QMessageBox.ButtonRole.AcceptRole)
            btn_raw = msg.addButton("폴더 그대로 업로드", QMessageBox.ButtonRole.ActionRole)
            btn_cancel = msg.addButton("취소", QMessageBox.ButtonRole.RejectRole)
            msg.setDefaultButton(btn_zip)
            msg.exec()
            clicked = msg.clickedButton()
            if clicked == btn_cancel or clicked is None:
                return
            if clicked == btn_zip:
                self._upload_local_paths_as_zip(local_paths, zip_name=default_zip)
                return
            _ = btn_raw

        self._set_busy(True, f"업로드 준비 중 ({len(local_paths)}개 항목)...")
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setVisible(True)
        self.btn_cancel_task.setEnabled(True)
        self.btn_cancel_task.setVisible(True)
        self._worker = TaskWorker(
            self._client.upload_paths,
            local_paths,
            folder_id,
            pass_progress=True,
            pass_cancel=True,
        )
        self._worker.progress.connect(self._on_progress)
        self._worker.finished_ok.connect(self._on_upload_done)
        self._worker.cancelled.connect(self._on_task_cancelled)
        self._worker.failed.connect(self._on_error)
        self._worker.start()

    def _upload_local_paths_as_zip(self, local_paths: list[str], zip_name: Optional[str] = None) -> None:
        if self._in_search_mode:
            QMessageBox.information(self, "업로드 안내", "검색 화면에서는 업로드할 수 없습니다.\n먼저 업로드할 드라이브 폴더로 이동해 주세요.")
            return
        folder_id = self._current_folder_id()
        if not folder_id or self._client is None or self._is_busy():
            return
        target_zip = zip_name or self._default_zip_name(local_paths)
        self._set_busy(True, f"초고속 ZIP 업로드 준비 중: {target_zip}...")
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setVisible(True)
        self.btn_cancel_task.setEnabled(True)
        self.btn_cancel_task.setVisible(True)
        self._worker = TaskWorker(
            self._client.upload_paths_as_zip,
            local_paths,
            folder_id,
            target_zip,
            False,
            pass_progress=True,
            pass_cancel=True,
        )
        self._worker.progress.connect(self._on_progress)
        self._worker.finished_ok.connect(self._on_upload_done)
        self._worker.cancelled.connect(self._on_task_cancelled)
        self._worker.failed.connect(self._on_error)
        self._worker.start()

    def _extract_drive_zip_in_cloud(self, entry: DriveEntry) -> None:
        """오른쪽 구글 드라이브 ZIP 파일 우클릭 -> 다운로드 후 현재 구글 드라이브 폴더에 압축 해제."""
        if self._in_search_mode:
            QMessageBox.information(self, "안내", "검색 화면에서는 클라우드 압축 풀기를 할 수 없습니다.\n해당 폴더로 이동한 뒤 실행해 주세요.")
            return
        folder_id = self._current_folder_id()
        if not folder_id or self._client is None or self._is_busy() or not entry.is_zip:
            return
        self._set_busy(True, f"클라우드에 압축 풀기 준비 중: {entry.name}...")
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setVisible(True)
        self.btn_cancel_task.setEnabled(True)
        self.btn_cancel_task.setVisible(True)
        self._worker = TaskWorker(
            self._client.extract_zip_in_cloud,
            entry,
            folder_id,
            pass_progress=True,
            pass_cancel=True,
        )
        self._worker.progress.connect(self._on_progress)
        self._worker.finished_ok.connect(self._on_cloud_extract_done)
        self._worker.cancelled.connect(self._on_task_cancelled)
        self._worker.failed.connect(self._on_error)
        self._worker.start()

    def _on_cloud_extract_done(self, result: tuple) -> None:
        folder_name, count = result
        self.progress.setVisible(False)
        self.btn_cancel_task.setVisible(False)
        self.status_lbl.setText(f"✅ 클라우드에 압축 풀기 완료: '{folder_name}' ({count:,}개 파일)")
        self._load_account_info()
        self._reload_drive()

    def _extract_drive_zip(self, entry: DriveEntry) -> None:
        """오른쪽 구글 드라이브 ZIP 파일 우클릭 -> 내 PC로 고속 다운로드 후 자동 압축 해제."""
        if self._client is None or self._is_busy() or not entry.is_zip:
            return
        dest_dir = self.local_pane.current_dir or os.path.join(os.path.expanduser("~"), "Downloads")
        safe_dest = self._resolve_writable_dest_dir(dest_dir)
        if not safe_dest:
            return
        self._set_busy(True, f"ZIP 다운로드 및 압축 해제 준비 중: {entry.name}...")
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setVisible(True)
        self.btn_cancel_task.setEnabled(True)
        self.btn_cancel_task.setVisible(True)
        self._worker = TaskWorker(
            self._client.download_and_extract_zip,
            entry,
            safe_dest,
            pass_progress=True,
            pass_cancel=True,
        )
        self._worker.progress.connect(self._on_progress)
        self._worker.finished_ok.connect(self._on_extract_done)
        self._worker.cancelled.connect(self._on_task_cancelled)
        self._worker.failed.connect(self._on_error)
        self._worker.start()

    def _extract_local_zip(self, zip_path: str) -> None:
        """왼쪽 내 PC ZIP 파일 우클릭 -> 현재 PC 폴더에 안전 압축 해제."""
        if self._is_busy() or not os.path.isfile(zip_path):
            return
        dest_dir = os.path.dirname(zip_path)
        safe_dest = self._resolve_writable_dest_dir(dest_dir)
        if not safe_dest:
            return
        self._set_busy(True, f"압축 해제 중: {os.path.basename(zip_path)}...")
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setVisible(True)
        self.btn_cancel_task.setEnabled(True)
        self.btn_cancel_task.setVisible(True)
        self._worker = TaskWorker(
            extract_zip_safe,
            zip_path,
            safe_dest,
            pass_progress=True,
            pass_cancel=True,
        )
        self._worker.progress.connect(self._on_progress)
        self._worker.finished_ok.connect(self._on_extract_done)
        self._worker.cancelled.connect(self._on_task_cancelled)
        self._worker.failed.connect(self._on_error)
        self._worker.start()

    def _on_extract_done(self, result: tuple) -> None:
        out_dir, count = result
        self.progress.setVisible(False)
        self.btn_cancel_task.setVisible(False)
        self._set_busy(False, f"✅ 압축 해제 완료 ({count:,}개 파일) → {out_dir}")
        self.local_pane.refresh()

    def _on_upload_done(self, count: int) -> None:
        self.progress.setVisible(False)
        self.btn_cancel_task.setVisible(False)
        self.status_lbl.setText(f"✅ {count:,}개 파일 업로드 완료!")
        append_audit_log(self._current_user, "업로드", f"{count:,}개 파일 → {self._build_path_text()}")
        self._load_account_info()
        self._reload_drive()

    # ---------- 다운로드 ----------
    def _on_big_download_clicked(self) -> None:
        if not self.local_pane.can_receive_download():
            QMessageBox.information(self, "PC 폴더 선택", "왼쪽 '내 PC'에서 저장할 폴더 안으로 먼저 들어가 주세요.")
            return
        self._download_selected_to_dir(self.local_pane.current_dir)

    def _download_via_dialog(self) -> None:
        entries = self.drive_pane.selected_entries()
        if not entries:
            return
        start_dir = self.local_pane.current_dir or os.path.join(os.path.expanduser("~"), "Downloads")
        dest_dir = QFileDialog.getExistingDirectory(self, "내 PC에서 저장할 폴더 선택", start_dir)
        if dest_dir:
            self._download_selected_to_dir(dest_dir)

    def _resolve_writable_dest_dir(self, dest_dir: str) -> Optional[str]:
        """저장 대상 폴더의 쓰기 권한을 사전 확인하고, 보호 폴더면 초보자 친화적 대안을 제시한다."""
        if is_dir_writable(dest_dir):
            return dest_dir

        downloads_dir = os.path.join(os.path.expanduser("~"), "Downloads")
        if not os.path.isdir(downloads_dir):
            downloads_dir = os.path.expanduser("~")

        msg = QMessageBox(self)
        msg.setIcon(QMessageBox.Icon.Warning)
        msg.setWindowTitle("저장 폴더 권한 안내")
        msg.setText(f"선택한 폴더({dest_dir})에는 파일을 직접 저장할 수 없습니다.")
        msg.setInformativeText(
            "C:\\ 최상위나 Program Files 등은 Windows가 보호하는 시스템 폴더여서 일반 권한으로 저장이 제한됩니다.\n\n"
            f"대신 '다운로드' 폴더({downloads_dir})에 바로 저장하거나, 다른 폴더를 선택하시겠습니까?"
        )
        btn_dl = msg.addButton("다운로드 폴더에 저장", QMessageBox.ButtonRole.AcceptRole)
        btn_pick = msg.addButton("다른 폴더 직접 선택...", QMessageBox.ButtonRole.ActionRole)
        btn_cancel = msg.addButton("취소", QMessageBox.ButtonRole.RejectRole)
        msg.setDefaultButton(btn_dl)
        msg.exec()

        clicked = msg.clickedButton()
        if clicked == btn_dl:
            if is_dir_writable(downloads_dir):
                self.local_pane.navigate(downloads_dir)
                return downloads_dir
            QMessageBox.warning(self, "폴더 오류", f"다운로드 폴더에도 쓸 수 없습니다:\n{downloads_dir}")
            return None
        if clicked == btn_pick:
            picked = QFileDialog.getExistingDirectory(self, "파일을 저장할 PC 폴더 선택", downloads_dir)
            if not picked:
                return None
            if not is_dir_writable(picked):
                QMessageBox.warning(
                    self,
                    "저장 불가 폴더",
                    f"선택한 폴더({picked})도 쓰기 권한이 없습니다.\n'다운로드', '바탕화면', '문서' 등 사용자 폴더를 선택해 주세요.",
                )
                return None
            self.local_pane.navigate(picked)
            return picked
        _ = btn_cancel
        return None

    def _download_selected_to_dir(self, dest_dir: str) -> None:
        entries = self.drive_pane.selected_entries()
        if not entries or self._client is None or self._is_busy():
            return
        safe_dest = self._resolve_writable_dest_dir(dest_dir)
        if not safe_dest:
            return
        self._set_busy(True, f"다운로드 준비 중 ({len(entries)}개 항목)...")
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setVisible(True)
        self.btn_cancel_task.setEnabled(True)
        self.btn_cancel_task.setVisible(True)
        self._worker = TaskWorker(
            self._client.download_entries_to_dir,
            entries,
            safe_dest,
            pass_progress=True,
            pass_cancel=True,
        )
        self._worker.progress.connect(self._on_progress)
        self._worker.finished_ok.connect(lambda paths, d=safe_dest: self._on_download_done(paths, d))
        self._worker.cancelled.connect(self._on_task_cancelled)
        self._worker.failed.connect(self._on_error)
        self._worker.start()

    def _on_download_done(self, saved_paths: list[str], dest_dir: str) -> None:
        self.progress.setVisible(False)
        self.btn_cancel_task.setVisible(False)
        self._set_busy(False, f"✅ {len(saved_paths):,}개 파일 다운로드 완료 → {dest_dir}")
        append_audit_log(self._current_user, "다운로드", f"{len(saved_paths):,}개 파일 → {dest_dir}")
        self.local_pane.refresh()

    # ---------- 분석기 연동 선택 ----------
    def _select_for_analyzer(self) -> None:
        """구글 드라이브에서 선택한 폴더 또는 파일을 로컬 작업 폴더로 받아 VehicleDB_Analyzer에 전달한다."""
        if self._client is None or self._is_busy():
            return

        entries = self.drive_pane.selected_entries()
        selected_current_folder = False
        download_entries: list[DriveEntry] = []
        if entries:
            file_entries = [e for e in entries if not e.is_folder]
            if len(entries) > 1 and file_entries:
                download_entries = file_entries
                entry = file_entries[0]
            else:
                entry = entries[0]
                download_entries = [entry]
        elif not self._in_search_mode and len(self._stack) > 1:
            cur_id, cur_name = self._stack[-1]
            if not cur_id:
                return
            entry = DriveEntry(id=cur_id, name=cur_name, mime_type=FOLDER_MIME)
            download_entries = [entry]
            selected_current_folder = True
        else:
            QMessageBox.information(
                self,
                "항목 선택",
                "구글 드라이브에서 선택할 폴더나 파일(.vsb / .blf / .csv)을 먼저 클릭해 주세요.",
            )
            return

        base_work_root = os.path.join(
            os.environ.get("LOCALAPPDATA") or tempfile.gettempdir(),
            "VehicleDB_Analyzer",
            "cloud_work",
        )

        if entry.is_folder:
            drive_folder_id = entry.id
            if selected_current_folder:
                drive_display_path = self._build_path_text()
            elif self._in_search_mode:
                drive_display_path = entry.name
            else:
                drive_display_path = f"{self._build_path_text()} / {entry.name}"
            work_parent = os.path.join(base_work_root, sanitize_filename(drive_folder_id))
            local_target = os.path.join(work_parent, sanitize_filename(entry.name))
            local_root = local_target
            download_dest = work_parent
            is_folder = True
            entry_display_name = entry.name
        else:
            drive_folder_id = None if self._in_search_mode else self._current_folder_id()
            if not drive_folder_id:
                drive_folder_id = self._client.get_parent_folder_id(entry.id) or "root"
            entry_display_name = (
                f"{entry.name} 외 {len(download_entries) - 1}개"
                if len(download_entries) > 1
                else entry.name
            )
            if self._in_search_mode:
                drive_display_path = entry_display_name
                folder_label = sanitize_filename(drive_folder_id)
            else:
                drive_display_path = f"{self._build_path_text()} / {entry_display_name}"
                folder_label = sanitize_filename(self._stack[-1][1]) if len(self._stack) > 1 else sanitize_filename(drive_folder_id)
            work_dir = os.path.join(base_work_root, sanitize_filename(drive_folder_id), folder_label)
            local_target = ""
            local_root = work_dir
            download_dest = work_dir
            is_folder = False

        meta = {
            "drive_folder_id": drive_folder_id,
            "drive_display_path": drive_display_path,
            "drive_entry_name": entry_display_name,
            "is_folder": is_folder,
            "local_target": local_target,
            "local_root": local_root,
        }

        self._set_busy(True, f"분석기 연동 준비 중: {entry_display_name} 다운로드 중...")
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setVisible(True)
        self.btn_cancel_task.setEnabled(True)
        self.btn_cancel_task.setVisible(True)
        self._worker = TaskWorker(
            self._client.download_entries_to_dir,
            download_entries,
            download_dest,
            pass_progress=True,
            pass_cancel=True,
        )
        self._worker.progress.connect(self._on_progress)
        self._worker.finished_ok.connect(lambda paths, m=meta: self._on_select_download_done(paths, m))
        self._worker.cancelled.connect(self._on_task_cancelled)
        self._worker.failed.connect(self._on_error)
        self._worker.start()

    def _on_select_download_done(self, saved_paths: list[str], meta: dict) -> None:
        self.progress.setVisible(False)
        self.btn_cancel_task.setVisible(False)

        is_folder = bool(meta.get("is_folder"))
        local_path = meta.get("local_target") or ""
        if not is_folder:
            if saved_paths:
                local_path = saved_paths[0]
            else:
                self._set_busy(False, "❌ 선택한 파일을 다운로드하지 못했습니다.")
                QMessageBox.warning(self, "선택 실패", "선택한 파일을 다운로드하지 못했습니다.")
                return
        else:
            os.makedirs(local_path, exist_ok=True)

        payload = {
            "timestamp": time.time(),
            "local_path": os.path.abspath(local_path),
            "local_paths": [os.path.abspath(p) for p in saved_paths] if not is_folder else [],
            "local_root": os.path.abspath(meta.get("local_root") or local_path),
            "is_folder": is_folder,
            "drive_folder_id": meta.get("drive_folder_id") or "",
            "drive_display_path": meta.get("drive_display_path") or "",
            "drive_entry_name": meta.get("drive_entry_name") or "",
            "downloaded_count": len(saved_paths),
        }

        try:
            out_dir = os.path.dirname(os.path.abspath(self._select_output_path))
            if out_dir:
                os.makedirs(out_dir, exist_ok=True)
            tmp_path = f"{self._select_output_path}.tmp"
            with open(tmp_path, "w", encoding="utf-8") as fh:
                json.dump(payload, fh, ensure_ascii=False, indent=2)
            os.replace(tmp_path, self._select_output_path)
        except Exception as exc:
            self._set_busy(False, f"❌ 선택 정보 저장 실패: {exc}")
            QMessageBox.critical(self, "연동 오류", f"선택 정보를 저장하지 못했습니다:\n{exc}")
            return

        self._set_busy(
            False,
            f"✅ 분석기로 전달 완료: {payload['drive_entry_name']} ({len(saved_paths):,}개 파일)",
        )
        append_audit_log(
            self._current_user,
            "분석기 선택",
            f"{payload['drive_display_path'] or payload['drive_entry_name']} ({len(saved_paths):,}개 파일)",
        )
        self.showMinimized()

    # ---------- 파일 더블클릭 열기 ----------
    def _open_drive_file(self, entry: DriveEntry) -> None:
        if self._client is None or self._is_busy() or entry.is_folder:
            return
        self._set_busy(True, f"파일 여는 중: {entry.name}...")
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setVisible(True)
        self._worker = TaskWorker(self._client.download_file_to_cache, entry, pass_progress=True)
        self._worker.progress.connect(self._on_progress)
        self._worker.finished_ok.connect(self._on_open_file_done)
        self._worker.failed.connect(self._on_error)
        self._worker.start()

    def _on_open_file_done(self, local_path: str) -> None:
        self.progress.setVisible(False)
        self._set_busy(False, f"✅ 파일 열기: {os.path.basename(local_path)}")
        try:
            os.startfile(local_path)  # type: ignore[attr-defined]
        except Exception as exc:
            QMessageBox.warning(self, "파일 열기 실패", str(exc))

    # ---------- 외부 탐색기/바탕화면 드래그 다운로드 지원 ----------
    def _prepare_external_drag_files(self) -> list[str]:
        """외부 Windows 탐색기·바탕화면으로 드래그할 때 소용량/캐시 파일 경로를 즉시 준비한다."""
        if self._client is None or self._is_busy():
            return []
        entries = [e for e in self.drive_pane.selected_entries() if not e.is_folder]
        if not entries:
            return []

        ready_paths: list[str] = []
        total_uncached = sum(
            e.size_bytes for e in entries if self._client.get_cached_path(e) is None
        )
        # 이미 캐시되어 있거나 총 30MB 이하이면 즉시 준비 (외부 바탕화면 드롭 즉시 동작)
        if total_uncached <= 30 * 1024 * 1024:
            QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
            try:
                for e in entries:
                    cached = self._client.get_cached_path(e)
                    if cached:
                        ready_paths.append(cached)
                    else:
                        self.status_lbl.setText(f"드래그 준비 중: {e.name}...")
                        QApplication.processEvents()
                        ready_paths.append(self._client.download_file_to_cache(e))
            except Exception:
                pass
            finally:
                QApplication.restoreOverrideCursor()
        else:
            # 대용량 파일은 왼쪽 '내 PC' 패널로 드롭하면 비동기 진행률로 다운로드되도록 안내
            self.status_lbl.setText("💡 대용량 파일은 왼쪽 '내 PC' 창에 놓거나 [⬅ 다운로드] 버튼을 사용해 주세요.")
        return ready_paths

    # ---------- 공통 콜백 ----------
    def _cancel_current_task(self) -> None:
        if self._worker and self._worker.isRunning():
            self._worker.request_cancel()
            self.btn_cancel_task.setEnabled(False)
            self.status_lbl.setText("⏹ 작업 취소 중...")

    def _on_task_cancelled(self, msg: str) -> None:
        self.progress.setVisible(False)
        self.btn_cancel_task.setVisible(False)
        self._set_busy(False, f"⏹ {msg}")
        self.local_pane.refresh()
        self._reload_drive()

    def _on_progress(self, pct: int, msg: str) -> None:
        self.progress.setValue(pct)
        self.status_lbl.setText(msg)

    def _on_error(self, err_text: str) -> None:
        self.progress.setVisible(False)
        self.btn_cancel_task.setVisible(False)
        self._set_busy(False, "❌ 작업 중 오류가 발생했습니다.")
        QMessageBox.critical(self, "구글 드라이브 오류", err_text)
