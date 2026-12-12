"""오른쪽 패널: 구글 드라이브 탐색기 (드래그&드롭 업로드/다운로드, 검색, 우클릭 메뉴 지원)."""
from __future__ import annotations

import os
from typing import Callable, Optional

from PySide6.QtCore import QMimeData, QPoint, Qt, QUrl, Signal
from PySide6.QtGui import QAction, QDrag, QDragEnterEvent, QDragLeaveEvent, QDragMoveEvent, QDropEvent, QMouseEvent
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMenu,
    QPushButton,
    QStyle,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from core.gdrive_client import DriveEntry
from ui.local_pane import MIME_DRIVE_DRAG, MIME_SOURCE


class _DriveTableWidget(QTableWidget):
    """구글 드라이브 테이블: 외부/내PC 드롭 업로드 + 외부/내PC 드래그 다운로드."""

    paths_dropped = Signal(list)

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(0, 4, parent)
        self.setAcceptDrops(True)
        self.viewport().setAcceptDrops(True)
        self._drag_start_pos: Optional[QPoint] = None
        self._prepare_external_drag: Optional[Callable[[], list[str]]] = None
        self._has_selection: Optional[Callable[[], bool]] = None

    def set_drag_callbacks(
        self,
        has_selection_fn: Callable[[], bool],
        prepare_external_drag_fn: Callable[[], list[str]],
    ) -> None:
        self._has_selection = has_selection_fn
        self._prepare_external_drag = prepare_external_drag_fn

    def _set_drop_highlight(self, active: bool) -> None:
        self.setProperty("dropActive", active)
        self.style().unpolish(self)
        self.style().polish(self)

    @staticmethod
    def _extract_local_paths(mime: QMimeData) -> list[str]:
        if not mime.hasUrls() or mime.hasFormat(MIME_DRIVE_DRAG):
            return []
        result: list[str] = []
        for url in mime.urls():
            if url.isLocalFile():
                p = url.toLocalFile()
                if os.path.isfile(p) or os.path.isdir(p):
                    result.append(p)
        return result

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if self._extract_local_paths(event.mimeData()):
            self._set_drop_highlight(True)
            event.acceptProposedAction()
            return
        event.ignore()

    def dragMoveEvent(self, event: QDragMoveEvent) -> None:
        if self._extract_local_paths(event.mimeData()):
            event.acceptProposedAction()
            return
        event.ignore()

    def dragLeaveEvent(self, event: QDragLeaveEvent) -> None:
        self._set_drop_highlight(False)
        super().dragLeaveEvent(event)

    def dropEvent(self, event: QDropEvent) -> None:
        self._set_drop_highlight(False)
        paths = self._extract_local_paths(event.mimeData())
        if paths:
            event.acceptProposedAction()
            self.paths_dropped.emit(paths)
            return
        event.ignore()

    def mousePressEvent(self, event: QMouseEvent) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self._drag_start_pos = event.position().toPoint()
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event: QMouseEvent) -> None:
        if not (event.buttons() & Qt.MouseButton.LeftButton) or self._drag_start_pos is None:
            super().mouseMoveEvent(event)
            return
        dist = (event.position().toPoint() - self._drag_start_pos).manhattanLength()
        if dist < QApplication.startDragDistance():
            super().mouseMoveEvent(event)
            return
        self._drag_start_pos = None
        if self._has_selection is None or not self._has_selection():
            return

        mime = QMimeData()
        mime.setData(MIME_DRIVE_DRAG, b"1")
        mime.setData(MIME_SOURCE, b"drive")

        # 외부 Windows 탐색기/바탕화면으로 드래그할 때도 동작하도록 캐시/소용량 파일 URL 준비
        if self._prepare_external_drag is not None:
            local_urls = self._prepare_external_drag()
            if local_urls:
                mime.setUrls([QUrl.fromLocalFile(p) for p in local_urls])

        drag = QDrag(self)
        drag.setMimeData(mime)
        drag.exec(Qt.DropAction.CopyAction)


class DriveExplorerPane(QWidget):
    """구글 드라이브 탐색기 패널 UI."""

    navigate_up_requested = Signal()
    navigate_root_requested = Signal()
    folder_opened = Signal(object)            # DriveEntry (folder)
    file_open_requested = Signal(object)      # DriveEntry (file)
    refresh_requested = Signal()
    new_folder_requested = Signal()
    upload_button_requested = Signal()
    download_button_requested = Signal()
    select_button_requested = Signal()
    rename_requested = Signal(object)                # DriveEntry
    delete_requested = Signal(list)                  # list[DriveEntry]
    extract_zip_in_cloud_requested = Signal(object)  # DriveEntry (.zip -> 클라우드에 풀기)
    search_global_requested = Signal(str)            # keyword
    paths_dropped = Signal(list)              # list[str]
    selection_changed = Signal(int)

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self._entries: list[DriveEntry] = []
        self._visible_entries: list[DriveEntry] = []
        self._build_ui()

    def _build_ui(self) -> None:
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(6)

        # 패널 제목
        title_row = QHBoxLayout()
        self.title_lbl = QLabel("☁️ 구글 드라이브")
        self.title_lbl.setObjectName("PaneTitle")
        title_row.addWidget(self.title_lbl)
        title_row.addStretch(1)
        self.count_lbl = QLabel("연결 중...")
        self.count_lbl.setObjectName("MutedLabel")
        title_row.addWidget(self.count_lbl)
        lay.addLayout(title_row)

        # 주요 작업 버튼 바
        action_row = QHBoxLayout()
        action_row.setSpacing(4)

        self.btn_root = QPushButton("🏠 내 드라이브")
        self.btn_root.setObjectName("QuickBtn")
        self.btn_root.clicked.connect(self.navigate_root_requested.emit)

        self.btn_new_folder = QPushButton("+ 새 폴더")
        self.btn_new_folder.setObjectName("QuickBtn")
        self.btn_new_folder.clicked.connect(self.new_folder_requested.emit)

        self.btn_upload = QPushButton("⬆ 파일 업로드")
        self.btn_upload.setObjectName("QuickBtn")
        self.btn_upload.setToolTip("PC에서 파일을 선택해 현재 드라이브 폴더에 업로드")
        self.btn_upload.clicked.connect(self.upload_button_requested.emit)

        self.btn_download = QPushButton("⬇ 내 PC로 저장")
        self.btn_download.setObjectName("QuickBtn")
        self.btn_download.setToolTip("선택한 항목을 내 PC 원하는 폴더에 저장")
        self.btn_download.setEnabled(False)
        self.btn_download.clicked.connect(self.download_button_requested.emit)

        self.btn_select = QPushButton("✔ 선택")
        self.btn_select.setObjectName("SelectBtn")
        self.btn_select.setToolTip("선택한 폴더 또는 파일을 차량 평가 데이터 분석기에 입력합니다")
        self.btn_select.setEnabled(False)
        self.btn_select.clicked.connect(self.select_button_requested.emit)

        action_row.addWidget(self.btn_root)
        action_row.addWidget(self.btn_new_folder)
        action_row.addWidget(self.btn_upload)
        action_row.addWidget(self.btn_download)
        action_row.addWidget(self.btn_select)
        action_row.addStretch(1)
        lay.addLayout(action_row)

        # 경로 & 이동 바
        nav_row = QHBoxLayout()
        nav_row.setSpacing(4)

        self.btn_up = QPushButton("▲")
        self.btn_up.setToolTip("상위 폴더로 이동")
        self.btn_up.setFixedWidth(32)
        self.btn_up.setEnabled(False)
        self.btn_up.clicked.connect(self.navigate_up_requested.emit)

        self.path_lbl = QLineEdit("내 드라이브")
        self.path_lbl.setReadOnly(True)

        self.btn_refresh = QPushButton("↻")
        self.btn_refresh.setToolTip("새로고침")
        self.btn_refresh.setFixedWidth(32)
        self.btn_refresh.clicked.connect(self.refresh_requested.emit)

        nav_row.addWidget(self.btn_up)
        nav_row.addWidget(self.path_lbl, stretch=1)
        nav_row.addWidget(self.btn_refresh)
        lay.addLayout(nav_row)

        # 검색 바 (현재 폴더 필터 + 전체 드라이브 검색)
        search_row = QHBoxLayout()
        search_row.setSpacing(4)
        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText("🔍 현재 폴더 필터 또는 검색어 입력 후 [전체 검색]...")
        self.search_edit.setClearButtonEnabled(True)
        self.search_edit.textChanged.connect(self._render_entries)
        self.search_edit.returnPressed.connect(self._trigger_global_search)

        self.btn_search_all = QPushButton("전체 검색")
        self.btn_search_all.clicked.connect(self._trigger_global_search)

        search_row.addWidget(self.search_edit, stretch=1)
        search_row.addWidget(self.btn_search_all)
        lay.addLayout(search_row)

        # 드라이브 테이블
        self.tbl = _DriveTableWidget(self)
        self.tbl.setHorizontalHeaderLabels(["이름", "종류", "크기", "수정일"])
        self.tbl.setAlternatingRowColors(True)
        self.tbl.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tbl.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.tbl.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tbl.verticalHeader().setVisible(False)
        self.tbl.setShowGrid(False)
        self.tbl.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        self.tbl.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        self.tbl.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        self.tbl.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        self.tbl.cellDoubleClicked.connect(self._on_double_click)
        self.tbl.itemSelectionChanged.connect(self._on_selection_changed)
        self.tbl.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.tbl.customContextMenuRequested.connect(self._open_context_menu)
        self.tbl.paths_dropped.connect(self.paths_dropped.emit)
        lay.addWidget(self.tbl, stretch=1)

    def set_external_drag_preparer(self, fn: Callable[[], list[str]]) -> None:
        self.tbl.set_drag_callbacks(lambda: len(self.selected_entries()) > 0, fn)

    def set_path_text(self, text: str, can_go_up: bool) -> None:
        self.path_lbl.setText(text)
        self.btn_up.setEnabled(can_go_up)
        self.btn_select.setEnabled(len(self.selected_entries()) > 0 or can_go_up)

    def set_entries(self, entries: list[DriveEntry], clear_filter: bool = True) -> None:
        self._entries = list(entries)
        if clear_filter:
            self.search_edit.blockSignals(True)
            self.search_edit.clear()
            self.search_edit.blockSignals(False)
        self._render_entries()

    def set_busy(self, busy: bool, in_folder: bool) -> None:
        self.btn_root.setEnabled(not busy)
        self.btn_refresh.setEnabled(not busy)
        self.btn_new_folder.setEnabled(not busy and in_folder)
        self.btn_upload.setEnabled(not busy and in_folder)
        self.btn_search_all.setEnabled(not busy)
        self.tbl.setEnabled(not busy)
        if busy:
            self.btn_up.setEnabled(False)
            self.btn_download.setEnabled(False)
            self.btn_select.setEnabled(False)
        else:
            self._on_selection_changed()

    def _render_entries(self) -> None:
        kw = self.search_edit.text().strip().lower()
        if kw:
            self._visible_entries = [e for e in self._entries if kw in e.name.lower()]
        else:
            self._visible_entries = list(self._entries)

        self.tbl.setRowCount(len(self._visible_entries))
        dir_icon = self.style().standardIcon(QStyle.StandardPixmap.SP_DirIcon)
        file_icon = self.style().standardIcon(QStyle.StandardPixmap.SP_FileIcon)

        for r_i, e in enumerate(self._visible_entries):
            vals = [e.name, e.kind_text, e.size_text, e.modified_time]
            for c_i, txt in enumerate(vals):
                item = QTableWidgetItem(txt)
                if c_i == 0:
                    item.setIcon(dir_icon if e.is_folder else file_icon)
                    item.setToolTip(e.name)
                elif c_i in (1, 2, 3):
                    item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.tbl.setItem(r_i, c_i, item)

        self.count_lbl.setText(f"{len(self._visible_entries)}개 항목")
        self._on_selection_changed()

    def selected_entries(self) -> list[DriveEntry]:
        rows = sorted({idx.row() for idx in self.tbl.selectionModel().selectedRows()})
        return [self._visible_entries[r] for r in rows if 0 <= r < len(self._visible_entries)]

    def _on_selection_changed(self) -> None:
        sel = self.selected_entries()
        self.btn_download.setEnabled(len(sel) > 0)
        self.btn_select.setEnabled(len(sel) > 0 or self.btn_up.isEnabled())
        self.selection_changed.emit(len(sel))

    def _on_double_click(self, row: int, _col: int) -> None:
        if not (0 <= row < len(self._visible_entries)):
            return
        entry = self._visible_entries[row]
        if entry.is_folder:
            self.folder_opened.emit(entry)
        else:
            self.file_open_requested.emit(entry)

    def _trigger_global_search(self) -> None:
        kw = self.search_edit.text().strip()
        if kw:
            self.search_global_requested.emit(kw)
        else:
            self.refresh_requested.emit()

    def _open_context_menu(self, pos: QPoint) -> None:
        menu = QMenu(self)
        sel = self.selected_entries()

        if sel:
            act_dl = QAction("⬇ 내 PC로 다운로드", self)
            act_dl.triggered.connect(self.download_button_requested.emit)
            menu.addAction(act_dl)

            if len(sel) == 1 and sel[0].is_zip:
                act_cloud_unzip = QAction("☁️ 클라우드에 압축 풀기", self)
                act_cloud_unzip.triggered.connect(lambda: self.extract_zip_in_cloud_requested.emit(sel[0]))
                menu.addAction(act_cloud_unzip)

            if len(sel) == 1 and not sel[0].is_folder:
                act_open = QAction("파일 열기 (미리보기)", self)
                act_open.triggered.connect(lambda: self.file_open_requested.emit(sel[0]))
                menu.addAction(act_open)

            if len(sel) == 1:
                act_rename = QAction("이름 바꾸기", self)
                act_rename.triggered.connect(lambda: self.rename_requested.emit(sel[0]))
                menu.addAction(act_rename)

            act_del = QAction("휴지통으로 이동 (삭제)", self)
            act_del.triggered.connect(lambda: self.delete_requested.emit(sel))
            menu.addAction(act_del)
            menu.addSeparator()

        act_new = QAction("+ 새 폴더 만들기", self)
        act_new.triggered.connect(self.new_folder_requested.emit)
        menu.addAction(act_new)

        act_up = QAction("⬆ 파일 업로드", self)
        act_up.triggered.connect(self.upload_button_requested.emit)
        menu.addAction(act_up)

        act_ref = QAction("↻ 새로고침", self)
        act_ref.triggered.connect(self.refresh_requested.emit)
        menu.addAction(act_ref)

        menu.exec(self.tbl.viewport().mapToGlobal(pos))
