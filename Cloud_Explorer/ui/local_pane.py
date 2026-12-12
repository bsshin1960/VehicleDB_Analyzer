"""왼쪽 패널: Windows 탐색기 스타일의 '내 PC' 파일 탐색기 (양방향 드래그&드롭 지원)."""
from __future__ import annotations

import datetime
import os
import string
from typing import Optional

from PySide6.QtCore import QFileInfo, QMimeData, QPoint, Qt, QUrl, Signal
from PySide6.QtGui import QAction, QDrag, QDragEnterEvent, QDragLeaveEvent, QDragMoveEvent, QDropEvent, QMouseEvent
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QFileIconProvider,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMenu,
    QMessageBox,
    QPushButton,
    QStyle,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from core.gdrive_client import format_size, is_dir_writable

MIME_SOURCE = "application/x-cloudexplorer-source"
MIME_DRIVE_DRAG = "application/x-cloudexplorer-drive-drag"


class _LocalTableWidget(QTableWidget):
    """내 PC 파일 목록 테이블: 드래그(업로드용) + 드롭(구글 드라이브에서 다운로드용)."""

    drive_items_dropped = Signal()

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(0, 4, parent)
        self.setAcceptDrops(True)
        self.viewport().setAcceptDrops(True)
        self._drag_start_pos: Optional[QPoint] = None
        self._get_selected_paths = None

    def set_selected_paths_provider(self, fn) -> None:
        self._get_selected_paths = fn

    def _set_drop_highlight(self, active: bool) -> None:
        if active:
            self.setProperty("dropActive", True)
        else:
            self.setProperty("dropActive", False)
        self.style().unpolish(self)
        self.style().polish(self)

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if event.mimeData().hasFormat(MIME_DRIVE_DRAG):
            self._set_drop_highlight(True)
            event.acceptProposedAction()
            return
        event.ignore()

    def dragMoveEvent(self, event: QDragMoveEvent) -> None:
        if event.mimeData().hasFormat(MIME_DRIVE_DRAG):
            event.acceptProposedAction()
            return
        event.ignore()

    def dragLeaveEvent(self, event: QDragLeaveEvent) -> None:
        self._set_drop_highlight(False)
        super().dragLeaveEvent(event)

    def dropEvent(self, event: QDropEvent) -> None:
        self._set_drop_highlight(False)
        if event.mimeData().hasFormat(MIME_DRIVE_DRAG):
            event.acceptProposedAction()
            self.drive_items_dropped.emit()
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
        if self._get_selected_paths is None:
            return
        paths: list[str] = self._get_selected_paths()
        if not paths:
            return
        mime = QMimeData()
        mime.setUrls([QUrl.fromLocalFile(p) for p in paths])
        mime.setData(MIME_SOURCE, b"local")
        drag = QDrag(self)
        drag.setMimeData(mime)
        drag.exec(Qt.DropAction.CopyAction)


class LocalExplorerPane(QWidget):
    """Windows 탐색기처럼 익숙한 '내 PC' 탐색 패널."""

    upload_requested = Signal(list)            # 선택한 PC 파일/폴더 경로 리스트 업로드 요청
    upload_as_zip_requested = Signal(list)     # 선택한 PC 항목을 ZIP으로 묶어 초고속 업로드 요청
    extract_local_zip_requested = Signal(str)  # 선택한 로컬 ZIP 파일 압축 해제 요청
    drive_drop_received = Signal(str)          # 구글 드라이브에서 드롭됨 (대상 PC 폴더 경로)
    selection_changed = Signal(int)            # 선택된 항목 수 변경

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self._icon_provider = QFileIconProvider()
        self._history: list[str] = []
        self._current_dir: str = self._default_start_dir()
        self._all_items: list[tuple[str, bool, int, str]] = []  # (full_path, is_dir, size, mtime)
        self._visible_items: list[tuple[str, bool, int, str]] = []
        self._build_ui()
        self.navigate(self._current_dir, record_history=False)

    @staticmethod
    def _default_start_dir() -> str:
        home = os.path.expanduser("~")
        for cand in (os.path.join(home, "Desktop"), os.path.join(home, "Downloads"), home, os.getcwd()):
            if os.path.isdir(cand):
                try:
                    with os.scandir(cand):
                        return cand
                except OSError:
                    continue
        return os.getcwd()

    def _build_ui(self) -> None:
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(6)

        # 패널 제목
        title_row = QHBoxLayout()
        title_lbl = QLabel("💻 내 PC")
        title_lbl.setObjectName("PaneTitle")
        title_row.addWidget(title_lbl)
        title_row.addStretch(1)
        self.count_lbl = QLabel("0개 항목")
        self.count_lbl.setObjectName("MutedLabel")
        title_row.addWidget(self.count_lbl)
        lay.addLayout(title_row)

        # 자주 쓰는 폴더 바로가기
        quick_row = QHBoxLayout()
        quick_row.setSpacing(4)
        home = os.path.expanduser("~")
        shortcuts = [
            ("바탕화면", os.path.join(home, "Desktop")),
            ("다운로드", os.path.join(home, "Downloads")),
            ("문서", os.path.join(home, "Documents")),
            ("내 PC", ""),
        ]
        for label, target in shortcuts:
            btn = QPushButton(label)
            btn.setObjectName("QuickBtn")
            btn.clicked.connect(lambda _checked=False, p=target: self.navigate(p))
            quick_row.addWidget(btn)
        quick_row.addStretch(1)
        lay.addLayout(quick_row)

        # 주소창 & 툴바
        nav_row = QHBoxLayout()
        nav_row.setSpacing(4)

        self.btn_back = QPushButton("◀")
        self.btn_back.setToolTip("뒤로 가기")
        self.btn_back.setFixedWidth(32)
        self.btn_back.clicked.connect(self._go_back)

        self.btn_up = QPushButton("▲")
        self.btn_up.setToolTip("상위 폴더로 이동")
        self.btn_up.setFixedWidth(32)
        self.btn_up.clicked.connect(self._go_up)

        self.path_edit = QLineEdit()
        self.path_edit.setPlaceholderText("폴더 경로를 입력하고 Enter를 누르세요")
        self.path_edit.returnPressed.connect(self._on_path_entered)

        self.btn_new_folder = QPushButton("+ 새 폴더")
        self.btn_new_folder.setToolTip("현재 PC 폴더에 새 폴더 만들기")
        self.btn_new_folder.clicked.connect(self._create_new_folder)

        self.btn_refresh = QPushButton("↻")
        self.btn_refresh.setToolTip("새로고침")
        self.btn_refresh.setFixedWidth(32)
        self.btn_refresh.clicked.connect(self.refresh)

        nav_row.addWidget(self.btn_back)
        nav_row.addWidget(self.btn_up)
        nav_row.addWidget(self.path_edit, stretch=1)
        nav_row.addWidget(self.btn_new_folder)
        nav_row.addWidget(self.btn_refresh)
        lay.addLayout(nav_row)

        # 검색 필터
        self.filter_edit = QLineEdit()
        self.filter_edit.setPlaceholderText("🔍 현재 PC 폴더에서 파일 이름 검색...")
        self.filter_edit.setClearButtonEnabled(True)
        self.filter_edit.textChanged.connect(self._render_table)
        lay.addWidget(self.filter_edit)

        # Windows 보호 폴더(쓰기 불가) 안내 배너
        self.readonly_banner = QLabel(
            "⚠️ 이 폴더는 Windows 시스템 보호 폴더로 파일을 직접 저장할 수 없습니다. "
            "위의 [다운로드]·[바탕화면] 버튼 또는 하위 폴더를 선택해 주세요."
        )
        self.readonly_banner.setObjectName("WarnBanner")
        self.readonly_banner.setWordWrap(True)
        self.readonly_banner.setVisible(False)
        lay.addWidget(self.readonly_banner)

        # 파일 테이블
        self.tbl = _LocalTableWidget(self)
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
        self.tbl.set_selected_paths_provider(self.selected_paths)
        self.tbl.drive_items_dropped.connect(self._on_drive_items_dropped)
        lay.addWidget(self.tbl, stretch=1)

    @property
    def current_dir(self) -> str:
        return self._current_dir

    def can_receive_download(self) -> bool:
        return bool(self._current_dir) and os.path.isdir(self._current_dir)

    def is_current_dir_writable(self) -> bool:
        return is_dir_writable(self._current_dir)

    def navigate(self, path: str, record_history: bool = True) -> None:
        if path and not os.path.isdir(path):
            QMessageBox.warning(self, "폴더 열기 실패", f"폴더를 찾을 수 없습니다:\n{path}")
            return
        if record_history and self._current_dir != path:
            self._history.append(self._current_dir)
        self._current_dir = path
        self.filter_edit.blockSignals(True)
        self.filter_edit.clear()
        self.filter_edit.blockSignals(False)
        self.refresh()

    def refresh(self) -> None:
        self.btn_back.setEnabled(len(self._history) > 0)
        self.btn_up.setEnabled(bool(self._current_dir))
        writable = is_dir_writable(self._current_dir) if self._current_dir else False
        self.btn_new_folder.setEnabled(bool(self._current_dir) and writable)
        self.readonly_banner.setVisible(bool(self._current_dir) and not writable)
        self.path_edit.setText(self._current_dir if self._current_dir else "내 PC (드라이브 목록)")

        items: list[tuple[str, bool, int, str]] = []
        if not self._current_dir:
            # Windows 드라이브 목록 (C:\, D:\, ...)
            for letter in string.ascii_uppercase:
                drive = f"{letter}:\\"
                if os.path.exists(drive):
                    items.append((drive, True, 0, ""))
        else:
            try:
                with os.scandir(self._current_dir) as it:
                    for entry in it:
                        try:
                            is_dir = entry.is_dir(follow_symlinks=False)
                            st = entry.stat(follow_symlinks=False)
                            size = 0 if is_dir else st.st_size
                            mtime = datetime.datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M")
                            items.append((entry.path, is_dir, size, mtime))
                        except OSError:
                            continue
            except PermissionError:
                QMessageBox.warning(self, "접근 권한 없음", f"이 폴더에 접근할 수 없습니다:\n{self._current_dir}")
                return
            except OSError as exc:
                QMessageBox.warning(self, "폴더 읽기 오류", str(exc))
                return
            items.sort(key=lambda x: (not x[1], os.path.basename(x[0]).lower()))

        self._all_items = items
        self._render_table()

    def _render_table(self) -> None:
        keyword = self.filter_edit.text().strip().lower()
        if keyword:
            self._visible_items = [
                it for it in self._all_items
                if keyword in (os.path.basename(it[0]) or it[0]).lower()
            ]
        else:
            self._visible_items = list(self._all_items)

        self.tbl.setRowCount(len(self._visible_items))
        dir_fallback = self.style().standardIcon(QStyle.StandardPixmap.SP_DirIcon)
        file_fallback = self.style().standardIcon(QStyle.StandardPixmap.SP_FileIcon)

        for r_i, (full_path, is_dir, size, mtime) in enumerate(self._visible_items):
            display_name = os.path.basename(full_path) or full_path
            if not self._current_dir:
                kind = "로컬 디스크"
            elif is_dir:
                kind = "폴더"
            else:
                ext = os.path.splitext(display_name)[1].upper().lstrip(".")
                kind = f"{ext} 파일" if ext else "파일"

            size_txt = "-" if is_dir else format_size(size)
            vals = [display_name, kind, size_txt, mtime]
            icon = self._icon_provider.icon(QFileInfo(full_path))
            if icon.isNull():
                icon = dir_fallback if is_dir else file_fallback

            for c_i, txt in enumerate(vals):
                item = QTableWidgetItem(txt)
                if c_i == 0:
                    item.setIcon(icon)
                    item.setToolTip(full_path)
                elif c_i in (1, 2, 3):
                    item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.tbl.setItem(r_i, c_i, item)

        self.count_lbl.setText(f"{len(self._visible_items)}개 항목")
        self._on_selection_changed()

    def selected_paths(self) -> list[str]:
        rows = sorted({idx.row() for idx in self.tbl.selectionModel().selectedRows()})
        return [self._visible_items[r][0] for r in rows if 0 <= r < len(self._visible_items)]

    def _on_selection_changed(self) -> None:
        self.selection_changed.emit(len(self.selected_paths()))

    def _on_double_click(self, row: int, _col: int) -> None:
        if not (0 <= row < len(self._visible_items)):
            return
        full_path, is_dir, _, _ = self._visible_items[row]
        if is_dir:
            self.navigate(full_path)
        else:
            try:
                os.startfile(full_path)  # type: ignore[attr-defined]
            except Exception as exc:
                QMessageBox.warning(self, "파일 열기 실패", str(exc))

    def _go_back(self) -> None:
        if self._history:
            prev = self._history.pop()
            self.navigate(prev, record_history=False)

    def _go_up(self) -> None:
        if not self._current_dir:
            return
        parent = os.path.dirname(os.path.normpath(self._current_dir))
        if parent == self._current_dir or not parent:
            self.navigate("")
        else:
            self.navigate(parent)

    def _on_path_entered(self) -> None:
        text = self.path_edit.text().strip()
        if not text or text.startswith("내 PC"):
            self.navigate("")
        elif os.path.isdir(text):
            self.navigate(text)
        else:
            QMessageBox.warning(self, "경로 오류", f"존재하지 않는 폴더입니다:\n{text}")
            self.path_edit.setText(self._current_dir)

    def _create_new_folder(self) -> None:
        if not self._current_dir:
            return
        name, ok = QInputDialog.getText(self, "새 폴더 만들기", "새 폴더 이름:")
        if not ok or not name.strip():
            return
        target = os.path.join(self._current_dir, name.strip())
        try:
            os.makedirs(target, exist_ok=False)
            self.refresh()
        except FileExistsError:
            QMessageBox.information(self, "알림", "같은 이름의 폴더가 이미 존재합니다.")
        except Exception as exc:
            QMessageBox.warning(self, "폴더 생성 실패", str(exc))

    def _on_drive_items_dropped(self) -> None:
        if not self.can_receive_download():
            QMessageBox.information(self, "폴더 선택", "파일을 내려받을 PC 폴더 안으로 먼저 들어가 주세요.")
            return
        self.drive_drop_received.emit(self._current_dir)

    def _open_context_menu(self, pos: QPoint) -> None:
        menu = QMenu(self)
        paths = self.selected_paths()

        if paths:
            act_upload = QAction("⬆ 선택한 항목 구글 드라이브로 업로드", self)
            act_upload.triggered.connect(lambda: self.upload_requested.emit(paths))
            menu.addAction(act_upload)

            act_zip_up = QAction("📦 ZIP으로 묶어 초고속 업로드", self)
            act_zip_up.triggered.connect(lambda: self.upload_as_zip_requested.emit(paths))
            menu.addAction(act_zip_up)

            if len(paths) == 1 and os.path.isfile(paths[0]) and paths[0].lower().endswith(".zip"):
                act_unzip = QAction("📦 여기에 압축 풀기", self)
                act_unzip.triggered.connect(lambda: self.extract_local_zip_requested.emit(paths[0]))
                menu.addAction(act_unzip)

            if len(paths) == 1:
                act_open = QAction("열기", self)
                act_open.triggered.connect(lambda: self._open_single(paths[0]))
                menu.addAction(act_open)
            menu.addSeparator()

        if self._current_dir:
            act_new = QAction("+ 새 폴더 만들기", self)
            act_new.triggered.connect(self._create_new_folder)
            menu.addAction(act_new)

            act_explorer = QAction("Windows 탐색기에서 열기", self)
            act_explorer.triggered.connect(lambda: os.startfile(self._current_dir))  # type: ignore[attr-defined]
            menu.addAction(act_explorer)

        menu.exec(self.tbl.viewport().mapToGlobal(pos))

    def _open_single(self, path: str) -> None:
        if os.path.isdir(path):
            self.navigate(path)
        else:
            try:
                os.startfile(path)  # type: ignore[attr-defined]
            except Exception as exc:
                QMessageBox.warning(self, "파일 열기 실패", str(exc))
