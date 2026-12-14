"""사용자 이름 인증 대화상자 및 관리자 전용 암호화 접속 로그 뷰어."""
from __future__ import annotations

import csv
from datetime import datetime
from typing import Optional

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QDialog,
    QFileDialog,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from core.auth_audit import (
    ADMIN_USER,
    ALLOWED_USERS,
    append_audit_log,
    get_audit_log_path,
    is_admin_user,
    is_allowed_user,
    normalize_name,
    read_audit_logs_for_admin,
    save_today_session,
)

MAX_AUTH_ATTEMPTS = 3


class UserLoginDialog(QDialog):
    """허용된 사용자 이름 입력 인증 대화상자 (당일 1회 인증)."""

    def __init__(self, parent: Optional[QWidget] = None, subtitle: str = ""):
        super().__init__(parent)
        self.setWindowTitle("Cloud Explorer — 사용자 인증")
        self.setFixedWidth(400)
        self.setWindowFlags(self.windowFlags() & ~Qt.WindowType.WindowContextHelpButtonHint)

        self.authenticated_user: Optional[str] = None
        self._attempts = 0

        self.setStyleSheet(
            """
            QDialog {
                background-color: #F8FAFC;
                font-family: "Malgun Gothic", "Segoe UI", sans-serif;
                font-size: 9.5pt;
            }
            #TitleLbl {
                font-size: 12.5pt;
                font-weight: 700;
                color: #0D2137;
            }
            #SubLbl {
                color: #475569;
                font-size: 9pt;
            }
            #ErrLbl {
                color: #DC2626;
                font-size: 8.8pt;
                font-weight: 600;
            }
            QLineEdit {
                background-color: #FFFFFF;
                border: 1px solid #CBD5E1;
                border-radius: 6px;
                padding: 8px 10px;
                font-size: 10pt;
            }
            QLineEdit:focus {
                border: 1.5px solid #2563EB;
            }
            #OkBtn {
                background-color: #2563EB;
                color: #FFFFFF;
                border: none;
                border-radius: 6px;
                padding: 8px 18px;
                font-weight: 700;
            }
            #OkBtn:hover {
                background-color: #1D4ED8;
            }
            #CancelBtn {
                background-color: #FFFFFF;
                color: #334155;
                border: 1px solid #CBD5E1;
                border-radius: 6px;
                padding: 8px 16px;
                font-weight: 600;
            }
            #CancelBtn:hover {
                background-color: #F1F5F9;
            }
            """
        )

        lay = QVBoxLayout(self)
        lay.setContentsMargins(22, 20, 22, 18)
        lay.setSpacing(10)

        lbl_title = QLabel("🔒 Cloud Explorer 접근 인증")
        lbl_title.setObjectName("TitleLbl")
        lay.addWidget(lbl_title)

        info_txt = subtitle or (
            "승인된 사용자 이름을 입력해 주세요.\n"
            "오늘 한 번 인증하면 당일에는 다시 묻지 않습니다."
        )
        lbl_sub = QLabel(info_txt)
        lbl_sub.setObjectName("SubLbl")
        lbl_sub.setWordWrap(True)
        lay.addWidget(lbl_sub)

        self.ed_name = QLineEdit()
        self.ed_name.setPlaceholderText("사용자 이름 입력 (예: 홍길동)")
        self.ed_name.returnPressed.connect(self._on_submit)
        lay.addWidget(self.ed_name)

        self.lbl_err = QLabel("")
        self.lbl_err.setObjectName("ErrLbl")
        self.lbl_err.setVisible(False)
        lay.addWidget(self.lbl_err)

        btn_row = QHBoxLayout()
        btn_row.addStretch(1)
        self.btn_cancel = QPushButton("취소")
        self.btn_cancel.setObjectName("CancelBtn")
        self.btn_cancel.clicked.connect(self.reject)
        self.btn_ok = QPushButton("확인")
        self.btn_ok.setObjectName("OkBtn")
        self.btn_ok.setDefault(True)
        self.btn_ok.clicked.connect(self._on_submit)
        btn_row.addWidget(self.btn_cancel)
        btn_row.addWidget(self.btn_ok)
        lay.addLayout(btn_row)

        self.ed_name.setFocus()

    def _on_submit(self) -> None:
        entered = normalize_name(self.ed_name.text())
        if not entered:
            self.lbl_err.setText("이름을 입력해 주세요.")
            self.lbl_err.setVisible(True)
            self.ed_name.setFocus()
            return

        if is_allowed_user(entered):
            save_today_session(entered)
            role = "관리자" if is_admin_user(entered) else "일반 사용자"
            append_audit_log(entered, "로그인", f"당일 신규 인증 성공 ({role})")
            self.authenticated_user = entered
            self.accept()
            return

        self._attempts += 1
        append_audit_log(entered, "인증 실패", f"미승인 이름 입력 ({self._attempts}/{MAX_AUTH_ATTEMPTS}회)")
        remaining = MAX_AUTH_ATTEMPTS - self._attempts
        if remaining <= 0:
            QMessageBox.critical(
                self,
                "접근 거부",
                f"승인되지 않은 사용자입니다 ({MAX_AUTH_ATTEMPTS}회 실패).\n프로그램을 종료합니다.",
            )
            self.reject()
            return

        self.lbl_err.setText(f"승인되지 않은 이름입니다. (남은 시도: {remaining}회)")
        self.lbl_err.setVisible(True)
        self.ed_name.selectAll()
        self.ed_name.setFocus()


class AdminAuditLogDialog(QDialog):
    """관리자(신보성) 전용 암호화 접속 로그 열람 대화상자."""

    def __init__(self, requester: str, parent: Optional[QWidget] = None):
        super().__init__(parent)
        if not is_admin_user(requester):
            raise PermissionError(f"관리자({ADMIN_USER})만 로그를 열람할 수 있습니다.")

        self._requester = requester
        self._records: list[dict] = []

        self.setWindowTitle(f"📋 Cloud Explorer 접속 로그 — 관리자 전용 ({ADMIN_USER})")
        self.resize(920, 560)
        self.setWindowFlags(self.windowFlags() & ~Qt.WindowType.WindowContextHelpButtonHint)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(14, 14, 14, 12)
        lay.setSpacing(8)

        # 상단 필터 바
        top_row = QHBoxLayout()
        top_row.setSpacing(6)
        top_row.addWidget(QLabel("사용자:"))
        self.cb_user = QComboBox()
        self.cb_user.addItem("전체")
        for u in ALLOWED_USERS:
            self.cb_user.addItem(u)
        self.cb_user.addItem("(미승인/기타)")
        self.cb_user.currentIndexChanged.connect(self._render_table)
        top_row.addWidget(self.cb_user)

        self.ed_search = QLineEdit()
        self.ed_search.setPlaceholderText("작업/상세 내용/날짜 검색...")
        self.ed_search.setClearButtonEnabled(True)
        self.ed_search.textChanged.connect(self._render_table)
        top_row.addWidget(self.ed_search, stretch=1)

        self.btn_refresh = QPushButton("↻ 새로고침")
        self.btn_refresh.clicked.connect(self._load_logs)
        top_row.addWidget(self.btn_refresh)

        self.btn_export = QPushButton("CSV 내보내기")
        self.btn_export.clicked.connect(self._export_csv)
        top_row.addWidget(self.btn_export)
        lay.addLayout(top_row)

        # 로그 테이블
        self.tbl = QTableWidget(0, 5, self)
        self.tbl.setHorizontalHeaderLabels(["일시", "사용자", "PC", "작업", "상세 내용"])
        self.tbl.setAlternatingRowColors(True)
        self.tbl.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tbl.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tbl.verticalHeader().setVisible(False)
        self.tbl.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self.tbl.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        self.tbl.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        self.tbl.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        self.tbl.horizontalHeader().setSectionResizeMode(4, QHeaderView.ResizeMode.Stretch)
        lay.addWidget(self.tbl, stretch=1)

        # 하단 정보 바
        foot_row = QHBoxLayout()
        self.lbl_info = QLabel("")
        self.lbl_info.setStyleSheet("color: #64748B; font-size: 8.6pt;")
        foot_row.addWidget(self.lbl_info, stretch=1)
        btn_close = QPushButton("닫기")
        btn_close.clicked.connect(self.accept)
        foot_row.addWidget(btn_close)
        lay.addLayout(foot_row)

        self._load_logs()

    def _load_logs(self) -> None:
        try:
            self._records = list(reversed(read_audit_logs_for_admin(self._requester)))
        except Exception as exc:
            QMessageBox.critical(self, "로그 열람 오류", str(exc))
            self._records = []
        self._render_table()

    def _filtered_records(self) -> list[dict]:
        user_filter = self.cb_user.currentText()
        kw = self.ed_search.text().strip().lower()
        out: list[dict] = []
        for rec in self._records:
            u = str(rec.get("user") or "")
            if user_filter == "(미승인/기타)":
                if u in ALLOWED_USERS:
                    continue
            elif user_filter != "전체" and u != user_filter:
                continue
            if kw:
                hay = " ".join(str(rec.get(k) or "") for k in ("ts", "user", "host", "action", "detail")).lower()
                if kw not in hay:
                    continue
            out.append(rec)
        return out

    def _render_table(self) -> None:
        rows = self._filtered_records()
        self.tbl.setRowCount(len(rows))
        for r_i, rec in enumerate(rows):
            vals = [
                str(rec.get("ts") or ""),
                str(rec.get("user") or ""),
                str(rec.get("host") or ""),
                str(rec.get("action") or ""),
                str(rec.get("detail") or ""),
            ]
            for c_i, val in enumerate(vals):
                item = QTableWidgetItem(val)
                if c_i in (0, 1, 2, 3):
                    item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.tbl.setItem(r_i, c_i, item)
        self.lbl_info.setText(
            f"표시 {len(rows):,}건 / 전체 {len(self._records):,}건  |  🔒 암호화 로그: {get_audit_log_path()}"
        )

    def _export_csv(self) -> None:
        rows = self._filtered_records()
        if not rows:
            QMessageBox.information(self, "내보내기", "내보낼 로그가 없습니다.")
            return
        default_name = f"CloudExplorer_AuditLog_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
        out_path, _ = QFileDialog.getSaveFileName(
            self,
            "접속 로그 CSV 저장 (관리자 전용)",
            default_name,
            "CSV 파일 (*.csv)",
        )
        if not out_path:
            return
        try:
            with open(out_path, "w", encoding="utf-8-sig", newline="") as fh:
                writer = csv.writer(fh)
                writer.writerow(["일시", "사용자", "PC", "작업", "상세 내용"])
                for rec in rows:
                    writer.writerow(
                        [
                            rec.get("ts", ""),
                            rec.get("user", ""),
                            rec.get("host", ""),
                            rec.get("action", ""),
                            rec.get("detail", ""),
                        ]
                    )
            QMessageBox.information(self, "저장 완료", f"접속 로그 {len(rows):,}건을 저장했습니다:\n{out_path}")
        except Exception as exc:
            QMessageBox.critical(self, "저장 오류", str(exc))
