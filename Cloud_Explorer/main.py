"""Cloud Explorer 실행 진입점."""
from __future__ import annotations

import sys

from PySide6.QtWidgets import QApplication

from ui.main_window import CloudExplorerWindow


def main() -> int:
    app = QApplication(sys.argv)
    app.setApplicationName("Cloud Explorer")
    app.setStyle("Fusion")
    window = CloudExplorerWindow()
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
