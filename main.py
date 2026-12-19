"""Office Viewer — pptx / xlsx を表示するビューア。

使い方:
    python main.py [ファイル ...]
"""
import sys

from PySide6.QtCore import QTimer
from PySide6.QtWidgets import QApplication

from viewer.app import MainWindow


def main():
    app = QApplication(sys.argv)
    app.setApplicationName("Office Viewer")
    win = MainWindow()
    win.show()
    paths = sys.argv[1:]
    if paths:
        for path in paths:
            win.open_file(path)
    else:
        # ファイル指定なしで起動したら、ウィンドウ表示後にファイル選択ダイアログを開く
        QTimer.singleShot(0, win.open_dialog)
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
