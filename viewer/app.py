"""メインウィンドウ: 複数ファイルをタブで開く。"""
from __future__ import annotations

import os
import traceback

from PySide6.QtCore import Qt
from PySide6.QtGui import QAction, QKeySequence
from PySide6.QtWidgets import (
    QApplication, QFileDialog, QLabel, QMainWindow, QMessageBox, QStackedWidget, QTabWidget,
)

PPT_EXT = {".pptx", ".pptm", ".ppsx", ".ppsm", ".potx"}
XLS_EXT = {".xlsx", ".xlsm", ".xltx", ".xltm"}
FILTER = "Office ファイル (*.pptx *.pptm *.ppsx *.xlsx *.xlsm *.xltx);;PowerPoint (*.pptx *.pptm *.ppsx);;Excel (*.xlsx *.xlsm *.xltx);;すべて (*.*)"


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Office Viewer")
        self.resize(1280, 820)
        self.setAcceptDrops(True)

        self.tabs = QTabWidget()
        self.tabs.setTabsClosable(True)
        self.tabs.setMovable(True)
        self.tabs.setDocumentMode(True)
        self.tabs.tabCloseRequested.connect(self.close_tab)
        self.tabs.currentChanged.connect(lambda _: self._update_status())

        self.welcome = QLabel("ここに .pptx / .xlsx ファイルをドラッグ＆ドロップ\nまたは Ctrl+O で開く")
        self.welcome.setAlignment(Qt.AlignCenter)
        self.welcome.setStyleSheet("color: #888; font-size: 18px;")
        self.stack = QStackedWidget()
        self.stack.addWidget(self.welcome)
        self.stack.addWidget(self.tabs)
        self.setCentralWidget(self.stack)

        self._build_actions()
        self.status = QLabel()
        self.statusBar().addPermanentWidget(self.status)

    def _build_actions(self):
        def act(text, slot, shortcut=None):
            a = QAction(text, self)
            a.triggered.connect(slot)
            if shortcut:
                a.setShortcut(QKeySequence(shortcut))
            return a

        self.a_open = act("開く…", self.open_dialog, QKeySequence.Open)
        self.a_close = act("閉じる", lambda: self.close_tab(self.tabs.currentIndex()), QKeySequence.Close)
        self.a_quit = act("終了", self.close, QKeySequence.Quit)
        self.a_zin = act("拡大", lambda: self._call("zoom_in"), QKeySequence.ZoomIn)
        self.a_zout = act("縮小", lambda: self._call("zoom_out"), QKeySequence.ZoomOut)
        self.a_zfit = act("全体表示 / 100%", lambda: self._call("zoom_reset"), "Ctrl+0")
        self.a_show = act("スライドショー (最初から)", lambda: self._call("slideshow", False), "F5")
        self.a_show_cur = act("スライドショー (現在から)", lambda: self._call("slideshow", True), "Shift+F5")

        m = self.menuBar().addMenu("ファイル(&F)")
        m.addActions([self.a_open, self.a_close])
        m.addSeparator()
        m.addAction(self.a_quit)
        v = self.menuBar().addMenu("表示(&V)")
        v.addActions([self.a_zin, self.a_zout, self.a_zfit])
        v.addSeparator()
        v.addActions([self.a_show, self.a_show_cur])

        tb = self.addToolBar("main")
        tb.setMovable(False)
        tb.addActions([self.a_open])
        tb.addSeparator()
        tb.addActions([self.a_zout, self.a_zin, self.a_zfit])
        tb.addSeparator()
        tb.addAction(self.a_show)

    # --- ファイル操作 ---
    def open_dialog(self):
        paths, _ = QFileDialog.getOpenFileNames(self, "ファイルを開く", "", FILTER)
        for p in paths:
            self.open_file(p)

    def open_file(self, path: str):
        path = os.path.abspath(path)
        for i in range(self.tabs.count()):
            if getattr(self.tabs.widget(i), "path", None) == path:
                self.tabs.setCurrentIndex(i)
                return
        ext = os.path.splitext(path)[1].lower()
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            if ext in PPT_EXT:
                from .pptx_view import PptxView
                w = PptxView(path)
            elif ext in XLS_EXT:
                from .xlsx_view import XlsxView
                w = XlsxView(path)
            elif ext in (".ppt", ".xls"):
                raise ValueError("旧形式 (.ppt / .xls) には対応していません。\nOffice で .pptx / .xlsx に保存し直してください。")
            else:
                raise ValueError(f"対応していないファイル形式です: {ext or '(拡張子なし)'}")
        except Exception as e:
            QApplication.restoreOverrideCursor()
            traceback.print_exc()
            QMessageBox.warning(self, "開けませんでした", f"{os.path.basename(path)}\n\n{e}")
            return
        QApplication.restoreOverrideCursor()
        if hasattr(w, "status_changed"):
            w.status_changed.connect(self._update_status)
        if hasattr(w, "tabs"):
            w.tabs.currentChanged.connect(lambda _: self._update_status())
        i = self.tabs.addTab(w, os.path.basename(path))
        self.tabs.setTabToolTip(i, path)
        self.tabs.setCurrentIndex(i)
        self.stack.setCurrentWidget(self.tabs)
        w.setFocus()

    def close_tab(self, i: int):
        if i < 0:
            return
        w = self.tabs.widget(i)
        self.tabs.removeTab(i)
        w.deleteLater()
        if self.tabs.count() == 0:
            self.stack.setCurrentWidget(self.welcome)
        self._update_status()

    # --- 補助 ---
    def _call(self, name, *args):
        w = self.tabs.currentWidget()
        if w is not None and hasattr(w, name):
            getattr(w, name)(*args)
            self._update_status()

    def _update_status(self):
        w = self.tabs.currentWidget()
        self.status.setText(w.status_text() if w is not None and hasattr(w, "status_text") else "")
        is_ppt = w is not None and hasattr(w, "slideshow")
        self.a_show.setEnabled(is_ppt)
        self.a_show_cur.setEnabled(is_ppt)
        self.setWindowTitle(f"{os.path.basename(w.path)} - Office Viewer" if w is not None else "Office Viewer")

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        for url in e.mimeData().urls():
            if url.isLocalFile():
                self.open_file(url.toLocalFile())
