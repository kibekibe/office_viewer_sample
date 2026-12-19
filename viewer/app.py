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
CSV_EXT = {".csv", ".tsv"}
FILTER = ("対応ファイル (*.pptx *.pptm *.ppsx *.xlsx *.xlsm *.xltx *.csv *.tsv);;"
          "PowerPoint (*.pptx *.pptm *.ppsx);;Excel (*.xlsx *.xlsm *.xltx);;CSV / TSV (*.csv *.tsv);;すべて (*.*)")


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

        self.welcome = QLabel("ここに .pptx / .xlsx / .csv / .tsv ファイルをドラッグ＆ドロップ\n"
                              "または Ctrl+O で開く (Ctrl+N で新しい CSV)")
        self.welcome.setAlignment(Qt.AlignCenter)
        self.welcome.setStyleSheet("color: #888; font-size: 18px;")
        self.stack = QStackedWidget()
        self.stack.addWidget(self.welcome)
        self.stack.addWidget(self.tabs)
        self.setCentralWidget(self.stack)

        self._build_actions()
        self.status = QLabel()
        self.statusBar().addPermanentWidget(self.status)
        self._update_status()

    def _build_actions(self):
        def act(text, slot, shortcut=None):
            a = QAction(text, self)
            a.triggered.connect(slot)
            if shortcut:
                a.setShortcut(QKeySequence(shortcut))
            return a

        self.a_new = act("新しい CSV", self.new_csv, QKeySequence.New)
        self.a_open = act("開く…", self.open_dialog, QKeySequence.Open)
        self.a_save = act("上書き保存", lambda: self._call("save"), QKeySequence.Save)
        self.a_save_as = act("名前を付けて保存…", lambda: self._call("save_as"), "Ctrl+Shift+S")
        self.a_close = act("閉じる", lambda: self.close_tab(self.tabs.currentIndex()), QKeySequence.Close)
        self.a_quit = act("終了", self.close, QKeySequence.Quit)

        self.a_undo = act("元に戻す", lambda: self._call("undo"), QKeySequence.Undo)
        self.a_redo = act("やり直し", lambda: self._call("redo"), "Ctrl+Y")
        self.a_cut = act("切り取り", lambda: self._call("cut"), QKeySequence.Cut)
        self.a_copy = act("コピー", lambda: self._call("copy"), QKeySequence.Copy)
        self.a_paste = act("貼り付け", lambda: self._call("paste"), QKeySequence.Paste)
        self.a_ins_row = act("行を上に挿入", lambda: self._call("insert_rows"))
        self.a_del_row = act("行を削除", lambda: self._call("delete_rows"))
        self.a_ins_col = act("列を左に挿入", lambda: self._call("insert_cols"))
        self.a_del_col = act("列を削除", lambda: self._call("delete_cols"))

        self.a_zin = act("拡大", lambda: self._call("zoom_in"), QKeySequence.ZoomIn)
        self.a_zout = act("縮小", lambda: self._call("zoom_out"), QKeySequence.ZoomOut)
        self.a_zfit = act("全体表示 / 100%", lambda: self._call("zoom_reset"), "Ctrl+0")
        self.a_show = act("スライドショー (最初から)", lambda: self._call("slideshow", False), "F5")
        self.a_show_cur = act("スライドショー (現在から)", lambda: self._call("slideshow", True), "Shift+F5")

        m = self.menuBar().addMenu("ファイル(&F)")
        m.addActions([self.a_new, self.a_open, self.a_save, self.a_save_as, self.a_close])
        m.addSeparator()
        m.addAction(self.a_quit)
        e = self.menuBar().addMenu("編集(&E)")
        e.addActions([self.a_undo, self.a_redo])
        e.addSeparator()
        e.addActions([self.a_cut, self.a_copy, self.a_paste])
        e.addSeparator()
        e.addActions([self.a_ins_row, self.a_del_row, self.a_ins_col, self.a_del_col])
        v = self.menuBar().addMenu("表示(&V)")
        v.addActions([self.a_zin, self.a_zout, self.a_zfit])
        v.addSeparator()
        v.addActions([self.a_show, self.a_show_cur])

        tb = self.addToolBar("main")
        tb.setMovable(False)
        tb.addActions([self.a_open, self.a_save])
        tb.addSeparator()
        tb.addActions([self.a_undo, self.a_redo])
        tb.addSeparator()
        tb.addActions([self.a_zout, self.a_zin, self.a_zfit])
        tb.addSeparator()
        tb.addAction(self.a_show)

        # 現在のタブが対応している操作だけ有効にする (アクション → 必要なメソッド名)
        self._needs = {
            self.a_save: "save", self.a_save_as: "save_as", self.a_undo: "undo", self.a_redo: "redo",
            self.a_cut: "cut", self.a_copy: "copy", self.a_paste: "paste",
            self.a_ins_row: "insert_rows", self.a_del_row: "delete_rows",
            self.a_ins_col: "insert_cols", self.a_del_col: "delete_cols",
            self.a_zin: "zoom_in", self.a_zout: "zoom_out", self.a_zfit: "zoom_reset",
            self.a_show: "slideshow", self.a_show_cur: "slideshow", self.a_close: "status_text",
        }

    # --- ファイル操作 ---
    def open_dialog(self):
        paths, _ = QFileDialog.getOpenFileNames(self, "ファイルを開く", "", FILTER)
        for p in paths:
            self.open_file(p)

    def new_csv(self):
        from .csv_view import CsvView
        self._add_tab(CsvView(None), None)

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
            elif ext in CSV_EXT:
                from .csv_view import CsvView
                w = CsvView(path)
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
        self._add_tab(w, path)

    def _add_tab(self, w, path):
        if hasattr(w, "status_changed"):
            w.status_changed.connect(self._update_status)
        if hasattr(w, "tabs"):
            w.tabs.currentChanged.connect(lambda _: self._update_status())
        i = self.tabs.addTab(w, os.path.basename(path) if path else "")
        if path:
            self.tabs.setTabToolTip(i, path)
        self.tabs.setCurrentIndex(i)
        self.stack.setCurrentWidget(self.tabs)
        self._update_status()
        w.setFocus()

    def _confirm_close(self, w) -> bool:
        """未保存の変更があれば保存するか確認する。閉じてよければ True。"""
        if not (hasattr(w, "is_modified") and w.is_modified()):
            return True
        self.tabs.setCurrentWidget(w)
        ans = QMessageBox.question(
            self, "未保存の変更", f"{w.tab_title().rstrip(' *')} への変更を保存しますか？",
            QMessageBox.Save | QMessageBox.Discard | QMessageBox.Cancel, QMessageBox.Save)
        if ans == QMessageBox.Save:
            return w.save()
        return ans == QMessageBox.Discard

    def close_tab(self, i: int):
        if i < 0:
            return
        w = self.tabs.widget(i)
        if not self._confirm_close(w):
            return
        self.tabs.removeTab(self.tabs.indexOf(w))
        w.deleteLater()
        if self.tabs.count() == 0:
            self.stack.setCurrentWidget(self.welcome)
        self._update_status()

    def closeEvent(self, e):
        for i in range(self.tabs.count()):
            if not self._confirm_close(self.tabs.widget(i)):
                e.ignore()
                return
        e.accept()

    # --- 補助 ---
    def _call(self, name, *args):
        w = self.tabs.currentWidget()
        if w is not None and hasattr(w, name):
            getattr(w, name)(*args)
            self._update_status()

    def _update_status(self):
        w = self.tabs.currentWidget()
        self.status.setText(w.status_text() if w is not None and hasattr(w, "status_text") else "")
        for a, method in self._needs.items():
            a.setEnabled(w is not None and hasattr(w, method))
        if w is not None and hasattr(w, "undo_stack"):
            self.a_undo.setEnabled(w.undo_stack.canUndo())
            self.a_redo.setEnabled(w.undo_stack.canRedo())
        # タブ名 (未保存なら * を付ける) とツールチップを更新
        for i in range(self.tabs.count()):
            tw = self.tabs.widget(i)
            if hasattr(tw, "tab_title"):
                self.tabs.setTabText(i, tw.tab_title())
                if tw.path:
                    self.tabs.setTabToolTip(i, tw.path)
        if w is None:
            self.setWindowTitle("Office Viewer")
        else:
            title = w.tab_title() if hasattr(w, "tab_title") else os.path.basename(w.path)
            self.setWindowTitle(f"{title} - Office Viewer")

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        for url in e.mimeData().urls():
            if url.isLocalFile():
                self.open_file(url.toLocalFile())
