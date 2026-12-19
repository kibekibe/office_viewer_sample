"""CSV と xlsx で共通の、表を編集するための部品。"""
from __future__ import annotations

import csv
import io

from PySide6.QtCore import Qt
from PySide6.QtGui import QAction, QKeySequence
from PySide6.QtWidgets import QAbstractItemDelegate, QMenu, QPlainTextEdit, QStyledItemDelegate, QTableView


class MultilineEditDelegate(QStyledItemDelegate):
    """改行を含むセルは複数行エディタで編集する (1 行エディタだと改行が失われるため)。"""

    def createEditor(self, parent, option, index):
        if "\n" in (index.data(Qt.EditRole) or ""):
            ed = QPlainTextEdit(parent)
            ed.setFrameShape(QPlainTextEdit.Box)
            return ed
        return super().createEditor(parent, option, index)

    def setEditorData(self, editor, index):
        if isinstance(editor, QPlainTextEdit):
            editor.setPlainText(index.data(Qt.EditRole) or "")
        else:
            super().setEditorData(editor, index)

    def setModelData(self, editor, model, index):
        if isinstance(editor, QPlainTextEdit):
            text = editor.toPlainText()
            if "\r\n" in (index.data(Qt.EditRole) or ""):  # エディタは \n だけになるので元の改行コードに戻す
                text = text.replace("\n", "\r\n")
            model.setData(index, text, Qt.EditRole)
        else:
            super().setModelData(editor, model, index)

    def updateEditorGeometry(self, editor, option, index):
        r = option.rect
        if isinstance(editor, QPlainTextEdit):
            r = r.adjusted(0, 0, max(0, 250 - r.width()), r.height() * 4)
        editor.setGeometry(r)


class EditableTableMixin:
    """QTableView に混ぜて使う: Enter で下へ移動、Delete で消去、右クリックメニュー。

    self.owner は clear_selection / cut / copy / paste (と任意で insert_rows など) を持つこと。
    """

    def setup_editing(self, owner, structure_ops: bool):
        self.owner = owner
        self._structure_ops = structure_ops
        self.setEditTriggers(QTableView.DoubleClicked | QTableView.EditKeyPressed | QTableView.AnyKeyPressed)
        for w in (self, self.horizontalHeader(), self.verticalHeader()):
            w.setContextMenuPolicy(Qt.CustomContextMenu)
            w.customContextMenuRequested.connect(lambda pos, src=w: self._menu(src, pos))

    def closeEditor(self, editor, hint):
        # Enter で確定したら Excel のように下のセルへ移動する
        if hint == QAbstractItemDelegate.SubmitModelCache:
            super().closeEditor(editor, QAbstractItemDelegate.NoHint)
            self.move_current(1, 0)
        else:
            super().closeEditor(editor, hint)

    def move_current(self, dr, dc):
        cur = self.currentIndex()
        if not cur.isValid():
            return
        mdl = self.model()
        r = max(0, min(cur.row() + dr, mdl.rowCount() - 1))
        c = max(0, min(cur.column() + dc, mdl.columnCount() - 1))
        self.setCurrentIndex(mdl.index(r, c))

    def keyPressEvent(self, e):
        if self.state() != QTableView.EditingState:
            k = e.key()
            if k in (Qt.Key_Return, Qt.Key_Enter):
                self.move_current(-1 if e.modifiers() & Qt.ShiftModifier else 1, 0)
                return
            if k == Qt.Key_Delete:
                self.owner.clear_selection()
                return
        super().keyPressEvent(e)

    def _menu(self, src, pos):
        o = self.owner
        menu = QMenu(self)
        for text, slot, key in (("切り取り", o.cut, QKeySequence.Cut), ("コピー", o.copy, QKeySequence.Copy),
                                ("貼り付け", o.paste, QKeySequence.Paste), ("内容を消去", o.clear_selection, "Del")):
            a = QAction(text, menu)
            a.setShortcut(QKeySequence(key))
            a.triggered.connect(slot)
            menu.addAction(a)
        if self._structure_ops:
            menu.addSeparator()
            menu.addAction("行を上に挿入", o.insert_rows)
            menu.addAction("行を削除", o.delete_rows)
            menu.addSeparator()
            menu.addAction("列を左に挿入", o.insert_cols)
            menu.addAction("列を削除", o.delete_cols)
        target = self.viewport() if src is self else src
        menu.exec(target.mapToGlobal(pos))


def selection_bounds(indexes):
    """選択されたセルを囲む範囲 (r0, c0, r1, c1)。"""
    rows = [i.row() for i in indexes]
    cols = [i.column() for i in indexes]
    return min(rows), min(cols), max(rows), max(cols)


def grid_to_tsv(grid) -> str:
    """Excel と同じ形式 (タブ区切り・CRLF・必要なら引用符) でクリップボード用の文字列にする。"""
    buf = io.StringIO()
    csv.writer(buf, delimiter="\t", lineterminator="\r\n").writerows(grid)
    return buf.getvalue()


def tsv_to_grid(text: str) -> list[list[str]]:
    if text.endswith("\r\n"):
        text = text[:-2]
    elif text.endswith("\n"):
        text = text[:-1]
    return list(csv.reader(io.StringIO(text, newline=""), delimiter="\t")) or [[""]]


def paste_targets(grid, indexes):
    """貼り付け先の [(行, 列, 値)]。1 つの値を複数セルに貼るときは選択範囲全体に入れる。"""
    if len(grid) == 1 and len(grid[0]) == 1 and len(indexes) > 1:
        return [(i.row(), i.column(), grid[0][0]) for i in indexes]
    r0, c0, _, _ = selection_bounds(indexes)
    return [(r0 + dr, c0 + dc, v) for dr, row in enumerate(grid) for dc, v in enumerate(row)]
