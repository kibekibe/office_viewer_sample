"""CSV / TSV の表示・簡易編集 (セル編集、行・列の挿入削除、コピー&貼り付け、元に戻す)。"""
from __future__ import annotations

import codecs
import csv
import io
import os
import re
import tempfile

from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt, Signal
from PySide6.QtGui import QAction, QFontMetrics, QGuiApplication, QKeySequence, QUndoCommand, QUndoStack
from PySide6.QtWidgets import (
    QAbstractItemDelegate, QFileDialog, QMenu, QMessageBox, QPlainTextEdit, QStyledItemDelegate,
    QTableView, QVBoxLayout, QWidget,
)

# 保存形式: (ダイアログ表示名, 区切り文字, 文字コード, BOM)
SAVE_FORMATS = [
    ("CSV UTF-8 BOM付き・Excel向け (*.csv)", ",", "utf-8", True),
    ("CSV UTF-8 (*.csv)", ",", "utf-8", False),
    ("CSV Shift_JIS (*.csv)", ",", "cp932", False),
    ("TSV UTF-8 (*.tsv)", "\t", "utf-8", False),
    ("TSV Shift_JIS (*.tsv)", "\t", "cp932", False),
]
_NUM_RE = re.compile(r"^\s*[-+]?(?:\d{1,3}(?:,\d{3})+|\d*)(?:\.\d+)?(?:[eE][-+]?\d+)?%?\s*$")


def col_name(i: int) -> str:
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def decode_bytes(data: bytes) -> tuple[str, str, bool, bool]:
    """(テキスト, 文字コード, BOM有無, 読めない文字があったか) を返す。"""
    if data.startswith(codecs.BOM_UTF8):
        return data[3:].decode("utf-8", errors="replace"), "utf-8", True, False
    if data.startswith((codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE)):
        return data.decode("utf-16", errors="replace"), "utf-16", False, False
    for enc in ("utf-8", "cp932"):
        try:
            return data.decode(enc), enc, False, False
        except UnicodeDecodeError:
            pass
    return data.decode("utf-8", errors="replace"), "utf-8", False, True


def guess_delimiter(text: str, ext: str) -> str:
    default = "\t" if ext == ".tsv" else ","
    first = text.split("\n", 1)[0]
    if default in first:
        return default
    counts = {d: first.count(d) for d in (",", "\t", ";")}
    best = max(counts, key=counts.get)
    return best if counts[best] else default


def encoding_label(enc: str, bom: bool) -> str:
    name = {"utf-8": "UTF-8", "cp932": "Shift_JIS", "utf-16": "UTF-16"}.get(enc, enc)
    return name + (" (BOM付き)" if bom else "")


def delimiter_label(d: str) -> str:
    return {",": "カンマ区切り", "\t": "タブ区切り", ";": "セミコロン区切り"}.get(d, repr(d))


# ---------------------------------------------------------------------------- model
class CsvModel(QAbstractTableModel):
    """データは常に長方形 (全行が ncols 列) に保つ。末尾に空の行・列を 1 つずつ見せ、そこへの入力で表が広がる。"""

    def __init__(self, rows: list[list[str]], undo: QUndoStack, parent=None):
        super().__init__(parent)
        self.ncols = max((len(r) for r in rows), default=0)
        self.rows = [r + [""] * (self.ncols - len(r)) for r in rows]
        self.undo = undo

    # --- Qt API ---
    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self.rows) + 1

    def columnCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else self.ncols + 1

    def get(self, r: int, c: int) -> str:
        if r < len(self.rows) and c < self.ncols:
            return self.rows[r][c]
        return ""

    def data(self, index, role=Qt.DisplayRole):
        if not index.isValid():
            return None
        v = self.get(index.row(), index.column())
        if role == Qt.DisplayRole:
            return v.replace("\r\n", "\n").replace("\n", " ↵ ") if "\n" in v else v
        if role == Qt.EditRole:
            return v
        if role == Qt.ToolTipRole:
            return v if ("\n" in v or len(v) > 40) else None
        if role == Qt.TextAlignmentRole:
            return (Qt.AlignRight if v and _NUM_RE.match(v) else Qt.AlignLeft) | Qt.AlignVCenter
        return None

    def headerData(self, section, orientation, role=Qt.DisplayRole):
        if role == Qt.DisplayRole:
            return col_name(section) if orientation == Qt.Horizontal else str(section + 1)
        return None

    def flags(self, index):
        return Qt.ItemIsEnabled | Qt.ItemIsSelectable | Qt.ItemIsEditable

    def setData(self, index, value, role=Qt.EditRole):
        if role != Qt.EditRole or not index.isValid():
            return False
        value = "" if value is None else str(value)
        if value == self.get(index.row(), index.column()):
            return False
        self.undo.push(SetCellsCmd(self, [(index.row(), index.column(), value)], "セルの編集"))
        return True

    # --- 生データ操作 (undo コマンドから呼ぶ) ---
    def set_raw(self, r: int, c: int, v: str):
        self.ensure_size(r + 1, c + 1)
        self.rows[r][c] = v
        idx = self.index(r, c)
        self.dataChanged.emit(idx, idx)

    def ensure_size(self, nr: int, nc: int):
        if nc > self.ncols:
            self.insert_cols(self.ncols, nc - self.ncols)
        if nr > len(self.rows):
            self.insert_rows(len(self.rows), nr - len(self.rows))

    def truncate(self, nr: int, nc: int):
        if len(self.rows) > nr:
            self.remove_rows(nr, len(self.rows) - nr)
        if self.ncols > nc:
            self.remove_cols(nc, self.ncols - nc)

    def insert_rows(self, pos: int, count: int, data=None):
        self.beginInsertRows(QModelIndex(), pos, pos + count - 1)
        new = data if data is not None else [[""] * self.ncols for _ in range(count)]
        self.rows[pos:pos] = [list(r) for r in new]
        self.endInsertRows()

    def remove_rows(self, pos: int, count: int):
        self.beginRemoveRows(QModelIndex(), pos, pos + count - 1)
        removed = self.rows[pos:pos + count]
        del self.rows[pos:pos + count]
        self.endRemoveRows()
        return removed

    def insert_cols(self, pos: int, count: int, data=None):
        self.beginInsertColumns(QModelIndex(), pos, pos + count - 1)
        for i, row in enumerate(self.rows):
            row[pos:pos] = list(data[i]) if data is not None else [""] * count
        self.ncols += count
        self.endInsertColumns()

    def remove_cols(self, pos: int, count: int):
        self.beginRemoveColumns(QModelIndex(), pos, pos + count - 1)
        removed = [row[pos:pos + count] for row in self.rows]
        for row in self.rows:
            del row[pos:pos + count]
        self.ncols -= count
        self.endRemoveColumns()
        return removed


# ---------------------------------------------------------------------------- undo
class SetCellsCmd(QUndoCommand):
    """複数セルの値の変更。表の外への入力で広がった分は元に戻すときに縮める。"""

    def __init__(self, model: CsvModel, changes, text):
        super().__init__(text)
        self.m = model
        self.changes = changes
        self.old_size = (len(model.rows), model.ncols)
        self.olds = [model.get(r, c) for r, c, _ in changes]

    def redo(self):
        for r, c, v in self.changes:
            self.m.set_raw(r, c, v)

    def undo(self):
        for (r, c, _), v in zip(self.changes, self.olds):
            if r < len(self.m.rows) and c < self.m.ncols:
                self.m.set_raw(r, c, v)
        self.m.truncate(*self.old_size)


class RowsCmd(QUndoCommand):
    def __init__(self, model: CsvModel, pos, count, insert: bool):
        super().__init__("行の挿入" if insert else "行の削除")
        self.m, self.pos, self.count, self.insert = model, pos, count, insert
        self.saved = None

    def redo(self):
        if self.insert:
            self.m.insert_rows(self.pos, self.count)
        else:
            self.saved = self.m.remove_rows(self.pos, self.count)

    def undo(self):
        if self.insert:
            self.m.remove_rows(self.pos, self.count)
        else:
            self.m.insert_rows(self.pos, self.count, self.saved)


class ColsCmd(QUndoCommand):
    def __init__(self, model: CsvModel, pos, count, insert: bool):
        super().__init__("列の挿入" if insert else "列の削除")
        self.m, self.pos, self.count, self.insert = model, pos, count, insert
        self.saved = None

    def redo(self):
        if self.insert:
            self.m.insert_cols(self.pos, self.count)
        else:
            self.saved = self.m.remove_cols(self.pos, self.count)

    def undo(self):
        if self.insert:
            self.m.remove_cols(self.pos, self.count)
        else:
            self.m.insert_cols(self.pos, self.count, self.saved)


# ---------------------------------------------------------------------------- view
class CellDelegate(QStyledItemDelegate):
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


class CsvTable(QTableView):
    def __init__(self, owner: "CsvView"):
        super().__init__()
        self.owner = owner
        self.setItemDelegate(CellDelegate(self))
        self.setEditTriggers(QTableView.DoubleClicked | QTableView.EditKeyPressed | QTableView.AnyKeyPressed)
        self.setWordWrap(False)
        self.setStyleSheet("QTableView { gridline-color: #d9d9d9; }")
        self.setContextMenuPolicy(Qt.CustomContextMenu)
        self.customContextMenuRequested.connect(self._menu)
        self.horizontalHeader().setContextMenuPolicy(Qt.CustomContextMenu)
        self.horizontalHeader().customContextMenuRequested.connect(self._menu)
        self.verticalHeader().setContextMenuPolicy(Qt.CustomContextMenu)
        self.verticalHeader().customContextMenuRequested.connect(self._menu)

    def closeEditor(self, editor, hint):
        # Enter で確定したら Excel のように下のセルへ移動する
        if hint == QAbstractItemDelegate.SubmitModelCache:
            super().closeEditor(editor, QAbstractItemDelegate.NoHint)
            self._move(1, 0)
        else:
            super().closeEditor(editor, hint)

    def _move(self, dr, dc):
        cur = self.currentIndex()
        if not cur.isValid():
            return
        m = self.model()
        r = max(0, min(cur.row() + dr, m.rowCount() - 1))
        c = max(0, min(cur.column() + dc, m.columnCount() - 1))
        self.setCurrentIndex(m.index(r, c))

    def keyPressEvent(self, e):
        if self.state() != QTableView.EditingState:
            k = e.key()
            if k in (Qt.Key_Return, Qt.Key_Enter):
                self._move(-1 if e.modifiers() & Qt.ShiftModifier else 1, 0)
                return
            if k == Qt.Key_Delete:
                self.owner.clear_selection()
                return
        super().keyPressEvent(e)

    def _menu(self, pos):
        o = self.owner
        menu = QMenu(self)
        for text, slot, key in (("切り取り", o.cut, QKeySequence.Cut), ("コピー", o.copy, QKeySequence.Copy),
                                ("貼り付け", o.paste, QKeySequence.Paste), ("内容を消去", o.clear_selection, "Del")):
            a = QAction(text, menu)
            a.setShortcut(QKeySequence(key))
            a.triggered.connect(slot)
            menu.addAction(a)
        menu.addSeparator()
        menu.addAction("行を上に挿入", o.insert_rows)
        menu.addAction("行を削除", o.delete_rows)
        menu.addSeparator()
        menu.addAction("列を左に挿入", o.insert_cols)
        menu.addAction("列を削除", o.delete_cols)
        menu.exec(self.sender().mapToGlobal(pos) if self.sender() is not self else self.viewport().mapToGlobal(pos))


class CsvView(QWidget):
    status_changed = Signal()

    def __init__(self, path: str | None = None, parent=None):
        super().__init__(parent)
        self.path = path
        self.encoding, self.bom, self.delimiter = "utf-8", True, ","
        self.newline, self.trailing_newline, self.lossy = "\r\n", True, False
        rows: list[list[str]] = []
        if path:
            with open(path, "rb") as f:
                data = f.read()
            text, self.encoding, self.bom, self.lossy = decode_bytes(data)
            ext = os.path.splitext(path)[1].lower()
            self.delimiter = guess_delimiter(text, ext)
            self.newline = "\r\n" if "\r\n" in text else "\n"
            self.trailing_newline = text.endswith(("\n", "\r"))
            rows = list(csv.reader(io.StringIO(text, newline=""), delimiter=self.delimiter))

        self.undo_stack = QUndoStack(self)
        self.model = CsvModel(rows, self.undo_stack, self)
        self.table = CsvTable(self)
        self.table.setModel(self.model)
        self.base_pt = self.table.font().pointSizeF()
        self.zoom = 1.0
        self._fit_columns()
        self.undo_stack.cleanChanged.connect(self.status_changed)
        self.undo_stack.indexChanged.connect(self.status_changed)
        self.table.setCurrentIndex(self.model.index(0, 0))

        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.addWidget(self.table)
        if self.lossy:
            QMessageBox.warning(self, "文字コード", "文字コードを判別できず、一部の文字が正しく読み込めませんでした。\n"
                                "このまま保存すると、その文字は失われます。")

    # --- 表示 ---
    def _fit_columns(self):
        fm = QFontMetrics(self.table.font())
        sample = self.model.rows[:1000]
        for c in range(self.model.ncols):
            w = max((fm.horizontalAdvance(r[c].replace("\r\n", "\n").replace("\n", " ↵ ")) for r in sample),
                    default=0)
            self.table.setColumnWidth(c, max(50, min(w + 16, 400)))
        self.table.verticalHeader().setDefaultSectionSize(fm.height() + 8)

    def _apply_zoom(self, z):
        self.zoom = max(0.5, min(z, 3.0))
        f = self.table.font()
        f.setPointSizeF(self.base_pt * self.zoom)
        self.table.setFont(f)
        self._fit_columns()
        self.status_changed.emit()

    def zoom_in(self):
        self._apply_zoom(self.zoom * 1.2)

    def zoom_out(self):
        self._apply_zoom(self.zoom / 1.2)

    def zoom_reset(self):
        self._apply_zoom(1.0)

    def is_modified(self) -> bool:
        return not self.undo_stack.isClean()

    def tab_title(self) -> str:
        name = os.path.basename(self.path) if self.path else "無題.csv"
        return name + (" *" if self.is_modified() else "")

    def status_text(self) -> str:
        return (f"{encoding_label(self.encoding, self.bom)}  |  {delimiter_label(self.delimiter)}  |  "
                f"{len(self.model.rows)} 行 × {self.model.ncols} 列  |  {round(self.zoom * 100)}%"
                + ("  |  未保存の変更あり" if self.is_modified() else ""))

    # --- 選択範囲 ---
    def _selected(self):
        idx = self.table.selectionModel().selectedIndexes()
        if not idx and self.table.currentIndex().isValid():
            idx = [self.table.currentIndex()]
        return idx

    def _sel_rows(self):
        return sorted({i.row() for i in self._selected()})

    def _sel_cols(self):
        return sorted({i.column() for i in self._selected()})

    @staticmethod
    def _blocks(nums):
        """[1,2,3,7,8] → [(7,2),(1,3)] のように連続範囲を後ろから返す。"""
        out, start, prev = [], None, None
        for n in nums:
            if start is None:
                start = prev = n
            elif n == prev + 1:
                prev = n
            else:
                out.append((start, prev - start + 1))
                start = prev = n
        if start is not None:
            out.append((start, prev - start + 1))
        return list(reversed(out))

    # --- 編集操作 ---
    def undo(self):
        self.undo_stack.undo()

    def redo(self):
        self.undo_stack.redo()

    def clear_selection(self):
        changes = [(i.row(), i.column(), "") for i in self._selected() if self.model.get(i.row(), i.column())]
        if changes:
            self.undo_stack.push(SetCellsCmd(self.model, changes, "内容を消去"))

    def copy(self):
        idx = self._selected()
        if not idx:
            return
        r0, r1 = min(i.row() for i in idx), max(i.row() for i in idx)
        c0, c1 = min(i.column() for i in idx), max(i.column() for i in idx)
        r1, c1 = min(r1, max(len(self.model.rows) - 1, r0)), min(c1, max(self.model.ncols - 1, c0))
        buf = io.StringIO()
        w = csv.writer(buf, delimiter="\t", lineterminator="\r\n")
        for r in range(r0, r1 + 1):
            w.writerow([self.model.get(r, c) for c in range(c0, c1 + 1)])
        QGuiApplication.clipboard().setText(buf.getvalue())

    def cut(self):
        self.copy()
        self.clear_selection()

    def paste(self):
        text = QGuiApplication.clipboard().text()
        if not text:
            return
        if text.endswith("\r\n"):
            text = text[:-2]
        elif text.endswith("\n"):
            text = text[:-1]
        grid = list(csv.reader(io.StringIO(text, newline=""), delimiter="\t")) or [[""]]
        idx = self._selected()
        if not idx:
            return
        if len(grid) == 1 and len(grid[0]) == 1 and len(idx) > 1:
            changes = [(i.row(), i.column(), grid[0][0]) for i in idx]  # 1 つの値を選択範囲全体に貼る
        else:
            r0, c0 = min(i.row() for i in idx), min(i.column() for i in idx)
            changes = [(r0 + dr, c0 + dc, v) for dr, row in enumerate(grid) for dc, v in enumerate(row)]
        changes = [ch for ch in changes if ch[2] != self.model.get(ch[0], ch[1])]
        if changes:
            self.undo_stack.push(SetCellsCmd(self.model, changes, "貼り付け"))

    def insert_rows(self):
        rows = self._sel_rows() or [len(self.model.rows)]
        pos = min(rows[0], len(self.model.rows))
        self.undo_stack.push(RowsCmd(self.model, pos, len(rows), True))

    def delete_rows(self):
        rows = [r for r in self._sel_rows() if r < len(self.model.rows)]
        if not rows:
            return
        self.undo_stack.beginMacro("行の削除")
        for pos, count in self._blocks(rows):
            self.undo_stack.push(RowsCmd(self.model, pos, count, False))
        self.undo_stack.endMacro()

    def insert_cols(self):
        cols = self._sel_cols() or [self.model.ncols]
        pos = min(cols[0], self.model.ncols)
        self.undo_stack.push(ColsCmd(self.model, pos, len(cols), True))

    def delete_cols(self):
        cols = [c for c in self._sel_cols() if c < self.model.ncols]
        if not cols:
            return
        self.undo_stack.beginMacro("列の削除")
        for pos, count in self._blocks(cols):
            self.undo_stack.push(ColsCmd(self.model, pos, count, False))
        self.undo_stack.endMacro()

    # --- 保存 ---
    def _commit_editor(self):
        """編集中のセルがあれば確定させる。"""
        w = self.table.indexWidget(self.table.currentIndex()) or self.focusWidget()
        if self.table.state() == QTableView.EditingState and w is not None:
            self.table.commitData(w)
            self.table.closeEditor(w, QAbstractItemDelegate.NoHint)

    def save(self) -> bool:
        if not self.path:
            return self.save_as()
        return self._write(self.path, self.delimiter, self.encoding, self.bom)

    def save_as(self) -> bool:
        self._commit_editor()
        names = [f[0] for f in SAVE_FORMATS]
        current = next((f[0] for f in SAVE_FORMATS
                        if (f[1], f[2], f[3]) == (self.delimiter, self.encoding, self.bom)), names[0])
        start = self.path or os.path.join(os.path.expanduser("~"), "Documents", "無題.csv")
        path, chosen = QFileDialog.getSaveFileName(self, "名前を付けて保存", start, ";;".join(names), current)
        if not path:
            return False
        fmt = next(f for f in SAVE_FORMATS if f[0] == chosen) if chosen in names else SAVE_FORMATS[0]
        _, delim, enc, bom = fmt
        if not os.path.splitext(path)[1]:
            path += ".tsv" if delim == "\t" else ".csv"
        if not self._write(path, delim, enc, bom):
            return False
        self.path, self.delimiter, self.encoding, self.bom = path, delim, enc, bom
        self.status_changed.emit()
        return True

    def _write(self, path, delim, enc, bom) -> bool:
        self._commit_editor()
        buf = io.StringIO(newline="")
        csv.writer(buf, delimiter=delim, lineterminator=self.newline).writerows(self.model.rows)
        text = buf.getvalue()
        if not self.trailing_newline and text.endswith(self.newline):
            text = text[:-len(self.newline)]
        try:
            data = text.encode(enc)
        except UnicodeEncodeError as e:
            QMessageBox.warning(self, "保存できませんでした",
                                f"{encoding_label(enc, False)} では保存できない文字があります: {text[e.start:e.end]!r}\n"
                                "「名前を付けて保存」で UTF-8 を選んでください。")
            return False
        if bom:
            data = codecs.BOM_UTF8 + data
        # 書き込み途中で失敗しても元ファイルが壊れないよう、一時ファイルに書いてから置き換える
        folder = os.path.dirname(os.path.abspath(path))
        try:
            fd, tmp = tempfile.mkstemp(dir=folder, suffix=".tmp")
            with os.fdopen(fd, "wb") as f:
                f.write(data)
            os.replace(tmp, path)
        except OSError as e:
            QMessageBox.warning(self, "保存できませんでした", f"{path}\n\n{e}")
            try:
                os.remove(tmp)
            except Exception:
                pass
            return False
        self.undo_stack.setClean()
        self.status_changed.emit()
        return True
