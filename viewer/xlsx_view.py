"""xlsx / xlsm ビューア (openpyxl + QTableView)。"""
from __future__ import annotations

from openpyxl import load_workbook
from openpyxl.styles.colors import COLOR_INDEX
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet
from PySide6.QtCore import QAbstractTableModel, QModelIndex, QPoint, QRect, QRectF, Qt
from PySide6.QtGui import QColor, QFont, QFontMetrics, QImage, QPainter, QPen, QPolygon
from PySide6.QtWidgets import (
    QHBoxLayout, QLabel, QLineEdit, QStyle, QStyledItemDelegate, QTableView, QTabWidget,
    QVBoxLayout, QWidget,
)

from .numfmt import format_value
from .ooxml import EXCEL_THEME_ORDER, Theme, excel_tint, hex_to_qcolor

MAX_ROWS, MAX_COLS = 1_048_576, 16_384
EMU_PER_PX = 9525

_NAMED = {"red": "#FF0000", "blue": "#0000FF", "green": "#00FF00", "cyan": "#00FFFF",
          "magenta": "#FF00FF", "yellow": "#FFFF00", "white": "#FFFFFF", "black": "#000000"}

_BORDER_WIDTH = {"hair": 1, "thin": 1, "dotted": 1, "dashed": 1, "dashDot": 1, "dashDotDot": 1,
                 "medium": 2, "mediumDashed": 2, "mediumDashDot": 2, "mediumDashDotDot": 2,
                 "slantDashDot": 2, "thick": 3, "double": 3}
_BORDER_STYLE = {"dotted": Qt.DotLine, "hair": Qt.DotLine, "dashed": Qt.DashLine,
                 "mediumDashed": Qt.DashLine, "dashDot": Qt.DashDotLine,
                 "mediumDashDot": Qt.DashDotLine, "slantDashDot": Qt.DashDotLine,
                 "dashDotDot": Qt.DashDotDotLine, "mediumDashDotDot": Qt.DashDotDotLine}


def xl_color(color, theme: Theme) -> QColor | None:
    """openpyxl の Color を QColor にする。"""
    if color is None:
        return None
    try:
        t = color.type
        if t == "rgb":
            v = color.rgb
            q = hex_to_qcolor(v) if isinstance(v, str) else None
        elif t == "theme":
            idx = color.theme
            name = EXCEL_THEME_ORDER[idx] if 0 <= idx < len(EXCEL_THEME_ORDER) else "dk1"
            q = hex_to_qcolor(theme.colors.get(name))
        elif t == "indexed":
            idx = color.indexed
            if idx == 64:
                q = QColor("black")
            elif idx == 65:
                q = QColor("white")
            elif 0 <= idx < len(COLOR_INDEX):
                q = hex_to_qcolor(COLOR_INDEX[idx])
            else:
                q = None
        else:
            q = None
        if q is not None and color.tint:
            q = excel_tint(q, color.tint)
        return q
    except Exception:
        return None


class CellInfo:
    __slots__ = ("text", "fg", "bg", "font", "halign", "valign", "wrap", "indent",
                 "borders", "comment", "is_number")


class SheetModel(QAbstractTableModel):
    def __init__(self, ws: Worksheet, ws_formula: Worksheet | None, theme: Theme, parent=None):
        super().__init__(parent)
        self.ws = ws
        self.theme = theme
        self.cells = ws._cells  # {(row, col): Cell}  ※ 空セルを生成しないよう内部辞書を直接参照
        self.fcells = ws_formula._cells if ws_formula is not None else {}
        max_r = max((rc[0] for rc in self.cells), default=0)
        max_c = max((rc[1] for rc in self.cells), default=0)
        for rng in ws.merged_cells.ranges:
            max_r, max_c = max(max_r, rng.max_row), max(max_c, rng.max_col)
        self.nrows = min(max(max_r + 30, 100), MAX_ROWS)
        self.ncols = min(max(max_c + 5, 26), MAX_COLS)
        self.zoom = 1.0
        self._cache: dict[tuple[int, int], CellInfo | None] = {}
        self._fonts: dict[tuple, QFont] = {}
        wb = ws.parent
        try:
            f0 = wb._fonts[0]
            self.default_font = (f0.name or "Calibri", float(f0.sz or 11))
        except Exception:
            self.default_font = ("Calibri", 11.0)

    # --- Qt model API ---
    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else self.nrows

    def columnCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else self.ncols

    def headerData(self, section, orientation, role=Qt.DisplayRole):
        if role == Qt.DisplayRole:
            return get_column_letter(section + 1) if orientation == Qt.Horizontal else str(section + 1)
        if role == Qt.TextAlignmentRole:
            return Qt.AlignCenter
        return None

    def data(self, index, role=Qt.DisplayRole):
        if not index.isValid():
            return None
        info = self.info(index.row(), index.column())
        if role == Qt.DisplayRole:
            return info.text if info else ""
        if role == Qt.ToolTipRole:
            return info.comment if info else None
        return None

    # --- 独自 API ---
    def set_zoom(self, z: float):
        self.zoom = z
        self._cache.clear()
        self._fonts.clear()
        self.layoutChanged.emit()

    def is_empty(self, r: int, c: int) -> bool:
        cell = self.cells.get((r + 1, c + 1))
        return cell is None or cell.value is None

    def raw_content(self, r: int, c: int) -> str:
        cell = self.fcells.get((r + 1, c + 1)) or self.cells.get((r + 1, c + 1))
        if cell is None or cell.value is None:
            return ""
        v = cell.value
        if hasattr(v, "text") and not isinstance(v, str):  # ArrayFormula など
            v = v.text
        return str(v)

    def base_font(self) -> QFont:
        return self._font(self.default_font[0], self.default_font[1], False, False, False, False)

    def _font(self, name, size, bold, italic, underline, strike) -> QFont:
        key = (name, size, bold, italic, underline, strike)
        f = self._fonts.get(key)
        if f is None:
            f = QFont(name)
            f.setPointSizeF(max(size * self.zoom, 1.0))
            f.setBold(bold)
            f.setItalic(italic)
            f.setUnderline(underline)
            f.setStrikeOut(strike)
            self._fonts[key] = f
        return f

    def info(self, r: int, c: int) -> CellInfo | None:
        key = (r, c)
        if key in self._cache:
            return self._cache[key]
        cell = self.cells.get((r + 1, c + 1))
        info = None
        if cell is not None:
            try:
                info = self._make_info(cell)
            except Exception:
                info = CellInfo()
                info.text, info.fg, info.bg, info.font = str(cell.value or ""), None, None, self.base_font()
                info.halign, info.valign, info.wrap, info.indent = "left", "bottom", False, 0
                info.borders, info.comment, info.is_number = None, None, False
        self._cache[key] = info
        return info

    def _make_info(self, cell) -> CellInfo:
        th = self.theme
        info = CellInfo()
        v = cell.value
        text, color_name = format_value(v, cell.number_format)
        info.text = text
        info.is_number = isinstance(v, (int, float)) and not isinstance(v, bool)
        f = cell.font
        info.font = self._font(f.name or self.default_font[0], float(f.sz or self.default_font[1]),
                               bool(f.b), bool(f.i), bool(f.u and f.u != "none"), bool(f.strike))
        info.fg = QColor(_NAMED.get(color_name, "#000000")) if color_name else xl_color(f.color, th)
        info.bg = None
        fill = cell.fill
        if getattr(fill, "fill_type", None) == "solid":
            info.bg = xl_color(fill.fgColor, th)
        elif getattr(fill, "stop", None):  # GradientFill
            info.bg = xl_color(fill.stop[0].color, th)
        al = cell.alignment
        h = al.horizontal or "general"
        if h == "general":
            import datetime as _dt
            if info.is_number or isinstance(v, (_dt.date, _dt.time, _dt.timedelta)):
                h = "right"
            elif isinstance(v, bool) or (isinstance(v, str) and v.startswith("#") and v.endswith(("!", "?", "A"))):
                h = "center"
            else:
                h = "left"
        info.halign = h
        info.valign = al.vertical or "bottom"
        info.wrap = bool(al.wrap_text)
        info.indent = int(al.indent or 0)
        b = cell.border
        borders = []
        for side in (b.left, b.top, b.right, b.bottom):
            if side is not None and side.style:
                borders.append((_BORDER_WIDTH.get(side.style, 1), xl_color(side.color, th) or QColor("black"),
                                _BORDER_STYLE.get(side.style, Qt.SolidLine)))
            else:
                borders.append(None)
        info.borders = borders if any(borders) else None
        info.comment = cell.comment.text if cell.comment else None
        return info


class CellDelegate(QStyledItemDelegate):
    """セルの背景・書式付き文字・罫線・コメント印を描く。"""

    def __init__(self, view: "SheetTable"):
        super().__init__(view)
        self.view = view

    def paint(self, p: QPainter, option, index):
        model: SheetModel = index.model()
        r, c = index.row(), index.column()
        info = model.info(r, c)
        rect: QRect = option.rect
        p.save()
        if info is not None:
            if info.bg is not None:
                p.fillRect(rect, info.bg)
            if info.text:
                self._draw_text(p, model, info, rect, r, c)
            if info.borders:
                self._draw_borders(p, rect, info.borders)
            if info.comment:
                p.setPen(Qt.NoPen)
                p.setBrush(QColor("#C00000"))
                tr = rect.topRight()
                p.drawPolygon(QPolygon([tr, QPoint(tr.x() - 6, tr.y()), QPoint(tr.x(), tr.y() + 6)]))
        if option.state & QStyle.State_Selected:
            p.fillRect(rect, QColor(33, 115, 70, 45))
        if index == self.view.currentIndex():
            p.setClipping(False)
            p.setPen(QPen(QColor(33, 115, 70), 2))
            p.setBrush(Qt.NoBrush)
            p.drawRect(rect.adjusted(0, 0, -1, -1))
        p.restore()

    def _draw_text(self, p: QPainter, model: SheetModel, info: CellInfo, rect: QRect, r: int, c: int):
        p.setFont(info.font)
        p.setPen(info.fg or QColor("black"))
        pad = int(3 * model.zoom) + info.indent * int(9 * model.zoom)
        h = {"left": Qt.AlignLeft, "center": Qt.AlignHCenter, "centerContinuous": Qt.AlignHCenter,
             "right": Qt.AlignRight, "justify": Qt.AlignJustify, "distributed": Qt.AlignHCenter,
             "fill": Qt.AlignLeft}.get(info.halign, Qt.AlignLeft)
        v = {"top": Qt.AlignTop, "center": Qt.AlignVCenter, "justify": Qt.AlignVCenter,
             "distributed": Qt.AlignVCenter}.get(info.valign, Qt.AlignBottom)
        text_rect = rect.adjusted(pad if h != Qt.AlignRight else 2, 1, -(pad if h == Qt.AlignRight else 2),
                                  -max(int(2 * model.zoom), 1))
        if info.wrap:
            p.setClipRect(rect)
            p.drawText(text_rect, h | v | Qt.TextWordWrap, info.text)
            return
        fm = QFontMetrics(info.font)
        text = info.text.replace("\n", " ")
        need = fm.horizontalAdvance(text)
        if need > text_rect.width():
            if info.is_number:
                # 数値が入りきらない場合は Excel と同様に ### 表示
                text = "#" * max(1, text_rect.width() // max(fm.horizontalAdvance("#"), 1))
            elif h == Qt.AlignLeft:
                # 右隣が空セルならはみ出して表示する
                extra, k = 0, c + 1
                while need > text_rect.width() + extra and k < model.ncols and model.is_empty(r, k):
                    if not self.view.isColumnHidden(k):
                        extra += self.view.columnWidth(k)
                    k += 1
                text_rect = text_rect.adjusted(0, 0, extra, 0)
        p.setClipRect(text_rect.adjusted(-pad, -1, 2, 1))
        p.drawText(text_rect, h | v | Qt.TextSingleLine, text)

    @staticmethod
    def _draw_borders(p: QPainter, rect: QRect, borders):
        p.setClipping(False)
        x1, y1, x2, y2 = rect.left() - 1, rect.top() - 1, rect.right(), rect.bottom()
        lines = [((x1, y1), (x1, y2)), ((x1, y1), (x2, y1)), ((x2, y1), (x2, y2)), ((x1, y2), (x2, y2))]
        for spec, (a, b) in zip(borders, lines):
            if spec is None:
                continue
            w, color, style = spec
            pen = QPen(color, w)
            pen.setStyle(style)
            p.setPen(pen)
            p.drawLine(a[0], a[1], b[0], b[1])


class SheetTable(QTableView):
    """シート 1 枚分の表。画像は viewport 上に重ねて描く。"""

    def __init__(self, model: SheetModel, parent=None):
        super().__init__(parent)
        self.setModel(model)
        self.sheet_model = model
        self.setItemDelegate(CellDelegate(self))
        self.setEditTriggers(QTableView.NoEditTriggers)
        self.setWordWrap(False)
        # 選択色は delegate 側で半透明に重ねるので、Qt 既定の塗りは無効化する
        self.setStyleSheet("QTableView { gridline-color: #d9d9d9; background: white;"
                           " selection-background-color: transparent; selection-color: black; }")
        self.horizontalHeader().setMinimumSectionSize(2)
        self.verticalHeader().setMinimumSectionSize(2)
        ws = model.ws
        self.setShowGrid(ws.sheet_view.showGridLines is not False)
        for rng in ws.merged_cells.ranges:
            rs, cs = rng.max_row - rng.min_row + 1, rng.max_col - rng.min_col + 1
            if rng.max_row <= model.nrows and rng.max_col <= model.ncols:
                self.setSpan(rng.min_row - 1, rng.min_col - 1, rs, cs)
        self.images = self._load_images(ws)
        try:
            z = (ws.sheet_view.zoomScale or 100) / 100
        except Exception:
            z = 1.0
        self.apply_zoom(z)

    @staticmethod
    def _load_images(ws):
        out = []
        for img in getattr(ws, "_images", []):
            try:
                q = QImage.fromData(img._data())
                if not q.isNull():
                    out.append((img.anchor, q, img.width, img.height))
            except Exception:
                pass
        for chart in getattr(ws, "_charts", []):
            out.append((chart.anchor, None, None, None))
        return out

    def apply_zoom(self, z: float):
        z = max(0.25, min(z, 4.0))
        m = self.sheet_model
        m.set_zoom(z)
        ws = m.ws
        mdw = max(QFontMetrics(m.base_font()).horizontalAdvance("0"), 1)

        def col_px(width):
            return int(((256 * width + int(128 / mdw)) / 256) * mdw)

        fmt = ws.sheet_format
        default_w = fmt.defaultColWidth or ((fmt.baseColWidth or 8) + 0.71)
        self.horizontalHeader().setDefaultSectionSize(max(col_px(default_w), 2))
        default_h = float(fmt.defaultRowHeight or 15) * 96 / 72 * z
        self.verticalHeader().setDefaultSectionSize(max(int(default_h), 2))
        for key, dim in ws.column_dimensions.items():
            lo = dim.min or dim.index and _col_index(dim.index)
            hi = dim.max or lo
            if not lo:
                continue
            for col in range(lo, min(hi, m.ncols) + 1):
                if dim.hidden:
                    self.setColumnHidden(col - 1, True)
                elif dim.width:
                    self.setColumnWidth(col - 1, max(col_px(dim.width), 2))
        fixed_rows = set()
        for row, dim in ws.row_dimensions.items():
            if row > m.nrows:
                continue
            if dim.hidden:
                self.setRowHidden(row - 1, True)
                fixed_rows.add(row)
            elif dim.ht:
                self.setRowHeight(row - 1, max(int(dim.ht * 96 / 72 * z), 2))
                fixed_rows.add(row)
        # 高さ未指定の行は、大きいフォントのセルに合わせて自動で広げる (Excel の自動調整に相当)
        auto: dict[int, int] = {}
        base_h = int(default_h)
        for (r, c), cell in m.cells.items():
            if r in fixed_rows or r > m.nrows or cell.value is None:
                continue
            sz = cell.font.sz if cell.font is not None else None
            if sz and float(sz) > m.default_font[1]:
                info = m.info(r - 1, c - 1)
                need = QFontMetrics(info.font).height() + int(4 * z) if info else 0
                if need > max(auto.get(r, 0), base_h):
                    auto[r] = need
        for r, hgt in auto.items():
            self.setRowHeight(r - 1, hgt)
        hf = QFont(self.font())
        hf.setPointSizeF(max(9 * z, 5))
        self.horizontalHeader().setFont(hf)
        self.verticalHeader().setFont(hf)
        self.viewport().update()

    # --- 画像の重ね描き ---
    def _anchor_point(self, marker):
        x = self.columnViewportPosition(marker.col) + marker.colOff / EMU_PER_PX * self.sheet_model.zoom
        y = self.rowViewportPosition(marker.row) + marker.rowOff / EMU_PER_PX * self.sheet_model.zoom
        return x, y

    def paintEvent(self, event):
        super().paintEvent(event)
        if not self.images:
            return
        p = QPainter(self.viewport())
        z = self.sheet_model.zoom
        for anchor, img, w, h in self.images:
            try:
                if hasattr(anchor, "_from"):
                    x, y = self._anchor_point(anchor._from)
                    if getattr(anchor, "to", None) is not None:
                        x2, y2 = self._anchor_point(anchor.to)
                    elif getattr(anchor, "ext", None) is not None:
                        x2 = x + anchor.ext.width / EMU_PER_PX * z
                        y2 = y + anchor.ext.height / EMU_PER_PX * z
                    else:
                        x2, y2 = x + (w or 100) * z, y + (h or 100) * z
                else:  # 'A1' のような文字列アンカー
                    continue
                target = QRectF(x, y, x2 - x, y2 - y)
                if img is not None:
                    p.drawImage(target, img)
                else:
                    p.setPen(QPen(QColor("#888"), 1))
                    p.setBrush(QColor(245, 245, 245, 230))
                    p.drawRect(target)
                    p.drawText(target, Qt.AlignCenter, "グラフ (表示未対応)")
            except Exception:
                continue
        p.end()


def _col_index(letter: str) -> int:
    from openpyxl.utils import column_index_from_string
    try:
        return column_index_from_string(letter)
    except Exception:
        return 0


class XlsxView(QWidget):
    """ワークブック全体: 数式バー + シートタブ。"""

    def __init__(self, path: str, parent=None):
        super().__init__(parent)
        self.path = path
        self.wb = load_workbook(path, data_only=True)
        try:
            self.wb_f = load_workbook(path, data_only=False)
        except Exception:
            self.wb_f = None
        self.theme = Theme(getattr(self.wb, "loaded_theme", None))

        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(2)
        bar = QHBoxLayout()
        bar.setContentsMargins(4, 4, 4, 0)
        self.name_box = QLineEdit()
        self.name_box.setReadOnly(True)
        self.name_box.setFixedWidth(90)
        self.formula = QLineEdit()
        self.formula.setReadOnly(True)
        bar.addWidget(self.name_box)
        bar.addWidget(QLabel(" fx "))
        bar.addWidget(self.formula, 1)
        lay.addLayout(bar)

        self.tabs = QTabWidget()
        self.tabs.setTabPosition(QTabWidget.South)
        self.tabs.setDocumentMode(True)
        lay.addWidget(self.tabs, 1)

        self._tables: dict[int, SheetTable] = {}
        active = self.wb.active
        active_idx = 0
        for i, ws in enumerate(self.wb._sheets):
            holder = QWidget()
            QVBoxLayout(holder).setContentsMargins(0, 0, 0, 0)
            title = ws.title + (" (非表示)" if getattr(ws, "sheet_state", "visible") != "visible" else "")
            self.tabs.addTab(holder, title)
            try:
                tab_color = xl_color(ws.sheet_properties.tabColor, self.theme)
                if tab_color is not None:
                    self.tabs.tabBar().setTabTextColor(i, tab_color.darker(130))
            except Exception:
                pass
            if ws is active:
                active_idx = i
        self.tabs.currentChanged.connect(self._on_tab)
        self.tabs.setCurrentIndex(active_idx)
        self._on_tab(active_idx)

    def _on_tab(self, i: int):
        if i < 0:
            return
        if i not in self._tables:
            holder = self.tabs.widget(i)
            ws = self.wb._sheets[i]
            if not isinstance(ws, Worksheet):
                holder.layout().addWidget(QLabel("このシート (グラフシート等) は表示に対応していません。",
                                                 alignment=Qt.AlignCenter))
                self._tables[i] = None
                return
            ws_f = None
            if self.wb_f is not None:
                try:
                    ws_f = self.wb_f[ws.title]
                except KeyError:
                    pass
            table = SheetTable(SheetModel(ws, ws_f, self.theme), holder)
            holder.layout().addWidget(table)
            table.selectionModel().currentChanged.connect(lambda cur, _prev, t=table: self._update_bar(t, cur))
            self._tables[i] = table
            table.setCurrentIndex(table.model().index(0, 0))
        t = self._tables[i]
        if t is not None:
            self._update_bar(t, t.currentIndex())

    def _update_bar(self, table: SheetTable, index):
        if not index.isValid():
            self.name_box.clear()
            self.formula.clear()
            return
        self.name_box.setText(f"{get_column_letter(index.column() + 1)}{index.row() + 1}")
        self.formula.setText(table.sheet_model.raw_content(index.row(), index.column()))

    # --- MainWindow から呼ばれる操作 ---
    def _current(self) -> SheetTable | None:
        return self._tables.get(self.tabs.currentIndex())

    def zoom_in(self):
        t = self._current()
        if t:
            t.apply_zoom(t.sheet_model.zoom * 1.2)

    def zoom_out(self):
        t = self._current()
        if t:
            t.apply_zoom(t.sheet_model.zoom / 1.2)

    def zoom_reset(self):
        t = self._current()
        if t:
            t.apply_zoom(1.0)

    def status_text(self) -> str:
        t = self._current()
        z = f"  |  {round(t.sheet_model.zoom * 100)}%" if t else ""
        return f"シート {self.tabs.currentIndex() + 1} / {self.tabs.count()}{z}"
