"""pptx ビューア画面 (サムネイル一覧 + スライド表示 + ノート + スライドショー)。"""
from __future__ import annotations

from pptx import Presentation
from PySide6.QtCore import QRectF, QSize, Qt, QTimer, Signal
from PySide6.QtGui import QColor, QIcon, QPainter, QPixmap
from PySide6.QtWidgets import (
    QGraphicsView, QListWidget, QListWidgetItem, QPlainTextEdit, QSplitter, QVBoxLayout, QWidget,
)

from .pptx_render import SlideRenderer

THUMB_W = 180


class SlideView(QGraphicsView):
    """スライドを表示する。既定はウィンドウに合わせて全体表示、Ctrl+ホイールで拡大縮小。"""

    wheel_page = Signal(int)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setRenderHints(QPainter.Antialiasing | QPainter.SmoothPixmapTransform | QPainter.TextAntialiasing)
        self.setBackgroundBrush(QColor("#3c3c3c"))
        self.setDragMode(QGraphicsView.ScrollHandDrag)
        self.setTransformationAnchor(QGraphicsView.AnchorUnderMouse)
        self.fit = True
        self.zoom = 1.0

    def set_scene(self, scene):
        self.setScene(scene)
        if self.fit:
            self.fit_view()
        else:
            self.apply_zoom(self.zoom)

    def fit_view(self):
        self.fit = True
        if self.scene():
            r = self.scene().sceneRect()
            self.fitInView(r.adjusted(-8, -8, 8, 8), Qt.KeepAspectRatio)
            self.zoom = self.transform().m11()

    def apply_zoom(self, z: float):
        self.fit = False
        self.zoom = max(0.05, min(z, 8.0))
        self.resetTransform()
        self.scale(self.zoom, self.zoom)

    def resizeEvent(self, e):
        super().resizeEvent(e)
        if self.fit:
            self.fit_view()

    def wheelEvent(self, e):
        if e.modifiers() & Qt.ControlModifier:
            self.apply_zoom(self.zoom * (1.15 if e.angleDelta().y() > 0 else 1 / 1.15))
        elif self.fit:
            self.wheel_page.emit(-1 if e.angleDelta().y() > 0 else 1)
        else:
            super().wheelEvent(e)


class SlideShow(QGraphicsView):
    """全画面スライドショー。クリック/→で次へ、←で前へ、Esc で終了。"""

    def __init__(self, owner: "PptxView", start: int):
        super().__init__()
        self.owner = owner
        self.setWindowTitle("スライドショー")
        self.setRenderHints(QPainter.Antialiasing | QPainter.SmoothPixmapTransform | QPainter.TextAntialiasing)
        self.setBackgroundBrush(QColor("black"))
        self.setFrameShape(QGraphicsView.NoFrame)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setAttribute(Qt.WA_DeleteOnClose)
        self.order = [i for i in range(owner.count) if not owner.is_hidden(i)] or list(range(owner.count))
        self.pos_ = self.order.index(start) if start in self.order else 0
        self._show()

    def _show(self):
        self.setScene(self.owner.scene(self.order[self.pos_]))
        self.fitInView(self.sceneRect(), Qt.KeepAspectRatio)

    def resizeEvent(self, e):
        super().resizeEvent(e)
        if self.scene():
            self.fitInView(self.sceneRect(), Qt.KeepAspectRatio)

    def step(self, d: int):
        n = self.pos_ + d
        if n >= len(self.order):
            self.close()
            return
        self.pos_ = max(0, n)
        self._show()

    def keyPressEvent(self, e):
        k = e.key()
        if k == Qt.Key_Escape:
            self.close()
        elif k in (Qt.Key_Right, Qt.Key_Down, Qt.Key_PageDown, Qt.Key_Space, Qt.Key_Return, Qt.Key_N):
            self.step(1)
        elif k in (Qt.Key_Left, Qt.Key_Up, Qt.Key_PageUp, Qt.Key_Backspace, Qt.Key_P):
            self.step(-1)
        elif k == Qt.Key_Home:
            self.pos_ = 0
            self._show()
        elif k == Qt.Key_End:
            self.pos_ = len(self.order) - 1
            self._show()

    def mousePressEvent(self, e):
        self.step(1 if e.button() == Qt.LeftButton else -1)

    def wheelEvent(self, e):
        self.step(-1 if e.angleDelta().y() > 0 else 1)

    def closeEvent(self, e):
        self.owner.show_slide(self.order[self.pos_])
        super().closeEvent(e)


class PptxView(QWidget):
    status_changed = Signal()

    def __init__(self, path: str, parent=None):
        super().__init__(parent)
        self.path = path
        self.prs = Presentation(path)
        self.slides = list(self.prs.slides)
        self.count = len(self.slides)
        self.renderer = SlideRenderer(self.prs)
        self._scenes: dict[int, object] = {}
        self.current = 0

        self.thumbs = QListWidget()
        self.thumbs.setIconSize(QSize(THUMB_W, int(THUMB_W * self.renderer.height / self.renderer.width)))
        self.thumbs.setMinimumWidth(THUMB_W + 50)
        self.thumbs.setMaximumWidth(THUMB_W + 90)
        self.thumbs.setSpacing(4)
        self.thumbs.setStyleSheet("QListWidget { background: #2b2b2b; color: #ddd; }"
                                  "QListWidget::item:selected { background: #c55a11; }")
        blank = QPixmap(self.thumbs.iconSize())
        blank.fill(QColor("white"))
        for i in range(self.count):
            label = f"{i + 1}" + ("  (非表示)" if self.is_hidden(i) else "")
            self.thumbs.addItem(QListWidgetItem(QIcon(blank), label))
        self.thumbs.currentRowChanged.connect(self._on_row)

        self.view = SlideView()
        self.view.wheel_page.connect(lambda d: self.show_slide(self.current + d))
        self.notes = QPlainTextEdit()
        self.notes.setReadOnly(True)
        self.notes.setPlaceholderText("ノートはありません")

        right = QSplitter(Qt.Vertical)
        right.addWidget(self.view)
        right.addWidget(self.notes)
        right.setStretchFactor(0, 5)
        right.setStretchFactor(1, 1)
        split = QSplitter(Qt.Horizontal)
        split.addWidget(self.thumbs)
        split.addWidget(right)
        split.setStretchFactor(1, 1)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.addWidget(split)

        self._thumb_queue = list(range(self.count))
        if self.count:
            self.thumbs.setCurrentRow(0)
            QTimer.singleShot(0, self._next_thumb)

    # --- データ ---
    def is_hidden(self, i: int) -> bool:
        return self.slides[i]._element.get("show") in ("0", "false")

    def scene(self, i: int):
        if i not in self._scenes:
            self._scenes[i] = self.renderer.build_scene(self.slides[i], i + 1)
        return self._scenes[i]

    def _next_thumb(self):
        if not self._thumb_queue:
            return
        i = self._thumb_queue.pop(0)
        size = self.thumbs.iconSize()
        pm = QPixmap(size)
        pm.fill(QColor("white"))
        p = QPainter(pm)
        p.setRenderHints(QPainter.Antialiasing | QPainter.SmoothPixmapTransform | QPainter.TextAntialiasing)
        sc = self.scene(i)
        sc.render(p, QRectF(0, 0, size.width(), size.height()), sc.sceneRect())
        p.end()
        self.thumbs.item(i).setIcon(QIcon(pm))
        QTimer.singleShot(0, self._next_thumb)

    # --- 表示 ---
    def _on_row(self, row: int):
        if row < 0:
            return
        self.current = row
        self.view.set_scene(self.scene(row))
        notes = ""
        slide = self.slides[row]
        if slide.has_notes_slide:
            try:
                notes = slide.notes_slide.notes_text_frame.text
            except Exception:
                notes = ""
        self.notes.setPlainText(notes)
        self.status_changed.emit()

    def show_slide(self, i: int):
        if self.count:
            self.thumbs.setCurrentRow(max(0, min(i, self.count - 1)))

    def keyPressEvent(self, e):
        k = e.key()
        if k in (Qt.Key_PageDown, Qt.Key_Space, Qt.Key_Right):
            self.show_slide(self.current + 1)
        elif k in (Qt.Key_PageUp, Qt.Key_Backspace, Qt.Key_Left):
            self.show_slide(self.current - 1)
        elif k == Qt.Key_Home:
            self.show_slide(0)
        elif k == Qt.Key_End:
            self.show_slide(self.count - 1)
        else:
            super().keyPressEvent(e)

    # --- MainWindow から呼ばれる操作 ---
    def zoom_in(self):
        self.view.apply_zoom(self.view.zoom * 1.2)
        self.status_changed.emit()

    def zoom_out(self):
        self.view.apply_zoom(self.view.zoom / 1.2)
        self.status_changed.emit()

    def zoom_reset(self):
        self.view.fit_view()
        self.status_changed.emit()

    def slideshow(self, from_current=True):
        if not self.count:
            return
        self._show = SlideShow(self, self.current if from_current else 0)
        self._show.showFullScreen()

    def status_text(self) -> str:
        if not self.count:
            return "スライドがありません"
        return f"スライド {self.current + 1} / {self.count}  |  {round(self.view.zoom * 100)}%"
