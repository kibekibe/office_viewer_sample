"""pptx のスライドを QGraphicsScene に描画する。

python-pptx で構造を読み、細かい書式 (継承・テーマ色など) は XML を直接たどって解決する。
完全再現ではなく「内容が正しく読める」ことを目標にした近似レンダラー。
"""
from __future__ import annotations

import html
import math

from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import (
    QBrush, QColor, QFont, QImage, QLinearGradient, QPainter, QPainterPath, QPen, QPixmap,
    QPolygonF, QRadialGradient, QTransform,
)
from PySide6.QtWidgets import (
    QGraphicsItem, QGraphicsPathItem, QGraphicsPixmapItem, QGraphicsRectItem, QGraphicsScene,
    QGraphicsTextItem,
)

from .ooxml import DEFAULT_CLRMAP, Theme, color_from_el, localname, qn

EMU = 9525.0  # 1px (96dpi) あたりの EMU
PT2PX = 96 / 72

LINE_PRESETS = {"line", "straightConnector1", "bentConnector2", "bentConnector3", "bentConnector4",
                "bentConnector5", "curvedConnector2", "curvedConnector3", "curvedConnector4",
                "curvedConnector5"}

# Wingdings / Symbol 系の箇条書き記号を Unicode に寄せる
WINGDINGS_BULLETS = {"§": "■", "Ø": "➢", "ü": "✓", "l": "●", "n": "■", "q": "❑", "v": "❖",
                     "Ü": "➢", "à": "➔", "è": "➔", "o": "□", "p": "□", "u": "◆", "ð": "⇨"}

# 既定の表スタイル (中間スタイル 2 - アクセント n) の GUID
TABLE_STYLE_ACCENT = {
    "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}": "accent1",
    "{21E4AEA4-8DFA-4A89-87EB-49C32662AFE8}": "accent2",
    "{F5AB1C69-6EDB-4FF4-983F-18BD219EF322}": "accent3",
    "{00A15C55-8517-42AA-B614-E9B94910E393}": "accent4",
    "{7DF18680-E054-41AD-8BC1-D1AEF772440D}": "accent5",
    "{93296810-A885-4BE3-A3E7-6D5BEEA58F35}": "accent6",
}

FONTREF = "FONTREF"  # テキストスタイル継承チェーン内で <p:style><a:fontRef> の位置を表す目印


def px(v) -> float:
    try:
        return int(v) / EMU
    except (TypeError, ValueError):
        return 0.0


def _int(v, default=0) -> int:
    try:
        return int(v)
    except (TypeError, ValueError):
        return default


def _first_ph(el):
    for nv in el:
        if localname(nv).startswith("nv"):
            nvpr = nv.find(qn("p:nvPr"))
            if nvpr is not None:
                return nvpr.find(qn("p:ph"))
    return None


def _norm_ph_type(t: str | None) -> str:
    t = t or "obj"
    return {"ctrTitle": "title", "subTitle": "body", "obj": "body"}.get(t, t)


def _has_text(txBody) -> bool:
    if txBody is None:
        return False
    return any((t.text or "").strip() for t in txBody.iter(qn("a:t")))


class Ctx:
    """スライド 1 枚分の描画コンテキスト。"""

    def __init__(self, renderer, slide, slide_no):
        self.r = renderer
        self.slide = slide
        self.layout = slide.slide_layout
        self.master = self.layout.slide_master
        self.theme = renderer.theme_of(self.master)
        cm = self.master._element.find(qn("p:clrMap"))
        self.clrmap = dict(cm.attrib) if cm is not None else dict(DEFAULT_CLRMAP)
        self.slide_no = slide_no
        self.owner = "slide"  # 'slide' / 'layout' / 'master'

    def color(self, el) -> QColor | None:
        return color_from_el(el, self.theme, self.clrmap)


class TextStyle:
    """段落・ランのプロパティ継承チェーン。"""

    def __init__(self, sources, bodyprs, fontref_color=None, default_bold=False):
        self.sources = sources  # lstStyle 相当の要素 (または FONTREF) のリスト
        self.bodyprs = [b for b in bodyprs if b is not None]
        self.fontref_color = fontref_color
        self.default_bold = default_bold

    def lvl_chain(self, pPr, lvl: int):
        chain = [pPr] if pPr is not None else []
        tag = qn(f"a:lvl{lvl + 1}pPr")
        for src in self.sources:
            if src is FONTREF:
                chain.append(FONTREF)
            elif src is not None:
                e = src.find(tag)
                if e is not None:
                    chain.append(e)
        return chain

    def body_attr(self, name, default):
        for b in self.bodyprs:
            v = b.get(name)
            if v is not None:
                return v
        return default


class SlideRenderer:
    def __init__(self, prs):
        self.prs = prs
        self.width = px(prs.slide_width or 12192000)
        self.height = px(prs.slide_height or 6858000)
        self._themes: dict = {}
        self.default_text_style = prs.part._element.find(qn("p:defaultTextStyle"))

    def theme_of(self, master) -> Theme:
        key = id(master.part)
        if key not in self._themes:
            try:
                blob = master.part.part_related_by(RT.THEME).blob
            except Exception:
                blob = None
            self._themes[key] = Theme(blob)
        return self._themes[key]

    # ------------------------------------------------------------------ scene
    def build_scene(self, slide, slide_no: int) -> QGraphicsScene:
        ctx = Ctx(self, slide, slide_no)
        scene = QGraphicsScene(0, 0, self.width, self.height)
        root = QGraphicsRectItem(0, 0, self.width, self.height)
        root.setPen(Qt.NoPen)
        root.setFlag(QGraphicsItem.ItemClipsChildrenToShape, True)
        scene.addItem(root)
        self._background(root, ctx)

        def xf(x, y, w, h):
            return QRectF(px(x), px(y), px(w), px(h))

        show_master = slide._element.get("showMasterSp", "1") not in ("0", "false")
        layout_show_master = ctx.layout._element.get("showMasterSp", "1") not in ("0", "false")
        if show_master:
            if layout_show_master:
                ctx.owner = "master"
                for shp in ctx.master.shapes:
                    if not shp.is_placeholder:
                        self._render_shape_safe(shp, root, xf, ctx)
            ctx.owner = "layout"
            for shp in ctx.layout.shapes:
                if not shp.is_placeholder:
                    self._render_shape_safe(shp, root, xf, ctx)
        ctx.owner = "slide"
        for shp in slide.shapes:
            self._render_shape_safe(shp, root, xf, ctx)
        return scene

    def _background(self, root, ctx: Ctx):
        brush = QBrush(QColor("white"))
        for owner in (ctx.slide, ctx.layout, ctx.master):
            csld = owner._element.find(qn("p:cSld"))
            bg = csld.find(qn("p:bg")) if csld is not None else None
            if bg is None:
                continue
            bgpr = bg.find(qn("p:bgPr"))
            rect = QRectF(0, 0, self.width, self.height)
            if bgpr is not None:
                b = self._fill_brush(bgpr, ctx, owner.part, rect)
                if b:
                    brush = b
            else:
                ref = bg.find(qn("p:bgRef"))
                c = ctx.color(ref) if ref is not None else None
                if c is not None:
                    brush = QBrush(c)
            break
        root.setBrush(brush)

    # ------------------------------------------------------------------ fills / lines
    def _fill_brush(self, container, ctx: Ctx, part, rect: QRectF, group_fill=None):
        """塗りつぶし要素を探して QBrush を返す。明示的な塗りなし → False、未指定 → None。"""
        if container is None:
            return None
        for child in container:
            name = localname(child)
            if name == "noFill":
                return False
            if name == "solidFill":
                c = ctx.color(child)
                return QBrush(c) if c is not None else None
            if name == "gradFill":
                return self._gradient(child, ctx, rect)
            if name == "pattFill":
                c = ctx.color(child.find(qn("a:fgClr")))
                return QBrush(c) if c is not None else None
            if name == "blipFill":
                return self._blip_brush(child, part, rect)
            if name == "grpFill":
                return group_fill
        return None

    def _gradient(self, grad, ctx: Ctx, rect: QRectF):
        stops = []
        gslst = grad.find(qn("a:gsLst"))
        for gs in (gslst if gslst is not None else []):
            c = ctx.color(gs)
            if c is not None:
                stops.append((_int(gs.get("pos")) / 100000, c))
        if not stops:
            return None
        stops.sort(key=lambda s: s[0])
        path = grad.find(qn("a:path"))
        if path is not None:
            g = QRadialGradient(rect.center(), max(rect.width(), rect.height()) / 2 * 1.2)
        else:
            lin = grad.find(qn("a:lin"))
            ang = math.radians(_int(lin.get("ang") if lin is not None else 0) / 60000)
            dx, dy = math.cos(ang), math.sin(ang)
            half = (abs(rect.width() * dx) + abs(rect.height() * dy)) / 2
            c = rect.center()
            g = QLinearGradient(QPointF(c.x() - dx * half, c.y() - dy * half),
                                QPointF(c.x() + dx * half, c.y() + dy * half))
        for pos, col in stops:
            g.setColorAt(min(max(pos, 0), 1), col)
        return QBrush(g)

    @staticmethod
    def _load_blip(blip_parent, part) -> QImage | None:
        blip = blip_parent.find(qn("a:blip")) if localname(blip_parent) != "blip" else blip_parent
        if blip is None:
            return None
        rid = blip.get(qn("r:embed"))
        if not rid:
            return None
        try:
            img = QImage.fromData(part.related_part(rid).blob)
            return None if img.isNull() else img
        except Exception:
            return None

    def _blip_brush(self, blipfill, part, rect: QRectF):
        img = self._load_blip(blipfill, part)
        if img is None:
            return None
        brush = QBrush(QPixmap.fromImage(img))
        t = QTransform()
        t.translate(rect.x(), rect.y())
        t.scale(rect.width() / max(img.width(), 1), rect.height() / max(img.height(), 1))
        brush.setTransform(t)
        return brush

    def _pen(self, sppr_chain, style_el, ctx: Ctx):
        width = None
        color = None
        dash = None
        for sppr in sppr_chain:
            ln = sppr.find(qn("a:ln")) if sppr is not None else None
            if ln is None:
                continue
            if width is None and ln.get("w"):
                width = _int(ln.get("w"))
            if dash is None:
                pd = ln.find(qn("a:prstDash"))
                if pd is not None:
                    dash = pd.get("val")
            if ln.find(qn("a:noFill")) is not None:
                return None
            sf = ln.find(qn("a:solidFill"))
            gf = ln.find(qn("a:gradFill"))
            if sf is not None:
                color = ctx.color(sf)
            elif gf is not None:
                gs = gf.find(".//" + qn("a:gs"))
                color = ctx.color(gs)
            if color is not None:
                break
        if color is None and style_el is not None:
            ref = style_el.find(qn("a:lnRef"))
            if ref is not None and _int(ref.get("idx")) > 0:
                color = ctx.color(ref)
                if width is None:
                    width = [0, 9525, 12700, 19050][min(_int(ref.get("idx")), 3)]
        if color is None:
            return None
        pen = QPen(color, max(px(width if width is not None else 9525), 0.75))
        pen.setStyle({"dash": Qt.DashLine, "lgDash": Qt.DashLine, "sysDash": Qt.DashLine,
                      "dot": Qt.DotLine, "sysDot": Qt.DotLine, "dashDot": Qt.DashDotLine,
                      "lgDashDot": Qt.DashDotLine, "sysDashDot": Qt.DashDotLine,
                      "lgDashDotDot": Qt.DashDotDotLine, "sysDashDotDot": Qt.DashDotDotLine,
                      }.get(dash, Qt.SolidLine))
        pen.setJoinStyle(Qt.MiterJoin)
        return pen

    # ------------------------------------------------------------------ geometry
    @staticmethod
    def _adj(prst_el, name, default):
        if prst_el is None:
            return default
        av = prst_el.find(qn("a:avLst"))
        if av is None:
            return default
        for gd in av:
            if gd.get("name") == name:
                f = (gd.get("fmla") or "").split()
                if len(f) == 2 and f[0] == "val":
                    return _int(f[1], default)
        return default

    def _geom_path(self, sppr, w: float, h: float):
        """(QPainterPath, 塗り可能か, 線か) を返す。"""
        path = QPainterPath()
        if sppr is None:
            path.addRect(0, 0, w, h)
            return path, True, False
        cust = sppr.find(qn("a:custGeom"))
        if cust is not None:
            return self._cust_path(cust, w, h)
        prst_el = sppr.find(qn("a:prstGeom"))
        name = prst_el.get("prst", "rect") if prst_el is not None else "rect"
        m = min(w, h)
        adj = lambda n, d: self._adj(prst_el, n, d) / 100000  # noqa: E731

        def poly(*pts):
            path.addPolygon(QPolygonF([QPointF(x, y) for x, y in pts]))
            path.closeSubpath()

        if name in LINE_PRESETS:
            path.moveTo(0, 0)
            if name.startswith("bentConnector"):
                path.lineTo(w / 2, 0)
                path.lineTo(w / 2, h)
            elif name.startswith("curvedConnector"):
                path.cubicTo(w / 2, 0, w / 2, h, w, h)
                return path, False, True
            path.lineTo(w, h)
            return path, False, True
        if name in ("ellipse", "flowChartConnector", "donut", "cloud", "pie", "chord", "flowChartOnlineStorage"):
            path.addEllipse(0, 0, w, h)
        elif name in ("roundRect", "round1Rect", "round2SameRect", "round2DiagRect", "flowChartAlternateProcess"):
            r = m * adj("adj", 16667) if name == "roundRect" else m * 0.1667
            path.addRoundedRect(0, 0, w, h, r, r)
        elif name in ("flowChartTerminator",):
            path.addRoundedRect(0, 0, w, h, h / 2, h / 2)
        elif name == "triangle":
            a = adj("adj", 50000)
            poly((w * a, 0), (w, h), (0, h))
        elif name == "rtTriangle":
            poly((0, 0), (w, h), (0, h))
        elif name in ("diamond", "flowChartDecision"):
            poly((w / 2, 0), (w, h / 2), (w / 2, h), (0, h / 2))
        elif name in ("parallelogram", "flowChartInputOutput"):
            o = m * adj("adj", 25000)
            poly((o, 0), (w, 0), (w - o, h), (0, h))
        elif name == "trapezoid":
            o = m * adj("adj", 25000)
            poly((o, 0), (w - o, 0), (w, h), (0, h))
        elif name == "pentagon":
            poly((w / 2, 0), (w, h * 0.38), (w * 0.81, h), (w * 0.19, h), (0, h * 0.38))
        elif name == "hexagon":
            o = m * adj("adj", 25000)
            poly((o, 0), (w - o, 0), (w, h / 2), (w - o, h), (o, h), (0, h / 2))
        elif name == "octagon":
            o = m * adj("adj", 29289)
            poly((o, 0), (w - o, 0), (w, o), (w, h - o), (w - o, h), (o, h), (0, h - o), (0, o))
        elif name == "homePlate":
            o = m * adj("adj", 50000)
            poly((0, 0), (w - o, 0), (w, h / 2), (w - o, h), (0, h))
        elif name == "chevron":
            o = m * adj("adj", 50000)
            poly((0, 0), (w - o, 0), (w, h / 2), (w - o, h), (0, h), (o, h / 2))
        elif name in ("rightArrow", "leftArrow"):
            t = h * adj("adj1", 50000)
            hl = m * adj("adj2", 50000)
            y1, y2 = (h - t) / 2, (h + t) / 2
            if name == "rightArrow":
                poly((0, y1), (w - hl, y1), (w - hl, 0), (w, h / 2), (w - hl, h), (w - hl, y2), (0, y2))
            else:
                poly((w, y1), (hl, y1), (hl, 0), (0, h / 2), (hl, h), (hl, y2), (w, y2))
        elif name in ("upArrow", "downArrow"):
            t = w * adj("adj1", 50000)
            hl = m * adj("adj2", 50000)
            x1, x2 = (w - t) / 2, (w + t) / 2
            if name == "downArrow":
                poly((x1, 0), (x2, 0), (x2, h - hl), (w, h - hl), (w / 2, h), (0, h - hl), (x1, h - hl))
            else:
                poly((x1, h), (x2, h), (x2, hl), (w, hl), (w / 2, 0), (0, hl), (x1, hl))
        elif name in ("star5", "star4", "star6", "star8"):
            n = int(name[4:])
            pts = []
            for k in range(n * 2):
                rr = 0.5 if k % 2 == 0 else 0.2
                a = -math.pi / 2 + k * math.pi / n
                pts.append((w / 2 + math.cos(a) * w * rr, h / 2 + math.sin(a) * h * rr))
            poly(*pts)
        elif name in ("plus", "mathPlus", "flowChartSummingJunction"):
            o = m * adj("adj", 25000)
            poly((o, 0), (w - o, 0), (w - o, o), (w, o), (w, h - o), (w - o, h - o), (w - o, h),
                 (o, h), (o, h - o), (0, h - o), (0, o), (o, o))
        elif name in ("snip1Rect",):
            o = m * adj("adj", 16667)
            poly((0, 0), (w - o, 0), (w, o), (w, h), (0, h))
        else:
            path.addRect(0, 0, w, h)
        return path, True, False

    @staticmethod
    def _cust_path(cust, w, h):
        out = QPainterPath()
        fillable = False
        plst = cust.find(qn("a:pathLst"))
        if plst is None:
            out.addRect(0, 0, w, h)
            return out, True, False
        for p in plst.findall(qn("a:path")):
            pw, ph = _int(p.get("w")), _int(p.get("h"))
            sx = w / pw if pw else 1 / EMU
            sy = h / ph if ph else 1 / EMU
            if p.get("fill") != "none":
                fillable = True
            cur = QPointF(0, 0)
            sub = QPainterPath()

            def pt(e):
                return QPointF(_int(e.get("x")) * sx, _int(e.get("y")) * sy)

            for cmd in p:
                name = localname(cmd)
                pts = cmd.findall(qn("a:pt"))
                if name == "moveTo" and pts:
                    cur = pt(pts[0])
                    sub.moveTo(cur)
                elif name == "lnTo" and pts:
                    cur = pt(pts[0])
                    sub.lineTo(cur)
                elif name == "cubicBezTo" and len(pts) == 3:
                    cur = pt(pts[2])
                    sub.cubicTo(pt(pts[0]), pt(pts[1]), cur)
                elif name == "quadBezTo" and len(pts) == 2:
                    cur = pt(pts[1])
                    sub.quadTo(pt(pts[0]), cur)
                elif name == "arcTo":
                    wr, hr = _int(cmd.get("wR")) * sx, _int(cmd.get("hR")) * sy
                    st, sw = _int(cmd.get("stAng")) / 60000, _int(cmd.get("swAng")) / 60000
                    cx = cur.x() - wr * math.cos(math.radians(st))
                    cy = cur.y() - hr * math.sin(math.radians(st))
                    sub.arcTo(QRectF(cx - wr, cy - hr, wr * 2, hr * 2), -st, -sw)
                    cur = sub.currentPosition()
                elif name == "close":
                    sub.closeSubpath()
            out.addPath(sub)
        return out, fillable, not fillable

    # ------------------------------------------------------------------ shapes
    def _render_shape_safe(self, shape, parent, xf, ctx, group_fill=None):
        try:
            self._render_shape(shape, parent, xf, ctx, group_fill)
        except Exception as e:  # 1 図形の失敗でスライド全体を落とさない
            import traceback
            traceback.print_exc()
            try:
                r = xf(shape.left, shape.top, shape.width, shape.height)
                box = QGraphicsRectItem(r, parent)
                box.setPen(QPen(QColor("#d33"), 1, Qt.DashLine))
                t = QGraphicsTextItem(f"描画エラー: {type(e).__name__}")
                t.setParentItem(box)
                t.setDefaultTextColor(QColor("#d33"))
                t.setPos(r.topLeft())
            except Exception:
                pass

    def _render_shape(self, shape, parent, xf, ctx: Ctx, group_fill=None):
        el = shape._element
        tag = localname(el)
        if tag == "contentPart":
            return
        x, y, w, h = shape.left, shape.top, shape.width, shape.height
        if x is None or y is None or w is None or h is None:
            return
        rect = xf(x, y, w, h)
        cont = QGraphicsRectItem(0, 0, rect.width(), rect.height(), parent)
        cont.setPen(Qt.NoPen)
        cont.setPos(rect.topLeft())
        xfrm = el.find(".//" + qn("a:xfrm"))
        rot = _int(xfrm.get("rot")) / 60000 if xfrm is not None else 0
        flip_h = xfrm is not None and xfrm.get("flipH") in ("1", "true")
        flip_v = xfrm is not None and xfrm.get("flipV") in ("1", "true")
        if rot:
            cont.setTransformOriginPoint(rect.width() / 2, rect.height() / 2)
            cont.setRotation(rot)
        w_px, h_px = rect.width(), rect.height()

        if tag == "grpSp":
            self._render_group(shape, cont, rect, ctx, group_fill)
            return
        if tag == "pic":
            self._render_picture(shape, cont, w_px, h_px, ctx, flip_h, flip_v)
            return
        if tag == "graphicFrame":
            if getattr(shape, "has_table", False) and shape.has_table:
                self._render_table(shape, cont, w_px, h_px, ctx)
            elif getattr(shape, "has_chart", False) and shape.has_chart:
                ChartItem(shape.chart, w_px, h_px, ctx).setParentItem(cont)
            else:
                self._placeholder_box(cont, w_px, h_px, self._frame_kind(el))
            return
        # sp / cxnSp
        self._render_sp(shape, cont, w_px, h_px, ctx, flip_h, flip_v, group_fill)

    @staticmethod
    def _frame_kind(el) -> str:
        gd = el.find(".//" + qn("a:graphicData"))
        uri = gd.get("uri", "") if gd is not None else ""
        if "diagram" in uri:
            return "SmartArt (表示未対応)"
        if "ole" in uri.lower():
            return "埋め込みオブジェクト"
        return "オブジェクト (表示未対応)"

    @staticmethod
    def _placeholder_box(parent, w, h, label):
        box = QGraphicsRectItem(0, 0, w, h, parent)
        box.setPen(QPen(QColor("#999"), 1, Qt.DashLine))
        box.setBrush(QColor(240, 240, 240, 160))
        t = QGraphicsTextItem(label)
        t.setParentItem(box)
        t.setDefaultTextColor(QColor("#666"))
        br = t.boundingRect()
        t.setPos((w - br.width()) / 2, (h - br.height()) / 2)

    def _render_group(self, shape, cont, rect: QRectF, ctx: Ctx, group_fill):
        el = shape._element
        gpr = el.find(qn("p:grpSpPr"))
        gx = gpr.find(qn("a:xfrm")) if gpr is not None else None
        ch_off, ch_ext, ext = (0, 0), (1, 1), (1, 1)
        if gx is not None:
            def pair(tag, a, b, d):
                e = gx.find(qn(tag))
                return (_int(e.get(a), d), _int(e.get(b), d)) if e is not None else (d, d)
            ext = pair("a:ext", "cx", "cy", 1)
            ch_off = pair("a:chOff", "x", "y", 0)
            ch_ext = pair("a:chExt", "cx", "cy", 0)
        sx = ext[0] / ch_ext[0] if ch_ext[0] else 1
        sy = ext[1] / ch_ext[1] if ch_ext[1] else 1

        def child_xf(x, y, w, h):
            return QRectF((x - ch_off[0]) * sx / EMU, (y - ch_off[1]) * sy / EMU, w * sx / EMU, h * sy / EMU)

        gf = self._fill_brush(gpr, ctx, shape.part, QRectF(0, 0, rect.width(), rect.height()), group_fill)
        for child in shape.shapes:
            self._render_shape_safe(child, cont, child_xf, ctx, gf or group_fill)

    def _render_picture(self, shape, cont, w, h, ctx: Ctx, flip_h, flip_v):
        img = None
        try:
            img = QImage.fromData(shape.image.blob)
        except Exception:
            pass
        if img is None or img.isNull():
            ext = ""
            try:
                ext = shape.image.ext
            except Exception:
                pass
            self._placeholder_box(cont, w, h, f"画像 ({ext or '不明な形式'})")
            return
        cl, cr, ct, cb = (getattr(shape, a, 0) or 0 for a in ("crop_left", "crop_right", "crop_top", "crop_bottom"))
        if any((cl, cr, ct, cb)):
            iw, ih = img.width(), img.height()
            x0, y0 = int(iw * cl), int(ih * ct)
            x1, y1 = int(iw * (1 - cr)), int(ih * (1 - cb))
            if x1 > x0 and y1 > y0:
                img = img.copy(x0, y0, x1 - x0, y1 - y0)
        item = QGraphicsPixmapItem(QPixmap.fromImage(img), cont)
        item.setTransformationMode(Qt.SmoothTransformation)
        t = QTransform()
        if flip_h or flip_v:
            t.translate(w if flip_h else 0, h if flip_v else 0)
            t.scale(-1 if flip_h else 1, -1 if flip_v else 1)
        t.scale(w / max(img.width(), 1), h / max(img.height(), 1))
        item.setTransform(t)
        sppr = shape._element.find(qn("p:spPr"))
        pen = self._pen([sppr], shape._element.find(qn("p:style")), ctx)
        if pen is not None:
            border = QGraphicsRectItem(0, 0, w, h, cont)
            border.setPen(pen)

    def _ph_chain(self, el, ctx: Ctx):
        """プレースホルダーの継承元 (レイアウト側, マスター側) の sp 要素。"""
        ph = _first_ph(el)
        if ph is None:
            return None, None
        ptype, idx = ph.get("type"), ph.get("idx")
        layout_ph = master_ph = None
        if ctx.owner == "slide":
            layout_ph = self._find_ph(ctx.layout, ptype, idx)
        if ctx.owner in ("slide", "layout"):
            master_ph = self._find_ph(ctx.master, ptype, None)
        return layout_ph, master_ph

    @staticmethod
    def _find_ph(owner, ptype, idx):
        by_type = None
        want = _norm_ph_type(ptype)
        for sp in owner._element.iter(qn("p:sp")):
            ph = _first_ph(sp)
            if ph is None:
                continue
            if idx is not None and ph.get("idx") == idx:
                return sp
            if by_type is None and _norm_ph_type(ph.get("type")) == want:
                by_type = sp
        return by_type

    def _master_txstyle(self, ctx: Ctx, ph_type):
        ts = ctx.master._element.find(qn("p:txStyles"))
        if ts is None:
            return None
        t = _norm_ph_type(ph_type)
        name = "p:titleStyle" if t == "title" else "p:bodyStyle" if t == "body" else "p:otherStyle"
        return ts.find(qn(name))

    def _render_sp(self, shape, cont, w, h, ctx: Ctx, flip_h, flip_v, group_fill):
        el = shape._element
        sppr = el.find(qn("p:spPr"))
        style = el.find(qn("p:style"))
        layout_ph, master_ph = self._ph_chain(el, ctx)
        ph_sps = [e for e in (layout_ph, master_ph) if e is not None]
        sppr_chain = [sppr] + [e.find(qn("p:spPr")) for e in ph_sps]

        # 形状
        geom_src = sppr
        if sppr is not None and sppr.find(qn("a:prstGeom")) is None and sppr.find(qn("a:custGeom")) is None:
            for e in sppr_chain[1:]:
                if e is not None and (e.find(qn("a:prstGeom")) is not None or e.find(qn("a:custGeom")) is not None):
                    geom_src = e
                    break
        path, fillable, is_line = self._geom_path(geom_src, w, h)
        if localname(el) == "cxnSp":
            is_line, fillable = True, False
        brush = None
        if fillable:
            for sp_pr in sppr_chain:
                brush = self._fill_brush(sp_pr, ctx, shape.part, QRectF(0, 0, w, h), group_fill)
                if brush is not None:
                    break
            if brush is None and style is not None:
                ref = style.find(qn("a:fillRef"))
                if ref is not None and _int(ref.get("idx")) > 0:
                    c = ctx.color(ref)
                    brush = QBrush(c) if c is not None else None
        pen = self._pen(sppr_chain, style, ctx)
        if brush or pen:
            item = QGraphicsPathItem(path, cont)
            item.setBrush(brush if brush else Qt.NoBrush)
            item.setPen(pen if pen else Qt.NoPen)
            if flip_h or flip_v:
                t = QTransform()
                t.translate(w if flip_h else 0, h if flip_v else 0)
                t.scale(-1 if flip_h else 1, -1 if flip_v else 1)
                item.setTransform(t)
            if is_line and pen is not None:
                self._arrow_heads(item, el, path, pen)

        # テキスト
        txBody = el.find(qn("p:txBody"))
        if not _has_text(txBody):
            return
        ph = _first_ph(el)
        sources = [txBody.find(qn("a:lstStyle"))]
        for e in ph_sps:
            tb = e.find(qn("p:txBody"))
            sources.append(tb.find(qn("a:lstStyle")) if tb is not None else None)
        fontref_color = None
        if style is not None:
            fr = style.find(qn("a:fontRef"))
            if fr is not None:
                fontref_color = ctx.color(fr)
        sources.append(FONTREF)
        if ph is not None:
            sources.append(self._master_txstyle(ctx, ph.get("type")))
        else:
            sources.append(self.default_text_style)
        bodyprs = [txBody.find(qn("a:bodyPr"))]
        for e in ph_sps:
            tb = e.find(qn("p:txBody"))
            bodyprs.append(tb.find(qn("a:bodyPr")) if tb is not None else None)
        tstyle = TextStyle(sources, bodyprs, fontref_color)
        self._add_text(txBody, cont, QRectF(0, 0, w, h), tstyle, ctx)

    def _arrow_heads(self, item, el, path: QPainterPath, pen: QPen):
        ln = el.find(".//" + qn("a:ln"))
        if ln is None:
            return
        size = max(pen.widthF() * 3, 6)
        for tag, at_end in (("a:headEnd", False), ("a:tailEnd", True)):
            e = ln.find(qn(tag))
            if e is None or e.get("type", "none") == "none":
                continue
            pct = 1.0 if at_end else 0.0
            tip = path.pointAtPercent(pct)
            ang = math.radians(-path.angleAtPercent(pct))
            if not at_end:
                ang += math.pi
            p1 = QPointF(tip.x() - size * math.cos(ang - 0.45), tip.y() - size * math.sin(ang - 0.45))
            p2 = QPointF(tip.x() - size * math.cos(ang + 0.45), tip.y() - size * math.sin(ang + 0.45))
            head = QGraphicsPathItem()
            head.setParentItem(item)
            hp = QPainterPath()
            hp.addPolygon(QPolygonF([tip, p1, p2]))
            hp.closeSubpath()
            head.setPath(hp)
            head.setBrush(pen.color())
            head.setPen(Qt.NoPen)

    # ------------------------------------------------------------------ text
    def _add_text(self, txBody, parent, rect: QRectF, tstyle: TextStyle, ctx: Ctx):
        ba = tstyle.body_attr
        l_ins, t_ins = px(ba("lIns", 91440)), px(ba("tIns", 45720))
        r_ins, b_ins = px(ba("rIns", 91440)), px(ba("bIns", 45720))
        anchor = ba("anchor", "t")
        wrap = ba("wrap", "square")
        vert = ba("vert", "horz")
        font_scale, spc_red = 1.0, 0.0
        own = txBody.find(qn("a:bodyPr"))
        if own is not None:
            na = own.find(qn("a:normAutofit"))
            if na is not None:
                font_scale = _int(na.get("fontScale"), 100000) / 100000
                spc_red = _int(na.get("lnSpcReduction"), 0) / 100000

        html_doc = self._text_html(txBody, tstyle, ctx, font_scale, spc_red)
        # PySide6 では親だけを渡すコンストラクタだと所有権が移らず GC で消えるため setParentItem を使う
        item = QGraphicsTextItem()
        item.setParentItem(parent)
        doc = item.document()
        doc.setDocumentMargin(0)
        f = QFont(ctx.theme.minor[0])
        f.setPixelSize(int(18 * PT2PX))
        doc.setDefaultFont(f)
        item.setHtml(html_doc)
        box_w, box_h = rect.width(), rect.height()
        vertical = vert in ("vert", "eaVert", "vert270", "wordArtVert", "mongolianVert")
        if vertical:
            box_w, box_h = box_h, box_w
        inner_w = max(box_w - l_ins - r_ins, 1)
        x = l_ins
        if wrap == "none":
            natural = doc.idealWidth()
            item.setTextWidth(max(inner_w, natural))
            if natural > inner_w:
                x -= (natural - inner_w) / 2
        else:
            item.setTextWidth(inner_w)
        dh = item.boundingRect().height()
        avail = box_h - t_ins - b_ins
        y = t_ins
        if anchor == "ctr":
            y = t_ins + (avail - dh) / 2
        elif anchor == "b":
            y = t_ins + avail - dh
        if vertical:
            item.setRotation(90 if vert != "vert270" else -90)
            if vert == "vert270":
                item.setPos(y, rect.height() - x)
            else:
                item.setPos(rect.width() - y, x)
        else:
            item.setPos(x, y)

    def _text_html(self, txBody, tstyle: TextStyle, ctx: Ctx, font_scale=1.0, spc_red=0.0) -> str:
        parts = []
        counters: dict[int, int] = {}
        for p in txBody.findall(qn("a:p")):
            parts.append(self._para_html(p, tstyle, ctx, font_scale, spc_red, counters))
        return "<html><body style='margin:0'>" + "".join(parts) + "</body></html>"

    def _para_html(self, p, tstyle: TextStyle, ctx: Ctx, font_scale, spc_red, counters) -> str:
        pPr = p.find(qn("a:pPr"))
        lvl = _int(pPr.get("lvl"), 0) if pPr is not None else 0
        chain = tstyle.lvl_chain(pPr, lvl)
        lvls = [e for e in chain if e is not FONTREF]

        def pattr(name, default=None):
            for e in lvls:
                v = e.get(name)
                if v is not None:
                    return v
            return default

        def pchild(names):
            for e in lvls:
                for c in e:
                    if localname(c) in names:
                        return c
            return None

        defrprs = [FONTREF if e is FONTREF else e.find(qn("a:defRPr")) for e in chain]
        defrprs = [d for d in defrprs if d is not None]

        algn = {"ctr": "center", "r": "right", "just": "justify", "dist": "justify"}.get(pattr("algn", "l"), "left")
        mar_l = px(pattr("marL", 0))
        indent = px(pattr("indent", 0))

        # 先頭ランのプロパティ (箇条書き記号や空段落の高さに使う)
        runs = [c for c in p if localname(c) in ("r", "fld")]
        first_rpr = runs[0].find(qn("a:rPr")) if runs else p.find(qn("a:endParaRPr"))
        first_props = self._run_props(first_rpr, defrprs, tstyle, ctx)
        size_px = first_props["size"] * PT2PX * font_scale

        css = [f"margin-top:0", f"margin-bottom:0", f"text-align:{algn}", "white-space:pre-wrap"]
        if mar_l:
            css.append(f"margin-left:{mar_l:.1f}px")
        if indent:
            css.append(f"text-indent:{indent:.1f}px")
        ls = pchild({"lnSpc"})
        if ls is not None:
            pct = ls.find(qn("a:spcPct"))
            pts = ls.find(qn("a:spcPts"))
            if pct is not None:
                css.append(f"line-height:{max(_int(pct.get('val'), 100000) / 1000 * (1 - spc_red), 50):.0f}%")
            elif pts is not None:
                css.append(f"line-height:{max(_int(pts.get('val')) / 100 / max(first_props['size'], 1) * 100 / 1.2, 50):.0f}%")
        elif spc_red:
            css.append(f"line-height:{(1 - spc_red) * 100:.0f}%")
        for tag, prop in (("spcBef", "margin-top"), ("spcAft", "margin-bottom")):
            sp = pchild({tag})
            if sp is None:
                continue
            pts = sp.find(qn("a:spcPts"))
            pct = sp.find(qn("a:spcPct"))
            val = _int(pts.get("val")) / 100 * PT2PX if pts is not None else \
                _int(pct.get("val")) / 100000 * size_px * 1.2 if pct is not None else 0
            css[0 if prop == "margin-top" else 1] = f"{prop}:{val * font_scale:.1f}px"

        body = []
        has_text = any((c.findtext(qn("a:t")) or "") for c in runs)
        # 箇条書き
        bu = pchild({"buNone", "buChar", "buAutoNum", "buBlip"})
        if bu is not None and localname(bu) != "buNone" and has_text:
            if localname(bu) == "buAutoNum":
                n = counters.get(lvl, _int(bu.get("startAt"), 1) - 1) + 1
                counters[lvl] = n
                bullet = self._autonum(bu.get("type", "arabicPeriod"), n)
            else:
                counters.pop(lvl, None)
                ch = bu.get("char", "•") if localname(bu) == "buChar" else "■"
                bfont = pchild({"buFont"})
                face = bfont.get("typeface", "") if bfont is not None else ""
                if "wingdings" in face.lower() or "symbol" in face.lower():
                    ch = WINGDINGS_BULLETS.get(ch, "•")
                bullet = ch
            bclr = pchild({"buClr"})
            bcolor = ctx.color(bclr) if bclr is not None else None
            bcolor = bcolor or first_props["color"]
            bsz = pchild({"buSzPct"})
            bsize = size_px * (_int(bsz.get("val"), 100000) / 100000 if bsz is not None else 1)
            body.append(f"<span style='color:{bcolor.name()};font-size:{bsize:.1f}px'>"
                        f"{html.escape(bullet)}&nbsp;</span>")
        else:
            counters.pop(lvl, None)

        for child in p:
            name = localname(child)
            if name in ("r", "fld"):
                text = child.findtext(qn("a:t")) or ""
                if name == "fld" and child.get("type", "").startswith("slidenum"):
                    text = str(ctx.slide_no)
                props = self._run_props(child.find(qn("a:rPr")), defrprs, tstyle, ctx)
                body.append(self._span(text, props, font_scale))
            elif name == "br":
                body.append("<br/>")
        if not has_text:
            body.append(f"<span style='font-size:{size_px:.1f}px'>&nbsp;</span>")
        return f"<p style='{';'.join(css)}'>{''.join(body)}</p>"

    @staticmethod
    def _autonum(kind: str, n: int) -> str:
        def roman(v):
            vals = [(1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"),
                    (50, "l"), (40, "xl"), (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")]
            out = ""
            for val, sym in vals:
                while v >= val:
                    out += sym
                    v -= val
            return out

        if kind.startswith("alphaLc"):
            core = chr(ord("a") + (n - 1) % 26)
        elif kind.startswith("alphaUc"):
            core = chr(ord("A") + (n - 1) % 26)
        elif kind.startswith("romanLc"):
            core = roman(n)
        elif kind.startswith("romanUc"):
            core = roman(n).upper()
        elif kind.startswith("circleNum"):
            core = chr(0x2460 + n - 1) if 1 <= n <= 20 else str(n)
            return core
        else:
            core = str(n)
        if kind.endswith("ParenBoth"):
            return f"({core})"
        if kind.endswith("ParenR"):
            return f"{core})"
        if kind.endswith("Plain"):
            return core
        return f"{core}."

    def _run_props(self, rPr, defrprs, tstyle: TextStyle, ctx: Ctx) -> dict:
        chain = ([rPr] if rPr is not None else []) + list(defrprs)
        elems = [e for e in chain if e is not FONTREF]

        def attr(name):
            for e in elems:
                v = e.get(name)
                if v is not None:
                    return v
            return None

        def face(tag):
            for e in elems:
                f = e.find(qn(tag))
                if f is not None and f.get("typeface"):
                    return ctx.theme.resolve_typeface(f.get("typeface"))
            return None

        color = None
        for e in chain:
            if e is FONTREF:
                if tstyle.fontref_color is not None:
                    color = tstyle.fontref_color
                    break
                continue
            sf = e.find(qn("a:solidFill"))
            if sf is None:
                gf = e.find(qn("a:gradFill"))
                sf = gf.find(".//" + qn("a:gs")) if gf is not None else None
            if sf is not None:
                color = ctx.color(sf)
                if color is not None:
                    break
        if color is None:
            color = ctx.color(etree_scheme("tx1")) or QColor("black")
        link = rPr is not None and rPr.find(qn("a:hlinkClick")) is not None
        if link:
            color = ctx.color(etree_scheme("hlink")) or color
        b = attr("b")
        return {
            "size": _int(attr("sz"), 1800) / 100,
            "bold": (b in ("1", "true")) if b is not None else tstyle.default_bold,
            "italic": attr("i") in ("1", "true"),
            "underline": (attr("u") not in (None, "none")) or link,
            "strike": attr("strike") not in (None, "noStrike"),
            "color": color,
            "latin": face("a:latin") or ctx.theme.minor[0],
            "ea": face("a:ea") or ctx.theme.minor[1],
            "baseline": _int(attr("baseline"), 0),
            "caps": attr("cap") == "all",
        }

    @staticmethod
    def _span(text: str, pr: dict, font_scale: float) -> str:
        if pr["caps"]:
            text = text.upper()
        text = html.escape(text.replace("\t", "    ").replace("\v", "\n")).replace("\n", "<br/>")
        fams = [f for f in (pr["latin"], pr["ea"]) if f]
        fams += ["Yu Gothic UI", "Meiryo"]
        css = [
            "font-family:" + ",".join(f"'{f}'" for f in fams),
            f"font-size:{pr['size'] * PT2PX * font_scale:.1f}px",
            f"color:{pr['color'].name()}",
        ]
        if pr["bold"]:
            css.append("font-weight:bold")
        if pr["italic"]:
            css.append("font-style:italic")
        deco = [d for d, on in (("underline", pr["underline"]), ("line-through", pr["strike"])) if on]
        if deco:
            css.append("text-decoration:" + " ".join(deco))
        if pr["baseline"] > 0:
            css.append("vertical-align:super")
        elif pr["baseline"] < 0:
            css.append("vertical-align:sub")
        return f"<span style=\"{';'.join(css)}\">{text}</span>"

    # ------------------------------------------------------------------ table
    def _render_table(self, gf, cont, w, h, ctx: Ctx):
        table = gf.table
        tbl = table._tbl
        col_w = [px(c.width) for c in table.columns]
        row_h = [px(r.height) for r in table.rows]
        tblPr = tbl.find(qn("a:tblPr"))
        first_row = tblPr is not None and tblPr.get("firstRow") in ("1", "true")
        band_row = tblPr is not None and tblPr.get("bandRow") in ("1", "true")
        style_id = tblPr.findtext(qn("a:tableStyleId")) if tblPr is not None else None
        if style_id is None and tblPr is not None and tblPr.find(qn("a:tableStyleId")) is None:
            styled = False
        else:
            styled = True
        accent = QColor("#" + ctx.theme.colors.get(TABLE_STYLE_ACCENT.get((style_id or "").upper(), "accent1"),
                                                   "4472C4"))
        white = QColor("white")

        def tint(c: QColor, t: float) -> QColor:
            return QColor.fromRgbF(*(1 - (1 - x) * t for x in (c.redF(), c.greenF(), c.blueF())))

        # 行の高さを文字量に合わせて広げる (PowerPoint の挙動に近づける)
        cells = []
        for r, row in enumerate(table.rows):
            for c, cell in enumerate(row.cells):
                if cell.is_spanned:
                    continue
                cells.append((r, c, cell))

        y_pos = [0.0]
        for hgt in row_h:
            y_pos.append(y_pos[-1] + hgt)
        x_pos = [0.0]
        for wd in col_w:
            x_pos.append(x_pos[-1] + wd)

        for r, c, cell in cells:
            span_w = cell.span_width if cell.is_merge_origin else 1
            span_h = cell.span_height if cell.is_merge_origin else 1
            cx, cy = x_pos[c], y_pos[r]
            cw = x_pos[min(c + span_w, len(col_w))] - cx
            ch = y_pos[min(r + span_h, len(row_h))] - cy
            tc = cell._tc
            tcPr = tc.find(qn("a:tcPr"))
            is_header = styled and first_row and r == 0
            brush = self._fill_brush(tcPr, ctx, gf.part, QRectF(0, 0, cw, ch))
            if brush is None and styled:
                if is_header:
                    brush = QBrush(accent)
                else:
                    data_r = r - (1 if first_row else 0)
                    brush = QBrush(tint(accent, 0.4 if (band_row and data_r % 2 == 0) else 0.2))
            box = QGraphicsRectItem(cx, cy, cw, ch, cont)
            box.setBrush(brush if brush else Qt.NoBrush)
            box.setPen(QPen(white, 1) if styled else Qt.NoPen)
            # セル罫線
            if tcPr is not None:
                for tag, (x1, y1, x2, y2) in (("a:lnL", (0, 0, 0, ch)), ("a:lnR", (cw, 0, cw, ch)),
                                               ("a:lnT", (0, 0, cw, 0)), ("a:lnB", (0, ch, cw, ch))):
                    ln = tcPr.find(qn(tag))
                    if ln is None or ln.find(qn("a:noFill")) is not None:
                        continue
                    col = ctx.color(ln.find(qn("a:solidFill")))
                    if col is None:
                        continue
                    line = QGraphicsPathItem()
                    line.setParentItem(box)
                    lp = QPainterPath(QPointF(cx + x1, cy + y1))
                    lp.lineTo(cx + x2, cy + y2)
                    line.setPath(lp)
                    line.setPen(QPen(col, max(px(ln.get("w", 12700)), 0.75)))
            txBody = tc.find(qn("a:txBody"))
            if _has_text(txBody):
                body_pr = QBodyPr(tcPr)
                ts = TextStyle([txBody.find(qn("a:lstStyle")), FONTREF, self.default_text_style], [body_pr],
                               fontref_color=white if is_header else None, default_bold=is_header)
                holder = QGraphicsRectItem(0, 0, cw, ch, cont)
                holder.setPen(Qt.NoPen)
                holder.setPos(cx, cy)
                self._add_text(txBody, holder, QRectF(0, 0, cw, ch), ts, ctx)


class QBodyPr:
    """tcPr の余白/配置属性を bodyPr と同じ名前で引けるようにするアダプタ。"""
    _MAP = {"lIns": ("marL", 91440), "rIns": ("marR", 91440), "tIns": ("marT", 45720),
            "bIns": ("marB", 45720), "anchor": ("anchor", "t")}

    def __init__(self, tcPr):
        self.tcPr = tcPr

    def get(self, name):
        if name not in self._MAP:
            return None
        attr, default = self._MAP[name]
        if self.tcPr is not None and self.tcPr.get(attr) is not None:
            return self.tcPr.get(attr)
        return default

    def find(self, _):
        return None


def etree_scheme(val: str):
    """schemeClr 要素をその場で作る (既定色の解決用)。"""
    from lxml import etree
    e = etree.Element(qn("a:schemeClr"))
    e.set("val", val)
    return e


class ChartItem(QGraphicsItem):
    """python-pptx のチャートデータを簡易描画する (縦棒/横棒/折れ線/面/円/散布図)。"""

    def __init__(self, chart, w, h, ctx: Ctx, parent=None):
        super().__init__(parent)
        self.w, self.h = w, h
        self.ok = True
        self.title = ""
        self.kind = "column"
        self.stacked = False
        self.cats: list[str] = []
        self.series: list[tuple[str, list[float], QColor]] = []
        try:
            self._extract(chart, ctx)
        except Exception:
            self.ok = False

    def _extract(self, chart, ctx: Ctx):
        name = chart.chart_type.name if chart.chart_type is not None else "COLUMN_CLUSTERED"
        if "PIE" in name or "DOUGHNUT" in name:
            self.kind = "pie"
        elif name.startswith("BAR"):
            self.kind = "bar"
        elif "LINE" in name or "RADAR" in name or "SCATTER" in name:
            self.kind = "line"
        elif "AREA" in name:
            self.kind = "area"
        self.stacked = "STACKED" in name
        if chart.has_title and chart.chart_title.has_text_frame:
            self.title = chart.chart_title.text_frame.text
        plot = chart.plots[0]
        try:
            self.cats = [str(c) for c in plot.categories]
        except Exception:
            self.cats = []
        accents = [ctx.theme.colors.get(f"accent{i}", "4472C4") for i in range(1, 7)]
        for i, s in enumerate(plot.series):
            vals = [float(v) if v is not None else 0.0 for v in s.values]
            col = None
            sppr = s._element.find(qn("c:spPr"))
            if sppr is not None:
                sf = sppr.find(qn("a:solidFill"))
                if sf is None:
                    ln = sppr.find(qn("a:ln"))
                    sf = ln.find(qn("a:solidFill")) if ln is not None else None
                col = ctx.color(sf) if sf is not None else None
            self.series.append((s.name or f"系列{i + 1}", vals, col or QColor("#" + accents[i % 6])))
        if not self.cats and self.series:
            self.cats = [str(i + 1) for i in range(len(self.series[0][1]))]
        self.accents = [QColor("#" + a) for a in accents]

    def boundingRect(self):
        return QRectF(0, 0, self.w, self.h)

    def paint(self, p: QPainter, option, widget=None):
        p.setRenderHint(QPainter.Antialiasing)
        if not self.ok or not self.series:
            p.setPen(QPen(QColor("#999"), 1, Qt.DashLine))
            p.drawRect(self.boundingRect())
            p.drawText(self.boundingRect(), Qt.AlignCenter, "グラフ (表示未対応)")
            return
        f = QFont("Yu Gothic UI")
        f.setPixelSize(max(int(min(self.w, self.h) / 22), 9))
        p.setFont(f)
        fh = p.fontMetrics().height()
        top = 4
        if self.title:
            tf = QFont(f)
            tf.setPixelSize(int(f.pixelSize() * 1.4))
            p.setFont(tf)
            p.setPen(QColor("#404040"))
            th = p.fontMetrics().height()
            p.drawText(QRectF(0, top, self.w, th), Qt.AlignCenter, self.title)
            top += th + 4
            p.setFont(f)
        # 凡例
        legend = [(c, self.accents[i % 6]) for i, c in enumerate(self.cats)] if self.kind == "pie" \
            else [(n, col) for n, _, col in self.series]
        lx, ly = 8, self.h - fh - 4
        total_w = sum(p.fontMetrics().horizontalAdvance(n) + fh + 16 for n, _ in legend)
        lx = max((self.w - total_w) / 2, 4)
        for n, col in legend:
            p.fillRect(QRectF(lx, ly + fh * 0.25, fh * 0.6, fh * 0.6), col)
            p.setPen(QColor("#404040"))
            p.drawText(QPointF(lx + fh * 0.8, ly + fh * 0.8), n)
            lx += p.fontMetrics().horizontalAdvance(n) + fh + 16
        plot = QRectF(8, top, self.w - 16, ly - top - 6)
        if self.kind == "pie":
            self._pie(p, plot)
        else:
            self._axes_chart(p, plot, fh)

    def _pie(self, p: QPainter, area: QRectF):
        vals = [max(v, 0) for v in self.series[0][1]]
        total = sum(vals) or 1
        d = min(area.width(), area.height())
        r = QRectF(area.center().x() - d / 2, area.center().y() - d / 2, d, d)
        ang = 90 * 16
        p.setPen(QPen(QColor("white"), 1.5))
        for i, v in enumerate(vals):
            span = -int(v / total * 360 * 16)
            p.setBrush(self.accents[i % 6])
            p.drawPie(r, ang, span)
            mid = math.radians((ang + span / 2) / 16)
            if v / total > 0.04:
                p.setPen(QColor("white"))
                cx = r.center().x() + math.cos(mid) * d * 0.33
                cy = r.center().y() - math.sin(mid) * d * 0.33
                p.drawText(QRectF(cx - 40, cy - 10, 80, 20), Qt.AlignCenter, f"{v / total:.0%}")
                p.setPen(QPen(QColor("white"), 1.5))
            ang += span

    def _axes_chart(self, p: QPainter, area: QRectF, fh):
        n = len(self.cats)
        if self.stacked:
            tops = [sum(max(s[1][i], 0) for s in self.series if i < len(s[1])) for i in range(n)]
            lows = [sum(min(s[1][i], 0) for s in self.series if i < len(s[1])) for i in range(n)]
            vmax, vmin = max(tops + [0]), min(lows + [0])
        else:
            allv = [v for _, vals, _ in self.series for v in vals]
            vmax, vmin = max(allv + [0]), min(allv + [0])
        step = _nice_step((vmax - vmin) or 1)
        vmax = math.ceil(vmax / step) * step
        vmin = math.floor(vmin / step) * step
        if vmax == vmin:
            vmax = vmin + step
        horizontal = self.kind == "bar"
        fm = p.fontMetrics()
        labels = []
        v = vmin
        while v <= vmax + step / 2:
            labels.append(v)
            v += step
        lab_w = max(fm.horizontalAdvance(_fmt_num(x)) for x in labels) + 6
        cat_w = max((fm.horizontalAdvance(c) for c in self.cats), default=0) + 6
        if horizontal:
            pa = QRectF(area.left() + cat_w, area.top(), area.width() - cat_w - 4, area.height() - fh - 2)
        else:
            pa = QRectF(area.left() + lab_w, area.top(), area.width() - lab_w - 4, area.height() - fh - 2)

        def vpos(val):
            t = (val - vmin) / (vmax - vmin)
            return pa.left() + t * pa.width() if horizontal else pa.bottom() - t * pa.height()

        p.setPen(QPen(QColor("#d9d9d9"), 1))
        for x in labels:
            q = vpos(x)
            if horizontal:
                p.drawLine(QPointF(q, pa.top()), QPointF(q, pa.bottom()))
            else:
                p.drawLine(QPointF(pa.left(), q), QPointF(pa.right(), q))
        p.setPen(QColor("#595959"))
        for x in labels:
            q = vpos(x)
            if horizontal:
                p.drawText(QRectF(q - 40, pa.bottom() + 2, 80, fh), Qt.AlignHCenter | Qt.AlignTop, _fmt_num(x))
            else:
                p.drawText(QRectF(area.left(), q - fh / 2, lab_w - 4, fh), Qt.AlignRight | Qt.AlignVCenter, _fmt_num(x))
        if n == 0:
            return
        band = (pa.height() if horizontal else pa.width()) / n
        for i, c in enumerate(self.cats):
            if horizontal:
                y = pa.top() + band * i
                p.drawText(QRectF(area.left(), y, cat_w - 4, band), Qt.AlignRight | Qt.AlignVCenter, c)
            else:
                x = pa.left() + band * i
                p.drawText(QRectF(x, pa.bottom() + 2, band, fh), Qt.AlignHCenter | Qt.AlignTop, c)
        zero = vpos(0)
        ns = len(self.series)
        if self.kind in ("column", "bar"):
            base_pos = [0.0] * n
            base_neg = [0.0] * n
            gap = band * 0.25
            bw = (band - gap * 2) / (1 if self.stacked else ns)
            for si, (_, vals, col) in enumerate(self.series):
                p.setPen(Qt.NoPen)
                p.setBrush(col)
                for i in range(min(n, len(vals))):
                    v = vals[i]
                    if self.stacked:
                        b0 = base_pos[i] if v >= 0 else base_neg[i]
                        a, b = vpos(b0), vpos(b0 + v)
                        if v >= 0:
                            base_pos[i] += v
                        else:
                            base_neg[i] += v
                        off = gap
                    else:
                        a, b = zero, vpos(v)
                        off = gap + bw * si
                    if horizontal:
                        y = pa.top() + band * i + off
                        p.drawRect(QRectF(min(a, b), y, abs(b - a), bw))
                    else:
                        x = pa.left() + band * i + off
                        p.drawRect(QRectF(x, min(a, b), bw, abs(b - a)))
        else:
            for _, vals, col in self.series:
                pts = [QPointF(pa.left() + band * (i + 0.5), vpos(vals[i])) for i in range(min(n, len(vals)))]
                if self.kind == "area" and pts:
                    poly = QPolygonF([QPointF(pts[0].x(), zero)] + pts + [QPointF(pts[-1].x(), zero)])
                    c2 = QColor(col)
                    c2.setAlpha(180)
                    p.setPen(Qt.NoPen)
                    p.setBrush(c2)
                    p.drawPolygon(poly)
                else:
                    p.setPen(QPen(col, 2.5))
                    p.setBrush(Qt.NoBrush)
                    p.drawPolyline(QPolygonF(pts))
                    p.setBrush(col)
                    for pt in pts:
                        p.drawEllipse(pt, 3, 3)
        p.setPen(QPen(QColor("#bfbfbf"), 1))
        if horizontal:
            p.drawLine(QPointF(zero, pa.top()), QPointF(zero, pa.bottom()))
        else:
            p.drawLine(QPointF(pa.left(), zero), QPointF(pa.right(), zero))


def _nice_step(rng: float) -> float:
    raw = rng / 5
    mag = 10 ** math.floor(math.log10(raw))
    for m in (1, 2, 2.5, 5, 10):
        if raw <= m * mag:
            return m * mag
    return 10 * mag


def _fmt_num(v: float) -> str:
    if abs(v - round(v)) < 1e-9:
        return f"{int(round(v)):,}"
    return f"{v:,.2f}".rstrip("0").rstrip(".")
