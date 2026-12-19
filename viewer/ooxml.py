"""OOXML 共通ユーティリティ (テーマ色・フォント・DrawingML カラー解決)。"""
from __future__ import annotations

import colorsys

from lxml import etree
from PySide6.QtGui import QColor

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
}


def qn(tag: str) -> str:
    prefix, local = tag.split(":")
    return "{%s}%s" % (NS[prefix], local)


def localname(el) -> str:
    try:
        return etree.QName(el).localname
    except ValueError:  # コメント等
        return ""


DEFAULT_COLORS = {
    "dk1": "000000", "lt1": "FFFFFF", "dk2": "44546A", "lt2": "E7E6E6",
    "accent1": "4472C4", "accent2": "ED7D31", "accent3": "A5A5A5",
    "accent4": "FFC000", "accent5": "5B9BD5", "accent6": "70AD47",
    "hlink": "0563C1", "folHlink": "954F72",
}

SYS_COLORS = {"windowText": "000000", "window": "FFFFFF"}

# Excel の theme インデックス順 (0 と 1、2 と 3 が入れ替わっている点に注意)
EXCEL_THEME_ORDER = [
    "lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3",
    "accent4", "accent5", "accent6", "hlink", "folHlink",
]


class Theme:
    """theme1.xml から配色とフォントを取り出したもの。"""

    def __init__(self, xml: bytes | None = None):
        self.colors = dict(DEFAULT_COLORS)
        self.major = ("Calibri Light", "")  # (latin, 東アジア)
        self.minor = ("Calibri", "")
        if xml:
            try:
                self._parse(etree.fromstring(xml))
            except Exception:
                pass

    def _parse(self, root):
        scheme = root.find(".//" + qn("a:clrScheme"))
        if scheme is not None:
            for child in scheme:
                name = localname(child)
                if not len(child):
                    continue
                inner = child[0]
                tag = localname(inner)
                if tag == "srgbClr":
                    self.colors[name] = inner.get("val", "000000")
                elif tag == "sysClr":
                    self.colors[name] = inner.get("lastClr") or SYS_COLORS.get(inner.get("val"), "000000")
        fs = root.find(".//" + qn("a:fontScheme"))
        if fs is not None:
            self.major = self._font(fs.find(qn("a:majorFont")), self.major)
            self.minor = self._font(fs.find(qn("a:minorFont")), self.minor)

    @staticmethod
    def _font(el, default):
        if el is None:
            return default
        latin = el.find(qn("a:latin"))
        ea = el.find(qn("a:ea"))
        latin_face = latin.get("typeface", "") if latin is not None else ""
        ea_face = ea.get("typeface", "") if ea is not None else ""
        if not ea_face:
            for f in el.findall(qn("a:font")):
                if f.get("script") == "Jpan":
                    ea_face = f.get("typeface", "")
                    break
        return (latin_face or default[0], ea_face)

    def resolve_typeface(self, face: str | None) -> str | None:
        """'+mj-lt' などのテーマフォント参照を実際の書体名にする。"""
        if not face:
            return None
        if face.startswith("+mj"):
            return self.major[1] if face.endswith("-ea") else self.major[0]
        if face.startswith("+mn"):
            return self.minor[1] if face.endswith("-ea") else self.minor[0]
        return face


def hex_to_qcolor(hexv: str | None) -> QColor | None:
    if not hexv:
        return None
    hexv = hexv.strip()
    if len(hexv) == 8:  # ARGB
        hexv = hexv[2:]
    if len(hexv) != 6:
        return None
    return QColor("#" + hexv)


def _hls(c: QColor):
    return colorsys.rgb_to_hls(c.redF(), c.greenF(), c.blueF())


def _from_hls(h, l, s, alpha=255) -> QColor:
    l = min(max(l, 0.0), 1.0)
    r, g, b = colorsys.hls_to_rgb(h, l, s)
    c = QColor.fromRgbF(r, g, b)
    c.setAlpha(alpha)
    return c


def excel_tint(c: QColor, tint: float) -> QColor:
    if not tint:
        return c
    h, l, s = _hls(c)
    if tint < 0:
        l = l * (1 + tint)
    else:
        l = l * (1 - tint) + tint
    return _from_hls(h, l, s, c.alpha())


COLOR_TAGS = {"srgbClr", "schemeClr", "sysClr", "prstClr", "scrgbClr", "hslClr"}
DEFAULT_CLRMAP = {"tx1": "dk1", "bg1": "lt1", "tx2": "dk2", "bg2": "lt2"}


def color_from_el(el, theme: Theme, clrmap: dict | None = None) -> QColor | None:
    """DrawingML のカラー要素 (または solidFill 等その親) から QColor を得る。"""
    if el is None:
        return None
    if localname(el) not in COLOR_TAGS:
        found = None
        for child in el:
            if localname(child) in COLOR_TAGS:
                found = child
                break
        if found is None:
            return None
        el = found
    tag = localname(el)
    clrmap = clrmap or DEFAULT_CLRMAP
    color = None
    if tag == "srgbClr":
        color = hex_to_qcolor(el.get("val"))
    elif tag == "schemeClr":
        name = el.get("val", "tx1")
        name = clrmap.get(name, DEFAULT_CLRMAP.get(name, name))
        color = hex_to_qcolor(theme.colors.get(name, "000000"))
    elif tag == "sysClr":
        color = hex_to_qcolor(el.get("lastClr") or SYS_COLORS.get(el.get("val"), "000000"))
    elif tag == "prstClr":
        color = QColor(el.get("val", "black"))
    elif tag == "scrgbClr":
        color = QColor.fromRgbF(
            int(el.get("r", 0)) / 100000, int(el.get("g", 0)) / 100000, int(el.get("b", 0)) / 100000)
    if color is None or not color.isValid():
        return None
    return apply_modifiers(color, el)


def apply_modifiers(color: QColor, el) -> QColor:
    lum_mod, lum_off = 1.0, 0.0
    has_lum = False
    for m in el:
        name = localname(m)
        try:
            val = int(m.get("val", "100000")) / 100000
        except ValueError:
            continue
        if name == "lumMod":
            lum_mod, has_lum = val, True
        elif name == "lumOff":
            lum_off, has_lum = val, True
        elif name == "tint":
            color = QColor.fromRgbF(*(1 - (1 - x) * val for x in (color.redF(), color.greenF(), color.blueF())))
        elif name == "shade":
            color = QColor.fromRgbF(*(x * val for x in (color.redF(), color.greenF(), color.blueF())))
        elif name == "alpha":
            color.setAlphaF(val)
    if has_lum:
        h, l, s = _hls(color)
        color = _from_hls(h, l * lum_mod + lum_off, s, color.alpha())
    return color
