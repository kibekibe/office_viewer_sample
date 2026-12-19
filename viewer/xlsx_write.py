"""xlsx の「変更したセルだけ」を書き換えて保存する。

openpyxl でブック全体を保存し直すと、openpyxl が扱えない要素 (図形・SmartArt・スライサー・
マクロなど) が消えてしまう。そこで zip 内のシート XML のうち編集したセルの <c> 要素だけを
差し替え、それ以外のパーツはバイト単位でそのままコピーする。

数式の再計算はできないので、Excel で開いたときに全体を再計算するよう fullCalcOnLoad を立て、
古い計算順序 (calcChain.xml) は削除する (Excel が開くときに作り直す)。
"""
from __future__ import annotations

import io
import posixpath
import re
import zipfile

from lxml import etree
from openpyxl.formula.translate import Translator
from openpyxl.utils import column_index_from_string, get_column_letter

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

_REF_RE = re.compile(r"^([A-Z]+)(\d+)$")
_ILLEGAL_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
# workbook.xml で calcPr より後ろに来る要素 (スキーマの順序を守って挿入するため)
_AFTER_CALCPR = ["oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes",
                 "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst"]


def m(tag: str) -> str:
    return "{%s}%s" % (NS_MAIN, tag)


def _split_ref(ref: str) -> tuple[int, int]:
    mt = _REF_RE.match(ref)
    if not mt:
        raise ValueError(f"セル参照を解釈できません: {ref}")
    return int(mt.group(2)), column_index_from_string(mt.group(1))


def _rels_path(part: str) -> str:
    d, b = posixpath.split(part)
    return posixpath.join(d, "_rels", b + ".rels")


def _resolve(base_part: str, target: str) -> str:
    if target.startswith("/"):
        return target[1:]
    return posixpath.normpath(posixpath.join(posixpath.dirname(base_part), target))


def _tostring(root) -> bytes:
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def save_edits(src: bytes, edits_by_sheet: dict[str, dict[tuple[int, int], tuple[str, object]]]) -> bytes:
    """元のファイル内容 src に編集を適用した xlsx のバイト列を返す。

    edits_by_sheet: {シート名: {(行, 列) (1 始まり): (種類, 値)}}
      種類は 'empty' / 'number' / 'bool' / 'text' / 'formula' (値は '=' を除いた数式)
    """
    with zipfile.ZipFile(io.BytesIO(src)) as zf:
        infos = zf.infolist()
        data = {i.filename: zf.read(i.filename) for i in infos}

    root_rels = etree.fromstring(data["_rels/.rels"])
    wb_part = next(_resolve("", r.get("Target")) for r in root_rels
                   if r.get("Type", "").endswith("/officeDocument"))
    wb = etree.fromstring(data[wb_part])
    wb_rels_part = _rels_path(wb_part)
    wb_rels = etree.fromstring(data[wb_rels_part])
    targets = {r.get("Id"): _resolve(wb_part, r.get("Target")) for r in wb_rels}
    sheet_parts = {s.get("name"): targets[s.get("{%s}id" % NS_REL)]
                   for s in wb.iter(m("sheet"))}

    changed = False
    for name, edits in edits_by_sheet.items():
        if not edits:
            continue
        part = sheet_parts[name]
        data[part] = _patch_sheet(data[part], edits)
        changed = True
    if not changed:
        return src

    # Excel で開いたときに全数式を再計算させる
    calc = wb.find(m("calcPr"))
    if calc is None:
        calc = etree.Element(m("calcPr"))
        anchor = next((c for c in wb if etree.QName(c).localname in _AFTER_CALCPR), None)
        if anchor is not None:
            anchor.addprevious(calc)
        else:
            wb.append(calc)
    calc.set("fullCalcOnLoad", "1")
    data[wb_part] = _tostring(wb)

    # calcChain は数式セルの一覧。数式を消したセルが残っていると Excel が修復を求めるので削除する
    removed = set()
    for r in list(wb_rels):
        if r.get("Type", "").endswith("/calcChain"):
            removed.add(_resolve(wb_part, r.get("Target")))
            wb_rels.remove(r)
    if removed:
        data[wb_rels_part] = _tostring(wb_rels)
        ct = etree.fromstring(data["[Content_Types].xml"])
        for o in list(ct):
            if o.get("PartName", "").lstrip("/") in removed:
                ct.remove(o)
        data["[Content_Types].xml"] = _tostring(ct)

    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in infos:
            if info.filename in removed:
                continue
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            zi.compress_type = info.compress_type
            zi.external_attr = info.external_attr
            zout.writestr(zi, data[info.filename])
    return out.getvalue()


def _patch_sheet(xml: bytes, edits) -> bytes:
    root = etree.fromstring(xml)
    sd = root.find(m("sheetData"))
    if sd is None:
        sd = etree.SubElement(root, m("sheetData"))

    # r 属性が省略された行・セルがあっても位置を特定できるよう、先に番号を振っておく
    rows: dict[int, object] = {}
    cells: dict[tuple[int, int], object] = {}
    last_r = 0
    for row in sd.findall(m("row")):
        r = int(row.get("r") or last_r + 1)
        row.set("r", str(r))
        last_r = r
        rows[r] = row
        last_c = 0
        for c in row.findall(m("c")):
            ref = c.get("r")
            col = _split_ref(ref)[1] if ref else last_c + 1
            if not ref:
                c.set("r", f"{get_column_letter(col)}{r}")
            last_c = col
            cells[(r, col)] = c

    # 編集するセルが共有数式の親なら、同じグループの子セルに数式を個別に書き出しておく
    for (r, col) in edits:
        c = cells.get((r, col))
        f = c.find(m("f")) if c is not None else None
        if f is not None and f.get("t") == "shared" and f.get("ref") is not None and f.text:
            _expand_shared(sd, f.get("si"), f.text, c.get("r"))

    col_styles = []
    cols = root.find(m("cols"))
    if cols is not None:
        for cdef in cols.findall(m("col")):
            if cdef.get("style"):
                col_styles.append((int(cdef.get("min", 0)), int(cdef.get("max", 0)), cdef.get("style")))

    touched = []
    for (r, col), (kind, value) in sorted(edits.items()):
        c = cells.get((r, col))
        if c is None:
            if kind == "empty":
                continue
            row = rows.get(r)
            if row is None:
                row = etree.Element(m("row"))
                row.set("r", str(r))
                nxt = next((rows[k] for k in sorted(rows) if k > r), None)
                if nxt is not None:
                    nxt.addprevious(row)
                else:
                    sd.append(row)
                rows[r] = row
            c = etree.Element(m("c"))
            c.set("r", f"{get_column_letter(col)}{r}")
            # 新しいセルは行・列に設定された書式を引き継ぐ (Excel と同じ)
            style = row.get("s") if row.get("customFormat") in ("1", "true") else None
            if style is None:
                style = next((s for lo, hi, s in col_styles if lo <= col <= hi), None)
            if style and style != "0":
                c.set("s", style)
            nxt = next((x for x in row.findall(m("c")) if _split_ref(x.get("r"))[1] > col), None)
            if nxt is not None:
                nxt.addprevious(c)
            else:
                row.append(c)
            cells[(r, col)] = c
        _write_cell(c, kind, value)
        if kind == "empty" and len(c) == 0 and c.get("s") in (None, "0"):
            c.getparent().remove(c)
            del cells[(r, col)]
        else:
            touched.append((r, col))

    _update_dimension(root, touched)
    return _tostring(root)


def _expand_shared(sd, si, master_text, master_ref):
    for f in sd.iter(m("f")):
        if f.get("t") != "shared" or f.get("si") != si:
            continue
        c = f.getparent()
        if not f.text:
            f.text = Translator("=" + master_text, origin=master_ref).translate_formula(c.get("r"))[1:]
        for a in ("t", "si", "ref"):
            f.attrib.pop(a, None)


def _write_cell(c, kind, value):
    for child in list(c):
        if etree.QName(child).localname in ("f", "v", "is"):
            c.remove(child)
    for a in ("t", "cm", "vm"):
        c.attrib.pop(a, None)
    if kind == "empty":
        return
    if kind == "number":
        v = etree.Element(m("v"))
        if isinstance(value, float) and value.is_integer() and abs(value) < 1e15:
            value = int(value)
        v.text = repr(value) if isinstance(value, float) else str(value)
        c.insert(0, v)
    elif kind == "bool":
        c.set("t", "b")
        v = etree.Element(m("v"))
        v.text = "1" if value else "0"
        c.insert(0, v)
    elif kind == "text":
        text = _ILLEGAL_XML.sub("", str(value))
        c.set("t", "inlineStr")
        is_ = etree.Element(m("is"))
        t = etree.SubElement(is_, m("t"))
        t.text = text
        if text != text.strip() or "\n" in text:
            t.set(XML_SPACE, "preserve")
        c.insert(0, is_)
    elif kind == "formula":
        f = etree.Element(m("f"))
        f.text = _ILLEGAL_XML.sub("", str(value))
        c.insert(0, f)
    else:
        raise ValueError(kind)


def _update_dimension(root, touched):
    dim = root.find(m("dimension"))
    if dim is None or not touched:
        return
    try:
        parts = [_split_ref(p) for p in dim.get("ref", "A1").split(":")]
    except ValueError:
        return
    rs = [p[0] for p in parts] + [t[0] for t in touched]
    cs = [p[1] for p in parts] + [t[1] for t in touched]
    a = f"{get_column_letter(min(cs))}{min(rs)}"
    b = f"{get_column_letter(max(cs))}{max(rs)}"
    dim.set("ref", a if a == b else f"{a}:{b}")
