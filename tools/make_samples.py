"""動作確認用のサンプル pptx / xlsx を samples/ に作る。"""
import datetime as dt
import io
import os

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QGuiApplication, QImage, QPainter

OUT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "samples")


def make_png() -> bytes:
    QGuiApplication.instance() or QGuiApplication([])
    img = QImage(320, 200, QImage.Format_RGB32)
    img.fill(QColor("#ddeeff"))
    p = QPainter(img)
    p.setRenderHint(QPainter.Antialiasing)
    p.setBrush(QColor("#ff9900"))
    p.drawEllipse(110, 50, 100, 100)
    p.setPen(QColor("#003366"))
    p.drawText(img.rect(), Qt.AlignBottom | Qt.AlignHCenter, "sample image")
    p.end()
    buf = io.BytesIO()
    from PySide6.QtCore import QBuffer, QByteArray
    ba = QByteArray()
    qb = QBuffer(ba)
    qb.open(QBuffer.WriteOnly)
    img.save(qb, "PNG")
    buf.write(bytes(ba))
    return buf.getvalue()


def make_pptx(path):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)

    s = prs.slides.add_slide(prs.slide_layouts[0])
    s.shapes.title.text = "Office Viewer サンプル"
    s.placeholders[1].text = "python-pptx で作成したテスト用プレゼンテーション"
    s.notes_slide.notes_text_frame.text = "これはノートです。"

    s = prs.slides.add_slide(prs.slide_layouts[1])
    s.shapes.title.text = "箇条書き"
    tf = s.placeholders[1].text_frame
    tf.text = "第1レベルの項目"
    for text, lvl in [("第2レベル", 1), ("もう一つ第2レベル", 1), ("第3レベル", 2), ("第1レベルに戻る", 0)]:
        p = tf.add_paragraph()
        p.text, p.level = text, lvl
    r = tf.paragraphs[-1].add_run()
    r.text = "（太字・赤）"
    r.font.bold = True
    r.font.color.rgb = RGBColor(0xC0, 0, 0)

    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = "図形と画像"
    shapes = [(MSO_SHAPE.RECTANGLE, "四角形"), (MSO_SHAPE.ROUNDED_RECTANGLE, "角丸"),
              (MSO_SHAPE.OVAL, "楕円"), (MSO_SHAPE.RIGHT_ARROW, "矢印"), (MSO_SHAPE.CHEVRON, "山形"),
              (MSO_SHAPE.STAR_5_POINT, "星")]
    for i, (kind, label) in enumerate(shapes):
        shp = s.shapes.add_shape(kind, Inches(0.6 + i * 2.1), Inches(2), Inches(1.8), Inches(1.2))
        shp.text = label
    rot = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(4.2), Inches(2.5), Inches(1))
    rot.rotation = 20
    rot.fill.solid()
    rot.fill.fore_color.rgb = RGBColor(0x70, 0xAD, 0x47)
    rot.text = "回転 20°"
    tb = s.shapes.add_textbox(Inches(4.2), Inches(4.3), Inches(3.5), Inches(1.5))
    tb.text_frame.word_wrap = True
    tb.text_frame.text = "テキストボックス: 折り返しのある長めの文章をここに書いて表示を確認します。"
    tb.text_frame.paragraphs[0].runs[0].font.size = Pt(16)
    s.shapes.add_picture(io.BytesIO(make_png()), Inches(8.5), Inches(4), height=Inches(2.6))

    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = "表"
    rows = [("地域", "4月", "5月", "6月"), ("東京", "120", "135", "150"), ("大阪", "98", "110", "104"),
            ("名古屋", "75", "80", "91"), ("福岡", "60", "66", "70")]
    tbl = s.shapes.add_table(len(rows), 4, Inches(1.5), Inches(1.8), Inches(10), Inches(3.5)).table
    for r, row in enumerate(rows):
        for c, v in enumerate(row):
            tbl.cell(r, c).text = v

    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = "グラフ"
    cd = CategoryChartData()
    cd.categories = ["4月", "5月", "6月", "7月"]
    cd.add_series("東京", (120, 135, 150, 142))
    cd.add_series("大阪", (98, 110, 104, 120))
    ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.5), Inches(1.7), Inches(6), Inches(5), cd).chart
    ch.has_legend = True
    ch.legend.position = XL_LEGEND_POSITION.BOTTOM
    pd = CategoryChartData()
    pd.categories = ["A", "B", "C", "D"]
    pd.add_series("構成比", (45, 25, 20, 10))
    pie = s.shapes.add_chart(XL_CHART_TYPE.PIE, Inches(7), Inches(1.7), Inches(5.8), Inches(5), pd).chart
    pie.has_title = True
    pie.chart_title.text_frame.text = "構成比"
    prs.save(path)


def make_xlsx(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "売上"
    ws["A1"] = "2026年 売上集計表 (タイトルは右のセルへはみ出して表示)"
    ws["A1"].font = Font(size=16, bold=True, color="1F4E78")
    hdr = ["地域", "4月", "5月", "6月", "合計", "前年比"]
    thin = Side(style="thin", color="808080")
    for c, h in enumerate(hdr, 1):
        cell = ws.cell(row=3, column=c, value=h)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4472C4")
        cell.alignment = Alignment(horizontal="center")
        cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    data = [("東京", 1200000, 1350000, 1500000, 1.12), ("大阪", 980000, 1100000, 1040000, 0.97),
            ("名古屋", 750000, 800000, 910000, 1.05), ("福岡", 600000, 660000, 700000, -0.02)]
    for r, (name, a, b, c, ratio) in enumerate(data, 4):
        ws.cell(row=r, column=1, value=name)
        for col, v in zip((2, 3, 4), (a, b, c)):
            ws.cell(row=r, column=col, value=v).number_format = "#,##0"
        ws.cell(row=r, column=5, value=a + b + c).number_format = "¥#,##0"
        ws.cell(row=r, column=6, value=ratio).number_format = "0.0%;[Red]-0.0%"
        for col in range(1, 7):
            ws.cell(row=r, column=col).border = Border(left=thin, right=thin, top=thin, bottom=thin)
            if r % 2:
                ws.cell(row=r, column=col).fill = PatternFill("solid", fgColor="DDEBF7")
    ws["E8"] = "=SUM(E4:E7)"
    ws["A8"] = "合計 (数式)"
    ws["A8"].comment = Comment("openpyxl で書いた数式はキャッシュ値が無いため空欄で表示されます", "test")
    ws["A10"] = "結合セル (中央揃え)"
    ws.merge_cells("A10:D11")
    ws["A10"].alignment = Alignment(horizontal="center", vertical="center")
    ws["A10"].fill = PatternFill("solid", fgColor="FFF2CC")
    ws["A13"] = "折り返しありのセル: 長い文章を折り返して表示します。"
    ws["A13"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[13].height = 45
    ws["C13"] = 12345678901234
    ws.column_dimensions["A"].width = 18
    for col in "BCDEF":
        ws.column_dimensions[col].width = 13

    ws2 = wb.create_sheet("書式テスト")
    ws2.sheet_properties.tabColor = "70AD47"
    samples = [
        ("日付 yyyy/m/d", dt.datetime(2026, 12, 12), "yyyy/m/d"),
        ("日付 和暦", dt.datetime(2026, 12, 12), 'ggge"年"m"月"d"日"'),
        ("日付+曜日", dt.datetime(2026, 12, 12), 'yyyy"年"m"月"d"日"(aaa)'),
        ("日時", dt.datetime(2026, 12, 12, 9, 5, 30), "yyyy-mm-dd hh:mm:ss"),
        ("時刻 AM/PM", dt.time(15, 30), "h:mm AM/PM"),
        ("通貨", 1234567.891, '"$"#,##0.00'),
        ("パーセント", 0.4567, "0.00%"),
        ("指数", 123456789, "0.00E+00"),
        ("負数を括弧", -1500, "#,##0;(#,##0)"),
        ("ゼロ埋め", 7, "000"),
        ("General 小数", 1 / 3, "General"),
        ("真偽値", True, "General"),
        ("文字列", "テキスト", "@"),
    ]
    ws2["A1"], ws2["B1"], ws2["C1"] = "種類", "表示", "書式"
    for c in "ABC":
        ws2[f"{c}1"].font = Font(bold=True)
    for r, (label, v, fmt) in enumerate(samples, 2):
        ws2.cell(row=r, column=1, value=label)
        ws2.cell(row=r, column=2, value=v).number_format = fmt
        ws2.cell(row=r, column=3, value=fmt)
    ws2.column_dimensions["A"].width = 16
    ws2.column_dimensions["B"].width = 26
    ws2.column_dimensions["C"].width = 30
    wb.save(path)


if __name__ == "__main__":
    os.makedirs(OUT, exist_ok=True)
    make_pptx(os.path.join(OUT, "sample.pptx"))
    make_xlsx(os.path.join(OUT, "sample.xlsx"))
    print("created:", OUT)
