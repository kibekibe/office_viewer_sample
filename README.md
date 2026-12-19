# Office Viewer

PowerPoint (.pptx) と Excel (.xlsx) を表示する、Python 製のビューアです。Office がインストールされていなくても動きます。

- 画面: PySide6 (Qt)
- ファイルの読み込み: python-pptx / openpyxl

## セットアップ

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

## 起動

```powershell
.\.venv\Scripts\python.exe main.py
.\.venv\Scripts\python.exe main.py samples\sample.pptx samples\sample.xlsx
```

- ファイルを指定せずに起動すると、ファイル選択ダイアログが開きます (複数選択可)。キャンセルしてもウィンドウは閉じません。
- ドラッグ＆ドロップや Ctrl+O でも開けます。ファイルごとにタブが分かれます。

サンプルファイルの作成: `.\.venv\Scripts\python.exe tools\make_samples.py`

## 操作方法

| 操作 | PowerPoint | Excel |
|---|---|---|
| 拡大・縮小 | Ctrl+ホイール / Ctrl++ / Ctrl+- | Ctrl++ / Ctrl+- |
| 元に戻す | Ctrl+0 (ウィンドウに合わせる) | Ctrl+0 (100%) |
| ページ移動 | ホイール、PageUp/PageDown、←→、サムネイル | 下部のシートタブ |
| スライドショー | F5 (最初から) / Shift+F5 (現在のスライドから)、Esc で終了 | - |

## 対応している機能

**PowerPoint**
- 文字: フォント、サイズ、太字、斜体、下線、色、配置、箇条書き・段落番号、行間、上下の配置、自動縮小
- スライドマスター・レイアウトからのスタイル継承、テーマの色・フォント
- 図形: 主な基本図形、フリーフォーム、線・コネクタ (矢印付き)、回転・反転、グループ
- 塗りつぶし: 単色、グラデーション、画像、背景
- 画像 (トリミング対応)、表 (既定の表スタイル、セル結合)
- グラフ: 縦棒、横棒、折れ線、面、円、散布図 (簡易描画)
- ノート、非表示スライド

**Excel**
- 表示形式: 桁区切り、%、通貨、指数、日付・時刻、和暦 (ggge)、曜日 (aaa)、負数の赤字など
- フォント、塗りつぶし、罫線、配置、折り返し、インデント
- 列幅、行の高さ、非表示の行・列、セル結合、枠線の表示/非表示
- 文字が右隣の空きセルにはみ出す表示、入りきらない数値の `###` 表示
- 数式バー (数式そのものを表示)、コメント (ツールチップと赤い印)、貼り付けた画像
- シート見出しの色、ファイルに保存された表示倍率

## 既知の制限

- 旧形式 (.ppt / .xls) には対応していません。.pptx / .xlsx で保存し直してください。
- 数式の結果は、ファイルに保存されている計算済みの値を表示します。Excel で保存したファイルは正しく表示されますが、openpyxl などのプログラムで書き込んだ数式は計算済みの値がないため空欄になります。
- SmartArt、埋め込み OLE オブジェクト、Excel のグラフ、条件付き書式、アニメーション、3D 効果・影には対応していません (枠だけ表示されるものもあります)。
- インストールされていないフォントは代わりのフォントで表示されるため、レイアウトが少しずれることがあります。

## ファイル構成

```
main.py                 起動用スクリプト
viewer/app.py           メインウィンドウ (タブ、メニュー、ドラッグ＆ドロップ)
viewer/pptx_view.py     スライド表示、サムネイル、ノート、スライドショー
viewer/pptx_render.py   スライドを QGraphicsScene に描画する処理
viewer/xlsx_view.py     シート表示 (QTableView + 独自描画)
viewer/numfmt.py        Excel の表示形式の処理
viewer/ooxml.py         テーマ色・DrawingML の色などの共通処理
tools/make_samples.py   テスト用サンプルファイルの作成
```
