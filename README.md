# 単語クイズ PWA（英語 ⇒ 日本語）

`wordquize_v12.0.py` の出題・採点ルールをそのまま移した、iPhone 用のオフライン Web アプリ。サーバー不要の静的ファイルのみ。

## ファイル
- `index.html` / `style.css` / `app.js` … 画面（日本語・スマホ向け）
- `core.js` … 出題・採点ロジックと Excel 読み書き（ブラウザ / Node 共用）
- `vendor/xlsx.full.min.js`（SheetJS 0.20.3, 読み込み用）、`vendor/jszip.min.js`（JSZip 3.10.1, 書き出し用）… 同梱、CDN 不使用
- `sw.js` … オフライン用サービスワーカー（ファイル更新時は `VERSION` を上げる）
- `manifest.json`、`icons/`（`make_icons.py` で再生成可）
- `test/` … テスト（Python 本体との照合、書き出し検証、ブラウザ E2E）

## 使い方
1. 「単語帳を読み込む」→ ファイルアプリで Google Drive の `English/E_to_J.xlsx` を選ぶ
2. 問題数を選んで「出題開始」。判定 / わからない / （不正解時のみ）正解にする
3. 終わったら「Excelを書き出す」→ 共有シートの「"ファイル"に保存」→ Drive の English フォルダに `E_to_J.xlsx` で保存（置き換え）

## 書き出しの仕組み
読み込んだ元の xlsx（zip）をそのまま保持し、`単語帳` シートの XML の D(状態)・E(Count) セルだけを書き換える。
G(=Dn^2)・H(=Gn/SUM) の数式は残してキャッシュ値だけ更新し、`workbook.xml` の `calcPr` に `fullCalcOnLoad="1"` を付けて Excel で開いたときに全数式（進捗シートを含む）を再計算させる。
それ以外の部品（進捗シート、グラフ、図形、スタイル、共有文字列など）は中身を一切変えない。

## ホスティング
HTTPS 必須（サービスワーカー・ホーム画面アプリのため）。パスはすべて相対なので、GitHub Pages のサブパス（`https://<user>.github.io/<repo>/`）でもそのまま動く。
