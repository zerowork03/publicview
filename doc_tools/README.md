# Document Conversion GUI Tools (PowerShell 5.1 + C# 5.0)

Windows 標準の PowerShell 5.1 と C# 5.0（.NET Framework）で動作する GUI ツール群です。Python 不要で利用できます。

## 収録ツール
- `excel_to_csv_v10.ps1`: Excel を CSV 化（OpenXML 高速読込／Excel COM、図形・グラフ・`IMG-XXXX` 画像 PDF 出力対応、軽量txt出力チェックボックスあり）
- `excel_to_md.ps1`: Excel を Markdown 化（同上）
- `docx_to_md.ps1`: Word (`.docx`) を Markdown 化（図形・グラフ・コメント・`IMG-XXXX` 画像 PDF 出力対応）
- `pptx_to_md.ps1`: PowerPoint (`.pptx`) を Markdown 化（スライド・ノート・SmartArt・図形・グラフ・`IMG-XXXX` 画像 PDF 出力対応）
- `mp4_frame_extractor.ps1`: MP4 フレーム抽出・類似度重複除外・しおり付きマルチアップ PDF
- `mp4_transcriber.ps1`: 動画・音声ファイルのオフライン文字起こし（`whisper.cpp`）と音声抽出
- `md_to_pdf_gui.ps1`: Markdown → しおり付き PDF（Edge 印刷＋純 C# N-up／多階層フォルダしおり）・画像フォルダ → Markdown・複数 Markdown フォルダ結合（アプリ内に「使い方・設定ガイド」タブあり）
- `xls_to_xlsx.ps1`: `.xls` を `.xlsx` に変換し、元のフォルダ構成を保ったまま別フォルダへ保存（GUI／コマンドライン）
- `text_splitter.ps1`: テキストを行数・ファイルサイズ・分割数で分割し、読み込み時の文字コードを自動判定。出力の改行コード（CRLF / LF / 元のまま）と文字コード（UTF-8 BOMあり / BOMなし / 元のまま）を選択（GUI／コマンドライン）
- `excel_to_csv_light.ps1`: Excel (`.xlsx` / `.xlsm`) から、罫線・条件付き書式などを除き、セルの値・数式・取り消し線・文字色・背景色・太字だけを軽量CSVへ出力（Excel不要・GUI／コマンドライン）

## 配布 ZIP
- `../doc_tools_utf8.zip`: 上記 10 本を UTF-8（BOM 付き）`.ps1.txt` としてまとめたアーカイブです。

## 外部ツールの入手先（whisper.cpp / ffmpeg / mermaid-cli）

GUI の各「?」ボタンからも、以下の公式リンクをそのままブラウザで開けます。

### 1. whisper.cpp と日本語音声モデル（`mp4_transcriber.ps1`・完全オフライン文字起こし）
- **whisper.cpp Windows x64 本体（ZIP）**: https://github.com/ggml-org/whisper.cpp/releases/download/b5907/whisper-bin-x64.zip
- **whisper.cpp リリース一覧**: https://github.com/ggml-org/whisper.cpp/releases/tag/b5907
- **公式モデル一覧（Hugging Face）**: https://huggingface.co/ggerganov/whisper.cpp/tree/main
  - おすすめモデル: `ggml-large-v3-turbo-q5_0.bin`（約574MB・精度と速度のバランス良）または `ggml-small.bin`（約488MB・軽量）
  - 解凍した `whisper-cli.exe`（同梱 `.dll` ごと）と `.bin` モデルを同じフォルダに置くか、GUI の「参照...」で指定してください。

### 2. ffmpeg（`mp4_frame_extractor.ps1` / `mp4_transcriber.ps1`）
- **Windows ビルド公式**: https://www.gyan.dev/ffmpeg/builds/
- PowerShell からの導入例: `winget install Gyan.FFmpeg`（または `ffmpeg.exe` をスクリプトと同じフォルダに配置）

### 3. Mermaid 図ツール（`md_to_pdf_gui.ps1`・任意）
- Mermaid 図（```` ```mermaid ````）を使わない場合は導入不要（空欄のまま）です。
- **Node.js 公式**: https://nodejs.org/
- **@mermaid-js/mermaid-cli 公式**: https://github.com/mermaid-js/mermaid-cli
- 導入コマンド: `npm install -g @mermaid-js/mermaid-cli`（導入後は `%APPDATA%\npm\mmdc.cmd` が自動検出されます）

## Excel 画像上の重なり図形取り込み（ハイブリッド方式）

`excel_to_csv_v10.ps1` と `excel_to_md.ps1` は、画像の上に描かれた打ち消し線・枠・吹き出しなどの図形を自動で検出し、次のように取り込みます。
- **重なりなし**：元の画像をそのまま高速に出力（`合成方式 = 元画像`）
- **重なりあり**：重なりがある画像だけ Excel COM の `CopyPicture` で見た目どおりに再現（`COM完全再現`）。Excel が使えない環境では C# 描画へ自動フォールバック（`C#合成`）
- **記録**：`images_index.csv`（13列）に `重なり図形数`・`重なり図形概要`・`合成方式` を記録し、PDF のしおりにも反映します。

## 動画のフレーム抽出と文字起こしの分離について

用途ごとに 2 本のツールに分けています。
- **`mp4_frame_extractor.ps1`**：動画 → フレーム画像・しおり付き PDF 変換専用（高速・軽量）
- **`mp4_transcriber.ps1`**：動画・音声ファイル → オフライン文字起こし（`whisper.cpp`）＆音声抽出専用
  - リアルタイム進捗表示（％・処理済み時刻・動画長・経過時間）とキャンセル対応
  - スレッド数 `0（自動）` 指定時は CPU 論理コア数の半分（最低4〜最大12）を自動で `-t` に設定
  - CPU 環境で速くしたい場合は `ggml-small-q5_1.bin`（約190MB）または `ggml-base.bin`（約148MB）を推奨

## Excel 有効シート全体 PDF 出力（既定モード・自動分割・軽量化）

`excel_to_csv_v10.ps1` と `excel_to_md.ps1` の PDF 出力は、既定で **「有効シート全体PDF（しおり＋自動分割）」** を使用します（従来の「切り抜き画像のみPDF（IMG-XXXX）」へも GUI から切り替え可能）。
- **図形・画像・グラフがあるシートのみ出力（既定 ON）**：純粋な表・テキストだけのシートは PDF 化せずスキップ（OFF で空以外の全有効シートを出力）
- **空白領域トリミング＆空白ページ除外**：書式だけ残った空白行・列を印刷範囲から自動除外し、さらに PDF 側の空白ページも自動削除
- **巨大シートの自動分割印刷**：横幅が大きいシートは文字が潰れない倍率を保つよう自動で複数ページへ分割印刷
- **画質維持＆容量最適化**：文字・罫線・図形はベクターのまま維持し、大きな埋め込み画像のみ JPEG 最適化＋重複ストリーム排除で軽量化
- **階層しおり＆自動分割**：`ブック名 → シート名` の階層しおりを付与し、最大ページ数・最大サイズ（MB）で `<頭文字>_sheets_all.pdf` / `<頭文字>_sheets_all_part01.pdf` 等へ自動分割（一覧 `<頭文字>_sheets_pdf_index.csv` を出力。頭文字が空のときは `sheets_all.pdf` / `sheets_pdf_index.csv`）

## xls から xlsx への変換（`xls_to_xlsx.ps1`）

`.xls` ファイルを `.xlsx` に変換し、入力フォルダのフォルダ構成をそのまま保って別の出力フォルダへ保存します。デスクトップ版の Excel を使います。

- **GUI**: ダブルクリック、または引数なしで起動すると画面が開きます。入力フォルダを選ぶと、出力フォルダが空のときは `<入力フォルダ>_xlsx` を提案します。
- **コマンドライン**:
  - `powershell -ExecutionPolicy Bypass -File .\xls_to_xlsx.ps1 -Headless -InputDir "C:\in" -OutputDir "C:\out"`
  - `-Overwrite`: 出力先に同名の `.xlsx` がある場合に上書きします（既定はスキップ）。
  - `-CopyOtherFiles`: `.xls` 以外のファイルも同じフォルダ構成でコピーします（既定はコピーしない）。
  - `-NoLogCsv`: 変換結果ログ `xls_to_xlsx_log.csv` を出力しません（既定は出力フォルダに保存）。
- **対象**: 拡張子が `.xls` のファイルだけを変換します（`.xlsx` / `.xlsm` は変換対象にしません）。Excel の一時ファイル `~$...` は無視します。
- **出力先**: 入力フォルダと同じ出力フォルダは指定できません。出力フォルダが入力フォルダの中にある場合は、その出力フォルダ配下を走査しません。
- **同名の衝突**: 同じフォルダに `foo.xls` と `foo.xlsx` がある場合、変換結果の `foo.xlsx` を優先し、元の `foo.xlsx` では上書きしません。
- **マクロとパスワード**: マクロ付き `.xls` はマクロを除いた `.xlsx` として保存します。パスワード付きファイルはスキップしてログに記録します。
- **ログ**: `xls_to_xlsx_log.csv`（UTF-8 BOM）。列は `相対パス`, `元ファイル`, `出力ファイル`, `種別`, `結果`, `詳細` です。
- **終了コード**: エラーがなければ `0`、変換またはコピーに失敗した場合や中止した場合は `1` です。

## Excel CSV化ツールの軽量txt出力（`excel_to_csv_v10.ps1`）

`excel_to_csv_v10.ps1` の画面に、チェックボックス **「軽量出力（値・数式・取り消し線・文字色・背景色・太字のみ）」** があります（既定は OFF。OFF のときは従来どおりの出力です）。

- **ON のとき**: まとめた txt（`<頭文字>_merged_excel_001.txt` など。分割・接頭辞・サブフォルダ名の付き方は従来と同じ）の中身を軽くします。各シートは従来と同じ見出し `【ブックのパス】【シート名】` に続けて、`[セル一覧（軽量）]` の下に `アドレス,表示値,数式,取り消し線,文字色,背景色,太字` の行だけを書きます。
- **除外するもの**: 表示形式・フォント名・サイズ・斜体・下線・罫線・配置などのデザイン、列幅、行高、結合セル、条件付き書式、入力規則、図形・画像、グラフ、書式だけの空セル。
- **数式**: 先頭に `=` を付けて出力します。共有数式は各セルへ展開します。
- **取り消し線**: セル全体なら `あり`、セル内の一部の文字だけなら `一部あり`、なければ空欄です。セルのフォント設定と、セル内の一部文字のフォント設定（リッチテキスト）の両方を見ます。
- **文字色**: 明示された文字色があるときだけ `#RRGGBB`（大文字）で出します。テーマ色と tint、標準のインデックス色も解決します。既定の黒（未指定・自動）は空欄です。セル内の一部文字だけ色が違うときは、出てくる色を順に `, ` でつなぎます。
- **背景色**: セル自身の塗りつぶしがあるときだけ `#RRGGBB` で出します。塗りなし、`none`、既定の `gray125` は空欄です。条件付き書式の色は含めません。
- **太字**: 取り消し線と同じ判定です。セル全体が太字、またはリッチテキストの全文字が太字なら `あり`、一部の文字だけなら `一部あり`、なければ空欄です。
- **文字コード**: 軽量出力の txt とインデックスは UTF-8（BOM 付き）です。
- **PDF 出力**: しおり付き PDF の出力とは独立して動き、軽量出力を ON にしても PDF 出力はそのまま行えます。
- `.xls` など Excel COM で読み込んだブックも、同じ軽量形式で出力します。
- 別ツールの `excel_to_csv_light.ps1`（軽量CSV出力）はそのまま残しています。

## Excel 軽量CSV出力（`excel_to_csv_light.ps1`）

Excel (`.xlsx` / `.xlsm`) を OpenXML から直接読み、罫線・斜体・条件付き書式・図形/画像を除いて、**セルの値・数式・取り消し線・文字色・背景色・太字**を軽量CSVへ出力します。Excel 本体は使いません。

- **出力**: ブックごとに `<頭文字>_<ブック名>_light.csv` を、入力フォルダのフォルダ構成を保って出力フォルダへ保存します（頭文字が空のときは `<ブック名>_light.csv`）。
- **列**: `ファイル`, `シート`, `シート状態`, `アドレス`, `行番号`, `列番号`, `表示値`, `数式`, `取り消し線`, `文字色`, `背景色`, `太字`。値または数式があるセルだけを1行ずつ出力します（書式だけの空セルは出しません）。
- **表示値**: 文字列・数値・日付（`yyyy/MM/dd`）・真偽値（`TRUE`/`FALSE`）・数式の計算結果。
- **数式**: `=` 付きで出力します。下方向へコピーした共有数式も、参照をずらして復元します。
- **取り消し線**: セル全体なら `あり`、セル内の一部の文字だけなら `一部あり`、なければ空欄です。
- **文字色・背景色・太字**: `excel_to_csv_v10.ps1` の軽量txt出力と同じ表し方です。文字色と背景色は明示されているときだけ `#RRGGBB`、太字は `あり` / `一部あり` / 空欄です。
- **GUI**: 引数なしで起動すると画面が開きます。入力フォルダを選ぶと、出力フォルダが空のときは `<入力フォルダ>_csv_light` を提案します。
- **コマンドライン**:
  - `powershell -ExecutionPolicy Bypass -File .\excel_to_csv_light.ps1 -Headless -InputDir "C:\in" -OutputDir "C:\out"`
  - `-Prefix "案件A"`: 出力ファイル名の先頭に頭文字を付けます。
  - `-IncludeHiddenSheets`: 非表示シートも出力します（既定は除外。出力時は `シート状態` 列に `非表示` と入ります）。
- **`.xls`**: 対象外です。ログに案内を出してスキップします。`xls_to_xlsx.ps1` で `.xlsx` に変換してから実行してください。Excel の一時ファイル `~$...` は無視します。
- **出力先**: 入力フォルダと同じ出力フォルダは指定できません。出力フォルダが入力フォルダの中にある場合は、その出力フォルダ配下を読み込みません。
- **文字コード**: 出力CSVは UTF-8（BOM 付き）です。

## テキスト分割（`text_splitter.ps1`）

テキストファイルを分割して別フォルダへ保存します。

- **入力**: 1ファイル、またはフォルダ（サブフォルダを含めるか、サブフォルダ構成を維持するかを選択）。フォルダ入力時は拡張子フィルタ（既定 `.txt;.md;.csv;.log;.sh;.ps1;.tsv;.json;.xml;.yaml;.yml`、空または `*` で全ファイル）。
- **文字コード自動判定**: UTF-8 BOM / UTF-16 LE・BE / UTF-32 LE・BE の BOM を判定し、BOM なしは UTF-8 を厳格に確認してから EUC-JP と Shift_JIS（CP932）を判別します。検出した文字コードと改行コード（CRLF / LF / CR / 混在 / 改行なし）をログに出します。
- **分割方法**: 行数（既定 1000）、ファイルサイズ（KB / MB、行の途中では切らない）、分割数（N等分）。先頭 N 行のヘッダーを各分割ファイルに付けられます。
- **出力**: 改行コードは CRLF（既定）/ LF / 元のまま維持。文字コードは UTF-8 BOMあり（既定）/ UTF-8 BOMなし / 元のまま維持。「Windows標準」「Linux / .sh向け」のプリセットボタンがあります。
- **出力ファイル名**: `<元ファイル名>_part001.<拡張子>`。
- **コマンドライン**: `powershell -ExecutionPolicy Bypass -File .\text_splitter.ps1 -Headless -InputPath "C:\in\a.txt" -OutputDir "C:\out" -SplitMode lines -LinesPerFile 1000`
