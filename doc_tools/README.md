# Document Conversion GUI Tools (PowerShell 5.1 + C# 5.0)

Windows 標準の PowerShell 5.1 と C# 5.0（.NET Framework）で動作する GUI ツール群です。Python 不要で利用できます。

## 収録ツール
- `excel_to_csv_v10.ps1`: Excel を CSV 化（OpenXML 高速読込／Excel COM、図形・グラフ・`IMG-XXXX` 画像 PDF 出力対応）
- `excel_to_md.ps1`: Excel を Markdown 化（同上）
- `docx_to_md.ps1`: Word (`.docx`) を Markdown 化（図形・グラフ・コメント・`IMG-XXXX` 画像 PDF 出力対応）
- `pptx_to_md.ps1`: PowerPoint (`.pptx`) を Markdown 化（スライド・ノート・SmartArt・図形・グラフ・`IMG-XXXX` 画像 PDF 出力対応）
- `mp4_frame_extractor.ps1`: MP4 フレーム抽出・類似度重複除外・しおり付きマルチアップ PDF・オフライン音声抽出＋ローカル `whisper.cpp` 文字起こし
- `md_to_pdf_gui.ps1`: Markdown → しおり付き PDF（Edge 印刷＋純 C# N-up／多階層フォルダしおり）・画像フォルダ → Markdown・複数 Markdown フォルダ結合（アプリ内に「使い方・設定ガイド」タブあり）

## 配布 ZIP
- `../doc_tools_utf8.zip`: 上記 6 本を UTF-8（BOM 付き）`.ps1.txt` としてまとめたアーカイブです。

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
