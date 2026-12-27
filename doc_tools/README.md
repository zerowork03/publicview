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
