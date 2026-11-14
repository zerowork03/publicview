---
name: java-analysis-tools
description: Java ソースの一覧化（パッケージ・クラス・メソッド・シグネチャの CSV 化）と、複数ファイルを目次つき Markdown にまとめる処理を行う。resources/ に逆コンパイル結果・SQL・WSDL・プロパティファイル・設計書を同梱した場合は、それらを参照して対象プロジェクトの Java ソース・SQL・Web サービス定義・メッセージ定義について調べて答え、設計書と実装の整合性（食い違い・抜け漏れ）も確認する。「この Java プロジェクトのクラス/メソッド一覧が欲しい」「これらの .java ファイルを1つの Markdown にまとめて」「このクラスはどこで使われている」「このテーブルを使っている SQL は」「この WSDL のオペレーションは」「このメッセージキーはどこで使われている」「設計書と実装が合っているか確認して」といった依頼で使う。外部コマンドやインターネット接続は使わない。
---

# java-analysis-tools スキル

ローカルのWeb UIで構文木から生成したクラス・メソッド一覧と、埋め込んだJava・SQL・設計書を参照して調査・整合性チェックを行う。構文木解析は手元のJDKで実行し、エージェントは生成済みCSV/Markdownを読む。

## 回答の原則（厳守: ハルシネーション・迎合の禁止）

- **推測・一般知識で埋めない。** `resources/` にない情報は、存在しないかのように作り出さず「`resources/` に見当たらない／確認できない」と明言する。存在しないクラス・メソッド・テーブル・カラム・設定キー・ファイルを作らない。
- **ユーザーの発言や前提を鵜呑みにしない。** 「〜ですよね？」「合っていますよね？」と聞かれても、同意する前に必ず `resources/` の該当ファイルを実際に確認する。確認せずに「はい」「その通りです」「問題ありません」と答えない。確認の結果、ユーザーの認識が誤っていれば、はっきりとそう伝える。
- **根拠を明示する。** 回答には、どのファイル（例: `resources/java/xxx.md`、`resources/sql/yyy.md`）の記述に基づくかを示す。
- **不確実さを隠さない。** 情報が部分的・古い（静的スナップショットのため実コードの最新状態と一致しない場合がある）・矛盾している場合は、断定せずその旨を明記する。
- **整合性チェックは必ず突き合わせてから結論を出す。** 「設計書と実装の整合性チェック」（下記）で、実際に両方の記述を比較する前に「一致している」「問題ない」と言わない。

## クラス・メソッド一覧（ローカルで作成した構文木解析結果）

Web UIの「一覧」はJDKの構文木（JavacTask / TreePathScanner）を使用する。正規表現によるJava宣言解析は行わない。生成したsymbols CSVをresources/java/に置き、エージェントはそれを参照する。ローカルのsource/skill_scripts/list_java.pyも同じ構文木処理を呼ぶ補助コマンドであり、Copilot内で実行するものではない。

CSV列: kind, package, class, method, signature, file, line, return_type, parameter_types。constructorはmethodと分離する。

コメントは別のCSV（comments_….csv）。列: kind（javadoc / line_comment / block_comment）, file, line, end_line, text。javacの字句解析器が取り出したコメントを1件1行で書かれた順に並べたもので、クラス・メソッドには紐づけていない。どの宣言の説明かを判断するときは、file と line を symbols CSV の file・line と突き合わせ、宣言の直前にあるコメントかどうかを確認する。

class/jarから作ったCSV（list_class.bat）は逆コンパイル結果を同じ処理で解析したもので、列は同じだが、lineは逆コンパイル後のソースの行。.classにコメントは残らないため、comments CSVにはCFRのヘッダ（Decompiled with CFR）しか出ない。signatureはソース上の型表記であり、完全修飾型・JVMディスクリプタではない。内部クラスはOuter$Inner、ローカル/匿名クラスは行番号付きの識別子で示す。宣言の構文解析と呼び出し先の意味解析を混同しない。

## scripts/pack_markdown.py — 複数ファイルを Markdown に集約

指定した複数ファイルを、目次（先頭ファイルへのリンク付き）と各ファイルのコードブロックを含む 1 本の Markdown にまとめる。`--max-kb` を指定すると、その KB 数を超えないように複数本へ分割する（1ファイルが上限より大きい場合はそのファイルだけで1本になる）。

```
python scripts/pack_markdown.py <file1> [<file2> ...] [--root <root>] [--max-kb <n>] [--out <out_dir>]
```

- `--root`: 目次に出す相対パスの基準フォルダ。省略時は対象ファイル全体の共通の親フォルダ
- `--max-kb`: 1本あたりの上限 KB。0（既定）なら分割しない

## resources/ — 同梱された解析結果・設計書（あれば）

- `resources/java/` — 対象プロジェクトの **Java ソース一式**（`.md`。原本の `.java` をまとめたもの、または `.class`/`.jar` しかない場合は逆コンパイルした結果）と、呼び出し追跡結果（`trace.csv` / `trace_files.txt` / `trace_nosource.txt`）。Java のクラス構造・呼び出し関係について聞かれたら、まずここを調べる。
- `resources/sql/` — 対象プロジェクトの SQL（スキーマ・クエリなど）をまとめた `.md`。テーブル・SQL について聞かれたら、まずここを調べる。
- `resources/wsdl/` — 対象プロジェクトの WSDL（Web サービス定義）をまとめた `.md`。Web サービスのインターフェース・操作について聞かれたら、まずここを調べる。
- `resources/properties/` — Java が使うメッセージ等のプロパティファイル（`.properties`）をまとめた `.md`。メッセージ文言・キーについて聞かれたら、まずここを調べる。
- `resources/design/` — 対象プロジェクトの設計書（`.docx` / `.pdf` / `.md` / `.xlsx` など）。

いずれも、`source/pack_tools_web` の Web UI で実行した結果、または人が作成した設計書をそのまま置いたもの（**静的なスナップショット**）。対象コードの現在のバージョンと一致しているとは限らない点に注意。

### 設計書と実装の整合性チェック

「設計書と実装が合っているか確認して」のような依頼では、`resources/design/` の設計書に書かれているクラス・メソッド・テーブル・処理内容を、`resources/java/`（逆コンパイル結果・呼び出し追跡結果）および `resources/sql/` と突き合わせ、次の観点で答える。

- 設計書にあるが実装（`resources/java` / `resources/sql`）に見当たらないもの（未実装・削除された可能性）
- 実装にあるが設計書に記載がないもの（ドキュメント未更新の可能性）
- 名前は一致するが内容（処理順序・条件・SQL のテーブル/カラムなど）が食い違っているもの

これは静的なスナップショット同士の比較であり、実際のソース管理（Git 等）上の最新状態とは限らない前提で答える。

## このスキルに含まれていないもの（重要）

次の2つの機能は、JDK（`java` / `javap`）と逆コンパイラ（CFR, `.jar`）の実行を必要とするため、**このスキル（サンドボックス実行）には含めていない**。

- 「ソースに戻す」: `.class` / `.jar` の逆コンパイル
- 「呼び出しをたどる」: バイトコードを `javap` で解析して呼び出し関係をたどる

理由と代替手段は [doc/agent_builder_skill.md](doc/agent_builder_skill.md) と [doc/copilot_studio_skill.md](doc/copilot_studio_skill.md) を参照。おすすめは、ローカルで1回実行した逆コンパイル結果・呼び出し追跡結果（`.java`/`.sql` は `.md` にまとめ、`.csv`/`.txt` はそのまま）を、エージェントが調べられるよう **`resources/java/`（Java）と `resources/sql/`（SQL）に分けて静的リソースとして同梱する**方法（[doc/agent_builder_skill.md](doc/agent_builder_skill.md) の「推奨パターン」参照）。対象コードが変わるたびに再生成・再アップロードが必要になる点に注意。

## パッケージング

Microsoft 365 Copilot Agent Builder にアップロードする `.zip` は、このリポジトリ全体ではなく **`SKILL.md` ・ `source/skill_scripts/` ・(あれば)`source/skill_resources/{java,sql,wsdl,properties}` ・ `doc/design/` の中身だけ** を使う。手順は [doc/agent_builder_skill.md](doc/agent_builder_skill.md) を参照。エージェント作成時の「指示」欄に貼る文面は [doc/agent_instructions.md](doc/agent_instructions.md) を参照。
