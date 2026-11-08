# ここに「実行した結果」を置く

[`source/pack_tools_web`](../pack_tools_web) を起動し、ブラウザの UI で対象フォルダを選んで実行した**結果ファイル**を、種類ごとに次のサブフォルダへコピーする。

- [`java/`](java) — **Java のソース一式**をまとめた `.md`（すでに `.java` の原本があればそれをそのまま、`.class`/`.jar` しかなければ逆コンパイルしてから）＋呼び出し追跡結果（`trace.csv` 等）
- [`sql/`](sql) — SQL（スキーマ・クエリなど）をまとめた `.md`
- [`wsdl/`](wsdl) — WSDL（Web サービス定義）をまとめた `.md`
- [`properties/`](properties) — Java が使うメッセージ等のプロパティファイル（`.properties`）をまとめた `.md`

`.java` / `.sql` / `.wsdl` / `.properties` はどれも Agent Builder にそのままでは同梱できない拡張子なので、**必ず「まとめる」タブ（または `source/skill_scripts/pack_markdown.py`）で `.md` にしてから**、該当するサブフォルダに置く。

## 手順

### Java ソースがすでにある場合

「まとめる」タブで、対象の `.java` 一式を選んで実行する。できた `.md` をそのまま `java/` に置けばよい（逆コンパイルは不要）。

### `.class` / `.jar` しかない場合（逆コンパイルが必要）

1. `python source\pack_tools_web\app.py` でツールを起動し、ブラウザで対象プロジェクトを選んで実行する。
   - 「ソースに戻す」タブ → 対象の `.class` / `.jar` を選んで実行 → `source/pack_tools_web/output/decompile_<日時>/` に `.java` ができる
   - 「呼び出しをたどる」タブ → ビルド出力・ソースフォルダ・起点クラスを選んで実行 → 同じ出力フォルダに `trace.csv` / `trace_files.txt` / `trace_nosource.txt` ができる
2. `.java` はそのままだと Agent Builder に同梱できない拡張子なので、「まとめる」タブ（または `source/skill_scripts/pack_markdown.py`）で `.md` にして `java/` へ。
3. `trace.csv` / `trace_files.txt` 等はそのまま `.csv` / `.txt` として使えるので、そのまま `java/` にコピーする。

### SQL の場合

対象の `.sql` 一式を「まとめる」タブ（または `pack_markdown.py`。`.sql` は `sql` コードブロックとして扱われる）で `.md` にして `sql/` へ。

### WSDL の場合

対象の `.wsdl` 一式を「まとめる」タブ（または `pack_markdown.py`）で `.md` にして `wsdl/` へ。

### プロパティファイル（メッセージ定義等）の場合

対象の `.properties` 一式を「まとめる」タブ（または `pack_markdown.py`）で `.md` にして `properties/` へ。

---

ここに置いたファイルは、[doc/agent_builder_skill.md](../../doc/agent_builder_skill.md) の手順でアップロード用 zip の `resources/java/` ・ `resources/sql/` ・ `resources/wsdl/` ・ `resources/properties/` としてまとめられる。
