# Javaソース解析・Copilotスキル

`list_java.bat`からJavaソースのフォルダを指定すると、JDKの構文木でクラス・メソッド一覧CSVを、javacの字句解析でコメント一覧CSV（全コメントを1件1行。クラス等には紐づけない）を作成します。`list_class.bat`からclassフォルダ（またはjar）を指定すると、CFRでJavaソースに戻してから同じ処理にかけ、同じ列のCSVを作成します。詳しくは `doc/list_java_bat.md` を参照してください。

Javaソースを1つのMarkdownにまとめるWebツールは `source/pack_tools_web/start.bat` で起動します。こちらも `config.bat` のPython・JDKを使います。

JDK・Python本体は同梱していません。実行にはPython 3.10以降とJDKを別途用意してください。プロジェクト直下の `config.bat` の `PYTHON_EXE` と `JDK_DIR` に場所を直接記入します（設定はこの1か所だけで、`list_java.bat`・`list_class.bat`・Webツールの `start.bat` がすべて読み込みます）。`PATH`・`JAVA_HOME` などのWindows環境変数は参照しません。PowerShellも使いません。

- `source/pack_tools_web/`: ローカルWebツールと共通の解析処理。逆コンパイルに必要なCFR jarを含みます（CFR 0.152、MITライセンス。ライセンス文は `source/pack_tools_web/lib/CFR_LICENSE.txt`）。
- `source/skill_scripts/`: ローカル解析コマンドとMarkdown集約処理。
- `source/skill_resources/`: Java・SQL・WSDL・プロパティの解析資料置き場。
- `doc/design/`: 設計書の置き場。
- `SKILL.md`: エージェント向けの指示。
- `test/`: 動作確認用のbat（下記）。

## 動作確認（test フォルダ）

`config.bat` を設定したあと、`test\test_all.bat` をダブルクリックすると次の4つを順に実行し、最後に `RESULT: all 4 tests PASSED` と表示されれば成功です。個別に実行することもできます。

| bat | 確認内容 |
| --- | --- |
| `test_list_java.bat` | `list_java.bat` でサンプルJavaソース（`source/sample_test/java`）の一覧CSVを `output/test_list_java/` に作る |
| `test_sample.bat` | 結合テスト。コンパイル → CFRで逆コンパイル → 再コンパイルして実行結果が一致、一覧・呼び出し追跡・Markdownまとめ（結果で `doc/sample_test_report.md` を更新） |
| `test_web.bat` | 実際の `source/pack_tools_web/start.bat` でWebツールを起動し（ブラウザは開かない）、`config.bat` の `JDK_DIR` の java・javap と `lib/cfr.jar` を認識し画面を返すことを確認して終了 |
| `test_list_class.bat` | サンプル（`source/sample_test/java_comments`）をコンパイルし、`list_java.bat`（ソース）と`list_class.bat`（class）のクラス・メソッド一覧が同じになること、コメント一覧にJavadoc・`//`・`/* */` の全コメントが正しく出ること（文字列中の `//` は除く）を確認 |

どのbatも、わざと `JAVA_HOME`・`CLASSPATH`・`_JAVA_OPTIONS` に誤った値を入れ、`PATH` をWindows標準フォルダだけにして実行します。`config.bat` の2つのパスだけで動くことの確認です。

テスト結果は `doc/websphere_test_report.md` を参照してください。実行環境・外部リポジトリ・依存jar・テスト生成物は同梱していません。テストを再実行する場合は、各テストスクリプトに記載された場所へJDK8や対象リポジトリ等を準備してください。
