# Javaソース解析・Copilotスキル

`list_java.bat`からJavaソースのフォルダを指定すると、JDKの構文木でクラス・メソッド一覧CSVを作成します。詳しくは `doc/list_java_bat.md` を参照してください。

JDK・Python本体は同梱していません。実行にはPython 3.10以降とJDKを別途用意してください。`list_java.bat` 冒頭の `PYTHON_PATH` と `JDK_PATH` に場所を直接記入します。Windowsの環境変数やPATHの設定は不要です。

- `source/pack_tools_web/`: ローカルWebツールと共通の解析処理。逆コンパイルに必要なCFR jarを含みます。
- `source/skill_scripts/`: ローカル解析コマンドとMarkdown集約処理。
- `source/skill_resources/`: Java・SQL・WSDL・プロパティの解析資料置き場。
- `doc/design/`: 設計書の置き場。
- `SKILL.md`: エージェント向けの指示。

テスト結果は `doc/websphere_test_report.md` を参照してください。実行環境・外部リポジトリ・依存jar・テスト生成物は同梱していません。テストを再実行する場合は、各テストスクリプトに記載された場所へJDK8や対象リポジトリ等を準備してください。
