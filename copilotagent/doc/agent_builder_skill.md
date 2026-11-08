# Microsoft 365 Copilot Agent Builder のスキルとして登録する

参照元: [エージェント ビルダーで宣言型エージェントにスキルを追加する](https://learn.microsoft.com/ja-jp/microsoft-365/copilot/extensibility/agent-builder-add-skills) / [宣言型エージェントのスキル](https://learn.microsoft.com/ja-jp/microsoft-365/copilot/extensibility/declarative-agent-skills)

## このリポジトリが受ける制約（上記ページのサポート マトリックスより）

| 項目 | 制限 |
| --- | --- |
| スキル パッケージ | 圧縮 `.zip`、最大 50MB |
| 最大ファイルサイズ | 1ファイルあたり 25MB |
| パッケージあたりの最大ファイル数 | 350 |
| ディレクトリ階層 | **最大深度 3** |
| エージェントあたりの最大スキル数 | 8 |
| サポートされるスクリプト | `.py` `.js` `.mjs` `.cjs` `.ts` `.mts` `.sh` `.bash` のみ |
| サポートされる手順・リソースファイル | `.json` `.xml` `.yaml` `.yml` `.ini` `.config` `.utf8` `.docx` `.doc` `.docm` `.pdf` `.txt` `.rtf` `.md` `.ppt` `.pptx` `.ppsm` `.xlsx` `.xls` `.xlsm` `.csv` `.tsv` `.html` `.htm` `.png` `.jpg` `.jpeg` `.gif` `.bmp` `.log` のみ |
| スクリプト実行サンドボックス | **ネットワーク/インターネットアクセス不可**。**パッケージの追加インストール不可**。プリインストール済みパッケージ以外に依存しない。コネクタ/API プラグイン/MCP サーバーはオーケストレータ経由でのみ利用可（スクリプトから直接は呼べない） |

`.java` `.sql` `.wsdl` `.properties` はいずれもこの対応拡張子に含まれないため、生のまま同梱することはできない。すべて「まとめる」（`.md` 化）してから同梱する。

## なぜ `source/pack_tools_web` をそのまま zip 化できないか

[`source/pack_tools_web`](../source/pack_tools_web) は上記の制約と次の点で相容れない。

1. **ファイル形式が非対応**: `lib/cfr.jar`（`.jar`）、`start.bat`（`.bat`）、`static/app.css`（`.css`）、同梱する場合の `trace_test_sample.zip`（`.zip`）はいずれもサポート対象外の拡張子。
2. **ネットワーク実行が前提**: `app.py` はブラウザ UI 向けに 127.0.0.1 で待ち受け続ける HTTP サーバーであり、要求ごとに1回実行されて終わる「スキル スクリプト」のモデルに合わない。サンドボックスにはそもそも実行時ネットワークアクセスがない。
3. **JDK 依存**: 「ソースに戻す」（CFR 逆コンパイル）と「呼び出しをたどる」（javap 解析）は `java` / `javap` という外部バイナリの実行に依存する。これは Python/JS 等のスクリプト言語のプリインストール済みパッケージとは別物で、サンドボックスに JDK が用意されている保証はなく、現状のサポート表にも含まれていない。

このため、**JDK を使う逆コンパイル・呼び出し追跡は Agent Builder のスキルとしては提供できない**。これらが必要な場合は、[copilot_studio_skill.md](copilot_studio_skill.md)（Copilot Studio のカスタムコネクタ + オンプレミスデータゲートウェイ経由で、実際に JDK がある PC/サーバーを呼び出す構成）か、[`source/pack_tools_web`](../source/pack_tools_web) をローカルでそのまま実行する方法を使う。

## ローカルの構文木解析とアップロードする結果

「一覧」はJDKの構文木で宣言を読み取る方式に変更した。PythonとJDK（java/javac）が必要。Web UI上部のJDKパスを指定できる。Java 8ソースでは同梱jdk8での解析を検証済み。

source/skill_scripts/list_java.pyはローカル専用で、source/pack_tools_web/toolsの構文木実装を呼ぶ。スキル内では実行しない。生成したsymbols CSVをresources/java/へコピーする。アップロードするscriptsにはpack_markdown.pyのみを含める。

検証結果は [websphere_test_report.md](websphere_test_report.md) を参照。

## アップロード用 `.zip` の作り方

Agent Builder にアップロードするのは **このリポジトリ全体ではなく**、`SKILL.md` ・ `source/skill_scripts/` ・ `source/skill_resources/{java,sql,wsdl,properties}` ・ `doc/design/`（それぞれ中身がある場合）だけを、次の構造で固めた zip。

```
java-analysis-tools.zip
├── SKILL.md
├── scripts/
│   └── pack_markdown.py
└── resources/
    ├── java/        ← Java ソース一式（原本 or 逆コンパイル結果）・trace.csv 等（.md/.csv/.txt）
    │   ├── (例) Main_decompiled.md
    │   └── (例) trace.csv
    ├── sql/          ← SQL をまとめた .md
    │   └── (例) schema.md
    ├── wsdl/         ← WSDL をまとめた .md
    │   └── (例) services.md
    ├── properties/   ← メッセージ等のプロパティファイルをまとめた .md
    │   └── (例) messages.md
    └── design/       ← 対象プロジェクトの設計書（.docx/.pdf/.md/.xlsx 等）
        └── (例) 基本設計書.docx
```

PowerShell での作成例:

```powershell
$stage = "$env:TEMP\java-analysis-tools"
Remove-Item $stage -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Path "$stage\scripts" -Force | Out-Null
New-Item -ItemType Directory -Path "$stage\resources\java" -Force | Out-Null
New-Item -ItemType Directory -Path "$stage\resources\sql" -Force | Out-Null
New-Item -ItemType Directory -Path "$stage\resources\wsdl" -Force | Out-Null
New-Item -ItemType Directory -Path "$stage\resources\properties" -Force | Out-Null
New-Item -ItemType Directory -Path "$stage\resources\design" -Force | Out-Null
Copy-Item SKILL.md "$stage\SKILL.md"
Copy-Item source\skill_scripts\pack_markdown.py "$stage\scripts\"
Copy-Item source\skill_resources\java\* "$stage\resources\java\" -Exclude "README.md" -ErrorAction SilentlyContinue
Copy-Item source\skill_resources\sql\* "$stage\resources\sql\" -Exclude "README.md" -ErrorAction SilentlyContinue
Copy-Item source\skill_resources\wsdl\* "$stage\resources\wsdl\" -Exclude "README.md" -ErrorAction SilentlyContinue
Copy-Item source\skill_resources\properties\* "$stage\resources\properties\" -Exclude "README.md" -ErrorAction SilentlyContinue
Copy-Item doc\design\* "$stage\resources\design\" -Exclude "README.md" -ErrorAction SilentlyContinue
Compress-Archive -Path "$stage\*" -DestinationPath ".\java-analysis-tools.zip" -Force
```

これでディレクトリ階層は `(zip root)/resources/java/*` のように最大2段（`resources` → `java`/`sql`/`wsdl`/`properties`/`design`）となり、最大深度3の制限に余裕を持って収まる。各 `resources` サブフォルダの中身がまだ無い場合は該当する `New-Item`/`Copy-Item` の行を省略してよい。

## 推奨パターン: Web UI で実行した「結果」をそのままスキルに入れる

JDK 依存の2機能（ソースに戻す・呼び出しをたどる）はサンドボックスで**実行**できないが、**結果**はただのテキスト（`.java` / `.csv` / `.txt`）。なので、普段どおりブラウザの UI でフォルダを選んで実行し、できた結果ファイルをスキルのフォルダに置いてそのままアップロードすればよい（ツール自体やJDKをサンドボックスに持ち込む必要はない）。`java -jar cfr.jar` 単体での動作は確認済み。

エージェントが種類ごとに調べられるよう、`resources/java/` ・ `resources/sql/` ・ `resources/wsdl/` ・ `resources/properties/` に分けて置く。`resources/java/` は「Java ソース一式」の置き場所で、原本の `.java` がすでにあればそれをまとめるだけでよく、`.class`/`.jar` しかない場合だけ逆コンパイルが必要になる。

手順（[source/skill_resources/README.md](../source/skill_resources/README.md) にも同じ内容あり）:

1. いつもどおり `python source\pack_tools_web\app.py` でツールを起動し、ブラウザの UI で対象フォルダを選んで実行する。
   - 「ソースに戻す」タブ → 対象の `.class` / `.jar` を選んで実行 → `.java` ができる
   - 「呼び出しをたどる」タブ → ビルド出力・ソースフォルダ・起点クラスを選んで実行 → `trace.csv` / `trace_files.txt` / `trace_nosource.txt` ができる
2. `.java` / `.sql` / `.wsdl` / `.properties` はどれもそのままだと同梱できない拡張子なので、「まとめる」タブ（`pack_markdown.py` と同じ処理）で `.md` にする。
   - Java（原本 or 逆コンパイルした `.java`）一式 → `.md` にして [`source/skill_resources/java/`](../source/skill_resources/java) へ（`trace.csv` 等はそのままここへコピー）
   - 対象の `.sql` 一式 → `.md` にして [`source/skill_resources/sql/`](../source/skill_resources/sql) へ
   - 対象の `.wsdl` 一式 → `.md` にして [`source/skill_resources/wsdl/`](../source/skill_resources/wsdl) へ
   - 対象の `.properties` 一式 → `.md` にして [`source/skill_resources/properties/`](../source/skill_resources/properties) へ
3. 対象プロジェクトの設計書があれば、そのまま（`.docx`/`.pdf`/`.md`/`.xlsx` 等）[`doc/design/`](design) に置く（[doc/design/README.md](design/README.md) 参照）。
4. 下の「アップロード用 zip の作り方」で `scripts/` と一緒に `resources/java/` ・ `resources/sql/` ・ `resources/wsdl/` ・ `resources/properties/` ・ `resources/design/` として zip に含める。
5. `SKILL.md` の指示に、各フォルダが何の結果かを明記する（下記参照）。

トレードオフ: これは特定時点のソースの**静的なスナップショット**になる。対象コードや設計書が変わったら、手順1〜4をやり直して zip を再アップロードする必要がある（ライブで `.class` / `.jar` を逆コンパイルし続ける用途には向かない）。

## Agent Builder への追加手順

0. エージェントを新規作成する場合は、先に [agent_instructions.md](agent_instructions.md) の「指示」文面を貼り付けておく（スキルの SKILL.md とは別に、エージェント自体の振る舞い・ハルシネーション/迎合防止の原則を定義するもの）。
1. [Copilot チャット](https://m365.cloud.microsoft) で宣言型エージェントを開く（または新規作成）。
2. 「構成」タブ → 「スキル」を展開 → 「追加」。
3. 上で作った `java-analysis-tools.zip` をアップロードする（`SKILL.md` 単体ではなく、必ず zip 全体をアップロードする）。
4. スキル名・説明・手順・含まれるファイルを確認する。
5. 「試してみる」タブで、「このJavaプロジェクトのクラス一覧をCSVにして」のようなプロンプトを試す。
