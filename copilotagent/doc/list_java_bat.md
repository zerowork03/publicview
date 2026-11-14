# batでJavaクラス・メソッド一覧を作る

1. 最初にプロジェクト直下の `config.bat` をメモ帳などで開き、`PYTHON_EXE` にpython.exeのフルパス、`JDK_DIR` にJDKフォルダのパスを記入します。
2. プロジェクト直下の `list_java.bat` をダブルクリックします。
3. Javaソースのフォルダのパスを貼り付け、Enterを押します。配下のJavaファイルを再帰的に解析します。
4. `output/java_list/` に次の2つのCSVができます。
   - `symbols_フォルダ名_日時.csv`: クラス・メソッドの一覧
   - `comments_フォルダ名_日時.csv`: コメントの一覧

対象フォルダをbatへドラッグ＆ドロップしても実行できます。ブラウザは開きません。

クラス・メソッドの一覧には、クラス・インターフェース・メソッド・明示的コンストラクタ・引数型・戻り値型・元ファイル・行番号を含みます。JDKの構文木を使用します。test/tests・target/buildなどは除外します。

Python 3.10以降とJDKが必要です。

## クラス・メソッド一覧（symbols_….csv）の列

| 列 | 内容 |
| --- | --- |
| kind | class / interface / enum / annotation_type / method / constructor |
| package, class, method | パッケージ・クラス（内部クラスは `Outer$Inner`）・メソッド名（コンストラクタは `<init>`） |
| signature, return_type, parameter_types | ソースに書かれた型の表記（例 `add(int, int)`、`List<Item>`） |
| file, line | 指定フォルダからの相対パスと行番号 |

## コメント一覧（comments_….csv）の列

ソース中のコメントを1件1行で、書かれている順に出します。クラスやメソッドには紐づけません。

| 列 | 内容 |
| --- | --- |
| kind | `javadoc`（`/** */`）・`line_comment`（`//`）・`block_comment`（`/* */`） |
| file | 指定フォルダからの相対パス |
| line, end_line | コメントの開始行と終了行 |
| text | コメントの本文。`//`・`/*`・`*/`・行頭の `*` を除き、複数行は空白でつなぎます |

コメントはjavacの字句解析器（トークナイザ）から取り出します。javacは `//` や `/* */` を構文木の要素にはせず、「次のトークンに付いたコメント」として持っています（Javadocはさらに専用のツリー DocCommentTree にもなります）。そのため次のものはコメントとして扱いません。

- 文字列の中の `//` や `/*`（例 `"http://example.com"`）
- 文字のリテラル `'/'`

ファイルの最終行で、改行のないコメントも出します。JDK 8のjavacはこのコメントを保持しないため、トークンの間からも読み取って補っています。

## classフォルダ・jarから同じCSVを作る（list_class.bat）

ソースが手元になく、classファイルだけある場合に使います。

1. プロジェクト直下の `list_class.bat` をダブルクリックします。
2. classフォルダ（パッケージの一番上。例: `target\classes`、`WEB-INF\classes`）またはjarファイルのパスを貼り付け、Enterを押します。
3. `output/class_list/` に次の3つができます。
   - `symbols_名前_日時.csv`
   - `comments_名前_日時.csv`
   - 逆コンパイルしたソースのフォルダ `decompiled_名前_日時/`

```bat
list_class.bat "C:\projects\sample\target\classes" "C:\analysis\result"
```

処理は「CFR（`source/pack_tools_web/lib/cfr.jar`）でJavaソースに戻す → `list_java.bat` と同じ処理」です。2つのCSVの列は `list_java.bat` と同じです。`file` は `decompiled_…` フォルダからの相対パスになります。逆コンパイルしたソースは残るので、Webツールの「まとめる」でMarkdownにできます。

ソースから作ったCSVとの違い:

- **コメント一覧**: 元のソースのコメントは出ません。コメントはコンパイル時に捨てられ、classファイルに残らないためです。出るのは、CFRが各ファイルの先頭に必ず付ける `Decompiled with CFR` のコメントだけです（CFRにこれを消すオプションはありません）。
- **`line`**: 逆コンパイル後のソースの行番号です。元ソースの行とは違います。
- **引数なし・中身が空のコンストラクタ（`public Order() {}`）**: 出ません。コンパイラが自動で作るものと、classファイル上で区別できないためです。
- **匿名クラス・メソッド内のローカルクラス**: 名前に行番号が付く（`anonymous@行:列`）ため、一致しません。
- **構文エラーのあるファイル**: 逆コンパイル結果に構文エラーがあるファイルは飛ばし、`SKIP` と表示します。それ以外のファイルの結果は出ます。

`test\test_list_class.bat` で、サンプルについて次の2点を確認できます。

- ソースとclassのクラス・メソッド一覧が一致すること
- コメント一覧にソースの全コメントが出ること

## 環境変数・PowerShellは使いません

- Python・JDKの場所は `config.bat` に書いた2つのパスだけを使います。`PATH`・`JAVA_HOME` などのWindows環境変数は参照しません（登録も不要です）。
- 見つからなければエラーを表示して終了します。別の場所のPython・JDKを勝手に探すことはありません。
- Pythonは `-E -s` 付きで起動するため、`PYTHONPATH` などの環境変数やユーザーのsite-packagesの影響を受けません。
- java/javacを呼ぶときは `CLASSPATH`・`JAVA_TOOL_OPTIONS`・`_JAVA_OPTIONS`・`JDK_JAVA_OPTIONS`・`JAVA_HOME` を取り除いて実行します。
- PowerShellは使いません。処理の流れは `list_java.bat` → `source/skill_scripts/list_java.py`（classは `list_class.bat` → `source/skill_scripts/list_class.py`）の2段だけです。

`config.bat` の最後の2行が設定です。配布時はサンプルの値が入っているので、使うPCの場所に書き換えてください。

```bat
set "PYTHON_EXE=C:\tools\python\python.exe"
set "JDK_DIR=C:\tools\jdk8"
```

`config.bat` の中には、ほかの書き方の例もコメント（`rem`）で入っています。

- インストーラーで入れたPython
- 埋め込み版（embeddable）のPython
- インストーラーで入れたJDK
- zipを展開したJDK
- `config.bat` と同じフォルダに置いたPython・JDK（`%~dp0python\python.exe`、`%~dp0jdk8`）

Python・JDK本体は同梱していません。`JDK_DIR` には `bin` ではなく、その親のJDKフォルダを指定してください。書き換えたら `test\test_all.bat` を実行し、`RESULT: all 4 tests PASSED` と出れば設定は正しく入っています。

`config.bat` は `list_class.bat` と、Javaソースを1つのMarkdownにまとめるWebツールの `source/pack_tools_web/start.bat` からも読み込まれます。設定する場所はここ1か所です。

出力先を指定する場合:

```bat
list_java.bat "C:\projects\sample\src" "C:\analysis\result"
```

batを使わずに直接実行する場合（動きを確認したいとき）:

```bat
"C:\Tools\Python312\python.exe" -E -s source\skill_scripts\list_java.py "C:\projects\sample\src" --out output\java_list --jdk "C:\Program Files\Java\jdk8"
```

生成したCSVをスキルの `resources/java/` にコピーすれば、エージェントが参照できます。
