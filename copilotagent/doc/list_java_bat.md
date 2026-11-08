# batでJavaクラス・メソッド一覧を作る

1. 最初に `list_java.bat` をメモ帳などで開き、冒頭の `PYTHON_PATH` にpython.exeのフルパス、`JDK_PATH` にJDKフォルダのパスを記入します。
2. プロジェクト直下の `list_java.bat` をダブルクリックします。
3. Javaソースのフォルダのパスを貼り付け、Enterを押します。配下のJavaファイルを再帰的に解析します。
4. `output/java_list/` に `symbols_フォルダ名_日時.csv` ができます。

対象フォルダをbatへドラッグ＆ドロップしても実行できます。ブラウザは開きません。

一覧にはクラス・インターフェース・メソッド・明示的コンストラクタ・引数型・戻り値型・元ファイル・行番号を含みます。JDKの構文木を使用します。test/tests・target/buildなどは除外します。

Python 3.10以降とJDKが必要です。Windowsの環境変数の設定やPATH登録は不要です。batに記入した場所だけを使い、見つからなければエラーを表示します。

設定例:

```bat
set "PYTHON_PATH=C:\Tools\Python312\python.exe"
set "JDK_PATH=C:\Program Files\Java\jdk8"
```

初期値はbatと同じフォルダの `python\python.exe` と `jdk8\` です。Python・JDK本体はリポジトリには同梱していません。JDK_PATHには `bin` ではなく、その親のJDKフォルダを指定してください。

出力先を指定する場合:

```bat
list_java.bat "C:\projects\sample\src" "C:\analysis\result"
```

生成したCSVをスキルの `resources/java/` にコピーすれば、エージェントが参照できます。
