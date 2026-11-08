# batでJavaクラス・メソッド一覧を作る

1. プロジェクト直下の `list_java.bat` をダブルクリックします。
2. Javaソースのフォルダのパスを貼り付け、Enterを押します。配下のJavaファイルを再帰的に解析します。
3. `output/java_list/` に `symbols_フォルダ名_日時.csv` ができます。

対象フォルダをbatへドラッグ＆ドロップしても実行できます。ブラウザは開きません。

一覧にはクラス・インターフェース・メソッド・明示的コンストラクタ・引数型・戻り値型・元ファイル・行番号を含みます。JDKの構文木を使用します。test/tests・target/buildなどは除外します。

Python 3.10以降とJDKが必要です。Pythonを自動検出できない場合は環境変数 `PYTHON_EXE` にpython.exeのフルパスを設定してください。JDKはJAVA_HOME、プロジェクト内のjdk8、既存のJDK探索の順で使用します。

出力先を指定する場合:

```bat
list_java.bat "C:\projects\sample\src" "C:\analysis\result"
```

生成したCSVをスキルの `resources/java/` にコピーすれば、エージェントが参照できます。
