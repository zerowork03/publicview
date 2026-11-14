file_pack Web 版
================

file_pack (PowerShell 版) の 4 つのツールを、ブラウザで使えるようにしたものです。
Python 3.13 だけで動きます (pip で入れるものはありません)。

起動
----
  先にプロジェクト直下の config.bat を開き、PYTHON_EXE (python.exe のフルパス) と
  JDK_DIR (JDK のフォルダ) を記入します。設定する場所はここだけです。

  start.bat をダブルクリック   (中身は "%PYTHON_EXE%" -E -s app.py --jdk "%JDK_DIR%")
  start.bat に付けた引数は app.py に渡ります (例: start.bat --port 8070 --no-browser)
  または  <python.exe のフルパス> -E -s app.py --jdk <JDK フォルダ> [--port 8060] [--no-browser]

  ・PATH・JAVA_HOME などの環境変数は使いません。PowerShell も使いません。
  ・python が見つからないときはエラーを表示して止まります (別の python を探しには行きません)。

  ・自分の PC (127.0.0.1) だけで待ち受けます。外からは見えません。
  ・ポートは 8060 から順に、空いているものを使います (使用中なら 8061, 8062 ...)。
  ・起動するとブラウザが自動で開きます。終了は黒い画面で Ctrl+C。

必要なもの
----------
  ・Python 3.13
  ・JDK8 など (「ソースに戻す」は java、「呼び出しをたどる」は javap を使います。JRE では javap がありません)
    使う JDK は config.bat の JDK_DIR (start.bat が --jdk で渡します)。
    画面上部の「JDK パス」に保存すると、そちらが優先されます。空に戻すと JDK_DIR を使います。
    JAVA_HOME・PATH・C:\Program Files の自動探索はしません。
    java / javap を呼ぶときは CLASSPATH・JAVA_TOOL_OPTIONS などの環境変数を外して実行します。
  ・lib\cfr.jar (同梱。逆コンパイラ CFR 0.152、MIT ライセンス。ライセンス文は lib\CFR_LICENSE.txt)

画面 (4 つのタブ)
-----------------
  1. 一覧             フォルダ → symbols_….csv (種別・パッケージ・クラス・メソッド・シグネチャ・ファイル)
                      と comments_….csv (全コメントの一覧)
                      test フォルダを含めるかを選べます (既定は含めない)
  2. まとめる         選んだファイル → 目次つき Markdown (.md)。上限 KB で分割もできます (0 = 分割しない)
                      ルートを空にすると、全ファイルの共通の親フォルダからの相対パスで表示します
  3. ソースに戻す     .class / .jar → .java (CFR)。入力ごとに出力サブフォルダができます
                      終わったら「戻した .java をまとめる」でそのまま .md にできます
  4. 呼び出しをたどる ビルド出力 (classes フォルダ、または jar) とソースのフォルダ、起点クラスを選ぶと、
                      起点から呼んでいる自前クラスを N 段 (既定 3、0 = 無制限) たどって .java の一覧を作ります
                      「クラス一覧を読む」で、起点クラスを一覧から選べます (単純名・.class のパスでも可)
                      出力: trace.csv / trace_files.txt / trace_nosource.txt / trace_log.txt
                      終わったら「見つかった .java を .md にまとめる」で同じフォルダに .md を作れます
                      追えないもの: リフレクション、Spring などの設定ファイル、ラムダ / メソッド参照 (invokedynamic)
                      WAR は WEB-INF\classes フォルダを、Spring Boot の fat jar は中の BOOT-INF\classes を展開して選びます

ファイルの選び方
----------------
  ブラウザは PC のパスを渡せないので、「参照…」でアプリ側が PC のフォルダ・ファイル一覧を出します。
  ・パスを直接入力するか、貼り付けることもできます (前後の " は自動で外します)
  ・↑ 上へ / ドライブの選択 / 拡張子の絞り込み
  ・フォルダ内を全選択、配下の該当ファイルを再帰追加
  ・最後に開いたフォルダは、入力欄ごとに settings.json に覚えます

出力
----
  app.py と同じフォルダの output\<ツール>_<日時>\ に作ります。
  結果の画面からダウンロードでき、「出力フォルダを開く」でエクスプローラーが開きます (Windows のみ)。
  文字コード: CSV は UTF-8 (BOM 付き)、.md は UTF-8 (BOM なし)。改行はすべて CRLF。
  読み込みは UTF-8 (BOM 可) → Shift_JIS (cp932) → latin-1 の順に試します。

設定
----
  settings.json (app.py の隣、自動作成): JDK パスと、最後に使ったフォルダ。壊れたら既定に戻ります。

PowerShell 版との違い
---------------------
  ・同じ名前の入力を複数選んだとき (a\x.jar と b\x.jar)、出力サブフォルダは x, x_2 のように連番にします。
  ・ソートは大文字小文字を無視した順です (PowerShell の Sort-Object とほぼ同じですが、記号の並びが違うことがあります)。
  ・java / javap は「画面の JDK パス」か「config.bat の JDK_DIR」だけから探します。

テスト（開発用。同梱しない場合あり）
------
  python tests_web\smoke_test.py   (サーバーを立てて API を叩く。JDK と PowerShell 版の ps1 が要ります)

注意
----
  逆コンパイルは、権利のあるコードだけに使ってください。難読化された jar は元どおりにならないことがあります。
  127.0.0.1 以外には公開しないでください (パスの一覧を返す機能があります)。

構文木解析への更新
----------------
「一覧」はJDKの構文木(JavacTask / TreePathScanner)を使用します。JDKのjava/javacが必要です。画面上部のJDKパスが適用されます。CSVの既存6列にline, return_type, parameter_typesを追加し、コンストラクタをconstructorとして分離します。
コメントは別ファイル comments_….csv に、1件1行で出します (kind / file / line / end_line / text)。
javac の字句解析器から取り出したもので、クラスやメソッドには紐づけません。文字列中の // などはコメントとして扱いません。
class フォルダ・jar からの一覧は、プロジェクト直下の list_class.bat で作れます (CFR で戻してから同じ構文木処理。列は同じ)。
