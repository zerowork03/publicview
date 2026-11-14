# Javaツール実行テスト

正常系: 13/13 成功

| テスト | 結果 |
| --- | --- |
| compile and execute original | PASS |
| CFR decompile JAR | PASS |
| CFR decompile CLASS | PASS |
| decompiled sources recompile and execute | PASS |
| web and standalone symbols match | PASS |
| four types extracted | PASS |
| overloads extracted | PASS |
| private method extracted | PASS |
| implicit public interface method extracted | PASS |
| trace reaches calculator and interface | PASS |
| trace excludes unused class | PASS |
| trace resolves sources | PASS |
| Markdown includes code and filenames | PASS |

## 検出した制約

- public を省略したインターフェースのメソッド: 検出成功（AST方式）。
- 逆コンパイル結果の再コンパイル・実行比較は、このサンプルの出力5について確認したものです。任意のプログラムの完全な同値性を保証するものではありません。

再実行: test フォルダの test_sample.bat（config.bat の JDK_DIR を使用）、または python source/sample_test/run_tests.py <JDKフォルダ>。
生成したJava原本は source/sample_test/java、詳細結果は source/sample_test/results/report.json にあります。
