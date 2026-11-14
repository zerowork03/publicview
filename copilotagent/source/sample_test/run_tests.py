"""Run local Java tool integration tests. Requires Python and a JDK (8+)."""
import csv
import importlib.util
import json
import os
from pathlib import Path
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[2]
JDK = sys.argv[1] if len(sys.argv) > 1 else str(ROOT / 'jdk8')  # 引数の JDK フォルダだけを使う (PATH・JAVA_HOME は見ない)
HERE = Path(__file__).resolve().parent
OUT = HERE / 'results'
SRC = HERE / 'java'
for p in (OUT, SRC):
    p.mkdir(parents=True, exist_ok=True)
sys.path.insert(0, str(ROOT / 'source/pack_tools_web'))
from tools import decompile, jdk, listjava, trace

def load(name):
    spec = importlib.util.spec_from_file_location(name, ROOT / f'source/skill_scripts/{name}.py')
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module

standalone = load('list_java')
packer = load('pack_markdown')
def tool(name):
    found = jdk.find_tool(name, JDK)
    if not found:
        raise RuntimeError(f'Missing JDK tool: {name}')
    return found

def command(args):
    result = subprocess.run([str(a) for a in args], capture_output=True, text=True, env=jdk.child_env())
    if result.returncode:
        raise RuntimeError(result.stdout + result.stderr)
    return result.stdout.strip()

files = {
'Main.java': '''package demo;
public class Main {
    public static void main(String[] args) {
        System.out.println(new Calculator().add(2, 3));
    }
}
''',
'Calculator.java': '''package demo;
public class Calculator implements Operation {
    public int add(int a, int b) {
        return a + b;
    }
    public int add(int a, int b, int c) {
        return add(add(a, b), c);
    }
    private String label() {
        return "sum";
    }
}
''',
'Operation.java': '''package demo;
public interface Operation {
    int add(int a, int b);
}
''',
'Unused.java': '''package demo;
public class Unused {
    public void ignored() {
    }
}
''',
}
for name, content in files.items():
    (SRC / name).write_text(content, encoding='utf-8')

checks = []
def check(name, condition, details=''):
    checks.append({'test': name, 'passed': bool(condition), 'details': details})

classes = OUT / 'classes'
classes.mkdir(exist_ok=True)
java_sources = sorted(SRC.glob('*.java'))
command([tool('javac'), '-encoding', 'UTF-8', '-source', '8', '-target', '8', '-g', '-d', classes, *java_sources])
check('compile and execute original', command([tool('java'), '-cp', classes, 'demo.Main']) == '5')
jar = OUT / 'sample.jar'
command([tool('jar'), 'cf', jar, '-C', classes, '.'])
decoded = decompile.run([str(jar)], str(OUT / 'decompiled'), tool('java'), str(ROOT / 'source/pack_tools_web/lib/cfr.jar'))
check('CFR decompile JAR', decoded['ok'] == 1 and len(decoded['java_files']) == 4, str(decoded))
single = decompile.run([str(classes / 'demo/Calculator.class')], str(OUT / 'single'), tool('java'), str(ROOT / 'source/pack_tools_web/lib/cfr.jar'))
check('CFR decompile CLASS', single['ok'] == 1 and len(single['java_files']) == 1)
rebuilt = OUT / 'rebuilt'
rebuilt.mkdir(exist_ok=True)
command([tool('javac'), '-encoding', 'UTF-8', '-source', '8', '-target', '8', '-d', rebuilt, *decoded['java_files']])
check('decompiled sources recompile and execute', command([tool('java'), '-cp', rebuilt, 'demo.Main']) == '5')

web_csv = listjava.run(str(SRC), out_dir=str(OUT / 'web_symbols'), jdk_path=JDK)['csv']
cli_csv = standalone.run(str(SRC), out_dir=str(OUT / 'skill_symbols'), jdk_path=JDK)
def rows(path):
    with open(path, encoding='utf-8-sig', newline='') as f:
        return list(csv.DictReader(f))
wr, sr = rows(web_csv), rows(cli_csv)
check('web and standalone symbols match', wr == sr)
check('four types extracted', sum(r['kind'] in listjava.TYPE_KINDS for r in sr) == 4)
check('overloads extracted', sum(r['method'] == 'add' and r['class'] == 'Calculator' for r in sr) == 2)
check('private method extracted', any(r['method'] == 'label' for r in sr))
# Regression for an interface method omitted by the previous regex extractor.
implicit_found = any(r['class'] == 'Operation' and r['method'] == 'add' for r in sr)
check('implicit public interface method extracted', implicit_found)
limitations = []
standalone.run(str(OUT / 'decompiled'), out_dir=str(OUT / 'decompiled_symbols'), jdk_path=JDK)
tr = trace.run([str(jar)], str(SRC), 'demo.Main', depth=0, prefix='demo', out_dir=str(OUT / 'trace'), javap=tool('javap'))
trace_rows = rows(OUT / 'trace/trace.csv')
reached = {r['クラス'] for r in trace_rows}
check('trace reaches calculator and interface', {'demo.Main', 'demo.Calculator', 'demo.Operation'} <= reached, str(sorted(reached)))
check('trace excludes unused class', 'demo.Unused' not in reached)
check('trace resolves sources', not tr['no_source'])
packed = packer.run(decoded['java_files'], str(OUT / 'markdown'), root=str(OUT / 'decompiled'))
text = '\n'.join(Path(p).read_text(encoding='utf-8') for p in packed)
check('Markdown includes code and filenames', 'Calculator.java' in text and '```java' in text)
report = {'checks': checks, 'limitations': limitations, 'java_version': command([tool('javac'), '-version'])}
(OUT / 'report.json').write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
lines = ['# Javaツール実行テスト', '', f'正常系: {sum(c["passed"] for c in checks)}/{len(checks)} 成功', '',
         '| テスト | 結果 |', '| --- | --- |']
lines += [f'| {c["test"]} | {"PASS" if c["passed"] else "FAIL"} |' for c in checks]
lines += ['', '## 検出した制約', '',
          f'- public を省略したインターフェースのメソッド: {"検出成功（AST方式）" if implicit_found else "抽出漏れ"}。',
          '- 逆コンパイル結果の再コンパイル・実行比較は、このサンプルの出力5について確認したものです。任意のプログラムの完全な同値性を保証するものではありません。',
          '', '再実行: test フォルダの test_sample.bat（config.bat の JDK_DIR を使用）、または python source/sample_test/run_tests.py <JDKフォルダ>。',
          '生成したJava原本は source/sample_test/java、詳細結果は source/sample_test/results/report.json にあります。']
(ROOT / 'doc/sample_test_report.md').write_text('\n'.join(lines) + '\n', encoding='utf-8')
print(json.dumps(report, ensure_ascii=False, indent=2))
sys.exit(0 if all(c['passed'] for c in checks) else 1)
