"""Integration checks against the pinned websphere-java checkout."""
import csv
from collections import Counter
import json
import os
from pathlib import Path
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[2]
JDK = str(ROOT / 'jdk8')  # 使う JDK はここだけ (PATH・JAVA_HOME は見ない)
HERE = Path(__file__).resolve().parent
REPO = ROOT / 'source/websphere-java'
OUT = HERE / 'results'
OUT.mkdir(exist_ok=True)
sys.path[:0] = [str(ROOT / 'source/pack_tools_web'), str(ROOT / 'source/skill_scripts')]
from tools import decompile, listjava, trace
import list_java
import pack_markdown

def run(args):
    p = subprocess.run([str(x) for x in args], capture_output=True)
    if p.returncode:
        raise RuntimeError(p.stdout.decode('utf-8', errors='replace') + p.stderr.decode('utf-8', errors='replace'))
    return p.stdout.decode('utf-8', errors='replace').strip()

def tool(name):
    return ROOT / f'jdk8/bin/{name}.exe'

src = REPO / 'app/src/main/java'
all_files = sorted(src.rglob('*.java'))
# Embedded Tomcat launcher is a local-debug helper, not part of the Liberty WAR.
sources = [p for p in all_files if p.name != 'LocalDebugServer.java']
classes = OUT / 'classes'
classes.mkdir(exist_ok=True)
servlet = HERE / 'dependencies/javax.servlet-api-4.0.1.jar'
run([tool('javac'), '-encoding', 'UTF-8', '-source', '8', '-target', '8', '-g', '-cp', servlet, '-d', classes, *sources])
jar = OUT / 'application.jar'
run([tool('jar'), 'cf', jar, '-C', classes, '.'])
original_csv = listjava.run(str(src), out_dir=str(OUT / 'original'), jdk_path=JDK)['csv']
skill_csv = list_java.run(str(src), out_dir=str(OUT / 'skill'), jdk_path=JDK)
decoded = decompile.run([str(jar)], str(OUT / 'decompiled'), str(tool('java')), str(ROOT / 'source/pack_tools_web/lib/cfr.jar'))
assert decoded['ok'] == 1
decompiled_csv = listjava.run(str(OUT / 'decompiled'), out_dir=str(OUT / 'decompiled_symbols'), jdk_path=JDK)['csv']
tr = trace.run([str(jar)], str(src), 'com.example.kanban.BoardApiServlet', depth=0, prefix='com.example', out_dir=str(OUT / 'trace'), javap=str(tool('javap')))
pack_markdown.run(decoded['java_files'], str(OUT / 'markdown/java'), root=str(OUT / 'decompiled'), max_kb=500)
sql = sorted((REPO / 'app/src/main/resources').rglob('*.sql'))
pack_markdown.run([str(p) for p in sql], str(OUT / 'markdown/sql'), root=str(REPO), max_kb=500)

def read(path):
    with open(path, encoding='utf-8-sig', newline='') as f:
        return list(csv.DictReader(f))

orig, skill, dec = read(original_csv), read(skill_csv), read(decompiled_csv)
def counts(rows):
    return {'types': sum(r['kind'] in listjava.TYPE_KINDS for r in rows),
            'methods': sum(r['kind'] == 'method' for r in rows),
            'constructors': sum(r['kind'] == 'constructor' for r in rows)}

# javap serves as a separate bytecode-based inventory; excludes constructors and generated members.
from tools.trace import read_javap
names = [str(p) for p in classes.rglob('*.class')]
javap_text = run([tool('javap'), '-p', '-s', *names])
(OUT / 'javap_inventory.txt').write_text(javap_text, encoding='utf-8')
inventory = read_javap(javap_text)
ast_names = Counter((r['package'] + '.' + r['class'], r['method']) for r in orig
                    if r['kind'] == 'method' and '@' not in r['class']
                    and r['file'].replace('\\', '/').rsplit('/', 1)[-1] != 'LocalDebugServer.java')
byte_names = Counter()
for c in inventory:
    if any(part[:1].isdigit() for part in c.fqn.split('$')):
        continue
    for m in c.methods:
        if m.name.startswith(('<', 'lambda$', 'access$')):
            continue
        byte_names[(c.fqn, m.name)] += 1
count_diff = {'missing_in_ast': [{'class': k[0], 'method': k[1], 'count': v} for k,v in (byte_names - ast_names).items()],
              'extra_in_ast': [{'class': k[0], 'method': k[1], 'count': v} for k,v in (ast_names - byte_names).items()]}
missing = []
for c in inventory:
    if '$' in c.fqn:
        continue
    simple = c.fqn.rsplit('.', 1)[-1]
    for m in c.methods:
        if m.name.startswith('<') or m.name.startswith('lambda$') or m.name.startswith('access$'):
            continue
        if not any(r['class'] == simple and r['method'] == m.name for r in orig):
            missing.append({'class': c.fqn, 'method': m.name, 'descriptor': m.desc})

recompiled = OUT / 'recompiled'
recompiled.mkdir(exist_ok=True)
re = subprocess.run([str(tool('javac')), '-encoding', 'UTF-8', '-cp', str(servlet), '-d', str(recompiled), *decoded['java_files']], capture_output=True)
(OUT / 'recompile_stderr.txt').write_bytes(re.stderr)
report = {
    'commit': run(['git', '-C', REPO, 'rev-parse', 'HEAD']),
    'java_sources': len(all_files), 'compiled_sources': len(sources),
    'excluded': ['com/example/debug/LocalDebugServer.java (embedded Tomcat helper)'],
    'jdk': run([tool('javac'), '-version']) or 'javac version is on stderr; JDK8 used',
    'class_major_versions': sorted({int.from_bytes(p.read_bytes()[6:8], 'big') for p in classes.rglob('*.class')}),
    'original_symbols': counts(orig), 'decompiled_symbols': counts(dec),
    'web_skill_equal': orig == skill, 'decompiled_files': len(decoded['java_files']),
    'decompiled_recompile_success': re.returncode == 0,
    'trace_reached': tr['reached'], 'trace_source_files': len(tr['found']), 'trace_missing_source': tr['no_source'],
    'sql_files': len(sql), 'methods_missing_by_name_vs_javap': missing,
    'named_class_method_counts_match': ast_names == byte_names,
    'named_class_method_count_diff': count_diff,
    'limits': ['No Liberty/Oracle runtime execution.', 'Method comparison checks names, not full overload signatures.', 'Static bytecode tracing cannot fully resolve reflection, configuration, or invokedynamic.']
}
(OUT / 'report.json').write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
lines = ['# WebSphere Java 8 解析テスト', '', f'対象コミット: {report["commit"]}', '',
         f'- Javaソース: {len(all_files)}件。Tomcat起動用1件を除く{len(sources)}件をJDK8でコンパイル成功。',
         f'- クラスファイルのmajor version: {report["class_major_versions"]}（52はJava 8）。',
         f'- 原本の簡易抽出: 型{counts(orig)["types"]}件 / メソッド{counts(orig)["methods"]}件。Web版・スキル版一致: {orig == skill}。',
         f'- CFR逆コンパイル: {len(decoded["java_files"])}ファイル。再コンパイル成功: {re.returncode == 0}。',
         f'- BoardApiServletから無制限追跡: {tr["reached"]}クラス、対応ソース{len(tr["found"])}件、ソース不足{len(tr["no_source"])}件。',
         f'- JavaおよびSQL{len(sql)}件をMarkdown化。', '', '## 抽出漏れの検証', '',
         'javapで確認したメソッド名と原本の簡易抽出結果を比較（コンストラクタ・生成メソッド・内部クラスは比較対象外）。オーバーロードのシグネチャ単位の完全比較ではありません。', '']
lines += [f'- {m["class"]}.{m["method"]} {m["descriptor"]}' for m in missing] or ['- メソッド名単位の抽出漏れなし。']
lines += ['', '## 制約', '', '- LibertyやOracleを起動しての業務動作確認はしていません。', '- 呼び出し追跡は静的解析です。設定・リフレクション・ラムダなどの網羅性を保証しません。', '- 詳細は source/websphere_test/results/report.json と各ログを参照。']
lines += ['', '## AST方式の検証', '',
          '- 抽出エンジンをJDKのJavacTask / TreePathScannerに変更。ソースの正規表現解析は使用しません。',
          f'- 名前付きクラス（メンバー内部クラスを含む）のメソッド名とオーバーロード件数がjavapの結果と一致: {ast_names == byte_names}。',
          f'- 差分: {json.dumps(count_diff, ensure_ascii=False)}',
          '- コンストラクタはconstructor種別として分離し、暗黙コンストラクタ・lambda$等の生成メソッドはソース宣言と混同しません。',
          '- anonymous@行番号・Local@行番号はソース位置による識別子で、コンパイラのバイナリ名とは異なります。',
          '- 構文木による宣言抽出です。完全修飾型の解決や呼び出し先の意味解析は行いません。',
          '- 別途 test_ast.py で注釈・複数行引数・ジェネリクス・可変長引数・内部/匿名/ローカルクラス・コメント記号を含む文字列・CP932・行番号を検証します。']
(ROOT / 'doc/websphere_test_report.md').write_text('\n'.join(lines) + '\n', encoding='utf-8')
print(json.dumps(report, ensure_ascii=False, indent=2))
