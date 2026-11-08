"""Golden declaration tests, compiled first to establish valid Java 8 inputs."""
from collections import Counter
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile

ROOT = Path(__file__).resolve().parents[2]
os.environ['JAVA_HOME'] = str(ROOT / 'jdk8')
sys.path.insert(0, str(ROOT / 'source/pack_tools_web'))
from tools import listjava, trace

JAVA = '''package example;
import java.util.List;
@interface Tag { String value() default "text"; }
interface Work {
    int work(int n);
    default int twice(int n) { return work(n) * 2; }
}
public class Shapes<T extends Number> implements Work {
    public Shapes() {}
    @Override public int work(int n) { return n; }
    public int work(String n) { return n.length(); }
    private <R extends Number> List<R> generic(
        final List<R> values,
        String... labels
    ) throws Exception { return values; }
    void packageMethod() { String s = "http://host/{ } /* text */"; }
    public void outer() {
        class Local { void local() {} }
        Runnable x = new Runnable() { @Override public void run() {} };
    }
    public void afterLocal() {}
    static class Inner { Inner() {} void inner() {} }
    enum State { A, B; int code() { return ordinal(); } }
}
'''
checks = {}
with tempfile.TemporaryDirectory() as tmp:
    base = Path(tmp)
    src = base / 'Shapes.java'
    src.write_text(JAVA, encoding='utf-8')
    subprocess.run([str(ROOT/'jdk8/bin/javac.exe'), '-encoding', 'UTF-8', '-g', '-d', tmp, str(src)], check=True, capture_output=True)
    rows = listjava.parse_files([str(src)], tmp, str(ROOT/'jdk8'))
    methods = {(r[2], r[3], r[4]) for r in rows if r[0] == 'method'}
    expected = {
        ('Tag', 'value', 'value()'), ('Work', 'work', 'work(int)'),
        ('Work', 'twice', 'twice(int)'), ('Shapes', 'work', 'work(int)'),
        ('Shapes', 'work', 'work(String)'), ('Shapes', 'generic', 'generic(List<R>, String[])'),
        ('Shapes', 'packageMethod', 'packageMethod()'), ('Shapes', 'outer', 'outer()'),
        ('Shapes', 'afterLocal', 'afterLocal()'), ('Shapes$Inner', 'inner', 'inner()'),
        ('Shapes$State', 'code', 'code()'),
    }
    checks['golden_named_methods'] = expected <= methods
    checks['exact_method_count'] = len(methods) == len(expected) + 2
    checks['local_class_method'] = any(c.startswith('Shapes$Local@') and m == 'local' for c,m,s in methods)
    checks['anonymous_class_method'] = any(c.startswith('Shapes$anonymous@') and m == 'run' for c,m,s in methods)
    checks['constructors_separate'] = sum(r[0] == 'constructor' for r in rows) == 2
    checks['annotation_type'] = any(r[0] == 'annotation_type' and r[2] == 'Tag' for r in rows)
    checks['source_lines'] = all(int(r[6]) > 0 for r in rows)
    for r in rows:
        if r[3] == 'work' and r[2] == 'Shapes' and r[4] == 'work(int)':
            checks['annotation_line'] = JAVA.splitlines()[int(r[6])-1].strip().startswith('@Override')

    # Independently inspect every compiled named class, comparing per-name counts
    # so overload multiplicity is checked. This is not a descriptor type-resolution check.
    ast_counts = Counter((r[2], r[3]) for r in rows if r[0] == 'method' and '@' not in r[2])
    compiled = sorted((base/'example').glob('*.class'))
    p = subprocess.run([str(ROOT/'jdk8/bin/javap.exe'), '-p', '-s', *map(str, compiled)], capture_output=True, check=True)
    byte_counts = Counter()
    for c in trace.read_javap(p.stdout.decode('utf-8', errors='replace')):
        owner = c.fqn.removeprefix('example.')
        if any(part[0].isdigit() for part in owner.split('$')):
            continue
        for m in c.methods:
            if m.name.startswith('<') or m.name in {'values', 'valueOf', '$values'} or m.name.startswith('access$'):
                continue
            byte_counts[(owner, m.name)] += 1
    checks['bytecode_method_name_and_overload_counts'] = ast_counts == byte_counts

    # Explicit encodings must be normalized without corrupting the source file.
    encoded = base/'Japanese.java'
    encoded.write_bytes('class Japanese { void 日本語() {} }'.encode('cp932'))
    before = encoded.read_bytes()
    checks['cp932'] = any(r[3] == '日本語' for r in listjava.parse_files([str(encoded)], tmp, str(ROOT/'jdk8')))
    checks['source_unmodified'] = before == encoded.read_bytes()

out = ROOT/'source/websphere_test/results/ast_checks.json'
out.write_text(json.dumps(checks, indent=2), encoding='utf-8')
print(json.dumps(checks, indent=2))
assert all(checks.values()), checks
