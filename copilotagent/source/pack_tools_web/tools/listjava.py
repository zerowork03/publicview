"""Java declaration inventory via JDK syntax trees, without regex source parsing."""
import base64
import os
from pathlib import Path
import subprocess
import tempfile
from . import common as C
from . import jdk

TYPE_KINDS = {'class', 'interface', 'enum', 'record', 'annotation_type'}
HEADER = ['kind', 'package', 'class', 'method', 'signature', 'file', 'line', 'return_type', 'parameter_types']
EXCLUDE = {'target', 'build', '.git', 'out', 'bin', 'node_modules'}


def java_files(root, exclude_test=True):
    result = []
    for directory, dirs, files in os.walk(root):
        dirs[:] = [d for d in dirs if d.lower() not in EXCLUDE
                   and not (exclude_test and d.lower() in {'test', 'tests'})]
        result.extend(os.path.join(directory, f) for f in files if f.lower().endswith('.java'))
    return sorted(result, key=C.sort_key)


def parse_files(files, root, jdk_path=''):
    """Parse declarations only; dependency jars and successful type resolution are not required."""
    javac, java = jdk.find_tool('javac', jdk_path), jdk.find_tool('java', jdk_path)
    if not javac or not java:
        raise C.ToolError('AST analysis requires a full JDK (java and javac). Set the JDK path.')
    helper = Path(__file__).with_name('JavaSymbols.java')

    def execute(args):
        try:
            p = subprocess.run([str(a) for a in args], capture_output=True, creationflags=jdk.NOWIN, timeout=90)
        except subprocess.TimeoutExpired as e:
            raise C.ToolError('Java AST analysis timed out. Check the selected JDK.') from e
        if p.returncode:
            raise C.ToolError('Java AST analysis failed:\n' + C.decode_bytes(p.stderr))
        return p.stdout

    with tempfile.TemporaryDirectory(prefix='java_symbols_') as temp:
        base = Path(temp)
        tools_jar = Path(javac).resolve().parents[1] / 'lib/tools.jar'
        compiler_path = ['-cp', str(tools_jar)] if tools_jar.is_file() else []
        execute([javac, *compiler_path, '-encoding', 'UTF-8', '-d', base, helper])
        manifest, originals = [], {}
        for i, f in enumerate(files):
            dest = base / str(i) / Path(f).name
            dest.parent.mkdir()
            dest.write_text(C.read_text(f), encoding='utf-8', newline='')
            manifest.append(str(dest))
            originals[os.path.normcase(str(dest.resolve()))] = os.path.relpath(f, root)
        paths = base / 'files.txt'
        paths.write_text('\n'.join(manifest), encoding='utf-8')
        classpath = str(base) + (os.pathsep + str(tools_jar) if tools_jar.is_file() else '')
        raw = execute([java, '-cp', classpath, 'JavaSymbols', paths]).decode('ascii')
        rows = []
        for line in raw.splitlines():
            row = [base64.b64decode(c).decode('utf-8') for c in line.split('\t')]
            row[5] = originals[os.path.normcase(str(Path(row[5]).resolve()))]
            rows.append(tuple(row))
        return rows


def parse_file(path, root):
    return parse_files([path], root)


def run(root, include_test=False, out_dir='.', log=lambda m: None, jdk_path=''):
    root = os.path.abspath(root)
    if not os.path.isdir(root):
        raise C.ToolError('Source folder not found: ' + root)
    files = java_files(root, not include_test)
    if not files:
        raise C.ToolError('No Java sources found: ' + root)
    log('JDK AST: parsing %d Java sources' % len(files))
    rows = parse_files(files, root, jdk_path)
    os.makedirs(out_dir, exist_ok=True)
    leaf = os.path.basename(root.rstrip('\\/')) or 'root'
    out = os.path.join(out_dir, 'symbols_%s_%s.csv' % (leaf, C.stamp()))
    C.write_lines(out, [','.join(HEADER)] + [','.join(map(C.esc, r)) for r in rows], bom=True)
    types = sum(r[0] in TYPE_KINDS for r in rows)
    methods = sum(r[0] == 'method' for r in rows)
    constructors = sum(r[0] == 'constructor' for r in rows)
    log('Types %d / methods %d / constructors %d' % (types, methods, constructors))
    return {'files': len(files), 'types': types, 'methods': methods, 'constructors': constructors, 'csv': out}
