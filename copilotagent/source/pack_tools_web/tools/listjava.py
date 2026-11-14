"""Java declaration inventory via JDK syntax trees, without regex source parsing.

- run()         : Java source folder -> symbols CSV + comments CSV
- run_classes() : class folder or .jar -> CFR decompile -> same analysis -> symbols CSV + comments CSV (same columns)

symbols  : classes / methods / constructors from the JDK syntax tree
comments : every comment from javac's tokenizer, listed on its own (not linked to classes or methods)
"""
import base64
import os
from pathlib import Path
import subprocess
import tempfile
import zipfile
from . import common as C
from . import jdk

TYPE_KINDS = {'class', 'interface', 'enum', 'record', 'annotation_type'}
HEADER = ['kind', 'package', 'class', 'method', 'signature', 'file', 'line', 'return_type', 'parameter_types']
COMMENT_HEADER = ['kind', 'file', 'line', 'end_line', 'text']
# javac's tokenizer is internal API; JDK 9+ needs it exported to the helper (JDK 8 uses lib/tools.jar)
EXPORTS = [x for m in ('api', 'parser', 'util')
           for x in ('--add-exports', 'jdk.compiler/com.sun.tools.javac.%s=ALL-UNNAMED' % m)]
EXCLUDE = {'target', 'build', '.git', 'out', 'bin', 'node_modules'}
CFR_JAR = str(Path(__file__).resolve().parents[1] / 'lib' / 'cfr.jar')


def java_files(root, exclude_test=True, exclude_dirs=EXCLUDE):
    result = []
    for directory, dirs, files in os.walk(root):
        dirs[:] = [d for d in dirs if d.lower() not in exclude_dirs
                   and not (exclude_test and d.lower() in {'test', 'tests'})]
        result.extend(os.path.join(directory, f) for f in files if f.lower().endswith('.java'))
    return sorted(result, key=C.sort_key)


def parse_files(files, root, jdk_path='', skipped=None, comments=None):
    """Parse declarations only; dependency jars and successful type resolution are not required.
    skipped=None : any syntax error stops the whole run (no partial inventory).
    skipped=[]   : files with syntax errors are skipped and appended as (relative path, message).
    comments=[]  : comment rows (kind, file, line, end_line, text) are appended."""
    javac, java = jdk.find_tool('javac', jdk_path), jdk.find_tool('java', jdk_path)
    if not javac or not java:
        raise C.ToolError('AST analysis requires a full JDK (java and javac). Set the JDK path.')
    helper = Path(__file__).with_name('JavaSymbols.java')

    def execute(args):
        try:
            p = subprocess.run([str(a) for a in args], capture_output=True, creationflags=jdk.NOWIN,
                               env=jdk.child_env(), timeout=600)
        except subprocess.TimeoutExpired as e:
            raise C.ToolError('Java AST analysis timed out. Check the selected JDK.') from e
        if p.returncode:
            raise C.ToolError('Java AST analysis failed:\n' + C.decode_bytes(p.stderr))
        return p

    with tempfile.TemporaryDirectory(prefix='java_symbols_') as temp:
        base = Path(temp)
        tools_jar = Path(javac).resolve().parents[1] / 'lib/tools.jar'
        jdk8 = tools_jar.is_file()
        compiler_path = ['-cp', str(tools_jar)] if jdk8 else EXPORTS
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
        classpath = str(base) + (os.pathsep + str(tools_jar) if jdk8 else '')
        p = execute([java] + ([] if jdk8 else EXPORTS) + ['-cp', classpath, 'JavaSymbols', paths]
                    + (['--lenient'] if skipped is not None else []))
        rows = []
        for line in p.stdout.decode('ascii').splitlines():
            marker, *cells = line.split('\t')
            row = [base64.b64decode(c).decode('utf-8') for c in cells]
            if marker == 'S':
                row[5] = originals[os.path.normcase(str(Path(row[5]).resolve()))]
                rows.append(tuple(row))
            elif marker == 'C' and comments is not None:
                row[1] = originals[os.path.normcase(str(Path(row[1]).resolve()))]
                comments.append(tuple(row))
        if skipped is not None:
            for line in C.decode_bytes(p.stderr).splitlines():
                parts = line.split('\t')
                if len(parts) == 3 and parts[0] == 'SKIP':
                    key = os.path.normcase(str(Path(parts[1]).resolve()))
                    skipped.append((originals.get(key, parts[1]), parts[2]))
        return rows


def parse_file(path, root, jdk_path=''):
    return parse_files([path], root, jdk_path)


def write_csv(rows, comments, leaf, out_dir, log=lambda m: None):
    """symbols_<leaf>_<time>.csv and comments_<leaf>_<time>.csv"""
    os.makedirs(out_dir, exist_ok=True)
    stamp = C.stamp()
    out = os.path.join(out_dir, 'symbols_%s_%s.csv' % (leaf, stamp))
    C.write_lines(out, [','.join(HEADER)] + [','.join(map(C.esc, r)) for r in rows], bom=True)
    cout = os.path.join(out_dir, 'comments_%s_%s.csv' % (leaf, stamp))
    C.write_lines(cout, [','.join(COMMENT_HEADER)] + [','.join(map(C.esc, r)) for r in comments], bom=True)
    types = sum(r[0] in TYPE_KINDS for r in rows)
    methods = sum(r[0] == 'method' for r in rows)
    constructors = sum(r[0] == 'constructor' for r in rows)
    kinds = {k: sum(c[0] == k for c in comments) for k in ('javadoc', 'line_comment', 'block_comment')}
    log('Types %d / methods %d / constructors %d' % (types, methods, constructors))
    log('Comments %d (javadoc %d / line %d / block %d)' % (len(comments), kinds['javadoc'], kinds['line_comment'],
                                                          kinds['block_comment']))
    return {'types': types, 'methods': methods, 'constructors': constructors, 'csv': out,
            'comments': len(comments), 'comments_csv': cout}


def _leaf(path):
    return os.path.basename(path.rstrip('\\/')) or 'root'


def run(root, include_test=False, out_dir='.', log=lambda m: None, jdk_path=''):
    root = os.path.abspath(root)
    if not os.path.isdir(root):
        raise C.ToolError('Source folder not found: ' + root)
    files = java_files(root, not include_test)
    if not files:
        raise C.ToolError('No Java sources found: ' + root)
    log('JDK AST: parsing %d Java sources' % len(files))
    comments = []
    rows = parse_files(files, root, jdk_path, comments=comments)
    result = write_csv(rows, comments, _leaf(root), out_dir, log)
    return dict(result, files=len(files))


def run_classes(target, out_dir='.', log=lambda m: None, jdk_path='', cfr=CFR_JAR):
    """Class folder (package root, e.g. WEB-INF/classes) or .jar -> CFR -> syntax tree -> CSV.
    The decompiled sources are kept in out_dir/decompiled_<name>_<time>/ (file column is relative to it).
    The comments CSV lists the comments found in the decompiled sources as they are. Comments are not stored in
    .class files, so normally only CFR's file header ("Decompiled with CFR ...") is listed
    (CFR's other notes are turned off with --comments false; the header cannot be turned off)."""
    target = os.path.abspath(target)
    java = jdk.find_tool('java', jdk_path)
    if not java:
        raise C.ToolError('java not found in the JDK folder: %s' % jdk_path)
    if not os.path.isfile(cfr):
        raise C.ToolError('CFR not found: ' + cfr)
    is_dir = os.path.isdir(target)
    if not is_dir and not (os.path.isfile(target) and target.lower().endswith('.jar')):
        raise C.ToolError('Class folder or .jar not found: ' + target)
    os.makedirs(out_dir, exist_ok=True)
    leaf = _leaf(os.path.splitext(target)[0] if not is_dir else target)
    decompiled = os.path.join(out_dir, 'decompiled_%s_%s' % (leaf, C.stamp()))
    with tempfile.TemporaryDirectory(prefix='class_list_') as temp:
        jar = target
        if is_dir:
            classes = sorted(os.path.join(d, f) for d, _, fs in os.walk(target) for f in fs if f.lower().endswith('.class'))
            if not classes:
                raise C.ToolError('No .class files found: ' + target)
            log('Classes: %d .class files' % len(classes))
            jar = os.path.join(temp, 'classes.jar')   # CFR reads one jar and restores the package folders
            with zipfile.ZipFile(jar, 'w', zipfile.ZIP_DEFLATED) as z:
                for c in classes:
                    z.write(c, os.path.relpath(c, target).replace(os.sep, '/'))
        log('CFR: decompiling to ' + decompiled)
        rc, _, err = jdk.run([java, '-jar', cfr, jar, '--outputdir', decompiled,
                              '--caseinsensitivefs', 'true', '--comments', 'false', '--silent', 'true'])
    if rc != 0:
        raise C.ToolError('CFR failed (exit %d):\n%s' % (rc, C.decode_bytes(err)))
    files = java_files(decompiled, exclude_test=False, exclude_dirs=set())
    if not files:
        raise C.ToolError('CFR produced no Java sources: ' + decompiled)
    log('JDK AST: parsing %d decompiled Java sources' % len(files))
    skipped, comments = [], []
    rows = parse_files(files, decompiled, jdk_path, skipped, comments)
    for name, msg in skipped:
        log('SKIP (syntax error in decompiled source): %s  %s' % (name, msg))
    result = write_csv(rows, comments, leaf, out_dir, log)
    return dict(result, files=len(files), skipped=skipped, decompiled=decompiled)
