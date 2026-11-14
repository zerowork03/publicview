"""Class folder / .jar -> CFR decompile -> JDK syntax-tree inventory CSV (same columns as list_java.py).
Usage: python list_class.py <class_folder_or_jar> --out <out_dir> --jdk <JDK folder>
The JDK is taken only from --jdk (PATH / JAVA_HOME are not used).
"""
import argparse
from pathlib import Path
import sys

if sys.version_info < (3, 10):
    raise SystemExit('ERROR: Python 3.10 or later is required (this is %d.%d). '
                     'Edit PYTHON_EXE in config.bat.' % sys.version_info[:2])

TOOLS_ROOT = Path(__file__).resolve().parents[1] / 'pack_tools_web'
if not (TOOLS_ROOT / 'tools/JavaSymbols.java').is_file():
    raise SystemExit('Run this utility locally with source/pack_tools_web present.')
sys.path.insert(0, str(TOOLS_ROOT))
from tools import common as C
from tools import jdk
from tools.listjava import run_classes


def run(target, out_dir='.', jdk_path=''):
    return run_classes(target, out_dir, print, jdk_path)


def main():
    for s in (sys.stdout, sys.stderr):
        s.reconfigure(errors="replace")   # never crash on characters the console cannot show
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('target', help='class folder (package root, e.g. WEB-INF/classes) or .jar')
    ap.add_argument('--out', default='.')
    ap.add_argument('--jdk', default='', help='JDK folder that contains bin/java and bin/javac')
    args = ap.parse_args()
    target = args.target.strip().strip('"')
    out = str(Path(args.out.strip().strip('"')).resolve())
    java, javac = jdk.find_tool('java', args.jdk), jdk.find_tool('javac', args.jdk)
    print('Python: ' + sys.executable)
    print('JDK:    ' + (args.jdk or '(not set)'))
    print('Input:  ' + target)
    print('Output: ' + out)
    if not java or not javac:
        print('ERROR: JDK not found. Edit JDK_DIR in config.bat to the JDK folder '
              'containing bin\\java.exe and bin\\javac.exe.')
        return 1
    p = Path(target) if target else None
    if not p or not (p.is_dir() or (p.is_file() and p.suffix.lower() == '.jar')):
        print('ERROR: Class folder or .jar not found: ' + target)
        return 1
    try:
        r = run(str(p.resolve()), out, args.jdk)
    except C.ToolError as e:
        print('ERROR: ' + str(e))
        return 1
    print('Symbols CSV:  ' + r['csv'])
    print('Comments CSV: ' + r['comments_csv'])
    print('Decompiled:   ' + r['decompiled'])
    if r['skipped']:
        print('WARNING: %d decompiled file(s) could not be parsed and were skipped (see SKIP lines above).'
              % len(r['skipped']))
    print('Completed. .class files do not contain comments: the comments CSV normally has only '
          'the "Decompiled with CFR" header of each file.')
    return 0


if __name__ == '__main__':
    sys.exit(main())
