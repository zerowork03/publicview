"""Local Java syntax-tree inventory. Requires a full JDK and pack_tools_web/tools.
This utility is for preparing resources locally, not for Copilot execution.
Usage: python list_java.py <source_root> --out <out_dir> --jdk <JDK folder>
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
    raise SystemExit('Run this utility locally with source/pack_tools_web present. Upload generated CSV/Markdown to Copilot instead.')
sys.path.insert(0, str(TOOLS_ROOT))
from tools import common as C
from tools import jdk
from tools.listjava import java_files, parse_file, parse_files, TYPE_KINDS
from tools.listjava import run as ast_run


def run(root, include_test=False, out_dir='.', jdk_path=''):
    result = ast_run(root, include_test, out_dir, print, jdk_path)
    return result['csv']


def main():
    for s in (sys.stdout, sys.stderr):
        s.reconfigure(errors="replace")   # never crash on characters the console cannot show
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('root')
    ap.add_argument('--include-test', action='store_true')
    ap.add_argument('--out', default='.')
    ap.add_argument('--jdk', default='', help='JDK folder that contains bin/java and bin/javac')
    args = ap.parse_args()
    root = args.root.strip().strip('"')
    out = str(Path(args.out.strip().strip('"')).resolve())
    java, javac = jdk.find_tool('java', args.jdk), jdk.find_tool('javac', args.jdk)
    print('Python: ' + sys.executable)
    print('JDK:    ' + (args.jdk or '(not set)'))
    print('Source: ' + root)
    print('Output: ' + out)
    if not java or not javac:
        print('ERROR: JDK not found. Edit JDK_DIR in config.bat to the JDK folder '
              'containing bin\\java.exe and bin\\javac.exe.')
        return 1
    if not root or not Path(root).is_dir():
        print('ERROR: Source folder not found: ' + root)
        return 1
    try:
        r = ast_run(str(Path(root).resolve()), args.include_test, out, print, args.jdk)
    except C.ToolError as e:
        print('ERROR: ' + str(e))
        return 1
    print('Symbols CSV:  ' + r['csv'])
    print('Comments CSV: ' + r['comments_csv'])
    print('Completed. Symbols: classes, methods, constructors (syntax tree). Comments: every comment (javac tokenizer).')
    return 0


if __name__ == '__main__':
    sys.exit(main())
