"""Local Java syntax-tree inventory. Requires a full JDK and pack_tools_web/tools.
This utility is for preparing resources locally, not for Copilot execution.
"""
import argparse
from pathlib import Path
import sys

TOOLS_ROOT = Path(__file__).resolve().parents[1] / 'pack_tools_web'
if not (TOOLS_ROOT / 'tools/JavaSymbols.java').is_file():
    raise SystemExit('Run this utility locally with source/pack_tools_web present. Upload generated CSV/Markdown to Copilot instead.')
sys.path.insert(0, str(TOOLS_ROOT))
from tools.listjava import java_files, parse_file, parse_files, TYPE_KINDS
from tools.listjava import run as ast_run


def run(root, include_test=False, out_dir='.', jdk_path=''):
    result = ast_run(root, include_test, out_dir, print, jdk_path)
    return result['csv']


if __name__ == '__main__':
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('root')
    ap.add_argument('--include-test', action='store_true')
    ap.add_argument('--out', default='.')
    ap.add_argument('--jdk', default='')
    args = ap.parse_args()
    run(args.root, args.include_test, args.out, args.jdk)
