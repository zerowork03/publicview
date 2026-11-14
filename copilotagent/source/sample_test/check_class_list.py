"""Checks that list_class.bat (class folder) gives the same symbols CSV as list_java.bat (source folder),
and that the comments CSV lists every comment of the sample sources.

  python check_class_list.py prepare --jdk <JDK folder> --src <java source root> --out <work folder>
      compiles the sources into <work folder>/classes (javac -g)
  python check_class_list.py compare --out <work folder>
      compares the newest CSVs in <work folder>/from_source and <work folder>/from_class

Known difference (cannot be recovered from .class files):
  - an explicit no-argument constructor with an empty body (e.g. "public Order() {}") is byte-for-byte the same
    as the compiler's default constructor, so CFR does not write it and it is missing from the class CSV.
  - line numbers are lines in the decompiled source.
  - comments are not stored in .class files. The class comments CSV only has the header comment that CFR
    always writes at the top of each file ("Decompiled with CFR ...").
"""
import argparse
import csv
from collections import Counter
from pathlib import Path
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / 'source/pack_tools_web'))
from tools import jdk  # noqa: E402

KEY = ('kind', 'package', 'class', 'method', 'signature', 'file', 'return_type', 'parameter_types')

# Every comment in source/sample_test/java_comments: (kind, file, line, end_line, text)
EXPECTED_COMMENTS = [
    ('block_comment', 'shop/Order.java', '1', '3', 'File header comment (before package).'),
    ('javadoc', 'shop/Order.java', '9', '12', '注文。明細の一覧と合計を持つ。 @author sample'),
    ('line_comment', 'shop/Order.java', '13', '13', '行コメント: クラスの補足'),
    ('line_comment', 'shop/Order.java', '15', '15', '明細 (行末コメントは次の宣言に含めない)'),
    ('javadoc', 'shop/Order.java', '17', '17', '空の注文を作る。'),
    ('line_comment', 'shop/Order.java', '21', '21', '明細を追加する'),
    ('block_comment', 'shop/Order.java', '27', '28', '複数をまとめて追加する (ブロックコメント・複数行)'),
    ('javadoc', 'shop/Order.java', '36', '36', '合計金額。'),
    ('line_comment', 'shop/Order.java', '37', '37', '税は含まない'),
    ('javadoc', 'shop/Order.java', '51', '51', '注文の明細。'),
    ('line_comment', 'shop/Order.java', '57', '57', '商品名・単価・個数'),
    ('javadoc', 'shop/Order.java', '65', '65', '注文の状態'),
    ('javadoc', 'shop/Order.java', '69', '69', '出荷済みか'),
    ('javadoc', 'shop/Priced.java', '5', '5', '金額を持つもの。'),
    ('line_comment', 'shop/Priced.java', '7', '7', '合計金額を返す'),
    ('javadoc', 'shop/Priced.java', '10', '10', '税込み金額 (default メソッド)'),
    ('javadoc', 'shop/Priced.java', '15', '15', '名前ごとの金額 (ジェネリクス)'),
    ('javadoc', 'shop/Tricky.java', '3', '3', '文字列やコメント内の記号の扱い'),
    ('line_comment', 'shop/Tricky.java', '5', '5', 'URL の後ろのコメント'),
    ('block_comment', 'shop/Tricky.java', '9', '9', 'メソッド内のコメント'),
    ('block_comment', 'shop/Tricky.java', '10', '10', '文の後ろ'),
    ('line_comment', 'shop/Tricky.java', '13', '13', '最後の行のコメント (改行なし)'),
]


def prepare(a):
    javac = jdk.find_tool('javac', a.jdk)
    if not javac:
        print('ERROR: javac not found in ' + a.jdk)
        return 1
    src = Path(a.src)
    classes = Path(a.out) / 'classes'
    classes.mkdir(parents=True, exist_ok=True)
    files = sorted(str(p) for p in src.rglob('*.java'))
    p = subprocess.run([javac, '-encoding', 'UTF-8', '-g', '-d', str(classes)] + files,
                       capture_output=True, env=jdk.child_env())
    if p.returncode:
        print(p.stdout.decode('utf-8', 'replace') + p.stderr.decode('utf-8', 'replace'))
        return 1
    print('Compiled %d sources -> %s (%d .class files)' % (len(files), classes, len(list(classes.rglob('*.class')))))
    return 0


def newest_csv(folder, prefix):
    found = sorted(Path(folder).glob(prefix + '_*.csv'), key=lambda p: p.stat().st_mtime)
    if not found:
        raise SystemExit('ERROR: no %s CSV in %s' % (prefix, folder))
    with open(found[-1], encoding='utf-8-sig', newline='') as f:
        return found[-1], list(csv.reader(f))


def compare(a):
    out = Path(a.out)
    src_path, src = newest_csv(out / 'from_source', 'symbols')
    cls_path, cls = newest_csv(out / 'from_class', 'symbols')
    _, src_com = newest_csv(out / 'from_source', 'comments')
    _, cls_com = newest_csv(out / 'from_class', 'comments')
    print('Source CSV: ' + str(src_path))
    print('Class CSV:  ' + str(cls_path))
    header, src_rows, cls_rows = src[0], src[1:], cls[1:]
    key = lambda r: tuple(dict(zip(header, r))[k] for k in KEY)
    only_src = Counter(map(key, src_rows)) - Counter(map(key, cls_rows))
    only_cls = Counter(map(key, cls_rows)) - Counter(map(key, src_rows))
    known = Counter({k: n for k, n in only_src.items() if k[0] == 'constructor' and k[4] == '<init>()'})
    unexpected_src = only_src - known
    got = [(r[0], r[1].replace('\\', '/'), r[2], r[3], r[4]) for r in src_com[1:]]
    missing = [c for c in EXPECTED_COMMENTS if c not in got]
    extra = [c for c in got if c not in EXPECTED_COMMENTS]
    checks = [
        ('symbols: same columns', src[0] == cls[0], ', '.join(src[0])),
        ('symbols: same declarations (kind/package/class/method/signature/file/types)',
         not unexpected_src and not only_cls,
         'only in source: %s / only in class: %s' % (sorted(unexpected_src), sorted(only_cls))),
        ('symbols: known difference only (explicit empty no-arg constructor)', True,
         ', '.join('%s.%s' % (k[2], k[4]) for k in sorted(known)) or 'none'),
        ('comments: same columns', src_com[0] == cls_com[0], ', '.join(src_com[0])),
        ('comments: all %d comments of the source, as they are' % len(EXPECTED_COMMENTS),
         not missing and not extra, 'missing: %s / extra: %s' % (missing, extra)),
        ('comments: // and /* inside string literals are not comments',
         not any('not a comment' in c[4] for c in got), ''),
        ('comments: class CSV has only CFR\'s header (no original comments in .class files)',
         all(r[4].startswith('Decompiled with CFR') for r in cls_com[1:]),
         '%d rows: %s' % (len(cls_com) - 1, sorted({r[4] for r in cls_com[1:]}))),
    ]
    for name, ok, detail in checks:
        print('%s  %s%s' % ('PASS' if ok else 'FAIL', name, ('  [' + detail + ']') if detail else ''))
    return 0 if all(ok for _, ok, _ in checks) else 1


def main():
    for s in (sys.stdout, sys.stderr):
        s.reconfigure(errors="replace")   # never crash on characters the console cannot show
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest='cmd', required=True)
    p = sub.add_parser('prepare')
    p.add_argument('--jdk', required=True)
    p.add_argument('--src', required=True)
    p.add_argument('--out', required=True)
    c = sub.add_parser('compare')
    c.add_argument('--out', required=True)
    a = ap.parse_args()
    return prepare(a) if a.cmd == 'prepare' else compare(a)


if __name__ == '__main__':
    sys.exit(main())
