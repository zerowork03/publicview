"""複数ファイルを、目次つきの 1 本（または上限 KB で分割した複数本）の Markdown にまとめる。
外部コマンド・ネットワーク・サードパーティ パッケージ不使用（標準ライブラリのみ）。

使い方:
    python pack_markdown.py <file1> [<file2> ...] [--root <root>] [--max-kb <n>] [--out <out_dir>]

出力: <out_dir>/pack_<日時>.md （--max-kb 指定時は pack_<日時>_01.md, _02.md, ...）
"""
import argparse
import os
import re
import sys
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP

NL = '\r\n'
LANG = {'java': 'java', 'xml': 'xml', 'properties': 'properties', 'sql': 'sql', 'js': 'js', 'ts': 'ts', 'html': 'html',
        'css': 'css', 'json': 'json', 'yaml': 'yaml', 'yml': 'yaml', 'sh': 'sh', 'bat': 'bat', 'cmd': 'bat', 'ps1': 'ps1',
        'cs': 'cs', 'py': 'py', 'md': 'markdown', 'jsp': 'jsp', 'kt': 'kotlin', 'gradle': 'groovy'}


def read_text(path):
    with open(path, 'rb') as f:
        b = f.read()
    for enc in ('utf-8-sig', 'cp932'):
        try:
            return b.decode(enc)
        except UnicodeDecodeError:
            pass
    return b.decode('latin-1')


def to_slash(p):
    return p.replace('\\', '/')


def common_root(files):
    segs = [to_slash(f).split('/')[:-1] for f in files]
    min_len = min(len(s) for s in segs)
    diff = next((i for i in range(min_len) if len({s[i].lower() for s in segs}) > 1), min_len) if min_len > 0 else 0
    return ('/'.join(segs[0][:diff]) or '/') if diff > 0 else ''


def root_dir(files, root):
    if root:
        rr = os.path.abspath(root) if os.path.exists(root) else root
        return to_slash(rr).rstrip('/') or '/'
    return common_root(files)


def kb_text(size):
    return str((Decimal(size) / 1024).quantize(Decimal('0.1'), rounding=ROUND_HALF_UP))


def make_item(no, p, prefix):
    try:
        text = read_text(p)
    except Exception as e:
        text = '<< read error: %s >>' % e
    body = re.sub(r'\r?\n', NL, text.rstrip())
    lang = LANG.get(os.path.splitext(p)[1].lstrip('.').lower(), '')
    fence = '`' * max(3, max((len(m) for m in re.findall(r'`+', body)), default=0) + 1)
    lines = 0 if body == '' else body.count('\n') + 1
    try:
        size = os.path.getsize(p)
    except OSError:
        size = len(text.encode('utf-8', errors='replace'))
    s = to_slash(p)
    rel = s[len(prefix):] if prefix and s.lower().startswith(prefix.lower()) else s
    toc = '%d. [%s](#f%d)%s' % (no, re.sub(r'([\[\]])', r'\\\1', rel), no, NL)
    block = ('<a id="f%d"></a>%s## %d. %s%s`%s` ・ %d 行 ・ %s KB%s%s%s%s%s%s%s%s%s%s'
             % (no, NL, no, rel, NL, p, lines, kb_text(size), NL, NL, fence, lang, NL, body, NL, fence, NL, NL))
    return {'toc': toc, 'block': block, 'bytes': len((toc + block).encode('utf-8', errors='replace'))}


def split_parts(items, max_bytes, head_bytes):
    parts, cur, used = [], [], head_bytes
    for it in items:
        big = max_bytes > 0 and it['bytes'] > max_bytes
        over = max_bytes > 0 and used + it['bytes'] > max_bytes
        if (big or over) and cur:
            parts, cur, used = parts + [cur], [], head_bytes
        cur, used = cur + [it], used + it['bytes']
        if big:
            parts, cur, used = parts + [cur], [], head_bytes
    return parts + [cur] if cur else parts


def run(files, out_dir='.', max_kb=0, root=''):
    listed = [f for f in files if f]
    ok = [f for f in listed if os.path.isfile(f)]
    warns = [f for f in listed if f not in ok]
    if not ok:
        raise SystemExit('まとめるファイルがありません')
    os.makedirs(out_dir, exist_ok=True)
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    max_bytes = max(int(max_kb), 0) * 1024
    rdir = root_dir(ok, root)
    prefix = rdir.rstrip('/') + '/' if rdir else ''
    shown = rdir or '(なし: 絶対パス)'
    items = [make_item(i, p, prefix) for i, p in enumerate(ok, 1)]
    parts = split_parts(items, max_bytes, 400 + len(shown.encode('utf-8')))
    split = max_bytes > 0
    paths = []
    for n, group in enumerate(parts, 1):
        title = '# pack_' + stamp + (' (part %d/%d)' % (n, len(parts)) if split else '')
        count = str(len(group)) + (' (全体 %d)' % len(ok) if split else '')
        head = '%s%s%s作成: %s / ファイル数: %s / ルート: %s%s%s## 目次%s%s' % (title, NL, NL, now, count, shown, NL, NL, NL, NL)
        tail = ('## スキップしたファイル%s%s' % (NL, NL) + ''.join('- `%s`%s' % (w, NL) for w in warns) + NL) if n == len(parts) and warns else ''
        text = head + ''.join(g['toc'] for g in group) + NL + ''.join(g['block'] for g in group) + tail
        path = os.path.join(out_dir, ('pack_%s_%02d.md' % (stamp, n)) if split else 'pack_%s.md' % stamp)
        with open(path, 'wb') as f:
            f.write((text.rstrip() + NL).encode('utf-8', errors='replace'))
        paths.append(path)
        print('書きました: ' + path)
    return paths


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('files', nargs='+', help='まとめる対象ファイル（2つ以上可）')
    ap.add_argument('--root', default='', help='相対パス表示の基準フォルダ（省略時は共通の親フォルダ）')
    ap.add_argument('--max-kb', type=int, default=0, help='1本あたりの上限 KB。0 = 分割しない（既定）')
    ap.add_argument('--out', default='.', help='出力フォルダ（既定: カレント）')
    a = ap.parse_args()
    run(a.files, a.out, a.max_kb, a.root)


if __name__ == '__main__':
    sys.exit(main())
