"""pack_files.ps1 の移植: ファイルを 1 つ (または指定 KB 分割) の Markdown にまとめる"""
import os
import re
from decimal import Decimal, ROUND_HALF_UP

from . import common as C

NL = C.NL
LANG = {'java': 'java', 'xml': 'xml', 'properties': 'properties', 'sql': 'sql', 'js': 'js', 'ts': 'ts', 'html': 'html',
        'css': 'css', 'json': 'json', 'yaml': 'yaml', 'yml': 'yaml', 'sh': 'sh', 'bat': 'bat', 'cmd': 'bat', 'ps1': 'ps1',
        'cs': 'cs', 'py': 'py', 'md': 'markdown', 'jsp': 'jsp', 'kt': 'kotlin', 'gradle': 'groovy'}


def to_slash(p):
    return p.replace('\\', '/')


def common_root(files):
    """全ファイルの共通の親フォルダ (フォルダ単位・大文字小文字無視)。なければ ''"""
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
    """1 ファイル → 目次の行とブロック (通し番号 f<no>)"""
    try:
        text = C.read_text(p)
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
    """上限を超えそうなら次のパートへ。1 ファイルが上限より大きければ単独。途中では切らない"""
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


def run(files, out_dir, max_kb=0, root='', log=lambda m: None, skipped=()):
    """files の順にまとめて pack_<日時>[_NN].md を out_dir に書く。書いたパスの一覧を返す"""
    listed = [f for f in files if f]
    ok = [f for f in listed if os.path.isfile(f)]
    warns = [f for f in listed if f not in ok] + list(skipped)
    if not ok:
        raise C.ToolError('まとめるファイルがありません')
    os.makedirs(out_dir, exist_ok=True)
    stamp, now = C.stamp(), C.now_text()
    max_bytes = max(int(max_kb), 0) * 1024
    rdir = root_dir(ok, root)
    prefix = rdir.rstrip('/') + '/' if rdir else ''
    shown = rdir or '(なし: 絶対パス)'
    log('%d ファイルを読んでいます (ルート: %s)' % (len(ok), shown))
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
        log('書きました: ' + path)
    return {'paths': paths, 'files': len(ok), 'skipped': warns, 'root': shown}
