"""各ツール共通の補助 (ps1 の挙動に合わせた読み書き・並べ順・分割)"""
import re
from datetime import datetime
from functools import reduce

NL = '\r\n'


class ToolError(Exception):
    """利用者に見せる失敗 (メッセージはそのまま画面に出す)"""


def stamp():
    return datetime.now().strftime('%Y%m%d_%H%M%S')


def now_text():
    return datetime.now().strftime('%Y-%m-%d %H:%M:%S')


def decode_bytes(b):
    """UTF-8 厳密 → cp932 → UTF-8 (置換)"""
    for enc in ('utf-8', 'cp932'):
        try:
            return b.decode(enc)
        except UnicodeDecodeError:
            pass
    return b.decode('utf-8', errors='replace')


def read_text(path):
    """テキストの読み込み: UTF-8 (BOM 可) → cp932 → latin-1"""
    with open(path, 'rb') as f:
        b = f.read()
    for enc in ('utf-8-sig', 'cp932'):
        try:
            return b.decode(enc)
        except UnicodeDecodeError:
            pass
    return b.decode('latin-1')


def write_lines(path, lines, bom=False):
    """WriteAllLines 相当 (Windows の ps1 に合わせ CRLF・各行の後に改行)"""
    data = ''.join(l + NL for l in lines).encode('utf-8', errors='replace')
    with open(path, 'wb') as f:
        f.write((b'\xef\xbb\xbf' if bom else b'') + data)


def read_list_file(path):
    """pack の ListFile: 空行と # 始まりは無視、前後の空白は除く"""
    return [t for t in (l.strip() for l in read_text(path).splitlines()) if t and not t.startswith('#')]


def esc(s):
    """CSV の 1 項目 (", 改行を含むときだけ引用)"""
    if s is None:
        return ''
    s = str(s)
    return '"' + s.replace('"', '""') + '"' if re.search(r'[",\r\n]', s) else s


def sort_key(s):
    """Sort-Object (大文字小文字を無視した文化依存順) の近似"""
    return (s.casefold(), s)


def chunks(items, base, limit=7000):
    """文字数の上限でひとまとまりずつに分ける (各要素 +3 文字として数える)"""
    def step(acc, it):
        out, cur, n = acc
        if cur and n + len(it) + 3 > limit:
            return out + [cur], [it], base + len(it) + 3
        return out, cur + [it], n + len(it) + 3
    out, cur, _ = reduce(step, items, ([], [], base))
    return out + [cur] if cur else out
