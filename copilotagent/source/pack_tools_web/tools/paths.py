"""サーバー側パスピッカー (ブラウザは絶対パスを渡せないため、フォルダ・ファイルの一覧を返す)"""
import os
import string
import sys

from . import common as C

WIN = sys.platform == 'win32'
LIMIT = 5000


def normalize(s):
    """貼り付けたパスの整形: 前後の空白・引用符を除き、'C:' だけなら 'C:\\' にする"""
    t = (s or '').strip().strip('"').strip("'").strip()
    return t + os.sep if WIN and len(t) == 2 and t[1] == ':' else t


def roots():
    """Windows は存在するドライブ A-Z、それ以外は /。ホームも添える"""
    drives = [d for d in (c + ':\\' for c in string.ascii_uppercase) if os.path.exists(d)] if WIN else ['/']
    home = os.path.expanduser('~')
    return [{'name': d, 'path': d} for d in drives] + ([{'name': 'ホーム', 'path': home}] if os.path.isdir(home) else [])


def _parent(p, pm=os.path):
    """親フォルダ。ルート ('C:\\' や '/') は '' (画面側でドライブ選択・ホームへ)"""
    s = p.rstrip('\\/')
    q = pm.dirname(s) if s else ''
    q = q + pm.sep if len(q) == 2 and q[1] == ':' else q
    return '' if not q or pm.dirname(p) == p or q.rstrip('\\/') == s else q


def _ext_ok(name, exts):
    return not exts or name.lower().endswith(tuple(e.lower() for e in exts))


def list_dir(path, exts=()):
    """フォルダの中身: {path, parent, dirs, files:[{name,size}], truncated}。path が空ならホーム"""
    p = normalize(path) or os.path.expanduser('~')
    p = os.path.abspath(p)
    if not os.path.isdir(p):
        raise C.ToolError('フォルダが見つかりません: ' + p)
    try:
        entries = list(os.scandir(p))
    except OSError as e:
        raise C.ToolError('フォルダを開けません: %s (%s)' % (p, e.strerror or e))

    def is_dir(e):
        try:
            return e.is_dir()
        except OSError:
            return False

    def size(e):
        try:
            return e.stat().st_size
        except OSError:
            return 0
    dirs = sorted((e.name for e in entries if is_dir(e)), key=C.sort_key)
    files = sorted((e for e in entries if not is_dir(e) and _ext_ok(e.name, exts)), key=lambda e: C.sort_key(e.name))
    return {'path': p, 'parent': _parent(p), 'dirs': dirs[:LIMIT],
            'files': [{'name': e.name, 'size': size(e)} for e in files[:LIMIT]],
            'truncated': len(dirs) > LIMIT or len(files) > LIMIT}


def expand(path, exts=()):
    """フォルダ配下の該当ファイルを再帰で集める (上限あり)"""
    p = os.path.abspath(normalize(path))
    if not os.path.isdir(p):
        raise C.ToolError('フォルダが見つかりません: ' + p)
    found = sorted((os.path.join(d, f) for d, _, fs in os.walk(p) for f in fs if _ext_ok(f, exts)), key=C.sort_key)
    return {'files': found[:LIMIT], 'truncated': len(found) > LIMIT, 'total': len(found)}
