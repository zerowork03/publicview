"""java / javap の探索と実行"""
import glob
import os
import shutil
import subprocess
import sys

from . import common as C

WIN = sys.platform == 'win32'
NOWIN = getattr(subprocess, 'CREATE_NO_WINDOW', 0) if WIN else 0

# 自動で探す場所 (新しい版を先に)
GLOBS = [r'C:\Program Files\Java\jdk*\bin', r'C:\Program Files (x86)\Java\jdk*\bin',
         r'C:\Program Files\Eclipse Adoptium\*\bin', r'C:\Program Files\Microsoft\jdk*\bin',
         r'C:\Program Files\Amazon Corretto\*\bin', r'C:\Program Files\Zulu\*\bin']


def _override_dirs(override):
    """設定の JDK パス (JDK のフォルダ・bin・実行ファイルのどれでも可) → 探すフォルダ"""
    ov = (override or '').strip().strip('"')
    return [] if not ov else [os.path.dirname(ov)] if os.path.isfile(ov) else [ov, os.path.join(ov, 'bin')]


def _dirs(override):
    """探す順: 設定の JDK パス → JAVA_HOME\\bin → PATH (javap・java) → 既定の場所"""
    home = os.environ.get('JAVA_HOME', '')
    on_path = [os.path.dirname(p) for p in (shutil.which('javap'), shutil.which('java')) if p]
    globbed = [d for g in GLOBS for d in sorted(glob.glob(g), reverse=True)]
    return _override_dirs(override) + ([os.path.join(home, 'bin')] if home else []) + on_path + globbed


def find_tool(name, override=''):
    """name ('java' / 'javap') の実行ファイルのパス。なければ None"""
    cands = [os.path.join(d, e) for d in _dirs(override) for e in (name + '.exe', name)]
    found = next((c for c in cands if os.path.isfile(c)), None)
    return found or shutil.which(name)


def run(argv, stdout=subprocess.PIPE, stderr=subprocess.PIPE):
    """shell なしで実行し (終了コード, 標準出力のバイト, 標準エラーのバイト) を返す"""
    r = subprocess.run(argv, stdin=subprocess.DEVNULL, stdout=stdout, stderr=stderr, creationflags=NOWIN)
    return r.returncode, r.stdout, r.stderr


def javap(path, args, logfn=None):
    """javap を実行して標準出力の文字列を返す (標準エラーは 'javap stderr: ' 付きで記録)"""
    argv = [path, '-J-Dfile.encoding=UTF-8', '-J-Dsun.stdout.encoding=UTF-8'] + list(args)
    _, out, err = run(argv)
    if logfn:
        for l in (x for x in C.decode_bytes(err).splitlines() if x.strip()):
            logfn('javap stderr: ' + l)
    return C.decode_bytes(out)


def javap_batched(path, flags, items, logfn=None):
    """コマンドラインが長くならないよう約 7000 文字ごとに分けて実行し、出力を改行でつなぐ"""
    base = sum(len(f) for f in flags) + 100
    return '\n'.join(javap(path, list(flags) + c, logfn) for c in C.chunks(items, base))
