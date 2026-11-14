"""java / javac / javap の場所決めと実行

探すのは「指定された JDK フォルダ」だけ。PATH・JAVA_HOME などの環境変数や
C:\\Program Files の自動探索は使わない (どの JDK で動いたか分からなくなるのを防ぐため)。
"""
import os
import subprocess
import sys

from . import common as C

WIN = sys.platform == 'win32'
NOWIN = getattr(subprocess, 'CREATE_NO_WINDOW', 0) if WIN else 0

# java / javac の動作を変えてしまう環境変数。子プロセスには渡さない
JAVA_ENV_VARS = {'CLASSPATH', 'JAVA_HOME', 'JAVA_TOOL_OPTIONS', '_JAVA_OPTIONS', 'JDK_JAVA_OPTIONS'}


def child_env():
    """子プロセス用の環境変数 (Java 関係を取り除いたもの)"""
    return {k: v for k, v in os.environ.items() if k.upper() not in JAVA_ENV_VARS}


def _dirs(jdk_path):
    """JDK パス (JDK のフォルダ・bin・実行ファイルのどれでも可) → 探すフォルダ"""
    p = (jdk_path or '').strip().strip('"')
    if not p:
        return []
    return [os.path.dirname(p)] if os.path.isfile(p) else [os.path.join(p, 'bin'), p]


def find_tool(name, jdk_path=''):
    """name ('java' / 'javac' / 'javap') の実行ファイルのパス。jdk_path の中になければ None"""
    cands = [os.path.join(d, e) for d in _dirs(jdk_path) for e in (name + '.exe', name)]
    return next((os.path.abspath(c) for c in cands if os.path.isfile(c)), None)


def run(argv, stdout=subprocess.PIPE, stderr=subprocess.PIPE):
    """shell なしで実行し (終了コード, 標準出力のバイト, 標準エラーのバイト) を返す"""
    r = subprocess.run(argv, stdin=subprocess.DEVNULL, stdout=stdout, stderr=stderr,
                       creationflags=NOWIN, env=child_env())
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
