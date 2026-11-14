"""file_pack Web 版: list_java / pack_files / decompile_java / trace_java のローカル Web アプリ
使い方: python app.py --jdk <JDKフォルダ> [--port 8060] [--no-browser]   (127.0.0.1 のみで待ち受ける)
JDK は --jdk (start.bat が config.bat の JDK_DIR を渡す) か画面の JDK パスだけを使う。PATH・JAVA_HOME は見ない。
"""
import argparse
import json
import mimetypes
import os
import re
import socket
import sys
import threading
import traceback
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import quote, unquote, urlparse

sys.path.insert(0, str(Path(__file__).resolve().parent))  # 埋め込み版 Python (._pth あり) は app.py のフォルダを読み込み先に入れないため

from tools import common as C
from tools import decompile, jdk, listjava, pack, paths, trace

BASE = Path(__file__).resolve().parent
DEFAULT_PORT = 8060
JOB_ID = re.compile(r'^[A-Za-z0-9_]+$')
MAX_BODY = 64 * 1024 * 1024
TYPES = {'.csv': 'text/csv; charset=utf-8', '.txt': 'text/plain; charset=utf-8', '.md': 'text/markdown; charset=utf-8',
         '.java': 'text/plain; charset=utf-8'}
DEFAULT_SETTINGS = {'jdk_path': '', 'last': {}}


class Job:
    def __init__(self, jid, tool, dir_name):
        self.id, self.tool, self.dir_name = jid, tool, dir_name
        self.status, self.lines, self.result, self.error = 'running', [], None, ''
        self.lock = threading.Lock()

    def log(self, msg):
        with self.lock:
            self.lines.append(str(msg))

    def snapshot(self, since):
        with self.lock:
            return {'id': self.id, 'tool': self.tool, 'status': self.status, 'log': self.lines[since:], 'total': len(self.lines),
                    'result': self.result, 'error': self.error, 'dir': self.dir_name}


class App:
    """設定・出力先・ジョブをまとめる (テストでは base を一時フォルダにして使う)"""

    def __init__(self, base=BASE, jdk_default=''):
        self.base = Path(base)
        self.jdk_default = jdk_default
        self.output = self.base / 'output'
        self.settings_path = self.base / 'settings.json'
        self.static = BASE / 'static'
        self.cfr = str(BASE / 'lib' / 'cfr.jar')
        self.jobs, self.lock = {}, threading.Lock()

    # ---- 設定 ----
    def settings(self):
        with self.lock:
            try:
                data = json.loads(self.settings_path.read_text(encoding='utf-8'))
            except (OSError, ValueError):
                data = {}
            data = data if isinstance(data, dict) else {}
            last = data.get('last') if isinstance(data.get('last'), dict) else {}
            return {'jdk_path': str(data.get('jdk_path', '')), 'last': {str(k): str(v) for k, v in last.items()}}

    def save_settings(self, body):
        cur = self.settings()
        new = {'jdk_path': str(body['jdk_path']).strip() if 'jdk_path' in body else cur['jdk_path'],
               'last': {**cur['last'], **{str(k): str(v) for k, v in (body.get('last') or {}).items()}}}
        with self.lock:
            tmp = self.settings_path.with_suffix('.tmp')
            tmp.write_text(json.dumps(new, ensure_ascii=False, indent=2), encoding='utf-8')
            os.replace(tmp, self.settings_path)
        return new

    def jdk_path(self):
        """画面で保存した JDK パス。空なら起動時の --jdk (config.bat の JDK_DIR)"""
        return self.settings()['jdk_path'] or self.jdk_default

    def tool(self, name):
        return jdk.find_tool(name, self.jdk_path())

    def state(self):
        java, javap = self.tool('java'), self.tool('javap')
        return {'settings': self.settings(), 'jdk_default': self.jdk_default, 'java': java, 'javap': javap, 'cfr': os.path.isfile(self.cfr),
                'win': sys.platform == 'win32', 'sep': os.sep, 'roots': paths.roots(), 'output': str(self.output)}

    # ---- ジョブ ----
    def new_job(self, tool, into=None, make_dir=True):
        with self.lock:
            base = '%s_%s' % (tool, C.stamp())
            jid = next(n for n in [base] + ['%s_%d' % (base, i) for i in range(2, 1000)]
                       if n not in self.jobs and not (self.output / n).exists())
            job = Job(jid, tool, into or jid)   # into = 既存の出力フォルダに追記 (trace の結果に md を足す)
            self.jobs[jid] = job
        if make_dir:
            (self.output / job.dir_name).mkdir(parents=True, exist_ok=True)
        return job

    def job_dir(self, job):
        return self.output / job.dir_name

    def finish_files(self, job, outputs):
        d = self.job_dir(job).resolve()
        rels = [(Path(p).resolve().relative_to(d).as_posix(), p) for p in outputs if Path(p).exists()]
        return [{'name': r, 'url': '/output/%s/%s' % (quote(job.dir_name), quote(r)), 'size': os.path.getsize(p)} for r, p in rels]

    def start(self, tool, fn, into=None, make_dir=True):
        """fn(job, out_dir) -> {'summary': [...], 'outputs': [...], 'extra': {...}} をスレッドで動かす"""
        job = self.new_job(tool, into, make_dir)

        def work():
            try:
                res = fn(job, self.job_dir(job))
                res['files'] = self.finish_files(job, res.pop('outputs', []))
                res['dir'] = str(self.job_dir(job))
                job.result, job.status = res, 'done'
            except (C.ToolError, ValueError) as e:
                job.error, job.status = str(e), 'error'
                job.log('エラー: ' + str(e))
            except Exception as e:
                job.error, job.status = '想定外のエラー: %s' % e, 'error'
                job.log(traceback.format_exc())
        threading.Thread(target=work, daemon=True).start()
        return {'job': job.id}

    # ---- 各ツール ----
    def run_list(self, body):
        root = paths.normalize(body.get('root'))

        def fn(job, out):
            r = listjava.run(root, bool(body.get('include_test')), str(out), job.log,
                             jdk_path=self.jdk_path())
            return {'summary': ['一覧を書きました。', '.java %d / 型 %d / メソッド %d' % (r['files'], r['types'], r['methods']),
                                'コメント %d 件 (comments_….csv)' % r['comments']],
                    'outputs': [r['csv'], r['comments_csv']], 'extra': {}}
        return self.start('list', fn)

    def run_pack(self, body):
        into = body.get('into_job')
        if into is not None and not (JOB_ID.match(str(into)) and (self.output / str(into)).is_dir()):
            raise ValueError('出力フォルダが見つかりません: %s' % into)
        files = [paths.normalize(f) for f in body.get('files') or []]
        if not files and into:
            lst = self.output / str(into) / 'trace_files.txt'
            files = C.read_list_file(str(lst)) if lst.is_file() else []
        root = paths.normalize(body.get('root'))
        max_kb = int(body.get('max_kb') or 0)

        def fn(job, out):
            r = pack.run(files, str(out), max_kb, root, job.log)
            return {'summary': ['Markdown (.md) にまとめました。', '%d ファイル → %d 本 / ルート: %s' % (r['files'], len(r['paths']), r['root'])]
                    + (['スキップ: %d 件' % len(r['skipped'])] if r['skipped'] else []), 'outputs': r['paths'], 'extra': {}}
        return self.start('pack', fn, into=str(into) if into else None)

    def run_decompile(self, body):
        targets = [paths.normalize(t) for t in body.get('targets') or []]
        java = self.tool('java')

        def fn(job, out):
            r = decompile.run(targets, str(out), java, self.cfr, job.log)
            return {'summary': ['逆コンパイルしました。', '成功: %d / 失敗: %d' % (r['ok'], r['ng']), '生成された .java: %d' % len(r['java_files'])],
                    'outputs': [r['log']], 'extra': {'java_files': r['java_files'], 'out_dir': str(out)}}
        return self.start('decompile', fn)

    def run_trace_classes(self, body):
        build, javap = [paths.normalize(b) for b in body.get('build') or []], self.tool('javap')

        def fn(job, out):
            names = trace.list_classes(build, javap, job.log)
            return {'summary': ['クラス %d 件' % len(names)], 'outputs': [], 'extra': {'classes': names}}
        return self.start('classes', fn, make_dir=False)
    def run_trace(self, body):
        build, javap = [paths.normalize(b) for b in body.get('build') or []], self.tool('javap')
        src, start = paths.normalize(body.get('src')), str(body.get('start') or '')
        depth, prefix = int(body.get('depth') if body.get('depth') not in (None, '') else 3), str(body.get('prefix') or '')

        def fn(job, out):
            r = trace.run(build, src, start, depth, prefix, str(out), javap, job.log)
            return {'summary': ['起点: ' + r['start'], '段数: %s' % ('無制限' if r['depth'] <= 0 else r['depth']), '到達クラス数: %d' % r['reached'],
                                '.java: %d 件 / ソースなし: %d 件' % (len(r['found']), len(r['no_source']))]
                    + (['(ソースなしのクラスは「ソースに戻す」タブで戻せます)'] if r['no_source'] else []),
                    'outputs': r['outputs'], 'extra': {'src': r['src'], 'found': len(r['found'])}}
        return self.start('trace', fn)

    def open_output(self, body):
        jid = str(body.get('job') or '')
        job = self.jobs.get(jid)
        if not job:
            raise ValueError('ジョブが見つかりません')
        if sys.platform == 'win32':
            os.startfile(str(self.job_dir(job)))
            return {'opened': True}
        return {'opened': False}

    def api(self, path, body):
        m = re.match(r'^/api/job/([A-Za-z0-9_]+)$', path)
        if m:
            job = self.jobs.get(m.group(1))
            if not job:
                raise ValueError('ジョブが見つかりません')
            return job.snapshot(int(body.get('since') or 0))
        table = {
            '/api/state': lambda b: self.state(),
            '/api/settings': self.save_settings,
            '/api/fs/roots': lambda b: {'roots': paths.roots()},
            '/api/fs/list': lambda b: paths.list_dir(b.get('path'), b.get('exts') or ()),
            '/api/fs/expand': lambda b: paths.expand(b.get('path'), b.get('exts') or ()),
            '/api/list/start': self.run_list, '/api/pack/start': self.run_pack, '/api/decompile/start': self.run_decompile,
            '/api/trace/classes': self.run_trace_classes, '/api/trace/start': self.run_trace,
            '/api/open_output': self.open_output,
        }
        if path not in table:
            raise LookupError(path)
        return table[path](body)


class Handler(BaseHTTPRequestHandler):
    server_version = 'FilePackWeb'

    def log_message(self, fmt, *args):
        pass

    def _send(self, code, data, ctype, extra=()):
        self.send_response(code)
        self.send_header('Content-Type', ctype)
        self.send_header('Content-Length', str(len(data)))
        self.send_header('X-Content-Type-Options', 'nosniff')
        self.send_header('Cache-Control', 'no-store')
        for k, v in extra:
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(data)

    def _json(self, code, obj):
        self._send(code, json.dumps(obj, ensure_ascii=False).encode('utf-8'), 'application/json; charset=utf-8')

    def _host_ok(self):
        return self.headers.get('Host', '') in self.server.allowed_hosts

    def do_GET(self):
        if not self._host_ok():
            return self._json(403, {'error': 'Host が許可されていません'})
        path = unquote(urlparse(self.path).path)
        if path == '/':
            return self._file(self.server.app.static / 'index.html', False)
        if path.startswith('/static/'):
            return self._file(self.server.app.static / path[len('/static/'):], False)
        if path.startswith('/output/'):
            return self._file(self.server.app.output / path[len('/output/'):], True)
        self._json(404, {'error': 'not found'})

    def _file(self, p, attach):
        """許可したフォルダの外 (.. や絶対パス) は 404"""
        root = (self.server.app.output if attach else self.server.app.static).resolve()
        try:
            real = p.resolve()
            ok = real.is_file() and real.is_relative_to(root) and '\x00' not in str(p)
        except (OSError, ValueError):
            ok = False
        if not ok:
            return self._json(404, {'error': 'not found'})
        ctype = TYPES.get(real.suffix.lower()) or (mimetypes.guess_type(real.name)[0] or 'application/octet-stream')
        ctype += '; charset=utf-8' if ctype.startswith('text/') and 'charset' not in ctype else ''
        extra = [('Content-Disposition', "attachment; filename*=UTF-8''" + quote(real.name))] if attach else []
        self._send(200, real.read_bytes(), ctype, extra)

    def do_POST(self):
        if not self._host_ok():
            return self._json(403, {'error': 'Host が許可されていません'})
        origin = self.headers.get('Origin')
        if origin and urlparse(origin).netloc != self.headers.get('Host'):
            return self._json(403, {'error': 'Origin が許可されていません'})
        if not self.headers.get('Content-Type', '').lower().startswith('application/json'):
            return self._json(415, {'error': 'JSON で送ってください'})
        n = int(self.headers.get('Content-Length') or 0)
        if n > MAX_BODY:
            return self._json(413, {'error': '大きすぎます'})
        try:
            body = json.loads(self.rfile.read(n) or b'{}')
            if not isinstance(body, dict):
                raise ValueError('JSON のオブジェクトを送ってください')
            self._json(200, self.server.app.api(urlparse(self.path).path, body))
        except LookupError:
            self._json(404, {'error': 'not found'})
        except (C.ToolError, ValueError) as e:
            self._json(400, {'error': str(e)})
        except Exception as e:
            self._json(500, {'error': '想定外のエラー: %s' % e})


class Server(ThreadingHTTPServer):
    allow_reuse_address = False   # Windows では既定の再利用だと使用中のポートにも bind できてしまう
    daemon_threads = True

    def server_bind(self):
        if sys.platform == 'win32':
            self.socket.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
        super().server_bind()


def make_server(port=DEFAULT_PORT, base=BASE, tries=50, jdk_default=''):
    """port から順に試して bind したサーバーを返す (app / allowed_hosts / port を載せる)"""
    for p in range(port, port + tries):
        try:
            srv = Server(('127.0.0.1', p), Handler)
        except OSError:
            continue
        srv.app, srv.port = App(base, jdk_default), p
        srv.allowed_hosts = {'127.0.0.1:%d' % p, 'localhost:%d' % p}
        return srv
    raise OSError('使えるポートがありません (%d から %d 個試しました)' % (port, tries))


def main():
    ap = argparse.ArgumentParser(description='file_pack Web 版')
    ap.add_argument('--port', type=int, default=DEFAULT_PORT)
    ap.add_argument('--no-browser', action='store_true')
    ap.add_argument('--jdk', default='', help='JDK フォルダ (bin\\java.exe などがある所)')
    a = ap.parse_args()
    for s in (sys.stdout, sys.stderr):
        s.reconfigure(errors='replace')
    srv = make_server(a.port, jdk_default=a.jdk.strip().strip('"'))
    url = 'http://127.0.0.1:%d/' % srv.port
    print('file_pack Web 版: %s  (終了は Ctrl+C)' % url)
    print('Python: %s' % sys.executable)
    print('JDK:    %s' % (a.jdk or '(未指定: 画面の JDK パスを設定してください)'))
    sys.stdout.flush()   # 画面やパイプにすぐ出す (起動確認用)
    if not a.no_browser:
        webbrowser.open(url)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        srv.server_close()


if __name__ == '__main__':
    main()
