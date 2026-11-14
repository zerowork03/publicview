"""decompile_java.ps1 の移植: .class / .jar を CFR で Java ソースに戻す"""
import os
import subprocess
from functools import reduce

from . import common as C
from . import jdk


def unique_names(targets):
    """各入力の出力サブフォルダ名 (拡張子なしのファイル名。重複は _2, _3 ... を付ける)"""
    def step(acc, t):
        used, out = acc
        base = os.path.splitext(os.path.basename(t))[0]
        name = next(n for n in (base,) + tuple('%s_%d' % (base, i) for i in range(2, len(targets) + 3)) if n.lower() not in used)
        return used | {name.lower()}, out + [(t, name)]
    return reduce(step, targets, (frozenset(), []))[1]


def java_files(folder):
    return sorted(os.path.join(d, f) for d, _, fs in os.walk(folder) for f in fs if f.lower().endswith('.java'))


def run(targets, out_dir, java, cfr, log=lambda m: None):
    """targets を整列して 1 つずつ CFR にかける。出力は out_dir/<名前>/ 、記録は _decompile_log.txt"""
    if not os.path.isfile(cfr):
        raise C.ToolError('CFR が見つかりません。\n%s\n\nzip をフォルダごと展開し直してください。' % cfr)
    if not java:
        raise C.ToolError('java コマンドが見つかりません。\nconfig.bat の JDK_DIR か、画面上部の JDK パスに JDK のフォルダを指定してください。')
    missing = [t for t in targets if not os.path.isfile(t)]
    if missing:
        raise C.ToolError('ファイルが見つかりません。\n' + '\n'.join(missing))
    os.makedirs(out_dir, exist_ok=True)
    _, vout, verr = jdk.run([java, '-version'])
    ver = C.decode_bytes(vout + verr).replace('\r\n', '\n').replace('\n', ' | ').strip()
    lines = ['CFR: ' + cfr, 'java: ' + java, ver, 'note: Java 6 class files are OK; CFR runs on JDK8',
             'started: ' + C.now_text(), '']
    ok = ng = 0
    for path, name in unique_names(sorted(targets, key=C.sort_key)):
        dest = os.path.join(out_dir, name)
        os.makedirs(dest, exist_ok=True)
        lines.append('==== %s ====' % path)
        log('逆コンパイル: ' + path)
        try:
            with open(os.path.join(dest, '_stdout.txt'), 'wb') as so, open(os.path.join(dest, '_stderr.txt'), 'wb') as se:
                rc, _, _ = jdk.run([java, '-jar', cfr, path, '--outputdir', dest, '--caseinsensitivefs', 'true'], so, se)
            if rc == 0:
                ok += 1
                lines.append('OK  java files: %d' % len(java_files(dest)))
            else:
                ng += 1
                lines.append('NG  exit=%d' % rc)
        except (OSError, subprocess.SubprocessError) as e:
            ng += 1
            lines.append('ERR %s' % e)
        log(lines[-1])
        lines.append('')
    log_path = os.path.join(out_dir, '_decompile_log.txt')
    C.write_lines(log_path, lines)
    return {'ok': ok, 'ng': ng, 'java_files': java_files(out_dir), 'log': log_path}
