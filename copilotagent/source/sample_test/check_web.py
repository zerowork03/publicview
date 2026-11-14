"""Web tool check: run the real start.bat (config.bat -> app.py), read /api/state and the top page, then stop it.
Usage: python check_web.py --jdk <JDK folder expected from config.bat> [--port 18070]
"""
import argparse
import json
import os
from pathlib import Path
import re
import subprocess
import sys
import threading
import time
import urllib.request

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / 'source/pack_tools_web'))
from tools import common as C  # noqa: E402
START_BAT = ROOT / 'source' / 'pack_tools_web' / 'start.bat'
SYSTEM32 = Path(os.environ.get('SystemRoot', r'C:\Windows')) / 'System32'
# Ignore HTTP_PROXY etc. so the check never depends on environment variables
OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('--jdk', required=True)
    ap.add_argument('--port', type=int, default=18070)
    a = ap.parse_args()
    for s in (sys.stdout, sys.stderr):
        s.reconfigure(errors='replace')
    jdk_path = a.jdk.strip().strip('"')
    expected_java = str(Path(jdk_path, 'bin', 'java.exe'))
    # stdin = nul: the "pause" at the end of start.bat returns at once
    proc = subprocess.Popen([str(SYSTEM32 / 'cmd.exe'), '/c', str(START_BAT), '--no-browser', '--port', str(a.port)],
                            stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
    output, found = [], {}

    def reader():
        for raw in proc.stdout:
            line = C.decode_bytes(raw).rstrip()   # app.py writes in the console code page (cp932 etc.)
            output.append(line)
            m = re.search(r'http://127\.0\.0\.1:(\d+)/', line)
            if m and 'url' not in found:
                found['url'] = m.group(0).rstrip('/')
    threading.Thread(target=reader, daemon=True).start()
    try:
        deadline = time.time() + 30
        while 'url' not in found and time.time() < deadline and proc.poll() is None:
            time.sleep(0.2)
        if 'url' not in found:
            print('FAIL  start.bat did not start the server. Output:')
            print('\n'.join(output))
            return 1
        url = found['url']
        req = urllib.request.Request(url + '/api/state', data=b'{}', headers={'Content-Type': 'application/json'})
        state = json.load(OPENER.open(req, timeout=10))
        page = OPENER.open(url + '/', timeout=10).status
    finally:
        if proc.poll() is None:   # stop cmd.exe and python.exe started by start.bat
            subprocess.run([str(SYSTEM32 / 'taskkill.exe'), '/T', '/F', '/PID', str(proc.pid)], capture_output=True)
        proc.wait(timeout=10)
    print('start.bat: ' + str(START_BAT))
    for line in output[:4]:
        print('  > ' + line)
    checks = [
        ('started by start.bat', url, True),
        ('java from config.bat JDK_DIR', state['java'],
         os.path.normcase(state['java'] or '') == os.path.normcase(expected_java)),
        ('javap found in JDK_DIR', state['javap'], bool(state['javap'])),
        ('lib\\cfr.jar present', state['cfr'], state['cfr'] is True),
        ('top page served', page, page == 200),
    ]
    for name, value, ok in checks:
        print('%s  %s: %s' % ('PASS' if ok else 'FAIL', name, value))
    return 0 if all(ok for _, _, ok in checks) else 1


if __name__ == '__main__':
    sys.exit(main())
