#!/usr/bin/env python3
"""Start both pqdoc servers, compare GET / and POST /render payloads, tear down."""
import json, subprocess, sys, time, urllib.request, urllib.error, os

os.environ['PATH'] = os.path.expanduser('~/.local/bin') + ':' + os.environ['PATH']
cd = os.path.normpath(os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..'))

py = subprocess.Popen(['python3', 'pqdoc.py', 'serve', '--host', '127.0.0.1', '--port', '8751'],
                      cwd=cd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
ps = subprocess.Popen(['pwsh', '-NoProfile', '-File', 'pqdoc.ps1', 'serve', '--host', '127.0.0.1', '--port', '8752'],
                      cwd=cd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
time.sleep(6)

def get(port):
    with urllib.request.urlopen(f'http://127.0.0.1:{port}/', timeout=10) as r:
        return r.read()

def post(port, body):
    req = urllib.request.Request(f'http://127.0.0.1:{port}/render',
                                 data=json.dumps(body).encode(),
                                 headers={'Content-Type': 'application/json'})
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            return r.status, json.loads(r.read().decode())
    except urllib.error.HTTPError as e:
        return e.code, e.read().decode()[:300]

fail = 0
# GET / comparison
a, b = get(8751), get(8752)
print(f'GET / : py={len(a)}B ps={len(b)}B identical={a == b}')
if a != b:
    fail = 1
    ta, tb = a.decode('utf-8', 'replace').splitlines(), b.decode('utf-8', 'replace').splitlines()
    import difflib
    for line in list(difflib.unified_diff(ta, tb, 'py', 'ps', lineterm=''))[:30]:
        print(line)

fixtures = ['advanced_editor_full.m', 'pasted_single_query.m', 'export_sample.json']
for fx in fixtures:
    text = open(f'{cd}/tests/fixtures/{fx}', encoding='utf-8').read()
    for redact in (False, True):
        body = {'text': text, 'name': '', 'redact': redact}
        sa, ra = post(8751, body)
        sb, rb = post(8752, body)
        ok = (sa == 200 and sb == 200 and ra == rb)
        print(f'POST /render {fx} redact={redact}: py={sa} ps={sb} payload_equal={ra == rb if sa==200 and sb==200 else "n/a"}')
        if not ok:
            fail = 1
            if sa == 200 and sb != 200:
                print('  PS error:', rb)
            elif sa == 200 and sb == 200:
                for k in sorted(set(ra) | set(rb)):
                    if ra.get(k) != rb.get(k):
                        print(f'  key {k} differs')
                        print('   py:', str(ra.get(k))[:160])
                        print('   ps:', str(rb.get(k))[:160])

py.terminate(); ps.terminate()
try:
    py.wait(timeout=5); ps.wait(timeout=5)
except Exception:
    pass
print('==== SERVE ' + ('FAIL' if fail else 'ALL PASS') + ' ====')
sys.exit(1 if fail else 0)