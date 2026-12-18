#!/usr/bin/env bash
# pqdoc cross-language verification: python3 pqdoc.py vs pwsh pqdoc.ps1
set -u
export PATH="$HOME/.local/bin:$PATH"
cd "$(cd "$(dirname "${BASH_SOURCE[0]}")/../.." && pwd)"
FAIL=0

run_pair() {
    local desc="$1"; shift
    rm -rf /tmp/v_py /tmp/v_ps
    python3 pqdoc.py "$@" -o /tmp/v_py  >/tmp/v_py.out 2>/tmp/v_py.err; local pyrc=$?
    timeout 90 pwsh -NoProfile -File pqdoc.ps1 "$@" -o /tmp/v_ps >/tmp/v_ps.out 2>/tmp/v_ps.err; local psrc=$?
    # normalise the 'wrote <path>' lines: same relative name expected
    sed 's#/tmp/v_py/#OUT/#' /tmp/v_py.out > /tmp/v_py.norm
    sed 's#/tmp/v_ps/#OUT/#' /tmp/v_ps.out > /tmp/v_ps.norm
    if diff -r -q /tmp/v_py /tmp/v_ps >/dev/null 2>&1 && diff -q /tmp/v_py.norm /tmp/v_ps.norm >/dev/null 2>&1; then
        echo "PASS: $desc (py rc=$pyrc ps rc=$psrc)"
    else
        echo "FAIL: $desc (py rc=$pyrc ps rc=$psrc)"
        diff -r /tmp/v_py /tmp/v_ps | head -8
        diff /tmp/v_py.norm /tmp/v_ps.norm | head -8
        FAIL=1
    fi
}

F=tests/fixtures
run_pair "m-paste advanced_editor_full"        $F/advanced_editor_full.m
run_pair "m-paste pasted_single_query"         $F/pasted_single_query.m
run_pair "json export_sample"                   $F/export_sample.json
run_pair "json promonitor3 literal params"       $F/promonitor3_sanitised.json
run_pair "multi-file mixed"                     $F/advanced_editor_full.m $F/pasted_single_query.m $F/export_sample.json
run_pair "redact json"                           $F/export_sample.json --redact
run_pair "redact m-paste"                        $F/advanced_editor_full.m --redact
run_pair "name override (m-paste)"                $F/pasted_single_query.m --name CustomName
# long-form --outdir=value gets its own check (run_pair appends -o, so no clash test there)
rm -rf /tmp/v_long_py /tmp/v_long_ps
python3 pqdoc.py $F/export_sample.json --outdir=/tmp/v_long_py >/dev/null 2>&1
timeout 90 pwsh -NoProfile -File pqdoc.ps1 $F/export_sample.json --outdir=/tmp/v_long_ps >/dev/null 2>&1
if diff -r -q /tmp/v_long_py /tmp/v_long_ps >/dev/null 2>&1; then echo "PASS: --outdir=value long form"; else echo "FAIL: --outdir=value long form"; diff -r /tmp/v_long_py /tmp/v_long_ps | head -6; FAIL=1; fi

echo "---- serve mode ----"
# start both servers on distinct ports
python3 pqdoc.py serve --host 127.0.0.1 --port 8731 >/tmp/serve_py.log 2>&1 &
PYPID=$!
timeout 120 pwsh -NoProfile -File pqdoc.ps1 serve --host 127.0.0.1 --port 8732 >/tmp/serve_ps.log 2>&1 &
PSPID=$!
sleep 4
for port in 8731 8732; do
    if ! curl -s -o /dev/null -w '' --max-time 5 "http://127.0.0.1:$port/"; then echo "SERVE NOT UP on $port"; FAIL=1; fi
done
# GET / must be identical
curl -s --max-time 5 http://127.0.0.1:8731/ > /tmp/page_py.html
curl -s --max-time 5 http://127.0.0.1:8732/ > /tmp/page_ps.html
if diff -q /tmp/page_py.html /tmp/page_ps.html >/dev/null; then echo "PASS: serve GET / identical"; else echo "FAIL: serve GET / differs"; diff /tmp/page_py.html /tmp/page_ps.html | head -6; FAIL=1; fi
# POST /render with each fixture's text; compare payloads
python3 - <<'PYEOF'
import json, urllib.request, sys

def post(port, body):
    req = urllib.request.Request(f'http://127.0.0.1:{port}/render',
                                 data=json.dumps(body).encode(), headers={'Content-Type': 'application/json'})
    with urllib.request.urlopen(req, timeout=30) as r:
        return json.loads(r.read().decode())

fixtures = ['/home/oc/scripts/pqdoc/tests/fixtures/advanced_editor_full.m',
            '/home/oc/scripts/pqdoc/tests/fixtures/pasted_single_query.m',
            '/home/oc/scripts/pqdoc/tests/fixtures/export_sample.json']
fail = 0
for path in fixtures:
    text = open(path, encoding='utf-8').read()
    for redact in (False, True):
        a = post(8731, {'text': text, 'name': '', 'redact': redact})
        b = post(8732, {'text': text, 'name': '', 'redact': redact})
        if a == b:
            print(f'PASS: /render {path.split("/")[-1]} redact={redact}')
        else:
            print(f'FAIL: /render {path.split("/")[-1]} redact={redact}')
            for k in set(a) | set(b):
                if a.get(k) != b.get(k):
                    print('  key differs:', k)
                    print('  py:', str(a.get(k))[:200])
                    print('  ps:', str(b.get(k))[:200])
            fail = 1
sys.exit(fail)
PYEOF
RENDER_RC=$?
[ $RENDER_RC -ne 0 ] && FAIL=1
kill $PYPID $PSPID 2>/dev/null
wait 2>/dev/null
echo "==== $([ $FAIL -eq 0 ] && echo ALL PASS || echo FAILURES PRESENT) ===="
exit $FAIL