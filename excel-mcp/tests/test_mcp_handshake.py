import json
import subprocess


def test_mcp_handshake_selftest():
    proc = subprocess.run(['python','src/server.py','--selftest'], capture_output=True, text=True, timeout=5)
    assert proc.returncode == 0, proc.stderr
    lines = [l for l in proc.stdout.strip().split('\n') if l]
    assert len(lines) >= 3
    init = json.loads(lines[0])
    assert init['result']['serverInfo']['name'] == 'excel-mcp'
    tools = json.loads(lines[1])
    assert 'tools' in tools['result'] and any(t['name']=='excel.read' for t in tools['result']['tools'])
    health = json.loads(lines[2])
    assert health['result']['content'][0]['data']['status'] == 'ok'
