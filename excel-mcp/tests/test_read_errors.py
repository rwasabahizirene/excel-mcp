import json, sys, subprocess
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SERVER = ROOT / "src" / "server.py"


def run_rpc(method: str, params: dict | None = None):
    p = subprocess.Popen([sys.executable, str(SERVER)], stdin=subprocess.PIPE, stdout=subprocess.PIPE)
    req = {"jsonrpc": "2.0", "id": 1, "method": method, "params": params or {}}
    p.stdin.write((json.dumps(req) + "\n").encode())
    p.stdin.flush()
    line = p.stdout.readline()
    p.kill()
    return json.loads(line.decode())


def test_allowlist_enforcement():
    resp = run_rpc("excel.workbook.open", {"path": "/etc/passwd"})
    assert "error" in resp
    assert resp["error"]["code"] == "E_AUTHZ"
