import json
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SERVER = ROOT / "src" / "server.py"


def run_rpc(method: str, params: dict | None = None):
    p = subprocess.Popen([sys.executable, str(SERVER)], stdin=subprocess.PIPE, stdout=subprocess.PIPE)
    req = {"jsonrpc": "2.0", "id": 1, "method": method, "params": params or {}}
    p.stdin.write((json.dumps(req) + "\n").encode("utf-8"))
    p.stdin.flush()
    line = p.stdout.readline()
    p.kill()
    return json.loads(line.decode("utf-8"))


def test_unknown_method():
    resp = run_rpc("no.such.method")
    assert "error" in resp
    assert resp["error"]["code"] == "E_INTERNAL"
