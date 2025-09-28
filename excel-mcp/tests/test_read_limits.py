import json, sys, subprocess
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SERVER = ROOT / "src" / "server.py"
ALLOW_ROOT = Path.home() / "Downloads" / "MCP"
DATA_DIR = ALLOW_ROOT / "excel-mcp" / "tests" / "limitdata"
DATA_DIR.mkdir(parents=True, exist_ok=True)


class ServerProc:
    def __init__(self):
        self.p = subprocess.Popen([sys.executable, str(SERVER)], stdin=subprocess.PIPE, stdout=subprocess.PIPE)
        self._id = 0

    def req(self, method: str, params: dict | None = None):
        self._id += 1
        msg = {"jsonrpc": "2.0", "id": self._id, "method": method, "params": params or {}}
        self.p.stdin.write((json.dumps(msg) + "\n").encode())
        self.p.stdin.flush()
        line = self.p.stdout.readline()
        return json.loads(line.decode())

    def close(self):  # pragma: no cover
        try:
            self.p.kill()
        except Exception:
            pass


def create_large(path: Path, rows: int):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Big"
    ws.append(["ID"])  # header
    for i in range(rows):
        ws.append([i])
    wb.save(path)
    wb.close()


def test_limit_exceeded():
    f = DATA_DIR / "big.xlsx"
    if not f.exists():
        # create with 200001 data rows to exceed cap (cap=200000)
        create_large(f, 200001)
    srv = ServerProc()
    try:
        resp = srv.req("excel.workbook.open", {"path": str(f)})
        assert "result" in resp, resp
        handle = resp["result"]["handle"]
        r = srv.req("excel.read", {"handle": handle, "sheet": "Big", "limit": 10000})
        assert "error" in r, r
        assert r["error"]["code"] == "E_LIMIT"
    finally:
        srv.close()
