import json, sys, subprocess
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SERVER = ROOT / "src" / "server.py"
ALLOW_ROOT = Path.home() / "Downloads" / "MCP"
DATA_DIR = ALLOW_ROOT / "excel-mcp" / "tests" / "schema"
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


def create_file(path: Path):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "T"
    ws.append(["ID", "Name"])  # headers
    ws.append([1, "Alice"])  # data
    wb.save(path)
    wb.close()


def test_unknown_column():
    f = DATA_DIR / "schema.xlsx"
    if not f.exists():
        create_file(f)
    srv = ServerProc()
    try:
        resp = srv.req("excel.workbook.open", {"path": str(f)})
        assert "result" in resp, resp
        handle = resp["result"]["handle"]
        # Unknown column filter triggers E_SCHEMA
        resp_read = srv.req("excel.read", {"handle": handle, "sheet": "T", "filters": [["missing", "=", 1]]})
        assert "error" in resp_read, resp_read
        assert resp_read["error"]["code"] == "E_SCHEMA"
    finally:
        srv.close()
