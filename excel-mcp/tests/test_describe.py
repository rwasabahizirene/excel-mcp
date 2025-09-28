import json, sys, subprocess, time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SERVER = ROOT / "src" / "server.py"
ALLOW_ROOT = Path.home() / "Downloads" / "MCP"
TEST_DATA_DIR = ALLOW_ROOT / "excel-mcp" / "tests" / "data"
TEST_DATA_DIR.mkdir(parents=True, exist_ok=True)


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


def create_excel(path: Path):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["ID", "Value", "Flag"])  # headers
    for i in range(1, 60):
        ws.append([i, float(i) + 0.5, True if i % 2 == 0 else False])
    wb.save(path)
    wb.close()


def test_sheet_describe():
    f = TEST_DATA_DIR / "sample.xlsx"
    create_excel(f)
    srv = ServerProc()
    try:
        resp = srv.req("excel.workbook.open", {"path": str(f)})
        assert "result" in resp, resp
        handle = resp["result"]["handle"]
        resp2 = srv.req("excel.sheet.describe", {"workbook": {"handle": handle}, "selector": {"sheet": "Data"}})
        assert "result" in resp2, resp2
        r = resp2["result"]
        assert r["name"] == "Data"
        assert r["has_headers"] is True
        norm_names = [c["normalized"] for c in r["columns"]]
        assert norm_names == ["id", "value", "flag"]
        assert len(r["sample"]) == 50
    finally:
        srv.close()
