import json
import os
import subprocess
import time
import uuid
from pathlib import Path

import pytest
from openpyxl import Workbook

ALLOW_ROOT = os.path.expanduser('~/Downloads/MCP')

SERVER_CANDIDATES = [Path('excel-mcp/src/server.py'), Path('src/server.py')]
for cand in SERVER_CANDIDATES:
    if cand.exists():
        SERVER_PATH = cand
        break
else:
    raise RuntimeError('server.py not found in expected locations')


def _make_wb(path: Path, rows):
    wb = Workbook()
    ws = wb.active
    for r in rows:
        ws.append(r)
    wb.save(path)
    wb.close()


def _start_server():
    return subprocess.Popen(['python', str(SERVER_PATH)], stdin=subprocess.PIPE, stdout=subprocess.PIPE, text=True)


def _rpc(proc, method, params=None, _id=None):
    if _id is None:
        _id = str(uuid.uuid4())
    msg = {"jsonrpc": "2.0", "id": _id, "method": method, "params": params or {}}
    proc.stdin.write(json.dumps(msg) + "\n")
    proc.stdin.flush()
    line = proc.stdout.readline().strip()
    assert line, "No response line"
    resp = json.loads(line)
    return resp


@pytest.fixture(scope="module")
def server():
    proc = _start_server()
    try:
        yield proc
    finally:
        proc.kill()


@pytest.fixture(scope="module")
def workbooks(tmp_path_factory):
    root = Path(ALLOW_ROOT)
    root.mkdir(parents=True, exist_ok=True)
    # Compare pair
    wb1 = root / 'phase2_compare_left.xlsx'
    _make_wb(wb1, [
        ['id', 'value', 'note'],
        [1, 10.0, 'alpha'],
        [2, 20.0, 'beta'],
        [3, 30.0, 'gamma'],
    ])
    wb2 = root / 'phase2_compare_right.xlsx'
    _make_wb(wb2, [
        ['id', 'value', 'note'],
        [1, 10.4, 'alpha'],  # within tolerance .5 difference
        [2, 22.0, 'betaX'],   # mismatches
        [4, 40.0, 'delta'],   # new key
    ])
    # Join pair
    wb3 = root / 'phase2_join_left.xlsx'
    _make_wb(wb3, [
        ['id', 'val_left'],
        [1, 'L1'],
        [2, 'L2'],
        [3, 'L3'],
    ])
    wb4 = root / 'phase2_join_right.xlsx'
    _make_wb(wb4, [
        ['id', 'val_right'],
        [2, 'R2'],
        [3, 'R3'],
        [4, 'R4'],
    ])
    # Union pair
    wb5 = root / 'phase2_union_a.xlsx'
    _make_wb(wb5, [
        ['id', 'A'],
        [1, 'a1'],
        [2, 'a2'],
    ])
    wb6 = root / 'phase2_union_b.xlsx'
    _make_wb(wb6, [
        ['ID ', ' b'],  # messy headers to normalize
        [2, 'b2'],
        [3, 'b3'],
    ])
    return {
        'compare_left': str(wb1),
        'compare_right': str(wb2),
        'join_left': str(wb3),
        'join_right': str(wb4),
        'union_a': str(wb5),
        'union_b': str(wb6),
    }


def _open(proc, path):
    resp = _rpc(proc, 'excel.workbook.open', {"path": path})
    assert 'error' not in resp, resp
    return resp['result']['handle']


def test_compare_with_tolerance(server, workbooks):
    h_left = _open(server, workbooks['compare_left'])
    h_right = _open(server, workbooks['compare_right'])
    resp = _rpc(server, 'excel.compare_sheets', {
        'left': {'handle': h_left, 'sheet': 'Sheet'},
        'right': {'handle': h_right, 'sheet': 'Sheet'},
        'policy': {'keys': ['id'], 'tolerance': 0.5}
    })
    assert 'error' not in resp, resp
    r = resp['result']
    assert r['summary']['only_left'] == 1  # key 3
    assert r['summary']['only_right'] == 1  # key 4
    mismatch_keys = {tuple(m['key']) for m in r['mismatches']}
    assert (2,) in mismatch_keys
    # key 1 within tolerance => not mismatched
    assert (1,) not in mismatch_keys


def test_compare_missing_keys_error(server, workbooks):
    h_left = _open(server, workbooks['compare_left'])
    h_right = _open(server, workbooks['compare_right'])
    resp = _rpc(server, 'excel.compare_sheets', {
        'left': {'handle': h_left, 'sheet': 'Sheet'},
        'right': {'handle': h_right, 'sheet': 'Sheet'},
        'policy': {'keys': []}
    })
    assert 'error' in resp and resp['error']['code'] == 'E_SCHEMA'


def test_join_types_and_projection(server, workbooks):
    hl = _open(server, workbooks['join_left'])
    hr = _open(server, workbooks['join_right'])
    # left join
    resp_left = _rpc(server, 'excel.join_sheets', {
        'sources': [ {'handle': hl, 'sheet': 'Sheet'}, {'handle': hr, 'sheet': 'Sheet'}],
        'spec': {'on': ['id'], 'type': 'left'}
    })
    assert 'error' not in resp_left, resp_left
    rleft = resp_left['result']
    assert rleft['rowcount'] == 3
    # inner join
    resp_inner = _rpc(server, 'excel.join_sheets', {
        'sources': [ {'handle': hl, 'sheet': 'Sheet'}, {'handle': hr, 'sheet': 'Sheet'}],
        'spec': {'on': ['id'], 'type': 'inner'}
    })
    assert 'error' not in resp_inner
    rinner = resp_inner['result']
    assert rinner['rowcount'] == 2
    # projection
    resp_proj = _rpc(server, 'excel.join_sheets', {
        'sources': [ {'handle': hl, 'sheet': 'Sheet'}, {'handle': hr, 'sheet': 'Sheet'}],
        'spec': {'on': ['id'], 'projection': ['id', 'val_right']}
    })
    assert 'error' not in resp_proj
    cols = resp_proj['result']['columns']
    assert cols == ['id', 'val_right']


def test_union_normalize_and_emit_sheet(server, workbooks):
    ha = _open(server, workbooks['union_a'])
    hb = _open(server, workbooks['union_b'])
    resp = _rpc(server, 'excel.union_sheets', {
        'sources': [ {'handle': ha, 'sheet': 'Sheet'}, {'handle': hb, 'sheet': 'Sheet'}],
        'normalize': True
    })
    assert 'error' not in resp, resp
    cols = resp['result']['columns']
    assert 'id' in cols and 'a' in cols and 'b' in cols
    # emit sheet
    resp_emit = _rpc(server, 'excel.union_sheets', {
        'sources': [ {'handle': ha, 'sheet': 'Sheet'}, {'handle': hb, 'sheet': 'Sheet'}],
        'normalize': True,
        'emit': 'sheet'
    })
    assert 'error' not in resp_emit
    union_sheet = resp_emit['result'].get('union_sheet')
    assert union_sheet
    sheets_list = _rpc(server, 'excel.sheets.list', {'handle': ha})
    assert union_sheet in sheets_list['result']['sheets']


def test_union_no_normalize_schema_error(server, workbooks):
    ha = _open(server, workbooks['union_a'])
    hb = _open(server, workbooks['union_b'])
    resp = _rpc(server, 'excel.union_sheets', {
        'sources': [ {'handle': ha, 'sheet': 'Sheet'}, {'handle': hb, 'sheet': 'Sheet'}],
        'normalize': False
    })
    assert 'error' in resp and resp['error']['code'] == 'E_SCHEMA'


def test_audit_log_entries_exist():
    log_path = Path('.mcp/audit.log')
    assert log_path.exists(), "Audit log missing"
    lines = log_path.read_text(encoding='utf-8').strip().splitlines()
    # Ensure at least one of each action present
    actions = set()
    for ln in lines[-50:]:
        try:
            obj = json.loads(ln)
            actions.add(obj.get('action'))
        except Exception:
            pass
    assert 'excel.compare' in actions
    assert 'excel.join' in actions
    assert 'excel.union' in actions
