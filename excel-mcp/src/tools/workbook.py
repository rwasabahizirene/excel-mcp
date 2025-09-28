from __future__ import annotations

import time
from typing import Dict, List
import warnings

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

# Suppress noisy defined-name warnings that don't affect sheet access
warnings.filterwarnings(
    "ignore",
    message=r"Defined names for sheet index .* cannot be located",
    category=UserWarning,
    module="openpyxl.reader.workbook",
)
warnings.filterwarnings(
    "ignore",
    message=r"File contains an invalid specification for 0.*",
    category=UserWarning,
    module="openpyxl.reader.workbook",
)

from models.errors import E_NOT_FOUND
from utils.io import ensure_in_allowlist
from utils.schema import normalize_headers, infer_types
import pandas as pd

_open_handles: Dict[str, object] = {}
_started_at = time.time()


def workbook_open(path: str) -> Dict:
    p = ensure_in_allowlist(path)
    wb = load_workbook(filename=str(p), data_only=False, read_only=False)
    _open_handles[str(p)] = wb
    return {"handle": str(p)}


def workbook_close(handle: str) -> Dict:
    wb = _open_handles.pop(handle, None)
    if wb is None:
        raise E_NOT_FOUND(f"Workbook not open: {handle}")
    wb.close()
    return {"closed": True}


def sheets_list(handle: str) -> Dict[str, List[str]]:
    wb = _open_handles.get(handle)
    if wb is None:
        raise E_NOT_FOUND(f"Workbook not open: {handle}")
    sheets = list(getattr(wb, 'sheetnames', []) or [])
    if not sheets:  # fallback via pandas if openpyxl failed to enumerate
        try:
            import pandas as _pd
            xls = _pd.ExcelFile(handle)
            sheets = list(xls.sheet_names)
        except Exception:
            pass
    return {"sheets": sheets}


def sheet_describe(handle: str, sheet: str) -> Dict:
    wb = _open_handles.get(handle)
    if wb is None:
        raise E_NOT_FOUND(f"Workbook not open: {handle}")
    if sheet not in wb.sheetnames:
        raise E_NOT_FOUND(f"Sheet not found: {sheet}")
    ws = wb[sheet]
    max_row = ws.max_row or 1
    max_col = ws.max_column or 1
    used_range = f"A1:{get_column_letter(max_col)}{max_row}"

    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return {
            "name": sheet,
            "used_range": "A1:A1",
            "columns": [],
            "has_headers": False,
            "sample": [],
        }
    header_raw = [str(h or "").strip() for h in rows[0]]
    normalized = normalize_headers(header_raw)

    data_rows = rows[1: 51]
    df = pd.DataFrame(data_rows, columns=normalized)
    types_map = infer_types(df)
    columns_desc = [
        {"name": header_raw[i], "normalized": normalized[i], "type": types_map.get(normalized[i], "string")}  # include original + normalized
        for i in range(len(normalized))
    ]
    sample = []
    for r in data_rows[:50]:
        sample.append([v for v in r])
    return {
        "name": sheet,
        "used_range": used_range,
        "columns": columns_desc,
        "has_headers": True,
        "sample": sample,
    }


def get_workbook(handle: str):
    wb = _open_handles.get(handle)
    if wb is None:
        raise E_NOT_FOUND(f"Workbook not open: {handle}")
    return wb


def health_check() -> Dict:
    return {"status": "ok", "uptime_s": time.time() - _started_at}
