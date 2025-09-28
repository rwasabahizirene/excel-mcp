from __future__ import annotations

import re
import uuid
from typing import Dict, List, Optional, Tuple

import pandas as pd

from models.common import HARD_CAP_ROWS, DEFAULT_LIMIT, ReadFilterOp
from models.errors import E_LIMIT, E_RANGE, E_SCHEMA
from tools.workbook import get_workbook
from utils.schema import normalize_headers

_cursors: Dict[str, tuple] = {}


def _ws_to_dataframe(wb, sheet: str) -> pd.DataFrame:
    if sheet not in wb.sheetnames:
        raise E_RANGE(f"Sheet not found: {sheet}")
    ws = wb[sheet]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return pd.DataFrame()
    headers = [str(h or "").strip() for h in rows[0]]
    norm = normalize_headers(headers)
    df = pd.DataFrame(rows[1:], columns=norm)
    return df


def _apply_filters(df: pd.DataFrame, filters: Optional[List[Tuple[str, str, object]]]) -> pd.DataFrame:
    if not filters:
        return df
    mask = pd.Series([True] * len(df))
    for col, op, val in filters:
        coln = col.lower().strip()
        if coln not in df.columns:
            raise E_SCHEMA(f"Unknown column: {col}. Available: {', '.join(df.columns)}")
        series = df[coln]
        if op == ReadFilterOp.eq.value:
            mask &= series == val
        elif op == ReadFilterOp.ne.value:
            mask &= series != val
        elif op == ReadFilterOp.gt.value:
            mask &= series > val
        elif op == ReadFilterOp.lt.value:
            mask &= series < val
        elif op == ReadFilterOp.ge.value:
            mask &= series >= val
        elif op == ReadFilterOp.le.value:
            mask &= series <= val
        elif op == ReadFilterOp.contains.value:
            mask &= series.astype(str).str.contains(str(val), na=False)
        elif op == ReadFilterOp.startswith.value:
            mask &= series.astype(str).str.startswith(str(val), na=False)
        elif op == ReadFilterOp.endswith.value:
            mask &= series.astype(str).str.endswith(str(val), na=False)
        elif op == ReadFilterOp._in.value:
            mask &= series.isin(val if isinstance(val, list) else [val])
        elif op == ReadFilterOp.regex.value:
            mask &= series.astype(str).str.contains(re.compile(str(val)), na=False)
        else:
            raise E_SCHEMA(f"Unsupported filter op: {op}")
    return df[mask]


def excel_read(handle: str, sheet: str, *, limit: int = DEFAULT_LIMIT, offset: int = 0,
               filters: Optional[List[Tuple[str, str, object]]] = None) -> Dict:
    if limit <= 0 or offset < 0:
        raise E_RANGE("Invalid limit/offset")
    if limit > HARD_CAP_ROWS:
        raise E_LIMIT(f"Limit exceeds hard cap {HARD_CAP_ROWS}")

    wb = get_workbook(handle)
    df = _ws_to_dataframe(wb, sheet)
    df = _apply_filters(df, filters)

    total = len(df)
    if total > HARD_CAP_ROWS:
        raise E_LIMIT(f"Result exceeds cap of {HARD_CAP_ROWS} rows: {total}")

    df_page = df.iloc[offset: offset + limit]
    columns = list(df.columns)
    rows = df_page.where(pd.notna(df_page), None).values.tolist()

    next_cursor = None
    if offset + limit < total:
        cid = str(uuid.uuid4())
        _cursors[cid] = (df, offset + limit, limit)
        next_cursor = {"id": cid, "position": offset + limit, "limit": limit}

    return {"columns": columns, "rows": rows, "next_cursor": next_cursor}


def excel_cursor_read(cursor_id: str) -> Dict:
    if cursor_id not in _cursors:
        raise E_RANGE("Invalid cursor")
    df, pos, limit = _cursors[cursor_id]
    total = len(df)
    df_page = df.iloc[pos: pos + limit]
    columns = list(df.columns)
    rows = df_page.where(pd.notna(df_page), None).values.tolist()

    next_cursor = None
    pos2 = pos + limit
    if pos2 < total:
        _cursors[cursor_id] = (df, pos2, limit)
        next_cursor = {"id": cursor_id, "position": pos2, "limit": limit}
    else:
        _cursors.pop(cursor_id, None)

    return {"columns": columns, "rows": rows, "next_cursor": next_cursor}


def create_list_cursor(items: List[dict], limit: int, offset: int = 0) -> Dict:
    """Create a cursor over a list of dict items (used by compare/join/union).
    Returns first page slice + cursor if more.
    """
    import uuid as _uuid
    total = len(items)
    page = items[offset: offset + limit]
    next_cursor = None
    if offset + limit < total:
        cid = str(_uuid.uuid4())
        _cursors[cid] = ("list", items, offset + limit, limit)
        next_cursor = {"id": cid, "position": offset + limit, "limit": limit}
    return {"items": page, "next_cursor": next_cursor, "total": total}


def list_cursor_read(cursor_id: str) -> Dict:
    if cursor_id not in _cursors:
        raise E_RANGE("Invalid cursor")
    entry = _cursors[cursor_id]
    if entry and entry[0] == "list":
        _, items, pos, limit = entry
        total = len(items)
        page = items[pos: pos + limit]
        next_cursor = None
        pos2 = pos + limit
        if pos2 < total:
            _cursors[cursor_id] = ("list", items, pos2, limit)
            next_cursor = {"id": cursor_id, "position": pos2, "limit": limit}
        else:
            _cursors.pop(cursor_id, None)
        return {"items": page, "next_cursor": next_cursor, "total": total}
    df, pos, limit = entry  # dataframe path
    total = len(df)
    df_page = df.iloc[pos: pos + limit]
    columns = list(df.columns)
    rows = df_page.where(pd.notna(df_page), None).values.tolist()

    next_cursor = None
    pos2 = pos + limit
    if pos2 < total:
        _cursors[cursor_id] = (df, pos2, limit)
        next_cursor = {"id": cursor_id, "position": pos2, "limit": limit}
    else:
        _cursors.pop(cursor_id, None)

    return {"columns": columns, "rows": rows, "next_cursor": next_cursor}
