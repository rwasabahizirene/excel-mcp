from __future__ import annotations

from typing import Dict, List
import pandas as pd

from models.errors import E_SCHEMA, E_RANGE, E_LIMIT
from tools.workbook import get_workbook
from utils.schema import normalize_headers
from models.common import HARD_CAP_ROWS, JoinType


def _sheet_df(handle: str, sheet: str) -> pd.DataFrame:
    wb = get_workbook(handle)
    if sheet not in wb.sheetnames:
        raise E_RANGE(f"Sheet not found: {sheet}")
    ws = wb[sheet]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return pd.DataFrame()
    headers = normalize_headers([str(h or '').strip() for h in rows[0]])
    df = pd.DataFrame(rows[1:], columns=headers)
    return df


def excel_join_sheets(sources: List[dict], *, spec: dict | None = None, limit: int = 10000, offset: int = 0,
                      emit: str = "json") -> Dict:
    if spec is None:
        raise E_SCHEMA("Join spec required")
    if not sources or len(sources) < 2:
        raise E_SCHEMA("At least two sources required")
    on = spec.get("on") or []
    if not on:
        raise E_SCHEMA("Join keys required (spec.on)")
    how = spec.get("type", "left")
    suffixes = spec.get("suffixes", ["_x", "_y"])
    projection = spec.get("projection")  # optional list of columns to keep
    where = spec.get("where")  # simple filters list: [{"col":..., "op":..., "val":...}]

    nk = [k.lower() for k in on]
    # Load first source as base
    base_info = sources[0]
    merged = _sheet_df(base_info['handle'], base_info['sheet'])
    for k in nk:
        if k not in merged.columns:
            raise E_SCHEMA(f"Key missing in first source: {k}")

    for src in sources[1:]:
        df = _sheet_df(src['handle'], src['sheet'])
        for k in nk:
            if k not in df.columns:
                raise E_SCHEMA(f"Key missing: {k}")
        merged = merged.merge(df, on=nk, how=how, suffixes=tuple(suffixes))
        if len(merged) > HARD_CAP_ROWS:
            raise E_LIMIT("Join result exceeds hard cap")

    if where:
        import operator
        ops_map = {
            '=': operator.eq, '!=': operator.ne, '>': operator.gt, '<': operator.lt,
            '>=': operator.ge, '<=': operator.le, 'contains': lambda a, b: a.astype(str).str.contains(str(b), na=False)
        }
        mask = None
        for cond in where:
            col = cond['col'].lower()
            op = cond['op']
            val = cond.get('val')
            if col not in merged.columns:
                raise E_SCHEMA(f"Unknown column in where: {col}")
            if op not in ops_map:
                raise E_SCHEMA(f"Unsupported where op: {op}")
            series = merged[col]
            res = ops_map[op](series, val) if op not in ('contains',) else ops_map[op](series, val)
            mask = res if mask is None else (mask & res)
        if mask is not None:
            merged = merged[mask]

    if projection:
        proj_norm = [c.lower() for c in projection]
        for c in proj_norm:
            if c not in merged.columns:
                raise E_SCHEMA(f"Projection column missing: {c}")
        merged = merged[proj_norm]

    total = len(merged)
    page = merged.iloc[offset: offset + limit]
    next_cursor = None
    if offset + limit < total:
        from tools.read import create_list_cursor
        # convert rows to list-of-dicts for cursor facility
        all_rows = merged.where(pd.notna(merged), None).to_dict(orient='records')
        cursor_info = create_list_cursor(all_rows, limit, offset + limit)
        next_cursor = cursor_info.get("next_cursor")
        rows_out = page.where(pd.notna(page), None).values.tolist()
    else:
        rows_out = page.where(pd.notna(page), None).values.tolist()

    result_obj = {
        "columns": list(page.columns),
        "rows": rows_out,
        "rowcount": total,
        "next_cursor": next_cursor
    }

    if emit == "sheet":
        wb = get_workbook(base_info['handle'])
        base_name = f"join_{base_info['sheet']}"
        name = base_name
        i = 1
        while name in wb.sheetnames:
            i += 1
            name = f"{base_name}_{i}"
        ws = wb.create_sheet(title=name)
        ws.append(list(page.columns))
        for r in page.where(pd.notna(page), None).values.tolist():
            ws.append(r)
        result_obj["join_sheet"] = name

    from utils.audit import get_audit_log
    get_audit_log().add(
        "excel.join",
        file=base_info.get('handle'),
        sheet=base_info.get('sheet'),
        row_count=total,
        user="local",
        meta={"sources": [s.get('handle') for s in sources[1:]], "type": how}
    )
    return result_obj
