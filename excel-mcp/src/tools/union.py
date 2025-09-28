from __future__ import annotations

from typing import Dict, List
import pandas as pd

from models.errors import E_RANGE, E_LIMIT, E_SCHEMA
from tools.workbook import get_workbook
from utils.schema import normalize_headers
from models.common import HARD_CAP_ROWS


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


def excel_union_sheets(sources: List[dict], *, normalize: bool = True, limit: int = 10000, offset: int = 0,
                       emit: str = "json") -> Dict:
    dfs = []
    for src in sources:
        dfs.append(_sheet_df(src['handle'], src['sheet']))
    if not dfs:
        return {"columns": [], "rows": []}
    if not normalize:
        # require identical columns order & names
        first_cols = list(dfs[0].columns)
        for d in dfs[1:]:
            if list(d.columns) != first_cols:
                raise E_SCHEMA("Schemas differ; enable normalization for union")
        all_cols = first_cols
        normed = dfs
    else:
        all_cols = sorted(set().union(*[df.columns for df in dfs]))
        normed = [df.reindex(columns=all_cols) for df in dfs]
    stacked = pd.concat(normed, ignore_index=True)
    total = len(stacked)
    if total > HARD_CAP_ROWS:
        raise E_LIMIT("Union result exceeds hard cap")
    page = stacked.iloc[offset: offset + limit]
    next_cursor = None
    if offset + limit < total:
        from tools.read import create_list_cursor
        all_rows = stacked.where(pd.notna(stacked), None).to_dict(orient='records')
        cursor_info = create_list_cursor(all_rows, limit, offset + limit)
        next_cursor = cursor_info.get("next_cursor")
    rows_out = page.where(pd.notna(page), None).values.tolist()
    result_obj = {"columns": all_cols, "rows": rows_out, "rowcount": total, "next_cursor": next_cursor}

    if emit == "sheet":
        # write into first source workbook
        wb = get_workbook(sources[0]['handle'])
        base_name = f"union_{sources[0]['sheet']}"
        name = base_name
        i = 1
        while name in wb.sheetnames:
            i += 1
            name = f"{base_name}_{i}"
        ws = wb.create_sheet(title=name)
        ws.append(all_cols)
        for r in rows_out:
            ws.append(r)
        result_obj["union_sheet"] = name

    from utils.audit import get_audit_log
    get_audit_log().add(
        "excel.union",
        file=sources[0].get('handle'),
        sheet=sources[0].get('sheet'),
        row_count=total,
        user="local",
        meta={"sources": [s.get('handle') for s in sources[1:]]}
    )
    return result_obj
