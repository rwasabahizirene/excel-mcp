from __future__ import annotations

from typing import Dict, List, Optional
import pandas as pd
import numbers

from models.errors import E_SCHEMA, E_RANGE, E_LIMIT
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


def excel_compare_sheets(left: dict, right: dict, *, policy: dict | None = None, limit: int = 10000, offset: int = 0,
                          emit: str = "json") -> Dict:
    if policy is None:
        raise E_SCHEMA("Compare policy required")
    keys = policy.get("keys") or []
    if not keys:
        raise E_SCHEMA("Comparison keys required")
    compare_columns = policy.get("compare_columns")  # optional subset
    global_tol = float(policy.get("tolerance", 0) or 0)
    per_col_tol = policy.get("tolerance_overrides", {}) or {}

    ldf = _sheet_df(left['handle'], left['sheet'])
    rdf = _sheet_df(right['handle'], right['sheet'])

    nk = [k.lower() for k in keys]
    for k in nk:
        if k not in ldf.columns or k not in rdf.columns:
            raise E_SCHEMA(f"Key missing: {k}")

    if compare_columns:
        cc_norm = [c.lower() for c in compare_columns]
    else:
        cc_norm = [c for c in sorted(set(ldf.columns).union(rdf.columns)) if c not in nk]

    ldf_idx = ldf.set_index(nk, drop=False)
    rdf_idx = rdf.set_index(nk, drop=False)

    only_left = list(ldf_idx.index.difference(rdf_idx.index))
    only_right = list(rdf_idx.index.difference(ldf_idx.index))
    common = ldf_idx.index.intersection(rdf_idx.index)

    mismatches = []
    matched_count = 0
    for k in common:
        lrow = ldf_idx.loc[k]
        rrow = rdf_idx.loc[k]
        diffs = {}
        for col in cc_norm:
            lv = lrow.get(col, None)
            rv = rrow.get(col, None)
            if lv == rv:
                continue
            # numeric tolerance check (treat None as not comparable)
            if isinstance(lv, numbers.Number) and isinstance(rv, numbers.Number):
                tol_val = float(per_col_tol.get(col, global_tol))
                if tol_val > 0 and abs(float(lv) - float(rv)) <= tol_val:
                    continue
            diffs[col] = {"left": lv, "right": rv}
        if diffs:
            key_tuple = k if isinstance(k, tuple) else (k,)
            mismatches.append({"key": list(key_tuple), "diffs": diffs})
        else:
            matched_count += 1
    total_artifacts = len(only_left) + len(only_right) + len(mismatches)
    if total_artifacts > HARD_CAP_ROWS:
        raise E_LIMIT("Diff result exceeds hard cap")

    # Pagination over mismatches list only (keys lists returned whole unless very large)
    mismatches_page = mismatches[offset: offset + limit]
    next_cursor = None
    if offset + limit < len(mismatches):
        # defer to list cursor helper
        from tools.read import create_list_cursor
        cursor_info = create_list_cursor(mismatches, limit, offset + limit)
        next_cursor = cursor_info.get("next_cursor")

    summary = {
        "only_left": len(only_left),
        "only_right": len(only_right),
        "mismatched": len(mismatches),
        "matched": matched_count,
        "total_compared": matched_count + len(mismatches)
    }

    result_obj = {
        "keys": nk,
        "summary": summary,
        "only_left_keys": [list(k if isinstance(k, tuple) else (k,)) for k in only_left],
        "only_right_keys": [list(k if isinstance(k, tuple) else (k,)) for k in only_right],
        "mismatches": mismatches_page,
        "next_cursor": next_cursor,
    }

    if emit == "sheet":
        # write a diff sheet representation into left workbook (new sheet name auto)
        wb = get_workbook(left['handle'])
        base_name = f"diff_{left['sheet']}_vs_{right['sheet']}"
        name = base_name
        i = 1
        while name in wb.sheetnames:
            i += 1
            name = f"{base_name}_{i}"
        ws = wb.create_sheet(title=name)
        ws.append(["_kind", *nk, "column", "left", "right"])
        for k in only_left:
            kt = k if isinstance(k, tuple) else (k,)
            ws.append(["only_left", *kt, "", "", ""])
        for k in only_right:
            kt = k if isinstance(k, tuple) else (k,)
            ws.append(["only_right", *kt, "", "", ""])
        for mm in mismatches:
            kt = mm["key"]
            for col, d in mm["diffs"].items():
                ws.append(["mismatch", *kt, col, d["left"], d["right"]])
        result_obj["diff_sheet"] = name
    # audit
    from utils.audit import get_audit_log
    get_audit_log().add(
        "excel.compare",
        file=left.get('handle'),
        sheet=left.get('sheet'),
        row_count=summary["mismatched"],
        user="local",
        meta={"right": right.get('handle'), "right_sheet": right.get('sheet')}
    )
    return result_obj
