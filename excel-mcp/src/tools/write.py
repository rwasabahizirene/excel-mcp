from __future__ import annotations

import tempfile
from typing import Dict, List, Optional

import pandas as pd
from openpyxl import load_workbook

from models.common import ConflictPolicy, WriteMode
from models.errors import E_CONFLICT, E_SCHEMA, E_TXN
from utils.io import ensure_in_allowlist, atomic_write, backup_file
from utils.schema import normalize_headers
from pathlib import Path


def _read_sheet_to_df(path: str, sheet: str) -> pd.DataFrame:
    # If workbook doesn't exist yet, treat as empty
    if not Path(path).exists():
        return pd.DataFrame()
    wb = load_workbook(filename=path, data_only=False, read_only=False)
    if sheet not in wb.sheetnames:
        wb.close()
        return pd.DataFrame()
    ws = wb[sheet]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if not rows:
        return pd.DataFrame()
    headers = normalize_headers([str(h or "").strip() for h in rows[0]])
    df = pd.DataFrame(rows[1:], columns=headers)
    return df


def _write_df_to_sheet(path: str, sheet: str, df: pd.DataFrame) -> None:
    from openpyxl import Workbook

    wb = load_workbook(filename=path, data_only=False, read_only=False) if ensure_in_allowlist(path).exists() else Workbook()
    if sheet in wb.sheetnames:
        ws = wb[sheet]
        wb.remove(ws)
    ws = wb.create_sheet(title=sheet)
    ws.append(list(df.columns))
    for _, row in df.iterrows():
        ws.append([None if pd.isna(v) else v for v in row.tolist()])
    if 'Sheet' in wb.sheetnames and len(wb.sheetnames) > 1:
        try:
            wb.remove(wb['Sheet'])
        except Exception:
            pass
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx')
    tmp_path = tmp.name
    tmp.close()
    wb.save(tmp_path)
    wb.close()
    atomic_write(Path(tmp_path), ensure_in_allowlist(path))


def excel_write(path: str, sheet: str, *, mode: WriteMode, rows: List[Dict[str, object]],
                key_columns: Optional[List[str]] = None,
                conflict_policy: ConflictPolicy = ConflictPolicy.fail,
                dry_run: bool = False, confirm: bool = False) -> Dict:
    p = ensure_in_allowlist(path)
    df_existing = _read_sheet_to_df(str(p), sheet)

    if not rows:
        return {"inserted": 0, "updated": 0, "replaced": False}

    df_in = pd.DataFrame(rows)
    df_in.columns = normalize_headers(df_in.columns)

    if mode == WriteMode.replace:
        if dry_run and not confirm:
            return {"inserted": len(df_in), "updated": 0, "replaced": True}
        if not confirm:
            raise E_TXN("Destructive replace requires confirm=true")
        backup = None
        if ensure_in_allowlist(p).exists():
            backup = backup_file(p)
        _write_df_to_sheet(str(p), sheet, df_in)
        resp = {"inserted": len(df_in), "updated": 0, "replaced": True}
        if backup:
            resp["backup_path"] = backup
        return resp

    if mode == WriteMode.append:
        combined = pd.concat([df_existing, df_in], ignore_index=True).reset_index(drop=True)
        if dry_run and not confirm:
            return {"inserted": len(df_in), "updated": 0, "replaced": False}
        backup = None
        if ensure_in_allowlist(p).exists():
            backup = backup_file(p)
        _write_df_to_sheet(str(p), sheet, combined)
        resp = {"inserted": len(df_in), "updated": 0, "replaced": False}
        if backup:
            resp["backup_path"] = backup
        return resp

    if mode == WriteMode.upsert:
        if not key_columns:
            raise E_SCHEMA("Upsert requires key_columns")
        keys = [k.lower() for k in key_columns]
        for k in keys:
            if k not in df_in.columns:
                raise E_SCHEMA(f"Key column missing in input: {k}")
        if not df_existing.empty:
            for k in keys:
                if k not in df_existing.columns:
                    raise E_SCHEMA(f"Key column missing in existing sheet: {k}")
            if conflict_policy == ConflictPolicy.fail and df_in.duplicated(subset=keys).any():
                raise E_CONFLICT("Duplicate keys in input")
        existing = df_existing.set_index(keys, drop=False) if not df_existing.empty else pd.DataFrame().set_index(pd.Index([]))
        incoming = df_in.set_index(keys, drop=False)
        inserted = 0
        updated = 0
        if existing.empty:
            combined = df_in
            inserted = len(df_in)
        else:
            all_cols = sorted(set(existing.columns).union(incoming.columns))
            existing = existing.reindex(columns=all_cols)
            incoming = incoming.reindex(columns=all_cols)
            common_keys = incoming.index.intersection(existing.index)
            updated = len(common_keys)
            existing.loc[common_keys] = incoming.loc[common_keys]
            new_keys = incoming.index.difference(existing.index)
            new_rows = incoming.loc[new_keys]
            inserted = len(new_rows)
            combined = pd.concat([existing.reset_index(drop=True), new_rows.reset_index(drop=True)], ignore_index=True)
        if dry_run and not confirm:
            return {"inserted": inserted, "updated": updated, "replaced": False}
        backup = None
        if ensure_in_allowlist(p).exists():
            backup = backup_file(p)
        _write_df_to_sheet(str(p), sheet, combined)
        resp = {"inserted": inserted, "updated": updated, "replaced": False}
        if backup:
            resp["backup_path"] = backup
        return resp

    raise E_TXN("Unknown write mode")
