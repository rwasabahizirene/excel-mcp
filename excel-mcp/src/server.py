from __future__ import annotations

import json
import sys
from typing import Any, Dict
from jsonschema import validate, ValidationError  # type: ignore

# Safe JSON handling for numpy/pandas scalars
try:  # pragma: no cover
    import numpy as _np  # type: ignore
except Exception:  # pragma: no cover
    _np = None  # type: ignore
try:  # pragma: no cover
    import pandas as _pd  # type: ignore
except Exception:  # pragma: no cover
    _pd = None  # type: ignore

from tools.filesystem import fs_allowlist_get, fs_list_dir
from tools.workbook import (
    workbook_open,
    workbook_close,
    sheets_list,
    sheet_describe,
    health_check,
    get_workbook,
)
from tools.read import excel_read, excel_cursor_read
from tools.write import excel_write
from tools.compare import excel_compare_sheets  # type: ignore
from tools.join import excel_join_sheets  # type: ignore
from tools.union import excel_union_sheets  # type: ignore
from models.errors import MCPError, E_INTERNAL
from models.common import WriteMode, ConflictPolicy
from mcp.schema import TOOLS_REGISTRY


_initialized = False
_shutting_down = False

_PROTOCOL_VERSION = "2024-09-01"
_client_protocol = None

# Map MCP tool names to internal dispatch method names (some identical)
_TOOL_DISPATCH = {
    "excel.read": "excel.read",
    "excel.write": "excel.write",
    "excel.compare_sheets": "excel.compare_sheets",
    "excel.join_sheets": "excel.join_sheets",
    "excel.union_sheets": "excel.union_sheets",
    "excel.workbook.open": "excel.workbook.open",
    "excel.workbook.close": "excel.workbook.close",
    "excel.sheets.list": "excel.sheets.list",
    "excel.sheet.describe": "excel.sheet.describe",
    "excel.health.check": "excel.health.check",
    # health/ping utility
    "ping": "ping",
    # convenience
    "excel.workbook.preview": "excel.workbook.preview",
    "excel.workbook.consolidate": "excel.workbook.consolidate",
}


def _mcp_error(code: str, message: str, data: Any | None = None, _id: Any | None = None):
    err = {"code": code, "message": message}
    if data is not None:
        err["data"] = data
    return {"jsonrpc": "2.0", "id": _id, "error": err}


def _wrap_tool_result(r: Any, _id: Any):
    return {
        "jsonrpc": "2.0",
        "id": _id,
        "result": {
            "content": [
                {"type": "json", "data": r}
            ],
            "isError": False
        }
    }


def handle_request(req: Dict[str, Any]) -> Dict[str, Any]:
    global _initialized, _client_protocol, _shutting_down
    try:
        method = req.get("method")
        if method == "initialize":
            _initialized = True
            params = req.get("params") or {}
            _client_protocol = params.get("protocolVersion")
            return {"jsonrpc": "2.0", "id": req.get("id"), "result": {
                "serverInfo": {"name": "excel-mcp", "version": "1.0.0"},
                "capabilities": {"tools": True, "ping": True, "cancellation": True},
                "protocolVersion": _PROTOCOL_VERSION
            }}
        if method == "listTools":
            tools = []
            for name, meta in TOOLS_REGISTRY.items():
                tools.append({
                    "name": name,
                    "description": meta.get("description", ""),
                    "inputSchema": meta.get("inputSchema"),
                    "outputSchema": meta.get("outputSchema")
                })
            return {"jsonrpc": "2.0", "id": req.get("id"), "result": {"tools": tools}}
        if method == "tools.call":
            if _shutting_down:
                return _mcp_error("E_RANGE", "Server shutting down", _id=req.get("id"))
            if not _initialized:
                return _mcp_error("E_RANGE", "Server not initialized", _id=req.get("id"))
            params = req.get("params") or {}
            tool_name = params.get("name")
            arguments = params.get("arguments") or {}
            if tool_name not in _TOOL_DISPATCH:
                return _mcp_error("E_NOT_FOUND", f"Unknown tool: {tool_name}", _id=req.get("id"))
            # Validate schema if available
            schema = TOOLS_REGISTRY.get(tool_name, {}).get("inputSchema")
            if schema:
                try:
                    validate(arguments, schema)
                except ValidationError as ve:
                    return _mcp_error("E_SCHEMA", f"Validation failed: {ve.message}", data={"path": list(ve.path)}, _id=req.get("id"))
            inner_method = _TOOL_DISPATCH[tool_name]
            # Reuse legacy handler logic: construct synthetic request
            legacy_req = {"id": req.get("id"), "method": inner_method, "params": arguments}
            legacy_resp = handle_request_legacy(legacy_req)
            if "error" in legacy_resp:
                e = legacy_resp["error"]
                return _mcp_error(e.get("code", "E_INTERNAL"), e.get("message", "error"), _id=req.get("id"))
            payload = legacy_resp["result"]
            # Chunk large row sets into multiple content blocks (simple threshold)
            content_blocks = []
            if isinstance(payload, dict) and "rows" in payload and isinstance(payload.get("rows"), list) and len(payload["rows"]) > 5000:
                rows = payload["rows"]
                meta = {k: v for k, v in payload.items() if k != "rows"}
                content_blocks.append({"type": "json", "data": meta})
                for i in range(0, len(rows), 5000):
                    content_blocks.append({"type": "json", "data": {"rows": rows[i:i+5000]}})
            else:
                content_blocks.append({"type": "json", "data": payload})
            return {
                "jsonrpc": "2.0",
                "id": req.get("id"),
                "result": {"content": content_blocks, "isError": False}
            }
        if method == "shutdown":
            _shutting_down = True
            return {"jsonrpc": "2.0", "id": req.get("id"), "result": {"ack": True}}
        if method == "exit":
            # client expects process exit after this
            return {"jsonrpc": "2.0", "id": req.get("id"), "result": {"bye": True}}
        # Fallback: legacy direct method support (for backward compatibility)
        return handle_request_legacy(req)
    except MCPError as e:
        return _mcp_error(e.code, str(e), _id=req.get("id"))
    except Exception as e:  # pragma: no cover
        return _mcp_error("E_INTERNAL", str(e), _id=req.get("id"))


def handle_request_legacy(req: Dict[str, Any]) -> Dict[str, Any]:
    try:
        method = req.get("method")
        params = req.get("params") or {}
        if method == "fs.allowlist.get":
            result = fs_allowlist_get()
        elif method == "fs.list_dir":
            result = fs_list_dir(params.get("path", ""))
        elif method == "excel.workbook.open":
            result = workbook_open(params.get("path", ""))
        elif method == "excel.workbook.close":
            result = workbook_close(params.get("handle", ""))
        elif method == "excel.sheets.list":
            result = sheets_list(params.get("handle", ""))
        elif method == "excel.sheet.describe":
            wb_obj = params.get("workbook", {})
            selector = params.get("selector", {})
            result = sheet_describe(wb_obj.get("handle", ""), selector.get("sheet", ""))
        elif method == "excel.health.check":
            result = health_check()
        elif method == "excel.read":
            result = excel_read(
                params.get("handle", ""),
                params.get("sheet", ""),
                limit=params.get("limit", 10000),
                offset=params.get("offset", 0),
                filters=params.get("filters"),
            )
        elif method == "excel.cursor.read":
            result = excel_cursor_read(params.get("id", ""))
        elif method == "excel.audit.history":
            from utils.audit import get_audit_log
            limit = params.get("limit", 50)
            offset = params.get("offset", 0)
            events = get_audit_log().recent(limit + offset)
            slice_events = events[offset:offset+limit]
            next_offset = offset + limit if offset + limit < len(events) else None
            result = {"events": [e.model_dump() for e in slice_events], "next_offset": next_offset}
        elif method == "ping":
            import time as _time
            result = {"ts": _time.time()}
        elif method == "excel.workbook.preview":
            # convenience: open workbook, list sheets, read first N rows each
            path = params.get("path", "")
            limit = int(params.get("limit", 10))
            # open
            open_res = workbook_open(path)
            handle = open_res.get("handle")
            try:
                # list sheets
                sheets = sheets_list(handle).get("sheets", [])
                preview: Dict[str, Any] = {}
                for sh in sheets:
                    r = excel_read(handle, sh, limit=limit, offset=0, filters=None)
                    preview[sh] = {"columns": r.get("columns", []), "rows": r.get("rows", [])}
                result = preview
            finally:
                try:
                    workbook_close(handle)
                except Exception:
                    pass
        elif method == "excel.workbook.consolidate":
            # Build a consolidated sheet by inner joining on key(s);
            # default behavior (backward compatible): keep only right-sheet columns and strip suffixes
            path = params.get("path", "")
            left = params.get("leftSheet", "")
            right = params.get("rightSheet", "")
            key = params.get("key", "")
            keys_param = params.get("keys") or []
            join_keys = [k for k in (keys_param if keys_param else [key]) if k]
            out = params.get("outSheet", "consolidated")
            keep_side = params.get("keep", "right")
            projection = params.get("projection") or None
            limit = int(params.get("limit", 100000))
            # open workbook
            open_res = workbook_open(path)
            handle = open_res.get("handle")
            try:
                from tools.read import _ws_to_dataframe
                wb = get_workbook(handle)
                df_left = _ws_to_dataframe(wb, left)
                df_right = _ws_to_dataframe(wb, right)
                left_cols = list(df_left.columns)
                right_cols = list(df_right.columns)
                join_keys_norm = [k.lower() for k in join_keys]
                conflicts = set(left_cols).intersection(set(right_cols)) - set(join_keys_norm)

                # Prepare join spec
                spec: Dict[str, Any] = {"on": join_keys, "type": "inner"}

                if keep_side in ("right", "left"):
                    # Determine the side's columns and map to joined column names
                    side_cols = right_cols if keep_side == "right" else left_cols
                    if projection:
                        # interpret projection against the chosen side's columns
                        side_cols = [c for c in projection if c in side_cols]
                    proj_mapped = []
                    for c in side_cols:
                        if c in conflicts:
                            proj_mapped.append(f"{c}_y" if keep_side == "right" else f"{c}_x")
                        else:
                            proj_mapped.append(c)
                    if proj_mapped:
                        spec["projection"] = proj_mapped
                else:  # keep both sides
                    if projection:
                        # projection is interpreted as joined column names directly
                        spec["projection"] = projection

                # Perform inner join
                join_res = excel_join_sheets(
                    sources=[{"handle": handle, "sheet": left}, {"handle": handle, "sheet": right}],
                    spec=spec,
                    limit=limit,
                    offset=0,
                    emit="json",
                )

                cols = join_res.get("columns", [])
                rows = join_res.get("rows", [])

                # Normalize column names for write-out depending on keep_side
                if keep_side == "right":
                    normalized_cols = [c[:-2] if c.endswith("_y") else c for c in cols]
                elif keep_side == "left":
                    normalized_cols = [c[:-2] if c.endswith("_x") else c for c in cols]
                else:
                    normalized_cols = cols[:]  # keep both with original suffixes for conflicts

                # Build rows of dicts with normalized col names
                out_rows = []
                for r in rows:
                    obj = {normalized_cols[i]: r[i] for i in range(len(normalized_cols))}
                    out_rows.append(obj)

                # Write to out sheet (replace mode)
                write_res = excel_write(
                    path,
                    out,
                    mode=WriteMode.replace,
                    rows=out_rows,
                    key_columns=None,
                    conflict_policy=ConflictPolicy.fail,
                    dry_run=False,
                    confirm=True,
                )
                result = {"sheet": out, "rowcount": len(out_rows), "write": write_res}
            finally:
                try:
                    workbook_close(handle)
                except Exception:
                    pass
        elif method == "excel.write":
            result = excel_write(
                params.get("path", ""),
                params.get("sheet", ""),
                mode=WriteMode(params.get("mode")),
                rows=params.get("rows", []),
                key_columns=params.get("key_columns"),
                conflict_policy=ConflictPolicy(params.get("conflict_policy", "fail")),
                dry_run=bool(params.get("dry_run", False)),
                confirm=bool(params.get("confirm", False)),
            )
        elif method == "excel.compare_sheets":
            result = excel_compare_sheets(
                params.get("left"),
                params.get("right"),
                policy=params.get("policy"),
                limit=params.get("limit", 10000),
                offset=params.get("offset", 0),
                emit=params.get("emit", "json")
            )
        elif method == "excel.join_sheets":
            result = excel_join_sheets(
                params.get("sources"),
                spec=params.get("spec"),
                limit=params.get("limit", 10000),
                offset=params.get("offset", 0),
                emit=params.get("emit", "json")
            )
        elif method == "excel.union_sheets":
            result = excel_union_sheets(
                params.get("sources", []),
                normalize=params.get("normalize", True),
                limit=params.get("limit", 10000),
                offset=params.get("offset", 0),
                emit=params.get("emit", "json")
            )
        else:
            raise E_INTERNAL(f"Unknown method: {method}")
        return {"jsonrpc": "2.0", "id": req.get("id"), "result": result}
    except MCPError as e:
        return {"jsonrpc": "2.0", "id": req.get("id"), "error": {"code": e.code, "message": str(e)}}
    except Exception as e:  # pragma: no cover
        return {"jsonrpc": "2.0", "id": req.get("id"), "error": {"code": "E_INTERNAL", "message": str(e)}}


def _json_default(o):  # pragma: no cover - serialization helper
    if _np is not None:
        if isinstance(o, (_np.integer,)):
            return int(o)
        if isinstance(o, (_np.floating,)):
            return float(o)
        if isinstance(o, (_np.bool_,)):
            return bool(o)
    if _pd is not None and hasattr(_pd, 'Timestamp') and isinstance(o, _pd.Timestamp):
        return o.isoformat()
    # Fallback to string representation
    return str(o)


def main() -> None:
    for line in sys.stdin.buffer:
        if not line:
            break
        try:
            req = json.loads(line.decode("utf-8"))
        except Exception:
            continue
        resp = handle_request(req)
        sys.stdout.write(json.dumps(resp, default=_json_default) + "\n")
        sys.stdout.flush()


if __name__ == "__main__":
    if "--selftest" in sys.argv:
        # Run a minimal MCP handshake & tool call sequence then exit.
        sequence = [
            {"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {}},
            {"jsonrpc": "2.0", "id": 2, "method": "listTools", "params": {}},
            {"jsonrpc": "2.0", "id": 3, "method": "tools.call", "params": {"name": "excel.health.check", "arguments": {}}},
            {"jsonrpc": "2.0", "id": 4, "method": "shutdown", "params": {}},
            {"jsonrpc": "2.0", "id": 5, "method": "exit", "params": {}},
        ]
        for req in sequence:
            resp = handle_request(req)
            sys.stdout.write(json.dumps(resp, default=_json_default) + "\n")
        sys.exit(0)
    try:
        main()
    except KeyboardInterrupt:
        pass
