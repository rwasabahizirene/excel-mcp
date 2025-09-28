TOOLS_REGISTRY = {
    "excel.read": {
        "version": "1.0.0",
        "tags": ["excel", "read"],
        "aliases": [],
        "description": "Read rows from an Excel sheet with optional filters and pagination.",
    "inputSchema": {
            "$schema": "http://json-schema.org/draft-07/schema#",
            "$id": "schema:excel.read.input",
            "type": "object",
            "additionalProperties": False,
            "required": ["handle", "sheet"],
            "properties": {
                "handle": {"type": "string"},
                "sheet": {"type": "string"},
                "limit": {"type": "integer", "minimum": 1},
                "offset": {"type": "integer", "minimum": 0},
                "filters": {"type": "array", "items": {"type": "array", "items": [{"type":"string"},{"type":"string"},{"type":["string","number","boolean","null","array"]}]}},
                "emit": {"type": "string", "enum": ["json", "sheet"], "default": "json"}
            }
        },
        "outputSchema": {
            "$schema": "http://json-schema.org/draft-07/schema#",
            "$id": "schema:excel.read.output",
            "type": "object",
            "properties": {
                "columns": {"type": "array", "items": {"type": "string"}},
                "rows": {"type": "array", "items": {"type": "array"}},
                "next_cursor": {"type": ["object","null"], "properties": {"id": {"type":"string"}, "position": {"type":"integer"}, "limit": {"type":"integer"}}}
            }
        }
    },
    "excel.write": {
        "description": "Write rows to a sheet (append, upsert, replace).",
        "inputSchema": {"type": "object", "required": ["path","sheet","mode","rows"], "properties": {"path": {"type": "string"}, "sheet": {"type": "string"}, "mode": {"type": "string"}, "rows": {"type": "array", "items": {"type": "object"}}, "key_columns": {"type": ["array","null"], "items": {"type":"string"}}, "conflict_policy": {"type":"string"}, "dry_run": {"type":"boolean"}, "confirm": {"type":"boolean"}}},
        "outputSchema": {"type": "object", "properties": {"inserted": {"type":"integer"}, "updated": {"type":"integer"}, "replaced": {"type":"boolean"}, "backup_path": {"type":["string","null"]}}}
    },
    "excel.compare_sheets": {
        "description": "Compare two sheets for differences using keys and tolerance.",
        "inputSchema": {"type": "object", "required": ["left","right","policy"], "properties": {"left": {"type": "object", "required": ["handle","sheet"], "properties": {"handle": {"type":"string"}, "sheet": {"type":"string"}}}, "right": {"type": "object", "required": ["handle","sheet"], "properties": {"handle": {"type":"string"}, "sheet": {"type":"string"}}}, "policy": {"type": "object", "required": ["keys"], "properties": {"keys": {"type": "array", "items": {"type":"string"}}, "compare_columns": {"type": ["array","null"], "items": {"type":"string"}}, "tolerance": {"type": ["number","null"]}, "tolerance_overrides": {"type": ["object","null"], "additionalProperties": {"type":"number"}}}}, "limit": {"type":"integer"}, "offset": {"type": "integer"}, "emit": {"type": "string"}}},
        "outputSchema": {"type": "object", "properties": {"keys": {"type": "array", "items": {"type":"string"}}, "summary": {"type": "object"}, "only_left_keys": {"type": "array"}, "only_right_keys": {"type": "array"}, "mismatches": {"type": "array"}}}
    },
    "excel.join_sheets": {
        "description": "Join multiple sheets on key columns.",
        "inputSchema": {"type": "object", "required": ["sources","spec"], "properties": {"sources": {"type": "array", "items": {"type": "object", "required": ["handle","sheet"], "properties": {"handle": {"type":"string"}, "sheet": {"type":"string"}}}}, "spec": {"type": "object", "required": ["on"], "properties": {"on": {"type": "array", "items": {"type":"string"}}, "type": {"type": "string"}, "suffixes": {"type": ["array","null"], "items": {"type":"string"}}, "projection": {"type": ["array","null"], "items": {"type":"string"}}, "where": {"type": ["array","null"], "items": {"type": "object"}}}}, "limit": {"type":"integer"}, "offset": {"type":"integer"}, "emit": {"type":"string"}}},
        "outputSchema": {"type": "object", "properties": {"columns": {"type": "array"}, "rows": {"type": "array"}, "rowcount": {"type":"integer"}}}
    },
    "excel.union_sheets": {
        "description": "Union multiple sheets with optional normalization.",
        "inputSchema": {"type": "object", "required": ["sources"], "properties": {"sources": {"type": "array", "items": {"type": "object", "required": ["handle","sheet"], "properties": {"handle": {"type":"string"}, "sheet": {"type":"string"}}}}, "normalize": {"type": "boolean"}, "limit": {"type": "integer"}, "offset": {"type": "integer"}, "emit": {"type": "string"}}},
        "outputSchema": {"type": "object", "properties": {"columns": {"type": "array"}, "rows": {"type": "array"}, "rowcount": {"type":"integer"}}}
    },
    "excel.workbook.open": {
        "description": "Open a workbook and return a handle.",
        "inputSchema": {"type": "object", "required": ["path"], "properties": {"path": {"type": "string"}}},
        "outputSchema": {"type": "object", "properties": {"handle": {"type": "string"}}}
    },
    "excel.workbook.close": {
        "description": "Close an open workbook handle.",
        "inputSchema": {"type": "object", "required": ["handle"], "properties": {"handle": {"type": "string"}}},
        "outputSchema": {"type": "object", "properties": {"closed": {"type": "boolean"}}}
    },
    "excel.sheets.list": {
        "description": "List sheets in a workbook.",
        "inputSchema": {"type": "object", "required": ["handle"], "properties": {"handle": {"type": "string"}}},
        "outputSchema": {"type": "object", "properties": {"sheets": {"type": "array", "items": {"type":"string"}}}}
    },
    "excel.sheet.describe": {
        "description": "Describe a sheet (schema, sample rows).",
        "inputSchema": {"type": "object", "required": ["workbook","selector"], "properties": {"workbook": {"type": "object", "required": ["handle"], "properties": {"handle": {"type":"string"}}}, "selector": {"type": "object", "required": ["sheet"], "properties": {"sheet": {"type": "string"}}}}},
        "outputSchema": {"type": "object", "properties": {"name": {"type":"string"}, "used_range": {"type":"string"}, "columns": {"type": "array"}, "sample": {"type": "array"}}}
    },
    "excel.health.check": {
        "description": "Health status of server.",
        "inputSchema": {"type": "object", "properties": {}},
        "outputSchema": {"type": "object", "properties": {"status": {"type": "string"}, "uptime_s": {"type": "number"}}}
    },
    "excel.cursor.read": {
        "version": "1.0.0",
        "tags": ["cursor"],
        "aliases": [],
        "description": "Read the next page for a previously issued cursor id.",
        "inputSchema": {"$schema": "http://json-schema.org/draft-07/schema#","$id": "schema:excel.cursor.read.input","type": "object","additionalProperties": False,"required": ["id"],"properties": {"id": {"type": "string"}}},
        "outputSchema": {"$schema": "http://json-schema.org/draft-07/schema#","$id": "schema:excel.cursor.read.output","type": "object","properties": {"columns": {"type": "array"}, "rows": {"type": "array"}, "next_cursor": {"type": ["object","null"]}}}
    },
    "excel.audit.history": {
        "version": "1.0.0",
        "tags": ["audit"],
        "aliases": [],
        "description": "Return recent audit log entries.",
        "inputSchema": {"$schema": "http://json-schema.org/draft-07/schema#","$id": "schema:excel.audit.history.input","type": "object","additionalProperties": False,"properties": {"limit": {"type": "integer", "minimum":1, "maximum":500}, "offset": {"type": "integer", "minimum":0}},},
        "outputSchema": {"$schema": "http://json-schema.org/draft-07/schema#","$id": "schema:excel.audit.history.output","type": "object","properties": {"events": {"type": "array"}, "next_offset": {"type": ["integer","null"]}}}
    },
    "ping": {
        "version": "1.0.0",
        "tags": ["health"],
        "aliases": [],
        "description": "Ping endpoint returning server time.",
        "inputSchema": {"$schema": "http://json-schema.org/draft-07/schema#","$id": "schema:ping.input","type": "object","additionalProperties": False,"properties": {}},
        "outputSchema": {"$schema": "http://json-schema.org/draft-07/schema#","$id": "schema:ping.output","type": "object","properties": {"ts": {"type": "number"}}}
    },
    "excel.workbook.preview": {
        "version": "1.0.0",
        "tags": ["excel", "read", "convenience"],
        "aliases": [],
        "description": "Open a workbook and return the first N rows for each sheet in one call.",
        "inputSchema": {
            "$schema": "http://json-schema.org/draft-07/schema#",
            "$id": "schema:excel.workbook.preview.input",
            "type": "object",
            "additionalProperties": False,
            "required": ["path"],
            "properties": {
                "path": {"type": "string"},
                "limit": {"type": "integer", "minimum": 1, "default": 10}
            }
        },
        "outputSchema": {
            "$schema": "http://json-schema.org/draft-07/schema#",
            "$id": "schema:excel.workbook.preview.output",
            "type": "object",
            "additionalProperties": {
                "type": "object",
                "properties": {
                    "columns": {"type": "array"},
                    "rows": {"type": "array"}
                }
            }
        }
    },
    "excel.workbook.consolidate": {
        "version": "1.0.0",
        "tags": ["excel", "join", "write", "convenience"],
        "aliases": [],
        "description": "Create a consolidated sheet by inner-joining two sheets on a key and writing only matching rows from the right sheet.",
    "inputSchema": {
            "$schema": "http://json-schema.org/draft-07/schema#",
            "$id": "schema:excel.workbook.consolidate.input",
            "type": "object",
            "additionalProperties": False,
            "required": ["path", "leftSheet", "rightSheet", "outSheet"],
            "anyOf": [
                {"required": ["key"]},
                {"required": ["keys"]}
            ],
            "properties": {
                "path": {"type": "string"},
                "leftSheet": {"type": "string"},
                "rightSheet": {"type": "string"},
                "key": {"type": "string", "description": "Primary key column (case-insensitive). Use 'keys' for multi-column."},
                "keys": {"type": "array", "items": {"type": "string"}, "description": "Optional multi-column key; overrides 'key' when provided and non-empty."},
                "outSheet": {"type": "string"},
                "keep": {"type": "string", "enum": ["right", "left", "both"], "default": "right", "description": "Which side's columns to keep in the output."},
                "projection": {"type": "array", "items": {"type": "string"}, "description": "Optional explicit list of columns to include in the output (interpreted against the chosen 'keep' side, or joined columns when keep=both)."},
                "limit": {"type": "integer", "minimum": 1}
            }
        },
        "outputSchema": {
            "$schema": "http://json-schema.org/draft-07/schema#",
            "$id": "schema:excel.workbook.consolidate.output",
            "type": "object",
            "properties": {
                "sheet": {"type": "string"},
                "rowcount": {"type": "integer"},
                "write": {"type": "object"}
            }
        }
    }
}
