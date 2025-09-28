from __future__ import annotations

import enum
from typing import Dict, List, Optional, Tuple
from pydantic import BaseModel, Field

ALLOWLIST_ROOT = "~/Downloads/MCP/"


class ConflictPolicy(str, enum.Enum):
    fail = "fail"
    skip = "skip"
    overwrite = "overwrite"


class WriteMode(str, enum.Enum):
    append = "append"
    upsert = "upsert"
    replace = "replace"


class JoinType(str, enum.Enum):
    inner = "inner"
    left = "left"
    right = "right"
    outer = "outer"


class ReadFilterOp(str, enum.Enum):
    eq = "="
    ne = "!="
    gt = ">"
    lt = "<"
    ge = ">="
    le = "<="
    contains = "contains"
    startswith = "startswith"
    endswith = "endswith"
    _in = "in"
    regex = "regex"


DEFAULT_LIMIT = 10_000
HARD_CAP_ROWS = 200_000
BACKUP_RETENTION = 10

DEFAULT_KEYS_PRIORITY = [["ID"], ["Id"], ["Record ID"], ["Key"]]


class AuditEvent(BaseModel):
    ts: float
    action: str
    file: Optional[str] = None
    sheet: Optional[str] = None
    row_count: Optional[int] = None
    user: Optional[str] = None
    correlation_id: Optional[str] = None
    meta: Dict = Field(default_factory=dict)


class CursorRef(BaseModel):
    id: str
    position: int
    limit: int


class RangeRef(BaseModel):
    workbook: str
    sheet: str
    a1: Optional[str] = None
    named_range: Optional[str] = None
    table: Optional[str] = None


class ReadRequest(BaseModel):
    ref: RangeRef
    filters: Optional[List[Tuple[str, ReadFilterOp, object]]] = None
    limit: int = DEFAULT_LIMIT
    offset: int = 0
    cursor: Optional[CursorRef] = None


class ReadResponse(BaseModel):
    columns: List[str]
    rows: List[List[object]]
    next_cursor: Optional[CursorRef] = None


class WriteRequest(BaseModel):
    ref: RangeRef
    mode: WriteMode
    rows: List[Dict[str, object]]
    key_columns: Optional[List[str]] = None
    conflict_policy: ConflictPolicy = ConflictPolicy.fail
    dry_run: bool = False
    confirm: bool = False


class WriteResponse(BaseModel):
    inserted: int = 0
    updated: int = 0
    replaced: bool = False
    backup_path: Optional[str] = None


class DescribeResponse(BaseModel):
    columns: List[str]
    types: Dict[str, str]
    sample_rows: List[Dict[str, object]]


class HealthResponse(BaseModel):
    status: str
    uptime_s: float
