## 1. Overview

* **Purpose:** Local MCP server exposing structured read/write access to Excel files and advanced cross-workbook operations.
* **Platform:** Linux only.
* **Concurrency:** Single-user, exclusive write.
* **Scope:** Core + Advanced tier (cross-workbook comparisons/joins, unions, virtual views).
* **Security:** Restrict to `~/Downloads/MCP/` (allow-listed root). No macros, no external links.
* **Performance target:** Workbooks up to ~300 MB. Paging/cursor for large reads.

---

## 2. Capability Matrix

| Feature                          | Supported ✅                                                                                    | Not Supported ❌                        | Notes                                |
| -------------------------------- | ----------------------------------------------------------------------------------------------- | --------------------------------------- | ------------------------------------ |
| **Read – Range/Sheet**    | ✅ A1 ranges, full sheets, named ranges, tables                                                 | ❌ Irregular/merged shapes              | Data normalized into rows × columns |
| **Read – Filters**        | ✅`=`,`!=`,`>`,`<`,`>=`,`<=`,`in`,`contains`,`startswith`,`endswith`, regex | ❌ Arbitrary Excel formula filters      |                                      |
| **Read – Paging**         | ✅ Limit/offset, cursor continuation                                                            | ❌ Streaming beyond cap                 | Hard cap: 200k rows per call         |
| **Read – Multi-workbook** | ✅ via compare/join/union                                                                       | ❌ Transparent external links           |                                      |
| **Write – Append**        | ✅ With optional conflict policy                                                                | ❌ Styling/formatting                   |                                      |
| **Write – Upsert**        | ✅ By key columns                                                                               | ❌ Complex merges without key           |                                      |
| **Write – Replace**       | ✅ Atomic sheet/table replace                                                                   | ❌ Partial formatting replace           | Always backups before replace        |
| **Cross-workbook Compare** | ✅ Row/col diffs by key                                                                         | ❌ Fuzzy logic without keys             | Tolerance supported                  |
| **Join**                   | ✅ Inner/left/right/outer                                                                       | ❌ Complex SQL functions                | Column suffixes applied              |
| **Union**                  | ✅ Null-fill for missing cols                                                                   | ❌ Mixed schema joins without normalize |                                      |
| **Virtual Views**          | ✅ Create reusable logical views                                                                | ❌ Materialize w/o request              |                                      |
| **Pivot**                  | ✅ Refresh, read                                                                                | ❌ Create new pivots                    |                                      |
| **Charts**                 | ✅ Export (PNG default)                                                                         | ❌ Create new charts                    |                                      |
| **Formulas**               | ✅ Best-effort evaluate (local engine)                                                          | ❌ Full Excel parity                    | Returns confidence flag              |
| **Schema Preview**         | ✅ Tool included                                                                                | ❌ —                                   | Helps before writes                  |
| **Mapping Suggest**        | ✅ Tool included                                                                                | ❌ —                                   | Suggest keys/joins                   |

---

## 3. Security Defaults

* **Allow-list root:** `~/Downloads/MCP/`.
* All requested paths resolved inside allow-list after symlink resolution, else → `E_AUTHZ`.
* **Macros disabled.** `.xlsm` can be read as data, but no execution.
* **Backups:** Always created for destructive writes. Retain last **10** backups per workbook.

---

## 4. Data Handling Defaults

* **Column normalization:** Trim, collapse spaces, case-insensitive, Unicode NFC.
* **Keys for joins/upserts:** Priority → `["ID"]`, `["Id"]`, `["Record ID"]`, `["Key"]`. Require explicit if none found.
* **Type inference:** Numbers (commas tolerated), Dates (ISO-8601 out, supports Excel serials), Booleans (`TRUE/FALSE`, `Yes/No`, `1/0`).
* **Date output:** ISO-8601 (e.g., `2025-09-24T00:00:00Z`).
* **Numeric tolerance:** Default = `0`. Optional per-column overrides.
* **Paging:** Default `limit=10,000`; hard cap 200,000 rows; cursor for larger.
* **Writes:** Dry-run preview required for destructive replace unless `confirm:true`.
* **Conflict policy:** Default `fail`.

---

## 5. Tools (High-level)

### Filesystem

* `fs.allowlist.get` → return allow-listed roots.
* `fs.list_dir` → list `.xlsx` files in a directory.

### Workbook Lifecycle

* `excel.workbook.open` / `close` → get handle to file.
* `excel.sheets.list` → enumerate sheets.
* `excel.sheet.describe` → schema, types, sample rows.

### Data Access

* `excel.read` → read ranges/tables with filters + paging.
* `excel.cursor.read` → continue cursor reads.

### Data Writes

* `excel.write` → append/upsert/replace rows with transactions.

### Cross-Workbook

* `excel.compare_sheets` → row/col diff.
* `excel.join_sheets` → SQL-style join.
* `excel.union_sheets` → stack compatible sheets.
* `excel.virtual_view.create` → define reusable logical view.

### Analysis & Assist

* `excel.schema.preview` → show columns/types/sample before write.
* `excel.mapping.suggest` → propose key/column matches across sheets.

### Pivots & Charts

* `excel.pivot.refresh` → refresh pivot.
* `excel.pivot.read` → extract summarized values.
* `excel.chart.export` → export existing chart (PNG default).

### Formulas

* `excel.formula.evaluate` → evaluate simple formulas, best-effort.

### Health & Audit

* `excel.health.check` → status, uptime.
* `excel.audit.history` → recent operations log (last 500).
* `excel.version.snapshot` → manual backup.

---

## 6. Errors (Deterministic Codes)

* `E_AUTHZ` — path not allowed.
* `E_NOT_FOUND` — workbook/sheet/table not found.
* `E_SCHEMA` — schema mismatch.
* `E_CONFLICT` — key conflict in write.
* `E_CAPABILITY` — unsupported feature (e.g. pivot create).
* `E_RANGE` — invalid range/columns.
* `E_LIMIT` — result exceeds caps.
* `E_IO` — disk/permission errors.
* `E_TXN` — transaction failed, rolled back.
* `E_ENGINE` — formula/pivot engine failed.
* `E_INTERNAL` — unexpected error.

---

## 7. Audit & Logging

* Store last **500** audit events.
* Each includes timestamp, action, file path, sheet, row count, user, correlation id.

---

## 8. Usability Enhancements

* Schema preview & mapping suggest help agents avoid errors.
* Dry-run previews before destructive writes.
* Clear error hints (e.g., list available columns).
* Auto-sample (50 rows) in `describe` for context.
