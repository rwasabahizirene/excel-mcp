# Excel MCP Server

Local MCP server exposing structured read/write access to Excel workbooks as defined in `mcp-spec.md`.

## Features
- Read ranges/sheets/tables with filters and paging
- Write (append/upsert/replace) with transactions and backups
- Cross-workbook compare/join/union and virtual views
- Pivot refresh/read, chart export, formula evaluate (best-effort)
- Schema preview and mapping suggest
- Deterministic error codes and auditing

## Requirements
- Python 3.11+
- macOS/Linux (spec states Linux; implementation aims to be portable but enforces path allowlist)

## Install
```bash
python -m venv .venv
source .venv/bin/activate
pip install -e .[dev]
```

## Run
```bash
python src/server.py
```

This starts the MCP server over stdio according to MCP protocol.

## Connect from an MCP client
Configure your client to launch: `python /path/to/excel-mcp/src/server.py`

## Using the tools (examples)
Below are copyable examples for every tool exposed by this MCP. For multi-step flows, use the workbook open → list/read → close pattern, or the convenience tools.

Conventions
- Replace `~/Downloads/MCP/test-report.xlsx` with your real path.
- Headers are normalized to lowercase; use preview to confirm names like "assigned to", "failurereason", etc.
- Two call styles are shown:
	- /call: JSON-RPC requests to tools.call
	- Natural language: a prompt you can issue to an agent that knows this MCP

### Tool index
- [Ping](#ping) — Simple server ping returning a timestamp.
- [excel.health.check](#excel-health-check) — Server health and uptime.
- [fs.allowlist.get](#fs-allowlist-get) — Show allowed filesystem roots (legacy direct method).
- [fs.list_dir](#fs-list-dir) — List files in a directory (legacy direct method).
- [excel.workbook.open → excel.sheets.list → excel.read → excel.workbook.close](#open-list-read-close) — Read workflow.
- [excel.cursor.read](#excel-cursor-read) — Fetch next page for a prior read cursor.
- [excel.sheet.describe](#excel-sheet-describe) — Describe a sheet (used range, columns, sample).
- [excel.write](#excel-write) — Append/replace rows (with backups for replace).
- [excel.join_sheets](#excel-join-sheets) — Join sheets on key columns.
- [excel.union_sheets](#excel-union-sheets) — Union multiple sheets (optional normalization).
- [excel.compare_sheets](#excel-compare-sheets) — Compare sheets with keys/policy.
- [excel.audit.history](#excel-audit-history) — Recent audit log entries.
- [excel.workbook.preview](#excel-workbook-preview) — One-shot preview of first N rows per sheet.
- [excel.workbook.consolidate](#excel-workbook-consolidate) — One-shot inner-join + write with keep/projection.

<a id="ping"></a>
### Ping
- /call
```json
{"jsonrpc":"2.0","id":1,"method":"tools.call","params":{"name":"ping","arguments":{}}}
```
- Natural language
> Ping the excel server and return the timestamp.

<a id="excel-health-check"></a>
### excel.health.check
- /call
```json
{"jsonrpc":"2.0","id":1,"method":"tools.call","params":{"name":"excel.health.check","arguments":{}}}
```
- Natural language
> Check the excel-mcp server health and uptime.

<a id="fs-allowlist-get"></a>
### fs.allowlist.get (legacy direct method)
- Direct method (not via tools.call)
```json
{"jsonrpc":"2.0","id":1,"method":"fs.allowlist.get","params":{}}
```
- Natural language
> Show the file system allowlist roots for this server.

<a id="fs-list-dir"></a>
### fs.list_dir (legacy direct method)
- Direct method (not via tools.call)
```json
{"jsonrpc":"2.0","id":1,"method":"fs.list_dir","params":{"path":"~/Downloads/MCP"}}
```
- Natural language
> List files under ~/Downloads/MCP.

<a id="open-list-read-close"></a>
### excel.workbook.open → excel.sheets.list → excel.read → excel.workbook.close
Read the first N rows from a specific sheet.
- /call sequence
```json
{"jsonrpc":"2.0","id":1,"method":"tools.call","params":{"name":"excel.workbook.open","arguments":{"path":"~/Downloads/MCP/test-report.xlsx"}}}
{"jsonrpc":"2.0","id":2,"method":"tools.call","params":{"name":"excel.sheets.list","arguments":{"handle":"<HANDLE_FROM_OPEN>"}}}
{"jsonrpc":"2.0","id":3,"method":"tools.call","params":{"name":"excel.read","arguments":{"handle":"<HANDLE_FROM_OPEN>","sheet":"ExistingFailures","limit":10}}}
{"jsonrpc":"2.0","id":4,"method":"tools.call","params":{"name":"excel.workbook.close","arguments":{"handle":"<HANDLE_FROM_OPEN>"}}}
```
- Natural language
> Open ~/Downloads/MCP/test-report.xlsx, list sheets, read the first 10 rows from ExistingFailures, then close the workbook.

<a id="excel-cursor-read"></a>
### excel.cursor.read
Continue reading when a read response returns `next_cursor`.
- /call
```json
{"jsonrpc":"2.0","id":1,"method":"tools.call","params":{"name":"excel.cursor.read","arguments":{"id":"<CURSOR_ID_FROM_READ>"}}}
```
- Natural language
> Continue reading using cursor id <CURSOR_ID>.

<a id="excel-sheet-describe"></a>
### excel.sheet.describe
Describe a sheet’s used range, columns, and a small sample.
- /call
```json
{"jsonrpc":"2.0","id":1,"method":"tools.call","params":{"name":"excel.workbook.open","arguments":{"path":"~/Downloads/MCP/test-report.xlsx"}}}
{"jsonrpc":"2.0","id":2,"method":"tools.call","params":{"name":"excel.sheet.describe","arguments":{"workbook":{"handle":"<HANDLE_FROM_OPEN>"},"selector":{"sheet":"ExistingFailures"}}}}
{"jsonrpc":"2.0","id":3,"method":"tools.call","params":{"name":"excel.workbook.close","arguments":{"handle":"<HANDLE_FROM_OPEN>"}}}
```
- Natural language
> Describe the ExistingFailures sheet.

<a id="excel-write"></a>
### excel.write
Append or replace rows in a sheet. Replace mode requires `confirm: true` and creates a backup.
- /call (append)
```json
{"jsonrpc":"2.0","id":1,"method":"tools.call","params":{"name":"excel.write","arguments":{"path":"~/Downloads/MCP/test-report.xlsx","sheet":"NewSheet","mode":"append","rows":[{"story":"TC-9999","status":"Open"},{"story":"TC-10000","status":"In Progress"}],"dry_run":false}}}
```
- /call (replace)
```json
{"jsonrpc":"2.0","id":1,"method":"tools.call","params":{"name":"excel.write","arguments":{"path":"~/Downloads/MCP/test-report.xlsx","sheet":"NewSheet","mode":"replace","rows":[{"story":"TC-1","status":"Fixed"}],"dry_run":false,"confirm":true}}}
```
- Natural language
> Append two rows to NewSheet in ~/Downloads/MCP/test-report.xlsx with story and status fields.

<a id="excel-join-sheets"></a>
### excel.join_sheets
Join two sheets on key columns; names are case-insensitive and normalized to lowercase.
- /call
```json
{"jsonrpc":"2.0","id":1,"method":"tools.call","params":{"name":"excel.workbook.open","arguments":{"path":"~/Downloads/MCP/test-report.xlsx"}}}
{"jsonrpc":"2.0","id":2,"method":"tools.call","params":{"name":"excel.join_sheets","arguments":{"sources":[{"handle":"<HANDLE>","sheet":"NewFailures"},{"handle":"<HANDLE>","sheet":"ExistingFailures"}],"spec":{"on":["story"],"type":"inner","projection":["story","status_x","status_y"]},"limit":1000}}}
{"jsonrpc":"2.0","id":3,"method":"tools.call","params":{"name":"excel.workbook.close","arguments":{"handle":"<HANDLE>"}}}
```
- Natural language
> Inner-join NewFailures and ExistingFailures on story and return story, status_x, and status_y.

<a id="excel-union-sheets"></a>
### excel.union_sheets
Union multiple sheets, optionally normalizing columns.
- /call
```json
{"jsonrpc":"2.0","id":1,"method":"tools.call","params":{"name":"excel.workbook.open","arguments":{"path":"~/Downloads/MCP/test-report.xlsx"}}}
{"jsonrpc":"2.0","id":2,"method":"tools.call","params":{"name":"excel.union_sheets","arguments":{"sources":[{"handle":"<HANDLE>","sheet":"NewFailures"},{"handle":"<HANDLE>","sheet":"ExistingFailures"}],"normalize":true,"limit":500}}}
{"jsonrpc":"2.0","id":3,"method":"tools.call","params":{"name":"excel.workbook.close","arguments":{"handle":"<HANDLE>"}}}
```
- Natural language
> Union NewFailures and ExistingFailures with normalization.

<a id="excel-compare-sheets"></a>
### excel.compare_sheets
Compare two sheets on a set of keys; optionally limit which columns to compare and set a tolerance.
- /call
```json
{"jsonrpc":"2.0","id":1,"method":"tools.call","params":{"name":"excel.workbook.open","arguments":{"path":"~/Downloads/MCP/test-report.xlsx"}}}
{"jsonrpc":"2.0","id":2,"method":"tools.call","params":{"name":"excel.compare_sheets","arguments":{"left":{"handle":"<HANDLE>","sheet":"NewFailures"},"right":{"handle":"<HANDLE>","sheet":"ExistingFailures"},"policy":{"keys":["story"],"compare_columns":["status"],"tolerance":null},"limit":1000}}}
{"jsonrpc":"2.0","id":3,"method":"tools.call","params":{"name":"excel.workbook.close","arguments":{"handle":"<HANDLE>"}}}
```
- Natural language
> Compare NewFailures vs ExistingFailures using story as the key and only compare the status column.

<a id="excel-audit-history"></a>
### excel.audit.history
Return recent audit log entries.
- /call
```json
{"jsonrpc":"2.0","id":1,"method":"tools.call","params":{"name":"excel.audit.history","arguments":{"limit":20,"offset":0}}}
```
- Natural language
> Show the last 20 audit events.

<a id="excel-workbook-preview"></a>
### excel.workbook.preview (convenience)
Open a workbook, list sheets, and return the first N rows for each sheet in a single call.
- /call
```json
{"jsonrpc":"2.0","id":1,"method":"tools.call","params":{"name":"excel.workbook.preview","arguments":{"path":"~/Downloads/MCP/test-report.xlsx","limit":10}}}
```
- Natural language
> Preview the workbook and show the first 10 rows from every sheet.

<a id="excel-workbook-consolidate"></a>
### excel.workbook.consolidate (convenience)
Create a consolidated sheet by inner-joining two sheets on key(s) and writing matches. Defaults to keeping only right-sheet columns and stripping suffixes. Supports:
- Single key (backward compatible)
- Multi-keys via `keys: [..]`
- `keep`: "right" | "left" | "both"
- `projection`: explicit output columns (joined names when keep=both)

- /call (single key; backward compatible)
```json
{"jsonrpc":"2.0","id":1,"method":"tools.call","params":{"name":"excel.workbook.consolidate","arguments":{"path":"~/Downloads/MCP/test-report.xlsx","leftSheet":"NewFailures","rightSheet":"ExistingFailures","key":"story","outSheet":"consolidated"}}}
```
- /call (multi-key; keep both; explicit projection using joined names)
```json
{"jsonrpc":"2.0","id":1,"method":"tools.call","params":{"name":"excel.workbook.consolidate","arguments":{"path":"~/Downloads/MCP/test-report.xlsx","leftSheet":"NewFailures","rightSheet":"ExistingFailures","keys":["story","assigned to"],"keep":"both","projection":["story","status_x","status_y","assigned to"],"outSheet":"consolidated_both"}}}
```
- /call (keep left only with selected columns)
```json
{"jsonrpc":"2.0","id":1,"method":"tools.call","params":{"name":"excel.workbook.consolidate","arguments":{"path":"~/Downloads/MCP/test-report.xlsx","leftSheet":"NewFailures","rightSheet":"ExistingFailures","key":"story","keep":"left","projection":["story","status","failurereason"],"outSheet":"consolidated_left"}}}
```
- Natural language
> Join NewFailures and ExistingFailures by story; first create a consolidated sheet with only the ExistingFailures columns, then produce a version that keeps both sides with columns story, status_x, status_y, and assigned to.

---

See `mcp-spec.md` for reference schemas and details.

## Quick Syntax Check
Run a fast syntax compilation for project sources (excludes the virtual environment):

```bash
./scripts/quick_syntax_check.sh
```

Policy: avoid using `compileall` (slow, traverses venv). Always prefer the script above for CI or local pre-commit syntax validation.
