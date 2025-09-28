from __future__ import annotations

import argparse
import importlib
import json
from pathlib import Path
import sys


def main():
    parser = argparse.ArgumentParser(description="Export Allure failures JSON to Excel using excel-mcp writer")
    parser.add_argument("--json", dest="json_path", type=str, default=None, help="Path to the JSON file containing rows[] to export")
    parser.add_argument("--out", dest="out_xlsx", type=str, default=str(Path("~/Downloads/MCP/Allure-Failures-758.xlsx").expanduser()), help="Output .xlsx path (must be within allowlist)")
    parser.add_argument("--sheet", dest="sheet", type=str, default="Allure_Failures_758", help="Sheet name to write")
    args = parser.parse_args()

    # Ensure we can import project modules (add src to path)
    repo_root = Path(__file__).resolve().parents[1]
    src_path = repo_root / "src"
    if str(src_path) not in sys.path:
        sys.path.insert(0, str(src_path))

    # Dynamic imports to avoid static analysis errors
    tools_write = importlib.import_module("tools.write")
    models_common = importlib.import_module("models.common")

    excel_write = getattr(tools_write, "excel_write")
    WriteMode = getattr(models_common, "WriteMode")

    # Resolve inputs
    json_path = Path(args.json_path) if args.json_path else (repo_root / "tests" / "allure-failures-758.json")
    out_xlsx = Path(args.out_xlsx).expanduser()
    out_sheet = args.sheet

    data = json.loads(json_path.read_text(encoding="utf-8"))
    rows = data.get("rows", [])

    if not rows:
        print(json.dumps({"ok": False, "error": "No rows found in JSON; nothing to export.", "json": str(json_path)}))
        return

    # Write/replace the sheet in a new workbook
    res = excel_write(
        str(out_xlsx),
        out_sheet,
        mode=WriteMode.replace,
        rows=rows,
        key_columns=None,
        dry_run=False,
        confirm=True,
    )

    print(
        json.dumps(
            {
                "ok": True,
                "output_path": str(out_xlsx),
                "sheet": out_sheet,
                "rowcount": len(rows),
                "write": res,
            }
        )
    )


if __name__ == "__main__":
    main()
