#!/usr/bin/env bash
set -euo pipefail

# Quick syntax (compilation) check limited to project src tree; excludes virtual env.
# Usage: ./scripts/quick_syntax_check.sh

PY_FILES=$(find excel-mcp/src -type f -name '*.py')

if [ -z "$PY_FILES" ]; then
  echo "No Python files found." >&2
  exit 0
fi

python -m py_compile $PY_FILES

echo "Syntax OK ($(echo "$PY_FILES" | wc -w) files)"
