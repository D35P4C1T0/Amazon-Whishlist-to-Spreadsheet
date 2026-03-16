#!/usr/bin/env bash
set -euo pipefail

if [ "$#" -lt 1 ] || [ "$#" -gt 2 ]; then
  echo "Usage: $0 <amazon-list-url> [output.xlsx]" >&2
  exit 1
fi

PYTHON_BIN=".venv/bin/python"

if [ ! -x "$PYTHON_BIN" ]; then
  echo "Missing $PYTHON_BIN" >&2
  echo "Set up the local environment first:" >&2
  echo "  python3 -m venv .venv" >&2
  echo "  .venv/bin/python -m pip install -r requirements.txt" >&2
  exit 1
fi

URL="$1"
OUTPUT="${2:-amazon_list.xlsx}"

"$PYTHON_BIN" amazon_list_exporter.py "$URL" -o "$OUTPUT"
