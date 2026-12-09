#!/usr/bin/env bash
set -euo pipefail
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PYTHON_BIN="${WORD_STUDIO_PYTHON:-}"
if [ -n "$PYTHON_BIN" ]; then
  if ! "$PYTHON_BIN" -c 'import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)'; then
    echo "WORD_STUDIO_PYTHON must point to Python 3.10+." >&2
    exit 1
  fi
else
  for candidate in python3 python3.14 python3.13 python3.12 python3.11 python3.10; do
    if command -v "$candidate" >/dev/null 2>&1 &&
       "$candidate" -c 'import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)' >/dev/null 2>&1; then
      PYTHON_BIN="$(command -v "$candidate")"
      break
    fi
  done
fi
if [ -z "$PYTHON_BIN" ]; then
  echo "Python 3.10+ is required. Please install Python and try again." >&2
  exit 1
fi
exec "$PYTHON_BIN" "$SCRIPT_DIR/scripts/install.py" "$@"
