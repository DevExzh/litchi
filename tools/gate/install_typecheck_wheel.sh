#!/bin/bash
set -eu
tools=$1 env=$2
shift 2

shopt -s dotglob nullglob
contents=("$env"/*)
if (( ${#contents[@]} )); then
    echo "Expected an empty wheel installation directory: $env" >&2
    exit 1
fi
"$tools/bin/python" -m venv --without-pip "$env"
installer=$(mktemp -d)
trap 'rm -rf -- "$installer"' EXIT
"$tools/bin/python" -m venv "$installer"
"$tools/bin/python" -I "$(dirname "$0")/pack_typing_extensions.py" "$installer"
"$installer/bin/python" -I -m pip --python "$env/bin/python" install -q --no-index --find-links "$installer" "$@"

"$env/bin/python" - <<'PY'
from pathlib import Path
import sys
from litchi_py import _native

native = Path(_native.__file__).resolve()
env = Path(sys.prefix).resolve()
if not native.is_relative_to(env):
    raise SystemExit(f"Expected litchi_py._native inside {env}, imported {native}")
PY
