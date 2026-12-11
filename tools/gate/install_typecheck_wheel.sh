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
"$tools/bin/python" -m venv "$env"
# pip skips a wheel if it can already see the same version in the tools venv.
"$env/bin/python" -I -m pip install -q --no-index --no-deps "$@"
purelib() { "$1" -c 'import sysconfig; print(sysconfig.get_path("purelib"))'; }
purelib "$tools/bin/python" > "$(purelib "$env/bin/python")/gate-tools.pth"

"$env/bin/python" - <<'PY'
from pathlib import Path
import sys
from litchi_py import _native

native = Path(_native.__file__).resolve()
env = Path(sys.prefix).resolve()
if not native.is_relative_to(env):
    raise SystemExit(f"Expected litchi_py._native inside {env}, imported {native}")
PY
