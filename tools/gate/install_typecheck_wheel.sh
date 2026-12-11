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
site=$("$env/bin/python" -I -c 'import sysconfig; print(sysconfig.get_path("purelib"))')
# Reuse the binding's runtime dependency offline without adding the tools site to sys.path.
runtime_site=$("$tools/bin/python" -I -c 'from importlib.metadata import distribution; print(distribution("typing-extensions").locate_file(""))')
cp -R "$runtime_site/typing_extensions.py" "$runtime_site"/typing_extensions-*.dist-info "$site/"

installer=$(mktemp -d)
trap 'rm -rf -- "$installer"' EXIT
"$tools/bin/python" -m venv "$installer"
"$installer/bin/python" -I -m pip --python "$env/bin/python" install -q --no-index "$@"

"$env/bin/python" - <<'PY'
from pathlib import Path
import sys
from litchi_py import _native

native = Path(_native.__file__).resolve()
env = Path(sys.prefix).resolve()
if not native.is_relative_to(env):
    raise SystemExit(f"Expected litchi_py._native inside {env}, imported {native}")
PY
