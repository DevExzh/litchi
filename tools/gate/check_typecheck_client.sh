#!/bin/bash
set -eu
tools=$(cd "$1" && pwd)
env=$(cd "$2" && pwd)
mkdir -p "$env/client"
cp "$3" "$env/client/client.py"
cd "$env/client"
unset MYPYPATH PYTHONPATH

# Both checkers inspect packages installed in the client's parent venv.
cat > pyrightconfig.json <<'EOF'
{"venvPath": "..", "venv": "."}
EOF
status=0
"$tools/bin/python" -I -m mypy --config-file= --no-incremental --strict --python-version 3.10 \
    --python-executable "$env/bin/python" client.py || status=$?
"$tools/bin/python" -I -m pyright --pythonversion 3.10 client.py || status=$?
if (( status )); then exit "$status"; fi
"$env/bin/python" -I client.py
