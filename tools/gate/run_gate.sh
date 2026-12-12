#!/bin/bash
# Coordinator gate: the 54 rows, run serially, one summary file.
#
# Usage: tools/gate/run_gate.sh <name> [row ...]
#   <name>   result directory name.
#   row      optional selection by index (41) or name (fuzz); default all rows.
#   --list   print the row table and exit.
#
# Environment:
#   GATE_DIR       checkout to gate (default: the checkout holding this script).
#   GATE_OUT       result directory (default: $GATE_DIR/target/gate-results/<name>).
#   CARGO_TARGET_DIR  build directory (default: $GATE_DIR/target); a directory
#                  not named `target` gets a `target` subdirectory for the gate.
#                  A relative path is taken from the caller's directory; a
#                  symbolic link is refused. Only a target the gate created
#                  (or the checkout's own) is ever pruned.
#   GATE_EXTRA     extra clippy `-p` arguments for row 1.
#   GATE_OFFLINE   set to 1 to forbid network access (CARGO_NET_OFFLINE).
#   GATE_PY_VENV   virtual environment holding maturin, mypy and pyright for
#                  the python-typecheck row; without one that row is SKIP.
#   GATE_LOCK_SEED Cargo.lock to copy into a checkout that has none (this
#                  library workspace does not track its root lock).
#   CARGO_HOME, RUSTUP_HOME, HOME  toolchain location (defaults derived from
#                  the passwd entry, so a systemd scope with an empty
#                  environment works the same as a login shell).
#
# Results: $GATE_OUT/summary.txt has one `NN name=status` line per row and a
# final `DONE failed=N skipped=N` line; $GATE_OUT/NN-name.out holds each row's
# output. A row that exits 77 lacks a prerequisite: its status is SKIP.
# Every cargo call goes through tools/gate/bin/cargo (per-command systemd
# memory scope). Exit status is 0 only when every selected row passes; a
# skipped row has not passed.
set -u
HERE=$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)
NAME=${1:?usage: run_gate.sh <name> [row ...] | --list}
shift
START_DIR=$PWD
GATE_DIR=$(cd "${GATE_DIR:-$HERE/../..}" && pwd) || exit 2
cd "$GATE_DIR" || exit 2

# Toolchain: never rely on a login-shell PATH.
export HOME=${HOME:-$(getent passwd "$(id -u)" | cut -d: -f6)}
export CARGO_HOME=${CARGO_HOME:-$HOME/.cargo}
export RUSTUP_HOME=${RUSTUP_HOME:-$HOME/.rustup}
export PATH="$GATE_DIR/tools/gate/bin:$CARGO_HOME/bin:/usr/local/bin:/usr/bin:/bin"
unset LITCHI_CAPPED RUSTC

export CARGO_BUILD_JOBS=${CARGO_BUILD_JOBS:-8} RUST_TEST_THREADS=${RUST_TEST_THREADS:-8}
# The headroom check prunes only a directory named `target` that carries the
# gate's ownership marker. A custom CARGO_TARGET_DIR with another name gets a
# `target` inside it. A relative path is taken from the caller's directory and
# made absolute, so every row (some change directory) sees the same target.
DEFAULT_TARGET=$GATE_DIR/target
CARGO_TARGET_DIR=${CARGO_TARGET_DIR:-$DEFAULT_TARGET}
[ "$(basename "$CARGO_TARGET_DIR")" = target ] || CARGO_TARGET_DIR=${CARGO_TARGET_DIR%/}/target
CARGO_TARGET_DIR=$(cd "$START_DIR" && realpath -ms -- "$CARGO_TARGET_DIR") || exit 2
if [ -L "$CARGO_TARGET_DIR" ]; then
    echo "CARGO_TARGET_DIR $CARGO_TARGET_DIR is a symbolic link; point it at a real directory" >&2
    exit 2
fi
export CARGO_TARGET_DIR CARGO_INCREMENTAL=0
export CARGO_PROFILE_DEV_DEBUG=0 CARGO_PROFILE_TEST_DEBUG=0 CARGO_TERM_COLOR=never
[ "${GATE_OFFLINE:-}" = 1 ] && export CARGO_NET_OFFLINE=true
export TMPDIR=${GATE_TMPDIR:-/tmp/litchi-gate-$(id -u)/$NAME}

S=tools/gate
CHUNKED="python3 $S/chunked_cargo_tests.py"
FEATURES=$(python3 -c 'import tomllib;f=tomllib.load(open("crates/litchi-ops/Cargo.toml","rb"))["features"];print(",".join(k for k in f if k not in ("default","encryption")))')
SUBS=("" xlsx pptx docx xls xlsb doc ppt rtf odt ods odp oth odm odg odc odi odb odf-formula pages keynote numbers)
LEAF="-p litchi-docx -p litchi-pptx -p litchi-xlsx -p litchi-xlsb -p litchi-doc -p litchi-xls -p litchi-ppt -p litchi-rtf -p litchi-odt -p litchi-odp -p litchi-opc -p xml-minifier -p litchi-drawingml -p litchi-spreadsheet-drawing -p litchi-keynote -p litchi-pages -p litchi-numbers -p litchi-numbers-wire -p litchi-iwa-text-wire"
TOOL_MODULES="tools.test_check_api_glossary tools.test_api_debt_inventory tools.test_validate_api_disposition tools.test_final_api_inventory tools.test_raw_api_coverage tools.test_officecli_corpus tools.test_officecli_capability_delta tools.test_no_3rdparty_references tools.test_check_crate_boundaries tools.test_non_iwork_gate tools.test_check_iwork_leaf_public_api tools.test_gate_runner tools.test_check_docs_policy"
# Every crates/*/fuzz workspace has a tracked Cargo.lock; all are checked --locked.
FUZZ='set -e; export CARGO_TARGET_DIR="$CARGO_TARGET_DIR/fuzz"
for m in crates/*/fuzz/Cargo.toml; do echo "+ check $m"; cargo check -q --locked --manifest-path "$m" --bins --all-features; done
cargo run -q --locked --release --manifest-path crates/litchi-ops/fuzz/Cargo.toml --bin smoke_batch_payload
cargo run -q --locked --release --manifest-path crates/litchi-ops/fuzz/Cargo.toml --features apply --bin smoke_batch_payload'
# The Python steps of the CI job "repository policy checks" that the fmt,
# tooling-unit, crate-boundaries and corpus-dispositions rows do not run.
POLICY='set -e
python3 tools/check_example_targets.py
python3 -m unittest tools/test_check_example_targets.py
python3 -m unittest tools.test_chunked_cargo_tests
python3 -m unittest tools/test_check_numbers_public_dependencies.py
python3 tools/check_numbers_public_dependencies.py
python3 -m unittest tools.test_native_odf_resave
python3 -m unittest tools.test_native_office_corpus
python3 -m unittest tools.test_publish_crates
python3 tools/publish_crates.py order
python3 tools/publish_crates.py check --ci'
# The type checks of the Python binding CI workflow, against a wheel built
# into the result directory and installed into a throwaway client environment.
PYTYPES='set -e
tools=${GATE_PY_VENV:-}
for t in python maturin mypy pyright; do
    if [ -z "$tools" ] || [ ! -x "$tools/bin/$t" ]; then
        echo "SKIP: set GATE_PY_VENV to a virtual environment with maturin, mypy and pyright (missing: ${tools:-GATE_PY_VENV}/bin/$t)"
        exit 77
    fi
done
tools=$(cd "$tools" && pwd)
wheels="$GATE_RESULTS/wheel" env="$TMPDIR/python-typecheck"
rm -rf "$wheels" "$env"
"$tools/bin/maturin" build --manifest-path crates/pyo3-litchi/Cargo.toml --out "$wheels"
bash tools/gate/install_typecheck_wheel.sh "$tools" "$env" "$wheels"/*.whl
site=$("$env/bin/python" -I -c "import sysconfig; print(sysconfig.get_path(\"purelib\"))")
(export PYTHONPATH="$site"
 cd crates/pyo3-litchi
 "$tools/bin/python" -m mypy
 "$tools/bin/python" -m pyright
 "$tools/bin/python" -m mypy.stubtest litchi_py --allowlist stubtest-allowlist.txt --mypy-config-file pyproject.toml)
"$env/bin/python" crates/pyo3-litchi/scripts/generate_vocabulary.py --check
bash tools/gate/check_typecheck_client.sh "$tools" "$env" crates/pyo3-litchi/tests/typing/client.py'

ROWS=()   # "name<TAB>command" (command is run with bash -c)
row() { ROWS+=("$1"$'\t'"$2"); }
row fmt "cargo fmt --all --check && cargo sort --workspace --check"
row clippy-all-features "cargo clippy -q ${GATE_EXTRA:-} -p litchi-cli -p litchi-ops -p litchi -p litchi-py --all-targets --all-features -- -D warnings"
row clippy-ops-no-encryption "cargo clippy -q -p litchi-ops --features '$FEATURES' --all-targets -- -D warnings"
for f in "${SUBS[@]}"; do
    row "clippy-ops-${f:-none}" "cargo clippy -q -p litchi-ops --no-default-features ${f:+--features $f} --all-targets -- -D warnings"
done
row tests-ops "$CHUNKED -p litchi-ops --all-features"
row tests-facade "$CHUNKED -p litchi --all-features && cargo test -q -p litchi --doc"
row tests-core "$CHUNKED -p litchi-core --all-features"
row clippy-leaves "cargo clippy -q $LEAF --all-targets --all-features -- -D warnings"
row clippy-ods "cargo clippy -q -p litchi-ods --all-targets --all-features -- -D warnings"
row tests-leaves "$CHUNKED $LEAF --all-features"
row tests-ods-full "$CHUNKED -p litchi-ods --all-features"
row clippy-workspace "cargo clippy -q --workspace --all-targets --all-features -- -D warnings"
row tests-workspace-excluding-ods-ops "$CHUNKED --workspace --exclude litchi-ods --exclude litchi-ops --all-features"
row wsdoc "CARGO_BUILD_JOBS=1 RUSTDOCFLAGS=-Dwarnings cargo doc -q --workspace --no-deps --all-features"
row ppt-alone "cargo test -q -p litchi-ppt --all-features --lib"
row rustdoc-core-ops-facade "RUSTDOCFLAGS=-Dwarnings cargo doc -q --no-deps --all-features -p litchi-core -p litchi-ops -p litchi"
row cli-tests "$CHUNKED -p litchi-cli --all-features"
row python-bindings "bash crates/pyo3-litchi/tests/run_tests.sh"
row feature-matrix "python3 tools/check_feature_matrix.py"
row feature-matrix-clippy "python3 tools/check_feature_matrix.py --only facade,facade-aggregate --all-targets --clippy"
row fuzz "$FUZZ"
row goldens "bash $S/check_goldens.sh"
row golden-clean 'test -z "$(git status --short | grep -v "^[AMDR] ")"'
row native-resave-check "cd tools/native-resave && cargo check --locked --all-targets"
row api-glossary 'RUSTC_BOOTSTRAP=1 python3 tools/check_api_glossary.py --target-dir "$CARGO_TARGET_DIR"'
row iwork-leaf-api "python3 -m unittest tools.test_check_iwork_leaf_public_api"
row tooling-unit "python3 -m unittest $TOOL_MODULES && python3 tools/check_docs_policy.py"
row crate-boundaries "python3 tools/check_crate_boundaries.py"
row non-iwork-gate "python3 tools/non_iwork_gate.py verify"
row corpus-dispositions "python3 tools/officecli_capability_delta.py --check && python3 tools/officecli_corpus.py --check"
row rustdoc-ops-no-default-features "RUSTDOCFLAGS=-Dwarnings cargo doc -q --no-deps --no-default-features -p litchi-ops"
row repository-policy "$POLICY"
row python-typecheck "$PYTYPES"

if [ "${#ROWS[@]}" -ne 54 ]; then echo "gate defines ${#ROWS[@]} rows, expected 54" >&2; exit 2; fi
if [ "$NAME" = --list ]; then
    for i in "${!ROWS[@]}"; do printf '%02d %s\n' "$i" "${ROWS[$i]%%$'\t'*}"; done
    exit 0
fi

selected() {  # selected <index> <name>
    [ "$#" -gt 0 ] || return 1
    [ "${#SELECT[@]}" -eq 0 ] && return 0
    local s
    for s in "${SELECT[@]}"; do
        if [ "$s" = "$2" ] || { [[ "$s" =~ ^[0-9]+$ ]] && [ "$((10#$s))" -eq "$1" ]; }; then return 0; fi
    done
    return 1
}
SELECT=("$@")
G=${GATE_OUT:-$GATE_DIR/target/gate-results/$NAME}
export GATE_RESULTS=$G
# The gate owns the checkout's own target and any target it creates; a
# pre-existing custom target without the marker is measured but never pruned.
[ -d "$CARGO_TARGET_DIR" ] && [ "$CARGO_TARGET_DIR" != "$DEFAULT_TARGET" ] || owned=1
mkdir -p "$TMPDIR" "$G" "$CARGO_TARGET_DIR"
[ -n "${owned:-}" ] && : > "$CARGO_TARGET_DIR/.litchi-gate-owned"

{
    echo "gate=$NAME dir=$GATE_DIR commit=$(git rev-parse HEAD) dirty=$(git status --porcelain | wc -l)"
    echo "started=$(date -u +%FT%TZ)"
    echo "PATH=$PATH"
    echo "cargo=$(cargo -V 2>&1)"
    rustc -vV 2>&1
} > "$G/environment.txt"
if ! rustc -V >/dev/null 2>&1 || ! cargo -V >/dev/null 2>&1; then
    echo "toolchain not found under $CARGO_HOME/bin; see $G/environment.txt" >&2
    exit 2
fi

# Root Cargo.lock: this library workspace does not track it, but
# several rows (feature matrix, --locked legs) need one. A checkout without a
# lock gets GATE_LOCK_SEED (e.g. the trunk worktree's lock) or, without a
# seed, a freshly resolved one; either way `cargo metadata` then reconciles it
# with the manifests, and the identity is recorded.
if [ ! -f Cargo.lock ]; then
    if [ -n "${GATE_LOCK_SEED:-}" ]; then
        cp "$GATE_LOCK_SEED" Cargo.lock || exit 2
        echo "lock=seeded from $GATE_LOCK_SEED" >> "$G/environment.txt"
    else
        cargo generate-lockfile -q >> "$G/environment.txt" 2>&1 || exit 2
        echo "lock=generated" >> "$G/environment.txt"
    fi
fi
if ! cargo metadata -q --format-version 1 > /dev/null 2>> "$G/environment.txt"; then
    echo "cargo metadata failed; see $G/environment.txt" >&2
    exit 2
fi
echo "lock_sha256=$(sha256sum Cargo.lock | cut -d' ' -f1)" >> "$G/environment.txt"

: > "$G/summary.txt"
failed=0 skipped=0
for i in "${!ROWS[@]}"; do
    name=${ROWS[$i]%%$'\t'*}
    command=${ROWS[$i]#*$'\t'}
    selected "$i" "$name" || continue
    out=$(printf '%s/%02d-%s.out' "$G" "$i" "$name")
    if ! python3 "$S/target_headroom.py" "$CARGO_TARGET_DIR" >> "$G/headroom.out" 2>&1; then
        echo "target headroom check failed; see headroom.out" > "$out"
        status=125
    else
        start=$(date +%s)
        bash -c "$command" > "$out" 2>&1 < /dev/null
        status=$?
        echo "[row $i $name: exit $status after $(( $(date +%s) - start ))s]" >> "$out"
    fi
    if [ "$status" -eq 77 ]; then
        status=SKIP skipped=$((skipped + 1))
    elif [ "$status" -ne 0 ]; then
        failed=$((failed + 1))
    fi
    printf '%02d %s=%s\n' "$i" "$name" "$status" >> "$G/summary.txt"
done
echo "DONE failed=$failed skipped=$skipped finished=$(date -u +%FT%TZ)" >> "$G/summary.txt"
[ "$failed" -eq 0 ] && [ "$skipped" -eq 0 ]
