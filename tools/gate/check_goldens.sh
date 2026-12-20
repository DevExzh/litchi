#!/bin/bash
set -euo pipefail
# Compare with reviewed snapshots; regeneration is a separate reviewed action.
unset LITCHI_BLESS
# Keep the renderer isolated from other packages' compression features.
cargo test -q -p litchi-equation --no-default-features --features render --test render -- --ignored --exact standalone_png_bytes
cargo test -q -p litchi-imgconv --no-default-features --lib bitmap_converts_to_office_formats
cargo test -q -p litchi-imgconv --features extra-formats --lib bitmap_converts_to_avif
cargo test -q -p litchi-ops --all-features --test capabilities --test registry
features=$(python3 - <<'PY'
import tomllib
with open('crates/litchi-ops/Cargo.toml', 'rb') as f:
    features=tomllib.load(f)['features']
print(','.join(k for k in features if k not in ('default', 'encryption')))
PY
)
cargo test -q -p litchi-ops --features "$features" --test capabilities --test registry
features_without_conversion=$(python3 - <<'PY'
import tomllib
with open('crates/litchi-ops/Cargo.toml', 'rb') as f:
    features=tomllib.load(f)['features']
print(','.join(k for k in features if k not in ('default', 'encryption', 'conversion')))
PY
)
cargo test -q -p litchi-ops --features "$features_without_conversion" --test capabilities --test registry
cargo test -q -p litchi-ops --features "$features_without_conversion,encryption" --test capabilities --test registry
cargo test -q -p litchi-cli --all-features --test officecli_corpus
python3 tools/officecli_capability_delta.py --check
python3 tools/officecli_corpus.py --check
