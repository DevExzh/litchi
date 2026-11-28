# litchi-numbers-wire fuzzing

This cargo-fuzz package covers the borrowed Numbers cell wire views; it
depends only on `litchi-numbers-wire` and `libfuzzer-sys`.

| Target | Input | Seeds |
| --- | --- | --- |
| `pre_bnc_cell` | Bytes as one legacy pre-BNC cell (versions 0 to 4): source-backed slices, typed scalar fields, truncation, unknown flags and non-finite scalars. | `corpus/pre_bnc_cell/` (hand-written hex recipes) |
| `table_cells` | Bytes as a table-cell tile, plus a built-in valid BNC row so row-span iteration and value classification stay reachable. | none |

Run from this directory, with a scratch copy of the seeds and build output
outside the checkout:

```sh
cp -R corpus/pre_bnc_cell/. "$scratch/corpus/"
CARGO_TARGET_DIR="$scratch/target" cargo +nightly fuzz run pre_bnc_cell "$scratch/corpus" -- \
  -artifact_prefix="$scratch/artifacts/" -max_len=65536 -timeout=10 -rss_limit_mb=2048
```
