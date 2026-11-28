# litchi-pages fuzzing

This cargo-fuzz package covers Pages body drawable order and body-table hidden
rows and columns through the selector-first package API. Inputs are small
fixture descriptors from which the harness builds an exact IWA package, so
corpus entries contain no native package bytes.

| Target | Input | Seeds |
| --- | --- | --- |
| `pages_body_drawable_order` | A descriptor for a package with 0 to 16 drawables and an optional body-storage slot, plus a move or permutation; checks native order, body-slot preservation and inverse restoration, and malformed descriptors. | `corpus/pages_body_drawable_order/` |
| `pages_body_table_hidden_axes` | A descriptor for a two-table IWA graph plus a set, clear, reset or no-op of hidden rows/columns; checks readback, patch replay and inverse, and atomic failure on malformed graphs, wire records and metadata. | `corpus/pages_body_table_hidden_axes/` (byte layout in its `README.md`) |

Seeds are hand-written `hex:` descriptors. Run from this directory, with a
scratch copy of the seeds and build output outside the checkout:

```sh
cp corpus/<target>/*.hex "$scratch/corpus/"
CARGO_TARGET_DIR="$scratch/target" cargo +nightly fuzz run <target> "$scratch/corpus" -- \
  -artifact_prefix="$scratch/artifacts/" -max_len=65536 -timeout=10 -rss_limit_mb=2048
```
