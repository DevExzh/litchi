# litchi-numbers fuzzing

This cargo-fuzz package covers the Numbers merged-cell reader through the
package facade.

| Target | Input |
| --- | --- |
| `numbers_table_merges` | Sheet/table selectors (names, indexes, out-of-range, missing) against `test-data/iwork/numbers/table-merges-native.numbers`, one-byte mutations of that package, and arbitrary ZIP-prefixed bytes. A successful read must leave the package bytes unchanged. |

The fixture was made for this repository in Numbers 14.4 (see
`test-data/iwork/README.md`). There is no checked-in corpus.

Run from this directory, with corpus, artifacts and build output outside the
checkout:

```sh
cargo +nightly fuzz check numbers_table_merges
CARGO_TARGET_DIR="$scratch/target" cargo +nightly fuzz run numbers_table_merges "$scratch/corpus" -- \
  -artifact_prefix="$scratch/artifacts/" -max_len=65536 -timeout=10 -rss_limit_mb=2048
```
