# litchi-rtf fuzzing

This cargo-fuzz package covers the RTF reader and the compressed-RTF decoder.

| Target | Input |
| --- | --- |
| `parse_rtf` | Arbitrary bytes (up to 1 MiB) through the compressed-RTF transport decoder and the `Package` byte parser; successful parses also visit document text and a paragraph selector. No checked-in corpus. |

Run from this directory, with corpus, artifacts and build output outside the
checkout:

```sh
cargo +nightly fuzz check parse_rtf
CARGO_TARGET_DIR="$scratch/target" cargo +nightly fuzz run parse_rtf "$scratch/corpus" -- \
  -artifact_prefix="$scratch/artifacts/" -max_len=1048576 -timeout=10 -rss_limit_mb=2048
```
