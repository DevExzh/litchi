# litchi-cfb fuzzing

This cargo-fuzz package covers the OLE2 compound-file reader.

| Target | Input |
| --- | --- |
| `parse_cfb` | Arbitrary bytes (up to 4 MiB) as a compound file: signature, header, FAT and directory parsing, directory walking, and bounded stream lookups. No checked-in corpus. |

Run from this directory, with corpus, artifacts and build output outside the
checkout:

```sh
cargo +nightly fuzz check parse_cfb
CARGO_TARGET_DIR="$scratch/target" cargo +nightly fuzz run parse_cfb "$scratch/corpus" -- \
  -artifact_prefix="$scratch/artifacts/" -max_len=4194304 -timeout=10 -rss_limit_mb=2048
```
