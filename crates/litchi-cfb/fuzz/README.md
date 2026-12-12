# litchi-cfb fuzz targets

| Target | Purpose |
| --- | --- |
| `cfb_streams` | Write and reopen streams in a compound file. |
| `parse_cfb` | Parse arbitrary bytes as a compound file and walk its directory and streams. |
| `cfb_tables` | Read compound files with broken sector chains, directory links, stream sizes and header fields. |

```sh
cargo +nightly fuzz run <target>
```
