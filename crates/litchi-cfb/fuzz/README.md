# litchi-cfb fuzz targets

| Target | Purpose |
| --- | --- |
| `cfb_streams` | Write and reopen streams in a compound file. |
| `parse_cfb` | Parse arbitrary bytes as a compound file and walk its directory and streams. |

```sh
cargo +nightly fuzz run <target>
```
