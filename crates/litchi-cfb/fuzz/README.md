# litchi-cfb fuzzing

This fuzz package feeds arbitrary bytes to the OLE2 compound-file reader.

| Target | Purpose |
| --- | --- |
| `parse_cfb` | Parse arbitrary bytes as a compound file and walk its directory and streams. |

Run from this directory:

```sh
cargo +nightly fuzz run <target>
```
