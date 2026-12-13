# litchi-core fuzz targets

| Target | Purpose |
| --- | --- |
| `detect_format` | Feed arbitrary bytes to the RTF signature detector. |
| `selector_grammar` | Parse arbitrary text as paths and queries, checking that every accepted value prints and reparses to itself. |

```sh
cargo +nightly fuzz run <target>
```
