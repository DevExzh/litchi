# litchi-rtf fuzz targets

| Target | Purpose |
| --- | --- |
| `write_rtf_text` | Write escaped text and reopen the resulting RTF document. |
| `parse_rtf` | Decode and parse arbitrary bytes as RTF, then read its text. |

```sh
cargo +nightly fuzz run <target>
```
