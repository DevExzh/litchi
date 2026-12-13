# litchi-simd fuzz targets

| Target | Purpose |
| --- | --- |
| `xml_escape` | Compare XML escape positions and text replacements with scalar scans. |
| `xml_attributes` | Compare attribute counts and failures with a sequential duplicate check. |

```sh
cargo +nightly fuzz run <target>
```
