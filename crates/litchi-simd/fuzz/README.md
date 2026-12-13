# litchi-simd fuzz targets

| Target | Purpose |
| --- | --- |
| `xml_escape` | Compare every XML escape position in arbitrary bytes with a byte-by-byte scan. |

```sh
cargo +nightly fuzz run <target>
```
