# litchi-odf fuzz targets

| Target | Purpose |
| --- | --- |
| `detect` | Recognize packaged and flat OpenDocument formats. |
| `parse_odt` | Read text from OpenDocument Text files. |

```sh
cargo +nightly fuzz run <target>
```
