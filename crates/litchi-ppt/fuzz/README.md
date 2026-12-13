# litchi-ppt fuzz targets

| Target | Purpose |
| --- | --- |
| `parse_ppt` | Open a legacy PowerPoint file and read its slides. |

```sh
cargo +nightly fuzz run <target>
```
