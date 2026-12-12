# litchi-drawingml fuzz targets

| Target | Purpose |
| --- | --- |
| `theme_family` | Write and read DrawingML theme family names and identifiers. |
| `parse_theme` | Read arbitrary bytes as a theme, a theme override and a theme family. |

```sh
cargo +nightly fuzz run <target>
```
