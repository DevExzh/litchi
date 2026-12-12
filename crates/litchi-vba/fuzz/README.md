# litchi-vba fuzz targets

| Target | Purpose |
| --- | --- |
| `project_metadata` | Build and reopen an inert macro project with a varying module count. |
| `parse_vba_project` | Read arbitrary bytes as a VBA project and its compressed directory stream. |

```sh
cargo +nightly fuzz run <target>
```
