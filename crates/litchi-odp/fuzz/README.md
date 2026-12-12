# litchi-odp fuzz targets

| Target | Purpose |
| --- | --- |
| `odp_slides` | Write slides and reopen an OpenDocument presentation. |
| `parse_odp` | Read arbitrary bytes as an OpenDocument presentation. |

```sh
cargo +nightly fuzz run <target>
```
