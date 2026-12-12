# litchi-ods fuzz targets

| Target | Purpose |
| --- | --- |
| `ods_sheets` | Add named worksheets and reopen an OpenDocument spreadsheet. |
| `parse_ods` | Read arbitrary bytes as an OpenDocument spreadsheet. |

```sh
cargo +nightly fuzz run <target>
```
