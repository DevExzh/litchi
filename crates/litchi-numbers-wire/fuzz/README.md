# litchi-numbers-wire fuzz targets

| Target | Purpose |
| --- | --- |
| `pre_bnc_cell` | Decode one legacy Numbers cell. |
| `table_cells` | Decode a table-cell tile and classify its cell values. |
| `formula_render_events` | Render stored Numbers formula events as text. |
| `formula_envelope` | Read the record surrounding a stored Numbers formula. |
| `table_merges` | Read stored Numbers merged-cell ranges. |
| `cell_value` | Decode a stored Numbers cell value. |
| `table_data_list` | Read values in a stored Numbers table data list. |

```sh
cargo +nightly fuzz run <target>
```
