# litchi-numbers-wire fuzzing

This fuzz package feeds arbitrary bytes to the borrowed Numbers cell readers.

| Target | Purpose |
| --- | --- |
| `pre_bnc_cell` | Decode one legacy Numbers cell. |
| `table_cells` | Decode a table-cell tile and classify its cell values. |

Run from this directory:

```sh
cargo +nightly fuzz run <target>
```
