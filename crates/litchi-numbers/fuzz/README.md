# litchi-numbers fuzzing

This fuzz package exercises the Numbers merged-cell reader on a native package and on mutated package bytes.

| Target | Purpose |
| --- | --- |
| `numbers_table_merges` | Read merged cells through sheet and table selectors without changing the package. |

Run from this directory:

```sh
cargo +nightly fuzz run <target>
```
