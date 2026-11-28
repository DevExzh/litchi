# litchi-pages fuzzing

This fuzz package drives Pages body edits on packages built from small descriptors, checking readback, replay and undo.

| Target | Purpose |
| --- | --- |
| `pages_body_drawable_order` | Reorder body drawables. |
| `pages_body_table_hidden_axes` | Hide and show body-table rows and columns. |

Run from this directory:

```sh
cargo +nightly fuzz run <target>
```
