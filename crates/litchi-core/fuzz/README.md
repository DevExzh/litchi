# litchi-core fuzzing

This fuzz package exercises format detection and the path and selector grammar.

| Target | Purpose |
| --- | --- |
| `detect_format` | Feed arbitrary bytes to the RTF signature detector. |
| `selector_grammar` | Parse arbitrary text as paths and queries, checking that every accepted value prints and reparses to itself. |

Run from this directory:

```sh
cargo +nightly fuzz run <target>
```
