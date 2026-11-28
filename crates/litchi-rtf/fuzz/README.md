# litchi-rtf fuzzing

This fuzz package feeds arbitrary bytes to the RTF reader and the compressed-RTF decoder.

| Target | Purpose |
| --- | --- |
| `parse_rtf` | Decode and parse arbitrary bytes as RTF, then read its text. |

Run from this directory:

```sh
cargo +nightly fuzz run <target>
```
