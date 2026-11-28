# litchi-odf-formula fuzzing

This fuzz package exercises the OpenDocument Formula reader, writer and package round trip.

| Target | Purpose |
| --- | --- |
| `formula` | Parse, validate, write, package and reopen generated and arbitrary formulas. |
| `replay` | Replay the saved corpus through the same checks without the fuzzer. |

Run from this directory:

```sh
cargo +nightly fuzz run <target>
```

The `replay` binary runs on the stable toolchain with `cargo run --release --bin replay`.
