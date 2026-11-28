# litchi-ops fuzzing

This fuzz package exercises value coercion, path notation, query planning, and batch decoding and application.

| Target | Purpose |
| --- | --- |
| `values`, `smoke_values` | Coerce values and check canonical round trips. |
| `paths`, `smoke_paths` | Parse and normalize paths and cell references. |
| `query_plan`, `smoke_queries` | Plan and run selectors, which must yield a plan or a typed refusal. |
| `batch_payload`, `smoke_batch_payload` | Decode batch payloads and round-trip them through the canonical form. |
| `batch_apply` | Apply decoded batches to blank Word, Excel and PowerPoint documents (needs the `apply` feature). |

Run from this directory:

```sh
cargo +nightly fuzz run <target>
```

The deterministic `smoke_*` binaries run on the stable toolchain with `cargo run --release --bin <name>`. Third-party seed provenance is in `PROVENANCE.md`.
