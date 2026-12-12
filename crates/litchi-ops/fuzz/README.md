# litchi-ops fuzz targets

| Target | Purpose |
| --- | --- |
| `values` | Coerce values and check canonical round trips. |
| `paths` | Parse and normalize paths and cell references. |
| `query_plan` | Plan and run selectors, which must yield a plan or a typed refusal. |
| `batch_payload` | Decode batch payloads and round-trip them through the canonical form. |
| `batch_apply` | Apply short decoded batches to Word, Excel and PowerPoint documents. |

```sh
cargo +nightly fuzz run <target>
```
