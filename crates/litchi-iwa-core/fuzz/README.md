# litchi-iwa-core fuzz targets

| Target | Purpose |
| --- | --- |
| `archive_object_identity_remap` | Renumber objects and references in an iWork archive. |
| `snappy_stream` | Compress and read back framed iWork archive data. |

```sh
cargo +nightly fuzz run <target>
```
