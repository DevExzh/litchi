# litchi-iwa-core fuzz targets

| Target | Purpose |
| --- | --- |
| `archive_object_identity_remap` | Renumber objects and references in an iWork archive. |
| `snappy_stream` | Compress and read back framed iWork archive data. |
| `parse_snappy_stream` | Decompress arbitrary bytes as IWA snappy frames and read the archive inside. |

```sh
cargo +nightly fuzz run <target>
```
