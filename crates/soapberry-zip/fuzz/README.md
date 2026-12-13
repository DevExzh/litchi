# soapberry-zip fuzz targets

| Target | Purpose |
| --- | --- |
| `parse_zip` | Read the directory and contents of ZIP archives. |
| `zip_framing` | Read ZIP archives whose headers, data descriptors and ZIP64 fields disagree, under size and count limits. |

```sh
cargo +nightly fuzz run <target>
```
