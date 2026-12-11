# litchi-crypto fuzz targets

| Target | Purpose |
| --- | --- |
| `encrypted_package` | Encrypt package contents and read them back with the test password. |

```sh
cargo +nightly fuzz run <target>
```
