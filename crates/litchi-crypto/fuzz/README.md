# litchi-crypto fuzz targets

| Target | Purpose |
| --- | --- |
| `encrypted_package` | Encrypt package contents and read them back with the test password. |
| `parse_encrypted_package` | Read arbitrary or damaged encrypted Office packages. |

```sh
cargo +nightly fuzz run <target>
```
