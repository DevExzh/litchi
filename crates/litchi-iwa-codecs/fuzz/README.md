# litchi-iwa-codecs fuzz targets

| Target | Purpose |
| --- | --- |
| `comment_storage_codec` | Read and rewrite stored comment threads. |
| `comment_storage_reply_codec` | Read and rewrite direct replies to comments. |

```sh
cargo +nightly fuzz run <target>
```
