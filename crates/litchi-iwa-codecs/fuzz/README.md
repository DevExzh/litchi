# litchi-iwa-codecs fuzz targets

| Target | Purpose |
| --- | --- |
| `comment_storage_codec` | Read and rewrite stored comment threads. |
| `comment_storage_reply_codec` | Read and rewrite direct replies to comments. |
| `movie_playback_codec` | Read and rewrite movie playback settings. |

```sh
cargo +nightly fuzz run <target>
```
