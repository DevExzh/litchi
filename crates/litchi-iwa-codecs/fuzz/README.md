# litchi-iwa-codecs fuzz targets

| Target | Purpose |
| --- | --- |
| `comment_storage_codec` | Read and rewrite stored comment threads. |
| `comment_storage_reply_codec` | Read and rewrite direct replies to comments. |
| `movie_playback_codec` | Read and rewrite movie playback settings. |
| `chart_data_codec` | Read and rewrite stored chart data. |
| `chart_grid_creation_codec` | Encode and decode a generated chart grid. |
| `chart_metadata_codec` | Read and rewrite stored chart metadata. |

```sh
cargo +nightly fuzz run <target>
```
