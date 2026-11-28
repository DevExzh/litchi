# litchi-keynote fuzzing

This cargo-fuzz package covers selector-first Keynote slide-media and comment
edits against native fixtures, checking replay, inverse restoration and source
preservation.

| Target | Input | Seeds |
| --- | --- | --- |
| `keynote_slide_audio_position` | Slide-audio position edits | `corpus/keynote_slide_audio_position/` |
| `keynote_slide_audio_creation` | Audio creation: selectors, filenames, placement, duration and WAV payloads | `corpus/keynote_slide_audio_creation/` |
| `keynote_slide_movie_creation` | Movie creation: video and poster payloads, filenames, placement, duration | `corpus/keynote_slide_movie_creation/` |
| `keynote_slide_movie_geometry` | Movie geometry and transform edits, original-size restoration | `corpus/keynote_slide_movie_geometry/` |
| `keynote_slide_media_properties` | Media property edits on placeholder and live-video media (must be rejected) | `corpus/keynote_slide_media_properties/` |
| `keynote_slide_drawable_comments` | Drawable comment-thread root and reply edits, plus malformed comment graphs | `corpus/keynote_slide_drawable_comments/` |

The native packages are the `*-native.key` fixtures in `test-data/iwork/keynote/`,
made for this repository in Keynote 14.4 (see `test-data/iwork/README.md`).

Run from this directory; use a scratch copy of the seeds if they must stay
unchanged:

```sh
cargo +nightly fuzz run <target> -- -runs=256 -max_len=4096 -timeout=60 -rss_limit_mb=2048
```
