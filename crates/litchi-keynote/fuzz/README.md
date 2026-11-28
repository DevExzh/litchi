# litchi-keynote fuzzing

This fuzz package drives Keynote slide-media and comment edits on native packages, checking replay, undo and that untouched content is preserved.

| Target | Purpose |
| --- | --- |
| `keynote_slide_audio_position` | Move slide audio. |
| `keynote_slide_audio_creation` | Add audio to a slide. |
| `keynote_slide_movie_creation` | Add a movie with an optional poster to a slide. |
| `keynote_slide_movie_geometry` | Change and restore movie geometry. |
| `keynote_slide_media_properties` | Edit media properties, including edits that must be rejected. |
| `keynote_slide_drawable_comments` | Edit comment threads on slide objects, including malformed threads. |

Run from this directory:

```sh
cargo +nightly fuzz run <target>
```
