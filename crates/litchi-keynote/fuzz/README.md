# litchi-keynote fuzz targets

| Target | Purpose |
| --- | --- |
| `keynote_slide_audio_position` | Move slide audio. |
| `keynote_slide_media_properties` | Edit media properties, including edits that must be rejected. |
| `keynote_slide_audio_creation` | Add audio to a slide. |
| `keynote_slide_movie_creation` | Add a movie with an optional poster to a slide. |
| `keynote_slide_movie_geometry` | Change and restore the placement of a slide movie. |
| `keynote_slide_drawable_comments` | Edit comment threads on slide objects, including malformed threads. |
| `keynote_slide_text` | Edit slide text in a Keynote presentation. |
| `keynote_show_settings` | Edit show settings in a Keynote presentation. |
| `keynote_slide_transition` | Edit slide transition in a Keynote presentation. |
| `keynote_slide_table_headers` | Edit slide table headers in a Keynote presentation. |
| `keynote_slide_table_lock_state` | Edit slide table lock state in a Keynote presentation. |
| `keynote_slide_table_appearance` | Edit slide table appearance in a Keynote presentation. |
| `keynote_slide_table_dimension` | Edit slide table dimension in a Keynote presentation. |
| `keynote_slide_table_name` | Edit slide table name in a Keynote presentation. |
| `keynote_slide_table_sort_order` | Edit slide table sort order in a Keynote presentation. |
| `keynote_slide_table_physical_sort` | Edit slide table physical sort in a Keynote presentation. |
| `keynote_movie_playback` | Edit movie playback in a Keynote presentation. |
| `keynote_soundtrack_items` | Edit soundtrack items in a Keynote presentation. |
| `keynote_chart_title` | Edit chart title in a Keynote presentation. |
| `keynote_chart_arrangement` | Edit chart arrangement in a Keynote presentation. |
| `keynote_chart_axis_title` | Edit chart axis title in a Keynote presentation. |
| `keynote_chart_value_axis` | Edit chart value axis in a Keynote presentation. |
| `keynote_slide_deletion` | Delete a Keynote slide and check the saved presentation. |
| `keynote_slide_media_data` | Edit slide media data in a Keynote presentation. |
| `keynote_slide_media_lifecycle` | Edit slide media lifecycle in a Keynote presentation. |

```sh
cargo +nightly fuzz run <target>
```
