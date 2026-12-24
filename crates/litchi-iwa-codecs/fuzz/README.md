# litchi-iwa-codecs fuzz targets

| Target | Purpose |
| --- | --- |
| `comment_storage_codec` | Read and rewrite stored comment threads. |
| `comment_storage_reply_codec` | Read and rewrite direct replies to comments. |
| `movie_playback_codec` | Read and rewrite movie playback settings. |
| `chart_data_codec` | Read and rewrite stored chart data. |
| `chart_grid_creation_codec` | Encode and decode a generated chart grid. |
| `chart_metadata_codec` | Read and rewrite stored chart metadata. |
| `keynote_chart_axis_title_codec` | Read and rewrite Keynote chart axis titles. |
| `keynote_chart_axis_value_settings_codec` | Read and rewrite Keynote value-axis settings. |
| `keynote_chart_caption` | Read and rewrite Keynote chart captions. |
| `keynote_chart_legend_codec` | Read and rewrite Keynote chart legend settings. |
| `keynote_chart_title_codec` | Read and rewrite Keynote chart titles. |
| `keynote_movie_caption` | Read and rewrite Keynote movie captions. |
| `keynote_movie_geometry_codec` | Read and rewrite Keynote movie geometry. |
| `pages_section_codec` | Read and rewrite Pages section settings. |
| `pages_drawable_order_codec` | Read and rewrite Pages drawable stacking order. |
| `pages_header_footer_codec` | Read and rewrite Pages section headers and footers. |
| `pages_body_footnote_codec` | Read and rewrite footnotes in the document body. |
| `pages_footnote_codec` | Read and rewrite stored Pages footnote markers. |
| `pages_footnote_graph_codec` | Check links between Pages footnotes and their text. |
| `pages_movie_caption_codec` | Resolve inherited Pages caption settings. |
| `pages_section_text_codec` | Read and rewrite text in Pages sections. |
| `table_appearance` | Read and rewrite table styles and appearance. |
| `table_info_codec` | Read and rewrite table ownership and lock state. |
| `table_model_discovery_codec` | Locate the canonical table model. |
| `numbers_table_header_settings_codec` | Read and rewrite table dimensions and header settings. |
| `numbers_table_title_codec` | Read and rewrite table-title settings. |
| `numbers_table_sort_order_codec` | Read and rewrite a table's persisted sort order. |
| `keynote_table_physical_sort_codec` | Read and rewrite a Keynote table's physical sort. |
| `numbers_formula_archive` | Decode and rewrite stored Numbers formulas. |
| `numbers_table_cell_custom_format_codec` | Read and rewrite the custom cell-format registry. |

```sh
cargo +nightly fuzz run <target>
```
