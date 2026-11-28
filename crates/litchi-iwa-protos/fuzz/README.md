# litchi-iwa-protos fuzzing

This fuzz package feeds bounded payloads to the IWA protobuf codecs shared by Keynote, Numbers and Pages, checking that rewrites keep unknown fields intact.

| Target | Purpose |
| --- | --- |
| `numbers_tile_storage` | Decode Numbers cell-storage tiles and row offsets. |
| `numbers_table_data_list` | Decode and rewrite Numbers table data lists. |
| `numbers_formula_archive` | Decode and rewrite stored Numbers formulas. |
| `numbers_table_sort_order_codec` | Read and rewrite a table's persisted sort order. |
| `numbers_table_header_settings_codec` | Read and rewrite table dimensions and header settings. |
| `numbers_table_title_codec` | Read and rewrite table-title settings. |
| `numbers_table_cell_number_format_codec`, `numbers_table_cell_percentage_format_codec`, `numbers_table_cell_currency_format_codec`, `numbers_table_cell_scientific_format_codec`, `numbers_table_cell_fraction_format_codec`, `numbers_table_cell_text_format_codec`, `numbers_table_cell_date_time_format_codec`, `numbers_table_cell_duration_format_codec` | Read and rewrite one cell format of that kind. |
| `numbers_table_cell_custom_format_codec` | Read and rewrite the custom cell-format registry. |
| `numbers_table_cell_pop_up_menu_codec`, `numbers_table_cell_control_codec` | Read and rewrite interactive cell controls and pop-up menus. |
| `comment_storage_codec`, `comment_storage_reply_codec` | Read comment threads and rewrite direct replies. |
| `table_dimension` | Decode table row and column header storage. |
| `table_info_codec` | Read and rewrite table ownership and lock state. |
| `table_appearance` | Read and rewrite table styles and appearance. |
| `table_model_discovery_codec` | Locate the canonical table model. |
| `keynote_table_physical_sort_codec` | Read and rewrite a Keynote table's physical sort. |
| `keynote_chart_title`, `keynote_chart_caption`, `keynote_chart_legend_codec` | Read and rewrite chart title, caption and legend fields. |
| `keynote_chart_axis_title_codec`, `keynote_chart_axis_value_settings_codec` | Read and rewrite chart axis titles and value-axis settings. |
| `chart_data_codec`, `chart_metadata_codec` | Read and rewrite chart data and chart metadata. |
| `chart_grid_creation_codec` | Encode and decode generated chart grids. |
| `keynote_movie_caption`, `keynote_movie_geometry_codec`, `movie_playback_codec` | Read and rewrite movie captions, geometry and playback. |
| `package_metadata_media_codec` | Read and rewrite media entries in package metadata. |
| `pages_section_codec`, `pages_section_text_codec` | Read and rewrite Pages section settings and section text. |
| `pages_body_footnote_codec`, `pages_footnote_graph_codec`, `pages_footnote_codec` | Read and rewrite Pages body boundaries, footnote graphs and footnote markers. |
| `pages_movie_caption_codec` | Resolve inherited Pages caption settings. |
| `pages_header_footer_codec` | Read and rewrite Pages section headers and footers. |
| `pages_drawable_order_codec` | Read and rewrite Pages drawable stacking order. |

Run from this directory:

```sh
cargo +nightly fuzz run <target>
```
