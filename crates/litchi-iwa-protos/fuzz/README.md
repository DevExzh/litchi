# litchi-iwa-protos fuzzing

This cargo-fuzz package covers the strict, source-preserving IWA protobuf
codecs shared by Keynote, Numbers and Pages. Each target feeds one bounded,
caller-owned payload (at most 64 KiB) to a codec's read and rewrite paths;
unknown fields must survive rewrites byte for byte.

| Target | Payload |
| --- | --- |
| `numbers_tile_storage` | Cell-storage tile (current, BNC and pre-BNC rows) and `CellSpans` row offsets |
| `numbers_table_data_list` | `TableDataList` root and `TableDataListSegment` |
| `numbers_formula_archive` | `TSCE.FormulaArchive` |
| `numbers_table_sort_order_codec` | Persisted sort order in `TST.TableModelArchive` |
| `numbers_table_header_settings_codec` | Table dimensions and header settings |
| `numbers_table_title_codec` | Table-title settings |
| `numbers_table_cell_number_format_codec`, `numbers_table_cell_percentage_format_codec`, `numbers_table_cell_currency_format_codec`, `numbers_table_cell_scientific_format_codec`, `numbers_table_cell_fraction_format_codec`, `numbers_table_cell_text_format_codec`, `numbers_table_cell_date_time_format_codec`, `numbers_table_cell_duration_format_codec` | One `FormatStructArchive` of that native format type |
| `numbers_table_cell_custom_format_codec` | `TSK.CustomFormatListArchive` / `CustomFormatArchive` registry |
| `numbers_table_cell_pop_up_menu_codec`, `numbers_table_cell_control_codec` | Interactive `CellSpecArchive` controls |
| `comment_storage_codec`, `comment_storage_reply_codec` | `TSD.CommentStorageArchive` reads and direct-reply rewrites |
| `table_dimension` | `TST.HeaderStorageBucket` |
| `table_info_codec` | `TST.TableInfoArchive` ownership and lock state |
| `table_appearance` | TableModel, TableStyle, preset and style-network appearance |
| `table_model_discovery_codec` | Canonical `TST.TableModelArchive` discovery |
| `keynote_table_physical_sort_codec` | Keynote physical table sort |
| `keynote_chart_title`, `keynote_chart_caption`, `keynote_chart_legend_codec` | `TSCH.ChartNonStyleArchive` title, caption and legend fields |
| `keynote_chart_axis_title_codec`, `keynote_chart_axis_value_settings_codec` | `ChartAxisNonStyleArchive` title and value-axis settings |
| `chart_data_codec`, `chart_metadata_codec` | Chart data and chart metadata |
| `chart_grid_creation_codec` | Generated label/value grids encoded and decoded as `ChartGridArchive` |
| `keynote_movie_caption`, `keynote_movie_geometry_codec`, `movie_playback_codec` | `TSD.MovieArchive` caption, geometry/transform and playback |
| `package_metadata_media_codec` | PackageMetadata media entries |
| `pages_section_codec`, `pages_section_text_codec` | `TP.SectionArchive` pagination/settings and section text storage |
| `pages_body_footnote_codec`, `pages_footnote_graph_codec`, `pages_footnote_codec` | Body/section boundaries, footnote graph, footnote references and markers |
| `pages_movie_caption_codec` | `TSA.CaptionInfoArchive` inheritance |
| `pages_header_footer_codec` | `TP.SectionTemplateArchive` |
| `pages_drawable_order_codec` | `TP.DrawablesZOrderArchive` |

Seeds live in `corpus/<target>/` (empty for targets that build their own
inputs). They are hand-written protobuf wire recipes in `hex:` form, encoded
from this crate's `src/protos/` and `src/buffa-projections/` schemas; none are
copied from native documents. `fuzz_targets/numbers_table_model.rs` and
`corpus/numbers_table_model/` are not registered in `Cargo.toml` and do not run.

Run from this directory, with a scratch copy of the seeds and build output
outside the checkout:

```sh
cargo +nightly fuzz list
cp corpus/<target>/*.hex "$scratch/corpus/" 2>/dev/null
CARGO_TARGET_DIR="$scratch/target" cargo +nightly fuzz run <target> "$scratch/corpus" -- \
  -artifact_prefix="$scratch/artifacts/" -runs=100 -max_len=65536 -timeout=10 -rss_limit_mb=2048
```
