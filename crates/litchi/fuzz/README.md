# litchi (iWork) fuzzing

This cargo-fuzz package covers the root `litchi::open_bytes` iWork path and the
selector-first Keynote, Numbers and Pages edit APIs. Each focused target offers
arbitrary bytes to bounded package ingress, then uses a fixed command prefix to
drive transactions on a native or source-built package and checks reopen,
patch replay, inverse restoration and source immutability.

| Targets | Input | `-max_len` |
| --- | --- | ---: |
| `parse_iwork` | Whole Pages, Numbers or Keynote packages to `litchi::open_bytes`: dispatch, object trees, text, stats, queries, exact no-op publication | 2097152 |
| `keynote_slide_text` | Slide text edits | 4096 |
| `keynote_slide_deletion` | Slide deletion | default |
| `keynote_show_settings`, `keynote_slide_transition` | Show settings; slide transitions | 512 |
| `keynote_slide_table_headers`, `keynote_slide_table_lock_state`, `keynote_slide_table_appearance`, `keynote_slide_table_dimension`, `keynote_slide_table_name`, `keynote_slide_table_sort_order`, `keynote_slide_table_physical_sort` | Slide-table edits | 4096 |
| `keynote_chart_title`, `keynote_chart_axis_title` | Chart title and axis-title edits | 4096 |
| `keynote_chart_value_axis`, `keynote_chart_arrangement` | Value-axis and arrangement edits | default |
| `keynote_soundtrack_items` | Soundtrack items | 4096 |
| `keynote_movie_playback`, `keynote_slide_movie_geometry`, `keynote_slide_media_data` | Movie playback and geometry, media replacement | default |
| `keynote_slide_media_lifecycle` | Slide media creation and removal | 1024 |
| `numbers_names`, `numbers_table_lock`, `numbers_table_title`, `numbers_formula_cells`, `numbers_table_sort_order` | Sheet/table renames, lock, title, formula cells, sort order | 1024 |
| `numbers_table_headers`, `numbers_table_appearance` | Header settings; table appearance | 512 |
| `numbers_table_cell_comment_reply`, `numbers_table_cell_control`, `numbers_table_cell_pop_up_menu` | Comment replies, cell controls, pop-up menus | 1024 |
| `numbers_table_cell_api` | Cell value reads and writes | default |
| `numbers_table_cell_number_format`, `numbers_table_cell_percentage_format`, `numbers_table_cell_currency_format`, `numbers_table_cell_scientific_format`, `numbers_table_cell_fraction_format`, `numbers_table_cell_text_format`, `numbers_table_cell_date_time_format`, `numbers_table_cell_custom_format`, `numbers_table_cell_duration_format` | Cell number formats | 1024 |
| `numbers_table_relocation` | Moving a table between sheets | 64 |
| `table_merges`, `table_data_list`, `cell_value` | Raw and structured input to the Numbers merge reader, table-data-list coordinator and cell-value reader | default |
| `formula_envelope`, `formula_render_arena`, `formula_render_events` | Formula envelope preflight and formula rendering | default |
| `archive_object_identity_remap` | `ArchiveObject` identity and remap, below any format | default |
| `pages_page_layout`, `pages_document_settings`, `pages_section_pagination` | Page layout, document settings, section pagination | 512 |
| `pages_section_text`, `pages_body_footnote_lifecycle`, `pages_header_footer_lifecycle` | Section text, body footnotes, headers and footers | default |
| `pages_body_table_name`, `pages_body_table_appearance` | Body-table name and appearance | 1024 |
| `pages_body_table_sort_order` | Body-table sort order | default |

## Seeds

`corpus/<target>/` holds hand-written command recipes; they contain no package
bytes. Native packages are read from `test-data/iwork/`, which were made for
this repository in Keynote, Numbers and Pages 14.4 (see
`test-data/iwork/README.md`). For `parse_iwork`, copy the basic packages into a
scratch corpus:

```sh
cp ../../../test-data/iwork/pages/basic.pages ../../../test-data/iwork/numbers/basic.numbers \
  ../../../test-data/iwork/keynote/basic.key "$scratch/corpus/"
```

## Running

From this directory, with corpus, artifacts and build output outside the
checkout:

```sh
cargo +nightly fuzz list
CARGO_TARGET_DIR="$scratch/target" cargo +nightly fuzz run <target> "$scratch/corpus" -- \
  -artifact_prefix="$scratch/artifacts/" -max_len=<see table> -timeout=10 -rss_limit_mb=2048
```

All targets share one `litchi` dependency with the `iwork` feature, so each
binary compiles the full iWork feature set.
