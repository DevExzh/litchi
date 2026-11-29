# litchi fuzzing

This fuzz package exercises Office-package opening, round trips, conversion, and Keynote, Numbers and Pages edit operations.

| Target | Purpose |
| --- | --- |
| `open_bytes` | Open ordinary Office bytes and read the unified surface. |
| `roundtrip_ole` | Round-trip legacy DOC, XLS and PPT inputs. |
| `roundtrip_ooxml` | Round-trip DOCX, XLSX, XLSB and PPTX inputs. |
| `convert_office` | Convert ordinary Word, spreadsheet and presentation documents within their format families and reopen successful outputs. |
| `parse_iwork` | Open whole Pages, Numbers and Keynote packages and read their content. |
| `keynote_slide_text`, `keynote_slide_deletion` | Edit slide text and delete slides. |
| `keynote_show_settings`, `keynote_slide_transition` | Edit show settings and slide transitions. |
| `keynote_slide_table_headers`, `keynote_slide_table_lock_state`, `keynote_slide_table_appearance`, `keynote_slide_table_dimension`, `keynote_slide_table_name`, `keynote_slide_table_sort_order`, `keynote_slide_table_physical_sort` | Edit slide tables. |
| `keynote_chart_title`, `keynote_chart_axis_title`, `keynote_chart_value_axis`, `keynote_chart_arrangement` | Edit chart titles, axes and arrangement. |
| `keynote_soundtrack_items` | Edit the soundtrack. |
| `keynote_movie_playback`, `keynote_slide_movie_geometry`, `keynote_slide_media_data`, `keynote_slide_media_lifecycle` | Edit movie playback and geometry, and replace, add and remove slide media. |
| `numbers_names`, `numbers_table_lock`, `numbers_table_title`, `numbers_formula_cells`, `numbers_table_sort_order` | Rename sheets and tables, and edit table lock, title, formula cells and sort order. |
| `numbers_table_headers`, `numbers_table_appearance` | Edit table headers and appearance. |
| `numbers_table_cell_api`, `numbers_table_cell_comment_reply`, `numbers_table_cell_control`, `numbers_table_cell_pop_up_menu` | Read and write cell values, comment replies, controls and pop-up menus. |
| `numbers_table_cell_number_format`, `numbers_table_cell_percentage_format`, `numbers_table_cell_currency_format`, `numbers_table_cell_scientific_format`, `numbers_table_cell_fraction_format`, `numbers_table_cell_text_format`, `numbers_table_cell_date_time_format`, `numbers_table_cell_custom_format`, `numbers_table_cell_duration_format` | Edit cell formats. |
| `numbers_table_relocation` | Move a table between sheets. |
| `table_merges`, `table_data_list`, `cell_value` | Read merged cells, table data lists and cell values from raw input. |
| `formula_envelope`, `formula_render_arena`, `formula_render_events` | Check stored formulas and render them as text. |
| `archive_object_identity_remap` | Renumber object identities in a package. |
| `pages_page_layout`, `pages_document_settings`, `pages_section_pagination`, `pages_section_text` | Edit page layout, document settings and sections. |
| `pages_body_footnote_lifecycle`, `pages_header_footer_lifecycle` | Add and remove footnotes, headers and footers. |
| `pages_body_table_name`, `pages_body_table_appearance`, `pages_body_table_sort_order` | Edit body-table name, appearance and sort order. |

Run from this directory:

```sh
cargo +nightly fuzz run <target>
```
