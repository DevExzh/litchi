# litchi-pages fuzz targets

| Target | Purpose |
| --- | --- |
| `pages_body_table_sort_order` | Edit body table sort order in a Pages document. |
| `pages_body_table_appearance` | Edit body table appearance in a Pages document. |
| `pages_body_table_name` | Edit body table name in a Pages document. |
| `pages_page_layout` | Edit page layout in a Pages document. |
| `pages_document_settings` | Edit document settings in a Pages document. |
| `pages_section_text` | Edit section text in a Pages document. |
| `pages_section_pagination` | Edit section pagination in a Pages document. |
| `pages_body_footnote_lifecycle` | Edit body footnote lifecycle in a Pages document. |
| `pages_header_footer_lifecycle` | Edit header footer lifecycle in a Pages document. |
| `pages_body_drawable_order` | Reorder body drawables. |
| `pages_body_table_hidden_axes` | Hide and show body-table rows and columns. |

```sh
cargo +nightly fuzz run <target>
```
