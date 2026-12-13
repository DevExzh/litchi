# litchi-numbers fuzz targets

| Target | Purpose |
| --- | --- |
| `numbers_table_merges` | Read merged cells through sheet and table selectors without changing the package. |
| `numbers_table_lock` | Edit table lock in a Numbers workbook. |
| `numbers_table_headers` | Edit table headers in a Numbers workbook. |
| `numbers_names` | Edit names in a Numbers workbook. |
| `numbers_table_title` | Edit table title in a Numbers workbook. |
| `numbers_formula_cells` | Edit formula cells in a Numbers workbook. |
| `numbers_table_cell_api` | Edit table cell api in a Numbers workbook. |
| `numbers_table_appearance` | Edit table appearance in a Numbers workbook. |
| `numbers_table_sort_order` | Edit table sort order in a Numbers workbook. |
| `numbers_table_relocation` | Edit table relocation in a Numbers workbook. |
| `numbers_table_cell_pop_up_menu` | Edit table cell pop up menu in a Numbers workbook. |
| `numbers_table_cell_control` | Edit table cell control in a Numbers workbook. |
| `numbers_table_cell_number_format` | Edit table cell number format in a Numbers workbook. |
| `numbers_table_cell_percentage_format` | Edit table cell percentage format in a Numbers workbook. |
| `numbers_table_cell_currency_format` | Edit table cell currency format in a Numbers workbook. |
| `numbers_table_cell_scientific_format` | Edit table cell scientific format in a Numbers workbook. |
| `numbers_table_cell_fraction_format` | Edit table cell fraction format in a Numbers workbook. |
| `numbers_table_cell_text_format` | Edit table cell text format in a Numbers workbook. |
| `numbers_table_cell_date_time_format` | Edit table cell date time format in a Numbers workbook. |
| `numbers_table_cell_custom_format` | Edit table cell custom format in a Numbers workbook. |
| `numbers_table_cell_duration_format` | Edit table cell duration format in a Numbers workbook. |
| `numbers_table_cell_comment_reply` | Edit table cell comment reply in a Numbers workbook. |

```sh
cargo +nightly fuzz run <target>
```
