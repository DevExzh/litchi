# Table layout and lists

A table separates **placement**, **logical content** and **view order**.
The enclosing Pages object, Numbers sheet or Keynote slide links a drawable,
usually type 6000. Its model link points to type 6001. The model embeds a
base data store, which points to row tiles, header buckets and typed lists.
More than one table can start at A1 and use string key 1.

## Placement and model

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TableInfoArchive#1` | `super` | Native | Drawable base with the saved position and frame. The visible grid can have different dimensions. |
| `TST.TableInfoArchive#2` | `tableModel` | Native | Object reference to the table model, type 6001. |
| `TST.TableInfoArchive#3` | `editing_state` | Layout | Reference to transient table editing state. |
| `TST.TableInfoArchive#4` | `summary_model` | Native | Reference to the separate summary model. Keep summary and base identities distinct. |
| `TST.TableInfoArchive#5` | `category_order` | Native | Category ordering object for this view. |
| `TST.TableInfoArchive#6` | `view_column_row_uids` | Native | Optional view coordinate map, type 6267. The base model can have a different map. |
| `TST.TableInfoArchive#7` | `group_by_uuid` | Native | UUID selecting the grouping used for this table view. |
| `TST.TableInfoArchive#8` | `hidden_states_uuid` | Native | UUID selecting a hidden-state set in the model. |
| `TST.TableInfoArchive#9` | `formula_coord_space_in_pre40` | Layout | Older formula-coordinate-space selector. |
| `TST.TableInfoArchive#10` | `formula_coord_space` | Native | Coordinate-space selector for formulas associated with this view. |
| `TST.TableInfoArchive#13` | `pasteboard_coord_mapper` | Layout | Coordinate mapping for pasted content. |
| `TST.TableInfoArchive#14` | `layout_engine` | Native | Layout cache including row-fitting data and column count. |
| `TST.TableInfoArchive#15` | `pivot_data_model` | Native | Additional model reference for pivot data. |
| `TST.TableInfoArchive#16` | `is_a_pivot_table` | Native | Pivot-table indicator. The associated model and order must also be followed. |
| `TST.TableInfoArchive#17` | `pivot_order` | Native | Reference to the pivot ordering object. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TableModelArchive#1` | `table_id` | Native | Table identity used independently of the display name and archive object ID. |
| `TST.TableModelArchive#3` | `table_style` | Native | Table-wide style, normally a type 6003 object. |
| `TST.TableModelArchive#4` | `base_data_store` | Native | Embedded base data store containing header, tile and list directories. |
| `TST.TableModelArchive#5` | `provider` | Layout | Alternate data-provider reference. |
| `TST.TableModelArchive#6` | `number_of_rows` | Native | Logical row count including header and footer rows. Empty and hidden rows still occupy coordinates. |
| `TST.TableModelArchive#7` | `number_of_columns` | Native | Logical column count including header columns. |
| `TST.TableModelArchive#8` | `table_name` | Native | Table name. The flag at tag 22 controls whether it is displayed. |
| `TST.TableModelArchive#9` | `number_of_header_rows` | Native | Number of leading header rows. |
| `TST.TableModelArchive#10` | `number_of_header_columns` | Native | Number of leading header columns. |
| `TST.TableModelArchive#11` | `number_of_footer_rows` | Native | Number of trailing footer rows. |
| `TST.TableModelArchive#12` | `header_rows_frozen` | Native | Freeze the header row band during scrolling. Independent of header repetition. |
| `TST.TableModelArchive#13` | `header_columns_frozen` | Native | Freeze the header column band during scrolling. |
| `TST.TableModelArchive#14` | `number_of_hidden_rows` | Layout | Aggregate hidden-row count. Explicit hidden state can exist even when this field is absent. |
| `TST.TableModelArchive#15` | `number_of_hidden_columns` | Layout | Aggregate hidden-column count. Resolve state per column by its stable ID. |
| `TST.TableModelArchive#16` | `default_row_height` | Native | Default row height in table layout units, before per-row overrides. |
| `TST.TableModelArchive#17` | `default_column_width` | Native | Default column width in table layout units, before per-column overrides. |
| `TST.TableModelArchive#18` | `body_cell_style` | Native | Body cell style, type 6004. Used for cells without a more specific style. |
| `TST.TableModelArchive#19` | `header_row_style` | Native | Cell style for the header-row band. |
| `TST.TableModelArchive#20` | `header_column_style` | Native | Cell style for the header-column band. |
| `TST.TableModelArchive#21` | `footer_row_style` | Native | Cell style for the footer-row band. |
| `TST.TableModelArchive#22` | `table_name_enabled` | Native | Display the table name above the grid. The name can exist while hidden. |
| `TST.TableModelArchive#23` | `origin_offset` | Layout | Offset of the table origin stored as a cell ID. |
| `TST.TableModelArchive#24` | `body_text_style` | Native | Default body text style, usually a paragraph style of type 2022. |
| `TST.TableModelArchive#25` | `header_row_text_style` | Native | Text style for the header-row band. |
| `TST.TableModelArchive#26` | `header_column_text_style` | Native | Text style for the header-column band. |
| `TST.TableModelArchive#27` | `footer_row_text_style` | Native | Text style for the footer-row band. |
| `TST.TableModelArchive#28` | `preset_index` | Layout | Style preset selection index, distinct from the preset object reference at tag 48. |
| `TST.TableModelArchive#29` | `repeating_header_rows_enabled` | Native | Repeat row headers when the table spans layout regions. |
| `TST.TableModelArchive#30` | `table_name_style` | Native | Text style used for the displayed table name. |
| `TST.TableModelArchive#31` | `style_apply_clears_all` | Native | Flag for clearing overrides when applying a style. The saved tables explicitly store false. |
| `TST.TableModelArchive#32` | `repeating_header_columns_enabled` | Native | Repeat column headers. Independent of the column freeze flag. |
| `TST.TableModelArchive#33` | `table_name_height` | Native | Table-name area height in layout units. This can be zero while the name is enabled. |
| `TST.TableModelArchive#34` | `hidden_state_formula_owner_for_columns` | Native | Reference to a hidden-state formula owner for columns. |
| `TST.TableModelArchive#35` | `hidden_state_formula_owner_for_rows` | Native | Reference to a hidden-state formula owner for rows. |
| `TST.TableModelArchive#36` | `table_name_shape_style` | Native | Shape style for the table name. |
| `TST.TableModelArchive#37` | `table_name_border_enabled` | Layout | Border visibility for the table name. |
| `TST.TableModelArchive#38` | `row_filter_set_pre_pivot` | Native | Older row-filter set link, type 6220. |
| `TST.TableModelArchive#39` | `conditional_style_formula_owner_id` | Native | Four-word identity of the conditional-style calculation owner. It can have time dependencies apart from the data cells. |
| `TST.TableModelArchive#40` | `number_of_filtered_rows` | Layout | Count of filtered rows, separate from user-hidden rows. |
| `TST.TableModelArchive#41` | `number_of_user_hidden_rows` | Layout | Aggregate number of rows explicitly hidden by the user. |
| `TST.TableModelArchive#42` | `number_of_user_hidden_columns` | Layout | Aggregate number of columns explicitly hidden by the user. |
| `TST.TableModelArchive#43` | `from_table_id` | Layout | Source-table identity for derived or transferred content. |
| `TST.TableModelArchive#44` | `sort_order` | Native | Sort rules and scope. Array order is significant when several keys apply. |
| `TST.TableModelArchive#45` | `sort_rule_reference_tracker` | Native | Its reference_tracker field points to a tracked reference store (4004). Its presence does not require active sort rules. |
| `TST.TableModelArchive#46` | `base_column_row_uids` | Native | Reference to the base row and column UID map, type 6267. |
| `TST.TableModelArchive#47` | `merge_owner` | Native | Merge owner and indexed formula store. A table can have this owner without any active merges. |
| `TST.TableModelArchive#48` | `table_style_preset` | Native | Style preset object, normally type 6008. |
| `TST.TableModelArchive#49` | `stroke_sidecar` | Native | Reference to the table's separate stroke data. |
| `TST.TableModelArchive#50` | `was_cut` | Layout | Marker associated with a cut operation. |
| `TST.TableModelArchive#51` | `preset_needs_strong_ownership` | Layout | Ownership flag for the style preset link. |
| `TST.TableModelArchive#52` | `text_import_record` | Native | Import metadata retained for structured text. |
| `TST.TableModelArchive#60` | `category_level_1_style` | Native | Cell style of first-level category rows. |
| `TST.TableModelArchive#61` | `category_level_2_style` | Native | Cell style of second-level category rows. |
| `TST.TableModelArchive#62` | `category_level_3_style` | Native | Cell style of third-level category rows. |
| `TST.TableModelArchive#63` | `category_level_4_style` | Native | Cell style of fourth-level category rows. |
| `TST.TableModelArchive#64` | `category_level_5_style` | Native | Cell style of fifth-level category rows. |
| `TST.TableModelArchive#65` | `category_level_1_text_style` | Native | Text style of first-level category rows. |
| `TST.TableModelArchive#66` | `category_level_2_text_style` | Native | Text style of second-level category rows. |
| `TST.TableModelArchive#67` | `category_level_3_text_style` | Native | Text style of third-level category rows. |
| `TST.TableModelArchive#68` | `category_level_4_text_style` | Native | Text style of fourth-level category rows. |
| `TST.TableModelArchive#69` | `category_level_5_text_style` | Native | Text style of fifth-level category rows. |
| `TST.TableModelArchive#70` | `hidden_states_owner` | Native | Owner of explicit visibility state, keyed by stable axis IDs. |
| `TST.TableModelArchive#71` | `label_level_1_style` | Native | Cell style for first-level category labels. |
| `TST.TableModelArchive#72` | `label_level_2_style` | Native | Cell style for second-level category labels. |
| `TST.TableModelArchive#73` | `label_level_3_style` | Native | Cell style for third-level category labels. |
| `TST.TableModelArchive#74` | `label_level_4_style` | Native | Cell style for fourth-level category labels. |
| `TST.TableModelArchive#75` | `label_level_5_style` | Native | Cell style for fifth-level category labels. |
| `TST.TableModelArchive#76` | `label_level_1_text_style` | Native | Text style for first-level category labels. |
| `TST.TableModelArchive#77` | `label_level_2_text_style` | Native | Text style for second-level category labels. |
| `TST.TableModelArchive#78` | `label_level_3_text_style` | Native | Text style for third-level category labels. |
| `TST.TableModelArchive#79` | `label_level_4_text_style` | Native | Text style for fourth-level category labels. |
| `TST.TableModelArchive#80` | `label_level_5_text_style` | Native | Text style for fifth-level category labels. |
| `TST.TableModelArchive#81` | `category_owner_deprecated` | Native | Older category data embedded in the model. It can contain a disabled grouping alongside the separate current owner at tag 86. |
| `TST.TableModelArchive#82` | `pencil_annotation_owner` | Native | The annotation owner carries a four-word ID linked to its own calculation record. It can exist without any strokes. |
| `TST.TableModelArchive#83` | `from_group_by_uid` | Layout | Source grouping ID. |
| `TST.TableModelArchive#84` | `haunted_owner` | Native | This owner has a separate calculation identity with the grid as its base. The lifetime of the retained references is unresolved. |
| `TST.TableModelArchive#85` | `pivot_owner` | Native | Pivot owner reference for the underlying table. |
| `TST.TableModelArchive#86` | `category_owner` | Native | Separate category owner, independent of the compatibility field at tag 81. |
| `TST.TableModelArchive#87` | `pivot_body_summary_row_style` | Native | Cell style for a pivot body summary row. |
| `TST.TableModelArchive#88` | `pivot_body_summary_column_style` | Native | Cell style for a pivot body summary column. |
| `TST.TableModelArchive#89` | `pivot_header_column_summary_style` | Native | Cell style for a pivot header-column summary. |
| `TST.TableModelArchive#90` | `pivot_value_types_by_col` | Native | Column value codes of the pivot data model. Two text columns and one numeric column can store 3, 3, 2 in order. |
| `TST.TableModelArchive#91` | `pivot_date_grouping_columns` | Layout | Pivot column indexes with date grouping. |
| `TST.TableModelArchive#92` | `pivot_date_grouping_types` | Layout | Grouping types associated with pivot date columns. |
| `TST.TableModelArchive#93` | `spill_owner` | Native | Spill results have an independent owner linked to the base grid. The owner can exist without a spilled range. |

## Data store

The row header directory is nested. The column header field is an object
reference. Follow each according to its declared type. The
[cell record chapter](cells.md) specifies the tile byte layout.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.DataStore#1` | `rowHeaders` | Native | Embedded directory of row header buckets. |
| `TST.DataStore#2` | `columnHeaders` | Native | Reference to a column header bucket, type 6006. |
| `TST.DataStore#3` | `tiles` | Native | Tile directory, with strip number, object link and row stride. |
| `TST.DataStore#4` | `stringTable` | Native | Plain strings, list type 1. Keys are scoped to this table. |
| `TST.DataStore#5` | `styleTable` | Native | Style references, list type 4. The cell and text style keys can select different object types. |
| `TST.DataStore#6` | `formula_table` | Native | Cell formula list, type 3. This list is separate from the merge owner's formula store. |
| `TST.DataStore#7` | `nextRowStripID` | Native | Allocation cursor for row strips. |
| `TST.DataStore#8` | `nextColumnStripID` | Native | Allocation cursor for column strips. |
| `TST.DataStore#9` | `rowTileTree` | Native | Row-start to tile-index mapping. A stride of 256 can give keys 0, 256 and 512. |
| `TST.DataStore#10` | `columnTileTree` | Native | Column tree. It can be empty even for a wide table. |
| `TST.DataStore#11` | `format_table_pre_bnc` | Native | Compatibility number-format list. Modern formats have their own directory entry. |
| `TST.DataStore#12` | `formulaErrorTable` | Native | [Formula error text](#formula-error-text), list type 5. |
| `TST.DataStore#13` | `merge_region_map` | Layout | Optional legacy merge-region map. Its absence does not establish that the table is unmerged. |
| `TST.DataStore#14` | `storage_version_pre_bnc` | Native | Storage version associated with compatibility records. |
| `TST.DataStore#15` | `deprecated_custom_format_table` | Layout | Older custom-format list. |
| `TST.DataStore#16` | `multipleChoiceListFormatTable` | Native | Multiple-choice format list, type 7. |
| `TST.DataStore#17` | `rich_text_table` | Native | Rich-text list, type 8. Entries lead to rich-text payload objects. |
| `TST.DataStore#18` | `conditionalstyletable` | Native | Conditional styles, list type 9. |
| `TST.DataStore#19` | `commentStorageTable` | Native | Comment storage list, type 10. Resolve a cell's comment key here. |
| `TST.DataStore#20` | `importWarningSetTable` | Native | Import warnings, list type 11. |
| `TST.DataStore#21` | `control_cell_spec_table` | Native | Interactive control specifications, list type 12. |
| `TST.DataStore#22` | `format_table` | Native | Current format list, type 2. Each active format slot in the cell selects a key here. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TableRBTree#1` | `nodes` | Native | Serialized key/value records of the strip lookup tree. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TableRBTree.Node#1` | `key` | Native | Strip origin on the indexed axis. Row-strip keys count logical rows. |
| `TST.TableRBTree.Node#2` | `value` | Native | Tile index corresponding to the strip. |

## Sparse rows and columns

A header bucket is an index of layout entries. The word “header” in the
storage name includes ordinary body rows and columns. Do not confuse it
with the visible header bands configured by the model. A stored size
can remain meaningful when no value occupies the row.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.HeaderStorage#1` | `bucketHashFunction` | Native | Bucket selector stored on the row directory. A native directory can carry 1 here and in each bucket. Use the numbered bucket links for lookup. |
| `TST.HeaderStorage#2` | `buckets` | Native | References to header buckets, type 6006. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.HeaderStorageBucket#1` | `bucketHashFunction` | Native | Bucket selector, also present in the enclosing directory. The value 1 occurs in both row and column buckets. |
| `TST.HeaderStorageBucket#2` | `headers` | Native | Individual row or column layout entries. Resolve by index. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.HeaderStorageBucket.Header#1` | `index` | Native | Zero-based position of this row or column. |
| `TST.HeaderStorageBucket.Header#2` | `size` | Native | Row height or column width in the same layout units as the model defaults. |
| `TST.HeaderStorageBucket.Header#3` | `hidingState` | Native | Local hiding state. It can be zero on a user-hidden row whose separate state extent is set. |
| `TST.HeaderStorageBucket.Header#4` | `numberOfCells` | Native | Number of stored cells along this axis member. Sparse rows can have fewer cells than the table width. |
| `TST.HeaderStorageBucket.Header#5` | `cell_style` | Layout | Cell style override for the row or column. |
| `TST.HeaderStorageBucket.Header#6` | `text_style` | Layout | Text style override for the row or column. |

### Measuring a grid

For an ordinary visible grid, sum the widths of its columns and the
heights of its rows. Use the model default where the header has no
explicit override. Keep any extra title area, borders and hidden axes
separate. The parent drawable's saved width and height can disagree
with these sums.

In Keynote, a table saved with three widths of 200 and two heights of 120
reopens and renders at 600 by 240 points. Its embedded geometry still
reads 874 by 568. Resizing just the second column of another table to
400 points leaves that same frame intact. The three widths in that
case are approximately 291.3333, 400 and 291.3333. Read
`TST.HeaderStorageBucket.Header#2` to recover the individual sizes.

Header buckets can have aggregate object references from the model
without any corresponding field-local entries or object UUIDs. Follow
the row and column links in the data store. A partial, conflicting or
shared set of links requires further resolution before a size edit.

## Local lists

The role of a list is encoded both by the data-store link and by
`TST.TableDataList.ListType`. A list entry uses a key rather than its
ordinal. A key may occur in many cells. For example, changing a shared
string in place can change several displayed values. Preserve the
other consumers by allocating or reusing a distinct entry and updating
only the intended cell's key.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TableDataList#1` | `listType` | Native | Discriminator selecting the kind of entries in this list. |
| `TST.TableDataList#2` | `nextListID` | Native | Next key allocation cursor. Deletions and sharing can make it different from the entry count. |
| `TST.TableDataList#3` | `entries` | Native | Inline entries, each with its own local key and reference count. |
| `TST.TableDataList#4` | `segments` | Layout | References to segments for a list whose entries span objects. |
| `TST.TableDataList#5` | `is_new_for_bnc` | Native | Marker for a list associated with the newer cell storage format. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TableDataListSegment#1` | `list_type` | Layout | Role of the partitioned list. |
| `TST.TableDataListSegment#2` | `key_range` | Layout | Local key interval assigned to this segment. |
| `TST.TableDataListSegment#3` | `entries` | Layout | Entries belonging to the interval. Resolve by key within the correct parent list. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TableDataList.ListEntry#1` | `key` | Native | Local key stored in the packed record. Interpret zero according to slot presence. |
| `TST.TableDataList.ListEntry#2` | `refcount` | Native | Number of uses tracked for the entry. A shared entry can have several consumers. |
| `TST.TableDataList.ListEntry#3` | `string` | Native | UTF-8 string for a plain text entry. Embedded line breaks are part of the value. |
| `TST.TableDataList.ListEntry#4` | `reference` | Native | Object link to a cell style, paragraph style or error text storage according to list type. |
| `TST.TableDataList.ListEntry#5` | `formula` | Native | Stored expression tree for a formula entry. Saved results live in the corresponding cell records. |
| `TST.TableDataList.ListEntry#6` | `format` | Native | Embedded number, date, duration, text or control format. |
| `TST.TableDataList.ListEntry#8` | `custom_format` | Layout | Custom format definition. |
| `TST.TableDataList.ListEntry#9` | `rich_text_payload` | Layout | Rich-text payload object linking to a text storage and range. |
| `TST.TableDataList.ListEntry#10` | `comment_storage` | Native | Comment storage object, type 3056. The local key differs from the target object ID. |
| `TST.TableDataList.ListEntry#11` | `import_warning_set` | Native | Cell warning set, including formula changes after a native transpose. List type 11 can exist without importing a foreign file. |
| `TST.TableDataList.ListEntry#12` | `cell_spec` | Native | Control settings for interactive cells, including checkboxes and value selectors. |

## Formula error text

`TST.DataStore#12` points to a list of type 5. Interpret its entries
using the cell's error key. Two payload forms have distinct layouts.

| Field on `TST.TableDataList.ListEntry` | Basis | Meaning |
| --- | --- | --- |
| 4 | Native | A local `TSP.Reference` to `TSWP.StorageArchive` (2001). Read repeated `TSWP.StorageArchive#3` directly. The rich-text payload wrapper used by type 8 is absent. |
| 3 | Layout | An inline UTF-8 error string supported by the reader. |

Treat entries containing both fields as ambiguous. Preserve any rejected
expression exactly, including whether a leading equals sign is present.
The calculation engine has a [separate error graph](formulas.md#error-records).
See [G2 and the neighboring formula](cells.md#rejected-formulas) for
the packed slots.

## Interactive cells

Read the control key from bit 10 of a [packed cell](cells.md#presence-mask).
Follow `TST.DataStore#21` to the list of type 12. Match the local key in
`TST.TableDataList.ListEntry#1` and read its field 12. A range, a display
format and a stored value have separate owners. Changing the value can
leave the control entry and display format untouched.

These cells from `test-data/iwork/numbers/mixed-controls.numbers`
show the distinction. Format names refer to the [display type](formats.md#display-families)
in the format list. The first column contains ordinary text.

| Cell | Interaction | Value | Display | Format type | Control fields |
| --- | --- | --- | --- | --- | --- |
| B1 | 8, checkbox | Boolean false | FALSE | 263 | No range |
| C1 | 5, slider | 2 | 2 | 256 | 0 through 2 by 1 |
| D1 | 4, stepper | 3 | 3 | 256 | 0 through 3 by 1 |
| E1 | 6, rating | 4 | 4 ★ | 267 | 0 through 5 by 1 |
| F1 | 7, pop-up menu | Choice 2 | Choice 2 | 260 | Model 905331, start with first enabled |

The slider and stepper share a display entry and use different control
keys. In contrast, two checkboxes in separate row strips can share both
keys and have opposite values. Reference counts span the whole table.
An arbitrary text assignment to a menu cell can remove the control key
and leave only the text and its format.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CellSpecArchive#1` | `interaction_type` | Native | Control interaction selector. A Boolean alone does not require an interactive control. |
| `TST.CellSpecArchive#2` | `formula` | Layout | Expression associated with this control. |
| `TST.CellSpecArchive#3` | `range_control_min` | Native | Inclusive lower bound for a stepper, slider or rating. Zero is valid. |
| `TST.CellSpecArchive#4` | `range_control_max` | Native | Upper bound. The current value can be below it, as in a four-star rating out of five. |
| `TST.CellSpecArchive#5` | `range_control_inc` | Native | Step between allowed values. A rating uses 1. |
| `TST.CellSpecArchive#6` | `chooser_control_popup_model` | Native | Object reference to the type 6206 menu model for interaction 7. |
| `TST.CellSpecArchive#7` | `chooser_control_start_w_first` | Native | Start with the first menu item. This setting does not encode the saved cell value. |
| `TST.CellSpecArchive#8` | `category_summary_should_display_label` | Layout | Whether a category summary draws a label. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.RichTextPayloadArchive#1` | `storage` | Layout | Reference to the text storage for the cell. |
| `TST.RichTextPayloadArchive#2` | `range` | Layout | Text range inside that storage. |
| `TST.RichTextPayloadArchive#3` | `cellid` | Layout | Cell coordinate associated with the payload. |

## Identity and visibility

Rows and columns have UUIDs independent of their current index. A sorted
array of UUIDs and a permutation represent each axis. In a complete map,
a column at position `i` has UUID
`sorted_column_uids[column_uid_for_index[i]]`. The inverse check is
`column_index_for_uid[column_uid_for_index[i]] == i`.
Use the row arrays in the same way. These arrays need not be in identity
order, even before an explicit sort. A hidden row still has an identity.

For example, a Numbers table with one header and seven data rows carries
the following permutations. The row identities in field 4 stay fixed.
Field 6 selects those identities in current display order. Field 5
maps them back to rows. The UUID belonging to row E has slot 7 in the
sorted array in all three versions.

| Order | Data labels | Field 6 including header | Field 5 including header |
| --- | --- | --- | --- |
| Original | A B C D E F G | `0 1 5 4 2 7 3 6` | `0 1 4 6 3 2 7 5` |
| Ascending | E B C D A G F | `0 7 5 4 2 1 6 3` | `0 5 4 7 3 2 6 1` |
| Descending | A G C D B E F | `0 1 6 4 2 5 7 3` | `0 1 4 7 3 5 2 6` |

The seven keys in original order are 3, 1, 2, 2, −1, empty and 3.
The blank ends both sorts and the tied rows retain their relative
order in this example. The tile cells already follow the new order.
Applying the UUID permutation a second time would scramble the data.
An immediate sort can leave the entire-table scope in field 44 of the
model with **no saved rules**. Seven row-relative formulas also share a
single formula-list entry with reference count 7 throughout the reorder.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ColumnRowUIDMapArchive#1` | `sorted_column_uids` | Native | Stable column UUIDs in UID order. |
| `TST.ColumnRowUIDMapArchive#2` | `column_index_for_uid` | Native | Column position for each entry of the sorted column UUID array. |
| `TST.ColumnRowUIDMapArchive#3` | `column_uid_for_index` | Native | Index into the sorted column UUID array for each column position. |
| `TST.ColumnRowUIDMapArchive#4` | `sorted_row_uids` | Native | Stable row UUIDs in UID order. |
| `TST.ColumnRowUIDMapArchive#5` | `row_index_for_uid` | Native | Row position for each entry of the sorted row UUID array. |
| `TST.ColumnRowUIDMapArchive#6` | `row_uid_for_index` | Native | Index into the sorted row UUID array for each row position. |

### Inserting and deleting axes

The physical position and a UUID's slot in the sorted array can both
change. For example, a six-row table has row ranks `0 1 4 3 2 5` in
field 6. Inserting a row above row 3 gives `1 2 0 5 4 3 6` when the new
UUID sorts first. All six original UUID values survive in the original
relative order. The new row inherits row 3's explicit height. Inserting
a column next to a custom-width column can similarly copy its width.
The header bucket indices and stored cell counts describe the resulting
grid, including any formulas filled into a new row.

Removing an axis also removes its UUID from the active permutation.
Rebuild both inverse arrays. Formula-list keys can be reassigned when
relative offsets change, even with a constant number of formulas.
For a missing target, check kind 46 in the [formula nodes](formulas.md).
The deleted identity can still be needed to explain a broken reference.

### Transposing a table

Numbers can move the values and formulas across the diagonal while
retaining identities on their **original axes**. For a table with one
header row and one header column, the table UUID, model, base UID map
and formula list remained the same objects during this operation.

| Property | Before | After |
| --- | --- | --- |
| Rows × columns | 4 × 5 | 5 × 4 |
| Explicit header sizes, rows | 32, 24, 28, 26 | 0, 0, 0, 0, 0 |
| Explicit header sizes, columns | 150, 85, 95, 110, 125 | 0, 0, 0, 0 |
| Column UUID indices by position, tag 3 | 0, 3, 2, 4, 1 | 0, 2, 1, 3 |
| Row UUID indices by position, tag 6 | 0, 1, 3, 2 | 0, 1, 4, 3, 2 |
| Formula keys and counts | 1 × 1, 2 × 3, 3 × 1, 4 × 1 | 1 × 3, 3 × 1, 5 × 1, 6 × 1 |

Resolve the indices against the sorted UUIDs in each version. The
first four column UUIDs stay in place and the fifth disappears. The
first four row UUIDs stay in place and a new fifth appears. Copying the
arrays to the opposite axes would give the wrong identities here.

In this operation Numbers cleared every explicit header size. The
defaults in model tags 16 and 17 stayed at approximately 19.93 and 98
points. The four columns were each 98 points wide after transposition
and fitted row heights ranged from 20.07 to 20.27 points. A zero in
header tag 2 therefore does not make the corresponding row or column
invisible.

| Source | Source expression | Destination | Destination expression | Cached value |
| --- | --- | --- | --- | --- |
| D2 | `=B2+C2` | B4 | `=B2+B3` | 5 |
| D3 | `=B3+$C$2` | C4 | `=C2+$B$3` | 8 |
| D4 | `=B4+C$2` | D4 | `=D2+$B3` | 14 |
| E2 | `=$B2*C$2` | B5 | `=B$2*$B3` | 6 |
| E3 | `=$B3*C$2` | C5 | `=C$2*$B3` | 15 |
| E4 | `=$B4*C$2` | D5 | `=D$2*$B3` | 33 |

In the source, E2 through E4 share formula key 2. The first reference
node has column (1, absolute) and row (0, relative). The second has
column (−2, relative) and row (1, absolute). B5 through D5 share key 1
after the operation. The first node now has column (0, relative) and
row (1, absolute), the second column (1, absolute) and row (−2,
relative). Swap the complete [coordinate records](formulas.md#references-and-ranges),
including their absolute flags. A list key can denote a different
expression in a later version of the same table.

#### Conversion warnings

Transpose can mark a formula even when its result is correct. In one
table the six affected cells shared one entry in the type 11 list
selected through `TST.DataStore#20`. Its key was 1 and its reference
count was 6. List entry tag 11 contained these bytes.

```text
0a 04 08 0d 20 0d     formula_import_warning: type 13, integer 13
92 01 02 08 0d        sorted_warnings: warning_type 13
```

Formula warning 13 is `TRANSPOSED_NO_ISSUES`. Its presence does not
mean the expression failed. The enumeration also defines 14 for
`TRANSPOSED_WITH_ISSUES` and 15 for `TRANSPOSED_WITH_ISSUES_UNCHANGED`.
Keep import warnings separate from the
[calculation engine](formulas.md) and its saved error states.

The corresponding [v5 cell](cells.md) has bit 20 in its presence
mask and a separate four-byte word. For example, after transposing a
table containing `SUM`, a cell with cached result 5 has this layout.

```text
00  05 02 00 00 00 00 00 00 01 32 10 00  header, mask 0x00103201
0c  05 00 00 00 00 00 00 00 00 00 00 00 00 00 40 30  decimal 5
1c  06 00 00 00                          formula key 6
20  01 00 00 00                          format family 1
24  02 00 00 00                          number format key 2
28  01 00 00 00                          import warning word 1
```

Offsets at left are hexadecimal and relative to the start of the cell.
Replacing one affected expression with a constant or a fresh formula
removes its bit and word. The list count falls to 5. A newly entered
formula can use formula key 1 without a warning. After removal of the
last warning, an empty list can retain `nextListID = 2` and a later
transpose can use key 1 again. The word was 1 in these examples, even
when the formula keys differed. This leaves two possibilities open
among others. It may be a list key or a fixed marker. Preserve it
verbatim and avoid using it to renumber, drop or synthesize list entries.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ImportWarningSetArchive#1` | `formula_import_warning` | Native | Structured description of a change to an imported or transposed formula. |
| `TST.ImportWarningSetArchive#2` | `cond_format_above_avg_equal_avg` | Layout | The above-average conditional format has special handling for equality with the mean. |
| `TST.ImportWarningSetArchive#3` | `cond_format_above_avg_std_dev` | Layout | The above-average condition includes a standard-deviation threshold. |
| `TST.ImportWarningSetArchive#4` | `cond_format_complex_formula` | Layout | Warning about a complex conditional-format formula. |
| `TST.ImportWarningSetArchive#5` | `cond_format_contains_errors` | Layout | Warning about a rule matching cells that contain errors. |
| `TST.ImportWarningSetArchive#6` | `cond_format_expr` | Layout | Warning about an expression-based conditional rule. |
| `TST.ImportWarningSetArchive#7` | `cond_format_not_contains_errors` | Layout | Warning about a rule matching cells without errors. |
| `TST.ImportWarningSetArchive#8` | `cond_format_parameters_not_all_same_type` | Layout | The rule parameters have different types. |
| `TST.ImportWarningSetArchive#9` | `cond_format_stop_if_true` | Layout | A qualifying rule can prevent evaluation of subsequent conditional rules. |
| `TST.ImportWarningSetArchive#10` | `cond_format_unsupported_operator` | Layout | Unsupported comparison operator in a conditional rule. |
| `TST.ImportWarningSetArchive#11` | `cond_format_unsupported_styling` | Layout | Unsupported styling in a conditional rule. |
| `TST.ImportWarningSetArchive#12` | `cond_format_unsupported_time_period` | Layout | Unsupported date interval in a conditional rule. |
| `TST.ImportWarningSetArchive#13` | `error_cell_with_no_formula` | Layout | A cell carries an error without a formula. |
| `TST.ImportWarningSetArchive#14` | `unsupported_cond_format` | Layout | Generic warning about unsupported conditional formatting. |
| `TST.ImportWarningSetArchive#15` | `original_data_format` | Layout | Text describing the original data format. Preserve the original spelling. |
| `TST.ImportWarningSetArchive#16` | `formula_warning_filtered_column_formula_not_copied` | Layout | A formula from a filtered column was omitted during copy. |
| `TST.ImportWarningSetArchive#17` | `duration_format_range_changed` | Layout | The displayed range of duration units changed. |
| `TST.ImportWarningSetArchive#18` | `sorted_warnings` | Native | Ordered warning messages. The transpose example also carries its code here, inside `TSCE.WarningArchive#1`. |
| `TST.ImportWarningSetArchive.FormulaImportWarning#1` | `formula_warning_type` | Native | Required formula warning enumeration. The six changed formulas all reference code 13. |
| `TST.ImportWarningSetArchive.FormulaImportWarning#2` | `original_formula` | Layout | Source expression before conversion, when retained. |
| `TST.ImportWarningSetArchive.FormulaImportWarning#3` | `supplementary_text` | Layout | Extra text associated with the formula warning. |
| `TST.ImportWarningSetArchive.FormulaImportWarning#4` | `formula_warning_type_int` | Native | Signed integer code accompanying the enum in tag 1. They agree in the native transpose example. |

### Hidden axes

The visible view may select a particular set through
`TST.TableInfoArchive#8`. Match the set UUID, then the direction and the
row or column UUID. A user-hidden row, a row excluded by a filter and a
row suppressed by a pivot can produce similar output. Their reasons have
different fields. Clearing a user-hidden flag should leave the other
reasons intact.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.HiddenStatesOwnerArchive#1` | `owner_uid` | Native | UUID of the hidden-state owner. |
| `TST.HiddenStatesOwnerArchive#2` | `hidden_states` | Native | Sets of visibility state. Use the selected set's UUID for a particular view. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.HiddenStatesArchive#1` | `hidden_states_uid` | Native | UUID identifying this state set. |
| `TST.HiddenStatesArchive#2` | `column_hidden_state_extent` | Native | Column state keyed by column UUIDs. |
| `TST.HiddenStatesArchive#3` | `row_hidden_state_extent` | Native | Row state keyed by row UUIDs. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.HiddenStateExtentArchive#1` | `hidden_state_extent_uid` | Native | Identity of the extent for a single axis. |
| `TST.HiddenStateExtentArchive#2` | `base_hidden_states` | Native | Explicit per-UUID states for base rows or columns. |
| `TST.HiddenStateExtentArchive#3` | `row_or_column_direction` | Native | Direction discriminator, 0 for columns and 1 for rows. |
| `TST.HiddenStateExtentArchive#5` | `threshold_value` | Layout | Threshold value for a state calculation. |
| `TST.HiddenStateExtentArchive#6` | `needs_to_update_filter_set_for_import` | Native | Import flag indicating that the filter set needs updating. |
| `TST.HiddenStateExtentArchive#7` | `collapsed_group_uids` | Layout | UUIDs of collapsed groups, distinct from explicit per-row hiding. |
| `TST.HiddenStateExtentArchive#8` | `filter_set` | Native | Reference to a filter set. A stored filter set can be disabled. |
| `TST.HiddenStateExtentArchive#9` | `summary_pivot_hidden_indexes` | Layout | Pivot-hidden summary indexes. |
| `TST.HiddenStateExtentArchive#10` | `summary_filtered_indexes` | Layout | Filtered summary indexes. |
| `TST.HiddenStateExtentArchive#11` | `unique_indexes` | Layout | Unique-index state for summaries. |
| `TST.HiddenStateExtentArchive#12` | `summary_hidden_states` | Layout | Per-UUID state for summary members. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.HiddenStateExtentArchive.RowOrColumnState#1` | `row_or_column_uid` | Native | Stable ID of the affected row or column. Match against the corresponding UID map. |
| `TST.HiddenStateExtentArchive.RowOrColumnState#2` | `user_hidden` | Native | User requested hiding this axis member. |
| `TST.HiddenStateExtentArchive.RowOrColumnState#3` | `filtered` | Layout | Hidden by filtering. |
| `TST.HiddenStateExtentArchive.RowOrColumnState#4` | `pivot_hidden` | Layout | Hidden by a pivot rule. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.HiddenStateFormulaOwnerArchive#1` | `owner_id` | Native | UUID of the formula owner associated with the axis. |
| `TST.HiddenStateFormulaOwnerArchive#2` | `threshold_value` | Layout | Threshold used by the calculation. |
| `TST.HiddenStateFormulaOwnerArchive#3` | `needs_to_update_filter_set_for_import` | Native | Flag for deferred filter updates during import. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.FilterSetArchive#1` | `type` | Native | Combine rules using All (0) or Any (1). |
| `TST.FilterSetArchive#2` | `is_enabled` | Native | Filter-set enable flag. Retaining rules does not imply an active filter. |
| `TST.FilterSetArchive#3` | `filter_rules_prepivot` | Layout | Older rules from before the pivot representation. |
| `TST.FilterSetArchive#4` | `needs_formula_rewrite_for_import` | Native | Indicates that formulas require rewriting on import. |
| `TST.FilterSetArchive#5` | `filter_offsets` | Native | Repeated filter offsets. A single unpacked zero occurs even in tables without active filters. |
| `TST.FilterSetArchive#6` | `filter_enabled` | Layout | Filter enablement information separate from the set flag. |
| `TST.FilterSetArchive#7` | `filter_rules` | Layout | Individual filter rules in the current representation. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TableSortOrderArchive#1` | `type` | Native | Scope. A table with no sort keys can store 0 (entire table). The row-range code is 1. |
| `TST.TableSortOrderArchive#2` | `rules` | Layout | Ordered set of sort keys. Preserve precedence. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TableSortOrderArchive.SortRuleArchive#1` | `index` | Layout | Column index associated with the key. |
| `TST.TableSortOrderArchive.SortRuleArchive#2` | `direction` | Layout | Sort direction for this key. |

## Merged regions

In a native merge of A1 through E1, the packed row can contain a single
stored value at A1. A request for another coordinate in that range can
return the same owner through the app. The remaining columns still exist.
Repeating the text in all five columns would change the table if the
merge were removed.

A modern merge can be recorded under `TST.TableModelArchive#47` as an
indexed formula with absolute range coordinates and a table identity.
Use the merge owner and its formula records together. A model may also
carry a separate compatibility region map. A missing cell is insufficient
evidence for a merge.

The range in the formula is zero-based and inclusive. In Numbers 14.4
the first node has kind 67 and the rectangle in field 40. Its four
sticky flags are true. The next node has kind 16, function ID 168 (SUM)
and one argument. This expression belongs to the merge owner and does
not calculate the displayed value of the top-left cell. A missing end
coordinate denotes a single position on that axis.

| Visible merge | Absolute column begin and end | Absolute row begin and end |
| --- | --- | --- |
| A1:B2 | 0, 1 | 0, 1 |
| C3:E3 | 2, 4 | 2, omitted |
| C5:C7 | 2, omitted | 4, 6 |
| D6:F8 | 3, 5 | 5, 7 |

Writing a single cell through scripting can split a merge. For example,
setting A1 after merging A1:B2 left B1:B2 merged with the previous
value at B1. Setting C3 after merging C3:E3 left D3:E3. Setting C5
after merging C5:C7 left C6:C7. A range name
can still refer to the original selection. Use the saved tract for
the actual extent. After an explicit unmerge, the formula can disappear
while its store retains the advanced `next_formula_index`.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.MergeOwnerArchive#1` | `owner_id` | Native | Identity of the merge formula owner. |
| `TST.MergeOwnerArchive#2` | `formula_store` | Native | Indexed store of merge expressions. An empty owner can have no active ranges. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.FormulaStoreArchive#2` | `next_formula_index` | Native | Next formula index in this owner, independent of cell formula list keys. |
| `TST.FormulaStoreArchive#3` | `formulas` | Native | Pairs of an owner-local index and a formula. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.FormulaStoreArchive.FormulaStorePair#1` | `formula_index` | Native | Formula index used to address this entry inside the owner. |
| `TST.FormulaStoreArchive.FormulaStorePair#2` | `formula` | Native | Expression describing the operation, including the range and its owning table. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.MergeOperationArchive#1` | `merge_type` | Layout | Action applied to the selected regions. |
| `TST.MergeOperationArchive#2` | `merge_ranges` | Layout | Range rectangles expressed through stable IDs. |
| `TST.MergeOperationArchive#3` | `merge_formulas` | Layout | Formula representations of the selected merges. |
| `TST.MergeOperationArchive#4` | `merge_formula_indexes` | Layout | Formula indexes associated with the operation. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.MergeRegionMapArchive#1` | `cell_range` | Layout | Rectangular cell ranges in the compatibility map. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CellRange#1` | `origin` | Native | First coordinate of the rectangle. |
| `TST.CellRange#2` | `size` | Native | Extent as column and row counts. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CellID#1` | `packedData` | Native | Little-endian word. For compact positions, the high 16 bits are the column and the low 16 bits are the row. |
| `TST.CellID#2` | `expanded_coord` | Native | Separate column and row fields. Keep these for positions that exceed the compact range. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TableSize#1` | `packedData` | Native | Compact little-endian word. The high 16 bits count columns and the low 16 bits count rows. |
| `TST.TableSize#2` | `num_columns` | Layout | Explicit column count for the extent. |
| `TST.TableSize#3` | `num_rows` | Layout | Explicit row count for the extent. |

### Check a merge against the calculation engine

Use the owner map to resolve both the table grid and the merge owner.
The merge owner has kind 5 in its type 4008 object and carries the
grid's UUID in field 12. The index of each merge in the formula
store supplies a **column** in the merge owner's coordinate space.
Its row is zero. For example, index 0 is A1 even when the merged
range starts at B11 on the visible table.

| Package | Model | Grid number | Merge owner number | Host | Visible range |
| --- | --- | --- | --- | --- | --- |
| `numbers/table-merges-native.numbers` | 905051 | 2 | 7 | A1 | B11:C12 |
| `pages/body-table-merges-native.pages` | 1733258 | 2 | 7 | A1 | C4:D4 |
| `keynote/slide-table-merges-native.key` | 2653184 | 4 | 9 | A1 | B4:C5 |

For the Numbers example, the pair spans bytes 7310 through 7387 in
the decompressed `Index/CalculationEngine-905088.iwa`. Follow these
links from merge owner object 905097.

| Field on `TSCE.FormulaOwnerDependenciesArchive` | B11:C12 example |
| --- | --- |
| 4, 13 | Inline cell record and a link to cell tile 914556 (4009). Both store host A1 with no individual cell inputs. |
| 5, 15 | Inline range record and a link to range tile 914557 (4010). Both point to grid 2. The tile uses origin (1, 10), width 2 and height 2. |
| 14 | The grid UUID maps to a coordinate set containing host A1. In the reverse index at `TSCE.CalculationEngineArchive#7`, the same UUID maps to owner 7 and its A1 coordinate. |

The two UUID indexes can both be empty, as in
`keynote/slide-table-read-native.key`. Keep the range and cell
dependencies separate from these optional indexes.

In a Numbers table with four new merges, their indices 0 through 3
correspond to hosts A1 through D1. The tracker formula count includes
these four entries. Removing the last merge can drop both dependency
tiles and the links to them in the owner's message header. The merge
owner and its allocation cursor survive. Creating the first tiles also
requires fresh package object identifiers covered by the
[metadata watermark](package.md).

```sh
python3 -m tools.iwork merges test-data/iwork/numbers/table-merges-native.numbers --check
python3 -m tools.iwork dependencies test-data/iwork/numbers/table-merges-native.numbers --owner 7 --host A1
python3 -m tools.iwork merges test-data/iwork/pages/body-table-merges-native.pages --model 1733258 --check
python3 -m tools.iwork merges test-data/iwork/keynote/slide-table-merges-native.key --json --check
```

`merges` reports the stored formula ranges, offsets, owner numbers
and any missing or conflicting copies. `--check` makes inconsistencies
fail the command. It covers the modern absolute-rectangle form and
requires the document's calculation engine. It does not evaluate
formulas or check legacy merge maps. Litchi's table merge transactions
edit the model alone. A changed range can therefore disagree with the
saved engine even when the model reopens with the intended extent.

## Header names

The header-name manager, type 6366, indexes the tokens used in formulas
that address cells by name. Its tiles, type 6365, use their own
coordinate space. Do not treat a name's precedent as a physical address
in the data store.

In `chart-arrangement-native.numbers` a table with three rows and five
columns has one header row and one header column. Its name tile has
the following entries. The right column comes from resolving the
fragment's owner, column and row UUIDs through the table's UID map.

| Fragment | Name precedent (column, row) | Table cell |
| --- | --- | --- |
| april | (3, 1) | B1 |
| july | (6, 1) | E1 |
| june | (5, 1) | D1 |
| may | (4, 1) | C1 |
| north | (7, 1) | A2 |
| region | (2, 1) | A1 |
| south | (8, 1) | A3 |

The physical cells B1 through E1 are dates, with cached seconds
796694400, 799286400, 801964800 and 804556800. The name fragments
are the lower-case month names. A1, A2 and A3 store the strings
`Region`, `North` and `South`. Scanning only the string list misses
all four month names.

To assign a physical address to a fragment, follow the calculation
engine's tag 14 to the manager. Follow each tag 4 reference to a tile.
In each tile entry, tag 3 groups uses by table UUID, then column UUID,
then row UUID. Match the table against both the manager's tag 3 entry
and the table model's tag 1. Follow tag 46 of that model to its base
UID map, type 6267.

1. Find the column UUID in the vector at tag 1. Read the same slot in
   tag 2 to get the zero-based column. The entry at that column in
   tag 3 must point back to the original slot.
2. Do the same with tags 4, 5 and 6 for the row.
3. Check that at least one axis is in the corresponding leading header
   band and in the manager's list of header rows or columns. Skip deleted
   tables. A retained use can outlive an axis, and pivot names can use
   identities absent from the grid. Keep the UUIDs in these cases.

A single fragment can have several uses. In a Numbers table where
B1 and F1 both contain `1`, their shared name has precedent (2, 1).
Changing B1 to `-999.5` leaves F1 at that precedent. The new name
gets its own entry with precedent (11, 1) and one use at B1. Clearing
G1 removes its use of `0` while A8 keeps the same name and precedent
(6, 1). The manager and the axis map stay unchanged in this example.
An edit to one header therefore needs to account for other uses of
the same name.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.HeaderNameMgrArchive#1` | `owner_uid` | Native | Persistent UUID of the owner of the header-name index. |
| `TST.HeaderNameMgrArchive#2` | `nrm_owner_uid` | Native | UUID for the named-reference manager owner. |
| `TST.HeaderNameMgrArchive#3` | `per_tables` | Native | Entries for participating tables, keyed by table identity. |
| `TST.HeaderNameMgrArchive#4` | `name_frag_tiles` | Native | References to name-fragment tiles, type 6365. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.HeaderNameMgrArchive.PerTableArchive#1` | `table_uid` | Native | Table UUID, also used in the owner groups at each fragment. |
| `TST.HeaderNameMgrArchive.PerTableArchive#2` | `per_table_precedent` | Native | Calculation coordinate for dependencies on this table's names. |
| `TST.HeaderNameMgrArchive.PerTableArchive#3` | `is_deleted` | Layout | Marks a deleted table whose entry has been retained. |
| `TST.HeaderNameMgrArchive.PerTableArchive#5` | `header_row_uids` | Native | Stable identities of the header rows. |
| `TST.HeaderNameMgrArchive.PerTableArchive#6` | `header_column_uids` | Native | Stable identities of the header columns. |
| `TST.HeaderNameMgrArchive.PerTableArchive#7` | `update_header_row_uids` | Layout | Header row identities queued for an update. |
| `TST.HeaderNameMgrArchive.PerTableArchive#8` | `update_header_column_uids` | Layout | Header column identities queued for an update. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.HeaderNameMgrTileArchive#1` | `first_fragment` | Native | First fragment key in the tile, for example april. |
| `TST.HeaderNameMgrTileArchive#2` | `last_fragment` | Native | Last fragment key in the tile, for example south. |
| `TST.HeaderNameMgrTileArchive#3` | `name_frag_entries` | Native | Fragment entries in key order. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.HeaderNameMgrTileArchive.NameFragmentArchive#1` | `name_fragment` | Native | Lookup token. Its spelling can be derived from a formatted value. |
| `TST.HeaderNameMgrTileArchive.NameFragmentArchive#2` | `name_precedent` | Native | Calculation precedent for the token within the manager's coordinate space. |
| `TST.HeaderNameMgrTileArchive.NameFragmentArchive#3` | `uses_of_name_fragment` | Native | Occurrences grouped by owner and stable row and column identities. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.SortRuleReferenceTrackerArchive#1` | `reference_tracker` | Native | Reference to a tracked-reference store, type 4004. The link can persist when no rules are active. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.PencilAnnotationOwnerArchive#1` | `owner_id` | Native | Four-word owner identifier for annotations associated with the table. |
| `TST.PencilAnnotationOwnerArchive#2` | `formula_store` | Native | Embedded formula store for this owner. It can be empty. |

## Fitting and pagination

The drawable's layout engine can carry a cache of row fits. A
three-row, four-column Numbers grid with a red text style in B2 has three
fit records with sizes approximately 19.72, 31.72 and 19.72. The table
model supplies the row and column counts independently. Pages and
Keynote can save the cache message without a single entry.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.LayoutEngineArchive#1` | `width_height_cache` | Native | Fitting cache within table-info tag 14. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.WidthHeightCache#1` | `rows_fitting_entries` | Native | Row fit records in row order when the cache is populated. |
| `TST.WidthHeightCache#3` | `columns_count` | Native | Cached column count. A wide table with 264 columns stores 264. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.WidthHeightCacheFittingEntry#1` | `fitting_index` | Native | Fitting index within the row. Values can repeat on consecutive rows. Treat the exact selection rule as unresolved. |
| `TST.WidthHeightCacheFittingEntry#2` | `fitting_size` | Native | Cached fit size in points. It need not equal the explicit header height. |

For a Pages table, a page hint can link to a type 6198 table layout
hint. A two-column, five-row table split over two pages illustrates
how to recover the fragments.

| Field | First fragment | Second fragment |
| --- | --- | --- |
| Range origin (column, row) | (0, 0) | (0, 4) |
| Size word | `0x00020004` | `0x00020001` |
| Columns × rows | 2 × 4 | 2 × 1 |
| Hint ID word | 0 | 1 |
| Maximum size (points) | 468 × 100.692 | 468 × 648 |
| Partition position | 13 | 14 |
| Horizontal | false | false |
| Effective size | 0 × 0 | 0 × 0 |

The maximum size is the available layout area. A zero effective size
in both records still allows the table to span two pages. To recover
the second fragment, use the start row 4 in the cell range. Its hint ID
has row 1, and its partition position is 14.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.LayoutHintArchive#1` | `isValid` | Native | Validity flag for this hint. |
| `TST.LayoutHintArchive#2` | `cellRange` | Native | Rectangle of table cells laid out in this fragment. |
| `TST.LayoutHintArchive#3` | `hintID` | Native | Hint identity expressed as a cell ID. Distinct from the range origin. |
| `TST.LayoutHintArchive#4` | `maximumSize` | Native | Bounding size available to the fragment in points. |
| `TST.LayoutHintArchive#5` | `partitionPosition` | Native | Partition position. The precise mapping of the position code is unresolved. |
| `TST.LayoutHintArchive#6` | `horizontal` | Native | Partition axis flag. False in a vertical split between rows. |
| `TST.LayoutHintArchive#7` | `effectiveSize` | Native | Effective size recorded by the layout engine. It can be zero for a valid range. |
| `TST.LayoutHintArchive#8` | `partitioningPass` | Layout | Optional pass number for partitioning. |

## Original text retained after import

A structured-text import can leave a second copy of the data in the
workbook. At `TST.TableModelArchive#52`, look for a source location,
the actual source bytes and the parsing settings. Removing a displayed
value from a table alone cannot guarantee that the original value is
absent from the package. Treat the saved location as metadata. Reading
a table does not require fetching an external file.

In `shared-model-native.numbers` the recorded bytes begin with
`Kind,Value,Note` followed by LF. The import uses comma as a separator
and double quote as a text qualifier. The record holds 91 bytes, with
counts of three rows and three columns. In
`pivot-all-summary-functions-native.numbers` the input begins with
`Region`, `Product` and `Amount` separated by tab characters. There
are 212 bytes, 13 rows and three columns. Both specify import type 1,
start row 0, encoding code 4 and confidence 0.75.

A recorded import region can be as small as A1 even when the source
has 13 rows. Read the table model and cell store for its current shape.
Recover the original byte stream directly from field 4 if it is present.
Reformatting a reconstructed grid can change quoting, line endings
and numeric spelling.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.StructuredTextImportRecord#1` | `import_settings` | Native | Embedded parsing and detection settings. |
| `TST.StructuredTextImportRecord#2` | `import_source` | Native | Original source location. It can include an absolute file path. |
| `TST.StructuredTextImportRecord#3` | `import_date` | Native | Time of import, represented as a floating-point count of seconds. |
| `TST.StructuredTextImportRecord#4` | `source_data` | Native | Source data as an inline byte string. It can contain the entire input including its separators. |
| `TST.StructuredTextImportRecord#5` | `source_encoding` | Native | Source encoding code. The comma and tab examples both carry 4. |
| `TST.StructuredTextImportRecord#6` | `confidence` | Native | Floating-point confidence in the import settings. |
| `TST.StructuredTextImportRecord#7` | `imported_region` | Native | Recorded import region in cell coordinates. Its extent can differ from the source dimensions. |
| `TST.StructuredTextImportRecord#8` | `source_row_count` | Native | Number of source rows, including the header in the tab-delimited example. |
| `TST.StructuredTextImportRecord#9` | `source_column_count` | Native | Number of source columns. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CellRegion#1` | `cell_ranges` | Native | Repeated rectangles of cells. Each rectangle consists of an origin and size. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.StructuredTextImportSettings#1` | `type` | Native | Input mode. Unknown is 0, delimited is 1 and fixed width is 2. |
| `TSK.StructuredTextImportSettings#2` | `starting_row` | Native | Index of the first source row to import. Zero begins with the first row. |
| `TSK.StructuredTextImportSettings#3` | `decimal_separators` | Layout | Decimal separators recognized during conversion. |
| `TSK.StructuredTextImportSettings#4` | `thousands_separators` | Layout | Thousands separators recognized during conversion. |
| `TSK.StructuredTextImportSettings#5` | `transpose_rows_and_columns` | Native | Transpose rows and columns on import. |
| `TSK.StructuredTextImportSettings#6` | `delimiters` | Native | Delimiter strings, including a literal tab for tab-delimited data. |
| `TSK.StructuredTextImportSettings#7` | `text_qualifiers` | Native | Text qualifier strings, such as the double quote. |
| `TSK.StructuredTextImportSettings#8` | `collapse_consecutive` | Native | Treat consecutive delimiters as one. False preserves empty fields. |
| `TSK.StructuredTextImportSettings#9` | `column_offsets` | Native | Column offsets stored as an index set. They can be present even for a delimited import. |
| `TSK.StructuredTextImportSettings#10` | `automatic_delimiters` | Native | Whether to detect delimiters automatically. True can coexist with an explicit delimiter in field 6. |
| `TSK.StructuredTextImportSettings#11` | `automatic_offsets` | Native | Whether to detect column offsets automatically. |
| `TSK.StructuredTextImportSettings#12` | `source_encoding` | Native | Encoding code in the settings, repeated in the enclosing import record. |
