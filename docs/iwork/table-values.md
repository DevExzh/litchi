# Cell values, expressions and selections

A cell can travel inside an operation or on the pasteboard. Decode the
containing field before choosing a layout. The tagged `TST.Cell` fields
below differ from the byte offsets in [tile rows](cells.md). The
[table model](tables.md) supplies the reference frame for a saved table.

For a numeric value in `TST.Cell`, read the kind at tag 2 and examine
tag 5 and the low and high decimal words at 32 and 33. The corresponding
tags in `TST.CellFormatAndValueArchive` are 1, 2, 20 and 21. Keep both
words together. A display string at tag 16 in the latter message can
coexist with the underlying number. Do not reparse that string as the
value. A formatting operation can even suppress the value change at
tag 22.

## Values, formats and controls

### `TST.Cell`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.Cell#2` | `valueType` | Layout | Selector for the cell value variant. |
| `TST.Cell#3` | `cell_style` | Layout | Reference to the cell's cell-style object. |
| `TST.Cell#4` | `text_style` | Layout | Reference to the cell's text-style object. |
| `TST.Cell#5` | `numberValue` | Layout | Numeric scalar cell value. |
| `TST.Cell#6` | `stringValue` | Layout | String scalar cell value. |
| `TST.Cell#7` | `boolValue` | Layout | Boolean scalar cell value. |
| `TST.Cell#9` | `current_format` | Layout | Current effective format payload. |
| `TST.Cell#10` | `formulaError` | Layout | Reference to the cell's formula-error information. |
| `TST.Cell#11` | `number_format` | Layout | Number-format payload. |
| `TST.Cell#12` | `currency_format` | Layout | Currency-format payload. |
| `TST.Cell#13` | `duration_format` | Layout | Duration-format payload. |
| `TST.Cell#14` | `date_format` | Layout | Date-format payload. |
| `TST.Cell#16` | `custom_format` | Layout | Custom-format payload. |
| `TST.Cell#17` | `base_format` | Layout | Base format payload used when more-specific formatting is absent. |
| `TST.Cell#19` | `explicit_format_flags` | Layout | Flags marking explicit formats. Treat this as a flag word independent of the cell's value and format fields. |
| `TST.Cell#20` | `richText` | Layout | Reference to rich-text content for the cell. |
| `TST.Cell#21` | `conditional_style` | Layout | Reference to conditional styling applied to the cell. |
| `TST.Cell#23` | `comment_storage` | Layout | Reference to the cell's comment-storage entry. |
| `TST.Cell#24` | `conditional_style_applied_rule` | Layout | Identifier of the conditional-style rule currently applied. |
| `TST.Cell#25` | `import_warning_set` | Layout | Import warnings retained for the cell. |
| `TST.Cell#26` | `custom_format_object` | Layout | Custom-format object with the cell's custom-format definition. |
| `TST.Cell#27` | `cell_border` | Layout | Per-edge borders for the cell. |
| `TST.Cell#28` | `cell_spec` | Layout | Control/specification payload for an interactive cell. |
| `TST.Cell#29` | `cell_format_kind` | Layout | Numeric code identifying the cell-format family. |
| `TST.Cell#30` | `text_format` | Layout | Text-format payload. |
| `TST.Cell#31` | `boolean_format` | Layout | Boolean-format payload. |
| `TST.Cell#32` | `decimal_value_low` | Layout | Low 64-bit portion of the cell's decimal value representation. |
| `TST.Cell#33` | `decimal_value_high` | Layout | High 64-bit portion of the cell's decimal value representation. |

### `TST.CellBorderArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CellBorderArchive#1` | `top_stroke` | Layout | Top-edge stroke. |
| `TST.CellBorderArchive#2` | `top_stroke_order` | Layout | Draw-order value for the top-edge stroke. |
| `TST.CellBorderArchive#3` | `right_stroke` | Layout | Right-edge stroke. |
| `TST.CellBorderArchive#4` | `right_stroke_order` | Layout | Draw-order value for the right-edge stroke. |
| `TST.CellBorderArchive#5` | `bottom_stroke` | Layout | Bottom-edge stroke. |
| `TST.CellBorderArchive#6` | `bottom_stroke_order` | Layout | Draw-order value for the bottom-edge stroke. |
| `TST.CellBorderArchive#7` | `left_stroke` | Layout | Left-edge stroke. |
| `TST.CellBorderArchive#8` | `left_stroke_order` | Layout | Draw-order value for the left-edge stroke. |

### `TST.CellFillStandIn`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CellFillStandIn#1` | `fill` | Layout | Cell fill payload represented by this stand-in. |
| `TST.CellFillStandIn#2` | `type_is_mixed` | Layout | Whether the fill type is mixed across selected cells. |
| `TST.CellFillStandIn#3` | `color_has_been_modified` | Layout | Whether the fill color has been modified. |
| `TST.CellFillStandIn#4` | `color_is_mixed` | Layout | Whether the fill color is mixed across selected cells. |
| `TST.CellFillStandIn#5` | `first_color_has_been_modified` | Layout | Whether the first gradient color has been modified. |
| `TST.CellFillStandIn#6` | `first_color_is_mixed` | Layout | Whether the first gradient color is mixed across selected cells. |
| `TST.CellFillStandIn#7` | `last_color_has_been_modified` | Layout | Whether the last gradient color has been modified. |
| `TST.CellFillStandIn#8` | `last_color_is_mixed` | Layout | Whether the last gradient color is mixed across selected cells. |
| `TST.CellFillStandIn#9` | `gradient_type_has_been_modified` | Layout | Whether the gradient type has been modified. |
| `TST.CellFillStandIn#10` | `gradient_type_is_mixed` | Layout | Whether the gradient type is mixed across selected cells. |
| `TST.CellFillStandIn#11` | `gradient_angle_has_been_modified` | Layout | Whether the gradient angle has been modified. |
| `TST.CellFillStandIn#12` | `gradient_angle_is_mixed` | Layout | Whether the gradient angle is mixed across selected cells. |
| `TST.CellFillStandIn#13` | `image_data_has_been_modified` | Layout | Whether image data has been modified. |
| `TST.CellFillStandIn#14` | `image_data_is_mixed` | Layout | Whether image data is mixed across selected cells. |
| `TST.CellFillStandIn#15` | `tint_color_has_been_modified` | Layout | Whether tint color has been modified. |
| `TST.CellFillStandIn#16` | `tint_color_is_mixed` | Layout | Whether tint color is mixed across selected cells. |
| `TST.CellFillStandIn#17` | `scale_has_been_modified` | Layout | Whether fill scale has been modified. |
| `TST.CellFillStandIn#18` | `scale_is_mixed` | Layout | Whether fill scale is mixed across selected cells. |
| `TST.CellFillStandIn#19` | `technique_has_been_modified` | Layout | Whether fill technique has been modified. |
| `TST.CellFillStandIn#20` | `technique_is_mixed` | Layout | Whether fill technique is mixed across selected cells. |

### `TST.CellFormatAndValueArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CellFormatAndValueArchive#1` | `valueType` | Layout | Selector for the value variant in this format-and-value bundle. |
| `TST.CellFormatAndValueArchive#2` | `numberValue` | Layout | Numeric scalar value. |
| `TST.CellFormatAndValueArchive#3` | `stringValue` | Layout | String scalar value. |
| `TST.CellFormatAndValueArchive#4` | `boolValue` | Layout | Boolean scalar value. |
| `TST.CellFormatAndValueArchive#5` | `richTextStorage` | Layout | Reference to rich-text storage for the value. |
| `TST.CellFormatAndValueArchive#6` | `use_all_spare_formats` | Layout | Whether all spare format slots are to be considered. |
| `TST.CellFormatAndValueArchive#7` | `explicit_flags` | Layout | Explicit format marker flags for the cell. |
| `TST.CellFormatAndValueArchive#8` | `cell_format_kind` | Layout | Numeric code identifying the cell-format family. |
| `TST.CellFormatAndValueArchive#10` | `number_format` | Layout | Number-format payload. |
| `TST.CellFormatAndValueArchive#11` | `currency_format` | Layout | Currency-format payload. |
| `TST.CellFormatAndValueArchive#12` | `date_format` | Layout | Date-format payload. |
| `TST.CellFormatAndValueArchive#13` | `duration_format` | Layout | Duration-format payload. |
| `TST.CellFormatAndValueArchive#14` | `text_format` | Layout | Text-format payload. |
| `TST.CellFormatAndValueArchive#15` | `boolean_format` | Layout | Boolean-format payload. |
| `TST.CellFormatAndValueArchive#16` | `formatted_value` | Layout | Pre-rendered formatted value. |
| `TST.CellFormatAndValueArchive#17` | `formatted_rich_text_value` | Layout | Reference to pre-rendered rich-text formatted value. |
| `TST.CellFormatAndValueArchive#18` | `apply_spare_format_only` | Layout | Whether only the spare format should be applied. |
| `TST.CellFormatAndValueArchive#19` | `spare_format_type` | Layout | Boolean selector for the spare-format type. Exact domain is not identified in the declaration. |
| `TST.CellFormatAndValueArchive#20` | `decimal_low` | Layout | Low 64-bit portion of the decimal value representation. |
| `TST.CellFormatAndValueArchive#21` | `decimal_high` | Layout | High 64-bit portion of the decimal value representation. |
| `TST.CellFormatAndValueArchive#22` | `suppress_apply_value` | Layout | Whether applying the value should be suppressed. |

### `TST.CellRefImportWarningSetPairArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CellRefImportWarningSetPairArchive#1` | `cell_ref` | Layout | Cell reference to which the warning set applies. |
| `TST.CellRefImportWarningSetPairArchive#3` | `warning_set` | Layout | Import warnings associated with that cell reference. |

### `TST.CommentStorageWrapperArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommentStorageWrapperArchive#1` | `comment_storage` | Layout | Reference to comment storage for the owning cell or object. |

### `TST.DefaultCellStylesContainerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.DefaultCellStylesContainerArchive#1` | `table_style_network` | Layout | Reference to the table's style network. |
| `TST.DefaultCellStylesContainerArchive#2` | `row_uids` | Layout | Stable UUIDs of rows with default styles. |
| `TST.DefaultCellStylesContainerArchive#3` | `column_uids` | Layout | Stable UUIDs of columns with default styles. |
| `TST.DefaultCellStylesContainerArchive#4` | `row_types` | Layout | Default style-type values for the rows. |
| `TST.DefaultCellStylesContainerArchive#5` | `column_types` | Layout | Default style-type values for the columns. |
| `TST.DefaultCellStylesContainerArchive#6` | `is_a_pivot_table` | Layout | Whether the table is a pivot table. |

### `TST.ImportWarningSetByCellRefArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ImportWarningSetByCellRefArchive#1` | `cellref_warning_set_pair` | Layout | Repeated cell-reference and warning-set associations. |

### `TST.PopUpMenuModel`

The [control specification](tables.md#interactive-cells) links to this
object by ID. Type 6206 can share an IWA member with the control list.
The model can be present in the list's aggregate object references with
no per-entry field record and no UUID. Follow the typed reference even
when the object has no separate component locator.

Current menu entries use `TSCE.CellValueArchive`. A leading nil
(type 1) can precede text choices (type 5). The nil has no text. A
string entry stores the label in `TSCE.StringCellValueArchive#1`
and its own format in field 2. The format can be Text (260) with
`format_is_explicit` false. Retain entry order and distinguish the
[saved cell value](cells.md#numeric-value-with-a-text-menu) from an
item ordinal.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.PopUpMenuModel#1` | `item` | Layout | Deprecated popup entries using the legacy CellValue message. |
| `TST.PopUpMenuModel#2` | `tsce_item` | Native | Ordered items using TSCE typed cell values, including nil and individual text choices. |

### `TST.PopUpMenuModel.CellValue`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.PopUpMenuModel.CellValue#1` | `cell_value_type` | Layout | Selector for the legacy popup value variant. |
| `TST.PopUpMenuModel.CellValue#2` | `boolean_value` | Layout | Boolean payload when the variant is boolean. |
| `TST.PopUpMenuModel.CellValue#3` | `date_value` | Layout | Date payload when the variant is date. |
| `TST.PopUpMenuModel.CellValue#4` | `number_value` | Layout | Number payload when the variant is numeric. |
| `TST.PopUpMenuModel.CellValue#5` | `string_value` | Layout | String payload when the variant is text. |

## Property maps and coordinate lists

A `TST.CellDiffArchive` has separate maps of properties to set and
reset. An omitted property can stay unchanged. For a UID-based selection
follow the row and column UUIDs and the lookup or index lists, then
resolve the identities in the target table. A visible coordinate can
change after a sort.

### `TST.CellDiffArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CellDiffArchive#1` | `property_map_to_set` | Layout | Property map containing values to set. |
| `TST.CellDiffArchive#2` | `property_map_to_reset` | Layout | Property map containing values to reset. |

### `TST.CellDiffArray`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CellDiffArray#1` | `large_array` | Layout | Reference to the large array holding cell-diff records. |

### `TST.CellDiffArraySegment`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CellDiffArraySegment#1` | `large_array_segment` | Layout | Reference to one segment of the large cell-diff array. |
| `TST.CellDiffArraySegment#2` | `elements` | Layout | Cell-diff elements in this segment. |

### `TST.CellDiffMapArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CellDiffMapArchive#1` | `uid_based` | Layout | Whether cell-diff addressing uses stable row/column UUIDs. |
| `TST.CellDiffMapArchive#2` | `expanded_cell_ids` | Layout | Explicit coordinates for cells represented by the diff map. |
| `TST.CellDiffMapArchive#3` | `cell_uids` | Layout | Stable row and column UUID lists for the diff map. |
| `TST.CellDiffMapArchive#4` | `cell_diff_array` | Layout | Reference to the large array of cell diffs. |

### `TST.CellListArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CellListArchive#1` | `cells` | Layout | Cells in row/list order, including optional empty slots. |
| `TST.CellListArchive#2` | `trailing_empty_cell_count` | Layout | Number of empty cell positions omitted at the end of the list. |

### `TST.CellListArchive.OptionalCell`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CellListArchive.OptionalCell#1` | `cell` | Layout | Optional cell payload for this list position. |

### `TST.CellMapArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CellMapArchive#2` | `cell_tiles` | Layout | References to tile objects containing cell data. |
| `TST.CellMapArchive#3` | `uid_based` | Layout | Whether cell addressing uses stable row/column UUIDs. |
| `TST.CellMapArchive#5` | `cell_uid_list` | Layout | Stable row and column UUID lists for UID-based addressing. |
| `TST.CellMapArchive#7` | `merge_uid_ranges` | Layout | Ranges to merge in stable-UUID space. |
| `TST.CellMapArchive#9` | `unmerge_uid_ranges` | Layout | Ranges to unmerge in stable-UUID space. |
| `TST.CellMapArchive#10` | `may_modify_formulas_in_cells` | Layout | Whether the operation may alter formulas in cells. |
| `TST.CellMapArchive#11` | `may_modify_values_referenced_by_formulas` | Layout | Whether the operation may alter values referenced by formulas. |
| `TST.CellMapArchive#12` | `should_reset_spill_formulas` | Layout | Whether spill formulas should be reset by the operation. |
| `TST.CellMapArchive#13` | `merge_actions` | Layout | Merge/unmerge actions to apply to the cell map. |
| `TST.CellMapArchive#14` | `expanded_cell_ids` | Layout | Explicit cell coordinates used when the map is not represented only by UID ranges. |

### `TST.CellUIDListArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CellUIDListArchive#1` | `row_uids` | Layout | Stable UUIDs for rows in the addressed cells. |
| `TST.CellUIDListArchive#2` | `column_uids` | Layout | Stable UUIDs for columns in the addressed cells. |
| `TST.CellUIDListArchive#3` | `compressed_row_indexes` | Layout | Compressed row-index sequence. |
| `TST.CellUIDListArchive#4` | `compressed_column_indexes` | Layout | Compressed column-index sequence. |
| `TST.CellUIDListArchive#5` | `uncompressed_lookup_list` | Layout | Optional lookup data for expanding compressed indexes. |

### `TST.CellUIDLookupListArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CellUIDLookupListArchive#1` | `column_uids` | Layout | Lookup list for column UUIDs. |
| `TST.CellUIDLookupListArchive#2` | `row_uids` | Layout | Lookup list for row UUIDs. |
| `TST.CellUIDLookupListArchive#3` | `column_indexes` | Layout | Column indexes paired with the column lookup list. |
| `TST.CellUIDLookupListArchive#4` | `row_indexes` | Layout | Row indexes paired with the row lookup list. |

### `TST.ChangePropagationMapWrapper`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ChangePropagationMapWrapper#1` | `replacement_behavior` | Layout | Replacement behavior code for the propagation map. |
| `TST.ChangePropagationMapWrapper#2` | `style_replace_prototypes` | Layout | Style references to replace. |
| `TST.ChangePropagationMapWrapper#3` | `style_replace_replacements` | Layout | Replacement style references corresponding to style_replace_prototypes. |
| `TST.ChangePropagationMapWrapper#4` | `style_modify_styles` | Layout | Style references to modify. |
| `TST.ChangePropagationMapWrapper#5` | `style_modify_old_prop_maps` | Layout | Old property maps for the styles being modified. |
| `TST.ChangePropagationMapWrapper#6` | `style_modify_new_prop_maps` | Layout | New property maps for the styles being modified. |
| `TST.ChangePropagationMapWrapper#7` | `style_delete_prototypes` | Layout | Style references to delete. |
| `TST.ChangePropagationMapWrapper#8` | `style_delete_replacements` | Layout | Replacement/deletion references corresponding to style_delete_prototypes. |
| `TST.ChangePropagationMapWrapper#9` | `table_preset_replace_prototype` | Layout | Table-preset style reference to replace. |
| `TST.ChangePropagationMapWrapper#10` | `table_preset_replace_replacement` | Layout | Replacement table-preset style reference. |
| `TST.ChangePropagationMapWrapper#11` | `table_preset_delete_prototype` | Layout | Table-preset style reference to delete. |
| `TST.ChangePropagationMapWrapper#12` | `table_preset_delete_replacement` | Layout | Replacement/deletion reference for the deleted table-preset style. |

### `TST.ColumnRowBundleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ColumnRowBundleArchive#1` | `is_row` | Layout | True for a row bundle, false for a column bundle. |
| `TST.ColumnRowBundleArchive#2` | `view_uid_list` | Layout | Stable UUIDs of current view items. |
| `TST.ColumnRowBundleArchive#3` | `view_type_list` | Layout | Item kinds for the current view UUIDs. |
| `TST.ColumnRowBundleArchive#4` | `base_uid_list` | Layout | Stable UUIDs of base items. |
| `TST.ColumnRowBundleArchive#5` | `base_type_list` | Layout | Item kinds for the base UUIDs. |
| `TST.ColumnRowBundleArchive#6` | `category_order_uid_list` | Layout | Stable UUIDs of category-order items. |
| `TST.ColumnRowBundleArchive#7` | `category_order_type_list` | Layout | Item kinds for category-order UUIDs. |
| `TST.ColumnRowBundleArchive#8` | `metadata_list` | Layout | Per-item size, visibility, style, and UUID metadata. |

### `TST.ColumnRowMetadataArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ColumnRowMetadataArchive#1` | `size` | Layout | Size of the column or row. |
| `TST.ColumnRowMetadataArchive#2` | `hiding_action` | Layout | Hide/show action applied to the column or row. |
| `TST.ColumnRowMetadataArchive#3` | `cell_style` | Layout | Cell style reference associated with the column or row. |
| `TST.ColumnRowMetadataArchive#4` | `text_style` | Layout | Text style reference associated with the column or row. |
| `TST.ColumnRowMetadataArchive#5` | `uuid` | Layout | Stable UUID of the column or row. |

### `TST.ColumnRowRestoreDataArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ColumnRowRestoreDataArchive#1` | `uid_list` | Layout | Stable UUIDs of restored rows or columns. |
| `TST.ColumnRowRestoreDataArchive#2` | `metadatas` | Layout | Metadata for restored rows or columns. |

### `TST.ConcurrentCellListArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ConcurrentCellListArchive#1` | `cells` | Layout | Cells in concurrent-list order, including optional empty slots. |
| `TST.ConcurrentCellListArchive#2` | `cell_uid_range` | Layout | Stable-UUID rectangle covered by the list. |
| `TST.ConcurrentCellListArchive#3` | `cell_range` | Layout | Coordinate-based cell range covered by the list. |

### `TST.ConcurrentCellListArchive.OptionalCell`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ConcurrentCellListArchive.OptionalCell#1` | `cell` | Layout | Optional cell payload for this concurrent-list position. |

### `TST.ConcurrentCellMapArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ConcurrentCellMapArchive#1` | `cell_lists` | Layout | References to cell-list objects used by the concurrent map. |
| `TST.ConcurrentCellMapArchive#2` | `uid_based` | Layout | Whether cell addressing uses stable row/column UUIDs. |
| `TST.ConcurrentCellMapArchive#3` | `merge_actions` | Layout | Merge/unmerge actions associated with the update. |
| `TST.ConcurrentCellMapArchive#4` | `may_modify_formulas_in_cells` | Layout | Whether the update may alter formulas in cells. |
| `TST.ConcurrentCellMapArchive#5` | `may_modify_values_referenced_by_formulas` | Layout | Whether the update may alter values referenced by formulas. |
| `TST.ConcurrentCellMapArchive#6` | `affects_cell_borders` | Layout | Whether the update may affect cell borders. |
| `TST.ConcurrentCellMapArchive#7` | `skip_dirtying_ranges` | Layout | Whether range dirtying should be skipped. |
| `TST.ConcurrentCellMapArchive#8` | `should_reset_spill_formulas` | Layout | Whether spill formulas should be reset. |

### `TST.DoubleStyleMapArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.DoubleStyleMapArchive#1` | `capacity` | Layout | Allocated capacity of the cell-to-style map. |
| `TST.DoubleStyleMapArchive#2` | `count` | Layout | Number of occupied entries in the cell-to-style map. |
| `TST.DoubleStyleMapArchive#3` | `cell_map_entry` | Layout | Cell-to-style replacement entries. |

### `TST.DoubleStyleMapArchive.DoubleStyleMapEntryArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.DoubleStyleMapArchive.DoubleStyleMapEntryArchive#1` | `cell_id` | Layout | Cell identifier whose style changes. |
| `TST.DoubleStyleMapArchive.DoubleStyleMapEntryArchive#2` | `old_style` | Layout | Style reference before the change. |
| `TST.DoubleStyleMapArchive.DoubleStyleMapEntryArchive#3` | `new_style` | Layout | Style reference after the change. |

### `TST.ExpandedCellRange`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ExpandedCellRange#1` | `origin` | Layout | Origin coordinate of the range in expanded row/column space. |
| `TST.ExpandedCellRange#2` | `size` | Layout | Width and height of the range in expanded space. |

### `TST.ExpandedTableSize`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ExpandedTableSize#1` | `num_columns` | Layout | Number of columns in expanded coordinate space. |
| `TST.ExpandedTableSize#2` | `num_rows` | Layout | Number of rows in expanded coordinate space. |

### `TST.HierarchicalCellDiffMapArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.HierarchicalCellDiffMapArchive#1` | `num_row_rules` | Layout | Number of row grouping rules represented by the diff map. |
| `TST.HierarchicalCellDiffMapArchive#2` | `num_column_rules` | Layout | Number of column grouping rules represented by the diff map. |
| `TST.HierarchicalCellDiffMapArchive#3` | `row_header_uids` | Layout | UUIDs of row-header grouping rules. |
| `TST.HierarchicalCellDiffMapArchive#4` | `column_header_uids` | Layout | UUIDs of column-header grouping rules. |
| `TST.HierarchicalCellDiffMapArchive#5` | `aggregate_rule_uids` | Layout | UUIDs of aggregate rules. |
| `TST.HierarchicalCellDiffMapArchive#6` | `active_flattening_dimension` | Layout | Dimension currently flattened when storing the hierarchical map. |
| `TST.HierarchicalCellDiffMapArchive#7` | `row_value_uids` | Layout | UUIDs of row values in hierarchy order. |
| `TST.HierarchicalCellDiffMapArchive#8` | `row_level_preorder` | Layout | Preorder levels for row values. |
| `TST.HierarchicalCellDiffMapArchive#9` | `column_value_uids` | Layout | UUIDs of column values in hierarchy order. |
| `TST.HierarchicalCellDiffMapArchive#10` | `column_level_preorder` | Layout | Preorder levels for column values. |
| `TST.HierarchicalCellDiffMapArchive#11` | `cell_diff_storage` | Layout | Rows of cell-diff records keyed by column index sets. |
| `TST.HierarchicalCellDiffMapArchive#12` | `row_sizes` | Layout | Stored row sizes for the hierarchy. |
| `TST.HierarchicalCellDiffMapArchive#13` | `column_sizes` | Layout | Stored column sizes for the hierarchy. |

### `TST.HierarchicalCellDiffMapArchive.BoxedRow`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.HierarchicalCellDiffMapArchive.BoxedRow#1` | `column_index_set` | Layout | Set of column indexes covered by this boxed diff row. |
| `TST.HierarchicalCellDiffMapArchive.BoxedRow#2` | `cell_diff_list` | Layout | Cell-diff records for the covered columns. |

### `TST.MultiTableRemapperArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.MultiTableRemapperArchive#1` | `mapping_purpose` | Layout | Purpose code for the multi-table remapping operation. |
| `TST.MultiTableRemapperArchive#2` | `should_steal_references` | Layout | Whether references should be transferred from the source table. |
| `TST.MultiTableRemapperArchive#3` | `can_reuse_table_names` | Layout | Whether existing table names may be reused. |
| `TST.MultiTableRemapperArchive#4` | `owner_uid_mapper` | Layout | Owner UUID mappers used while remapping. |
| `TST.MultiTableRemapperArchive#5` | `backing_tables_for_charts` | Layout | UUID map of backing tables used by charts. |
| `TST.MultiTableRemapperArchive#6` | `cross_document_paste` | Layout | Whether the operation is a cross-document paste. |
| `TST.MultiTableRemapperArchive#7` | `nested_inner_mapper` | Layout | Whether this mapper handles a nested inner table. |

### `TST.StyleTableMapArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.StyleTableMapArchive#1` | `capacity` | Layout | Allocated capacity of the style-table map. |
| `TST.StyleTableMapArchive#2` | `count` | Layout | Number of occupied style-table entries. |
| `TST.StyleTableMapArchive#3` | `map_entry` | Layout | Style-table replacement entries. |

### `TST.StyleTableMapArchive.StyleTableMapEntryArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.StyleTableMapArchive.StyleTableMapEntryArchive#1` | `key` | Layout | Style-table key for this replacement entry. |
| `TST.StyleTableMapArchive.StyleTableMapEntryArchive#2` | `old_style` | Layout | Style reference before the change. |
| `TST.StyleTableMapArchive.StyleTableMapEntryArchive#3` | `new_style` | Layout | Style reference after the change. |

### `TST.UniqueIndexArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.UniqueIndexArchive#1` | `column_uid` | Layout | UUID of the indexed column. |
| `TST.UniqueIndexArchive#2` | `unique_entries` | Layout | Entries mapping distinct text values to matching row UUIDs. |

### `TST.UniqueIndexArchive.UniqueIndexEntryArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.UniqueIndexArchive.UniqueIndexEntryArchive#1` | `string_value` | Layout | Text value represented by this unique-index entry. |
| `TST.UniqueIndexArchive.UniqueIndexEntryArchive#2` | `row_uids` | Layout | Rows containing this text value. |

## Expression trees and editing tokens

Follow `TST.ExpressionNodeArchive#1` to referenced children. A
function node embeds that base and adds its index at tag 2. The optional
name at tag 3 preserves an unrecognized function. This tree is distinct
from the [ordered calculation nodes](formulas.md) in a formula list.

### `TST.ArgumentPlaceholderNodeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ArgumentPlaceholderNodeArchive#1` | `super` | Layout | Inherited expression-node payload. |
| `TST.ArgumentPlaceholderNodeArchive#2` | `functionIndex` | Layout | Formula-function registry index owning the placeholder. |
| `TST.ArgumentPlaceholderNodeArchive#3` | `argumentIndex` | Layout | Argument position represented by the placeholder. |
| `TST.ArgumentPlaceholderNodeArchive#4` | `mode` | Layout | Placeholder mode code. |

### `TST.ArrayNodeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ArrayNodeArchive#1` | `super` | Layout | Inherited expression-node payload. |
| `TST.ArrayNodeArchive#2` | `columns` | Layout | Number of columns in the array expression. |
| `TST.ArrayNodeArchive#3` | `rows` | Layout | Number of rows in the array expression. |

### `TST.BooleanNodeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.BooleanNodeArchive#1` | `super` | Layout | Inherited expression-node payload. |
| `TST.BooleanNodeArchive#2` | `value` | Layout | Boolean literal value. |

### `TST.CompletionTokenAttachmentArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CompletionTokenAttachmentArchive#1` | `super` | Layout | Inherited token-attachment payload. |
| `TST.CompletionTokenAttachmentArchive#2` | `completionText` | Layout | Completion text supplied by the editor. |
| `TST.CompletionTokenAttachmentArchive#3` | `caretPosition` | Layout | Caret position within the completion text or source. |
| `TST.CompletionTokenAttachmentArchive#4` | `prefixStart` | Layout | Start position of the prefix being completed. |

### `TST.DateNodeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.DateNodeArchive#1` | `super` | Layout | Inherited expression-node payload. |
| `TST.DateNodeArchive#2` | `value` | Layout | Date literal text. |
| `TST.DateNodeArchive#3` | `format` | Layout | Optional format text for the date literal. |

### `TST.DurationNodeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.DurationNodeArchive#1` | `super` | Layout | Inherited expression-node payload. |
| `TST.DurationNodeArchive#2` | `timeinterval` | Layout | Duration interval value. |
| `TST.DurationNodeArchive#3` | `smallest` | Layout | Smallest displayed duration unit. |
| `TST.DurationNodeArchive#4` | `largest` | Layout | Largest displayed duration unit. |
| `TST.DurationNodeArchive#5` | `style` | Layout | Duration style code. |

### `TST.EmptyExpressionNodeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.EmptyExpressionNodeArchive#1` | `super` | Layout | Inherited expression-node payload for an empty expression. |

### `TST.ExpressionNodeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ExpressionNodeArchive#1` | `children` | Layout | References to child expression nodes in syntax order. |
| `TST.ExpressionNodeArchive#2` | `first_index` | Layout | First token/index covered by this expression node. |
| `TST.ExpressionNodeArchive#3` | `last_index` | Layout | Last token/index covered by this expression node. |

### `TST.FormulaEqualsTokenAttachmentArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.FormulaEqualsTokenAttachmentArchive#1` | `super` | Layout | Inherited graphical-attachment payload for a formula-equals token. |

### `TST.FormulaRewriteSpecArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.FormulaRewriteSpecArchive#1` | `rewrite_type` | Layout | Formula-rewrite operation code. |
| `TST.FormulaRewriteSpecArchive#2` | `table_uid` | Layout | Stable UUID of the affected table. |
| `TST.FormulaRewriteSpecArchive#3` | `cond_style_owner_uid` | Layout | Stable UUID of the conditional-style owner involved in the rewrite. |
| `TST.FormulaRewriteSpecArchive#4` | `group_by_uid` | Layout | Stable UUID of the group-by object involved in the rewrite. |
| `TST.FormulaRewriteSpecArchive#5` | `is_inverse` | Layout | Whether the rewrite is inverse to the normal transformation. |
| `TST.FormulaRewriteSpecArchive#6` | `column_or_row_uuids_info` | Layout | Column/row UUID mapping information for the rewrite. |
| `TST.FormulaRewriteSpecArchive#7` | `aux_column_or_row_uuids_info` | Layout | Auxiliary column/row UUID mapping information. |
| `TST.FormulaRewriteSpecArchive#8` | `region_moved_info` | Layout | Information about a moved region. |
| `TST.FormulaRewriteSpecArchive#9` | `region_info` | Layout | Information about the affected region. |
| `TST.FormulaRewriteSpecArchive#10` | `rewrite_table_id_info` | Layout | Information for rewriting table-identity references. |
| `TST.FormulaRewriteSpecArchive#11` | `transposed_table_info` | Layout | Information for a table transposition. |
| `TST.FormulaRewriteSpecArchive#12` | `merge_origin_moved_info` | Layout | Information about a moved merge origin. |
| `TST.FormulaRewriteSpecArchive#13` | `merge_source` | Layout | Description of the merge source. |
| `TST.FormulaRewriteSpecArchive#14` | `group_node_info` | Layout | Group-node UUID rewrite information. |
| `TST.FormulaRewriteSpecArchive#15` | `groupby_change` | Layout | Group-by change information. |

### `TST.FunctionEndNodeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.FunctionEndNodeArchive#1` | `super` | Layout | Inherited expression-node payload marking a function end. |

### `TST.FunctionNodeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.FunctionNodeArchive#1` | `super` | Layout | Inherited expression-node payload. |
| `TST.FunctionNodeArchive#2` | `functionIndex` | Layout | Formula-function registry index. |
| `TST.FunctionNodeArchive#3` | `invalidFunctionName` | Layout | Original function name when the registry index is invalid or unknown. |

### `TST.IdentifierNodeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.IdentifierNodeArchive#1` | `super` | Layout | Inherited expression-node payload. |
| `TST.IdentifierNodeArchive#2` | `identifier` | Layout | Textual identifier spelling, when present. |
| `TST.IdentifierNodeArchive#3` | `symbol` | Layout | Numeric symbol identifier, when present. |

### `TST.ListNodeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ListNodeArchive#1` | `super` | Layout | Inherited expression-node payload for a list expression. |

### `TST.NumberNodeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.NumberNodeArchive#1` | `super` | Layout | Inherited expression-node payload. |
| `TST.NumberNodeArchive#2` | `number` | Layout | Floating-point numeric literal when representable as binary64. |
| `TST.NumberNodeArchive#3` | `decimal_low` | Layout | Low 64-bit portion of a decimal numeric literal. |
| `TST.NumberNodeArchive#4` | `decimal_high` | Layout | High 64-bit portion of a decimal numeric literal. |

### `TST.OperatorNodeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.OperatorNodeArchive#1` | `super` | Layout | Inherited expression-node payload. |
| `TST.OperatorNodeArchive#2` | `operatorChar` | Layout | Character/code identifying the operator. |

### `TST.PostfixOperatorNodeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.PostfixOperatorNodeArchive#1` | `super` | Layout | Inherited operator-node payload for a postfix operator. |

### `TST.PrefixOperatorNodeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.PrefixOperatorNodeArchive#1` | `super` | Layout | Inherited operator-node payload for a prefix operator. |

### `TST.ReferenceNodeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ReferenceNodeArchive#1` | `super` | Layout | Inherited expression-node payload. |
| `TST.ReferenceNodeArchive#2` | `rangeReference` | Layout | Legacy/range reference payload. |
| `TST.ReferenceNodeArchive#3` | `preserve_flags` | Layout | Reference-preservation flags controlling row/column behavior. Numeric meanings are not fully identified here. |
| `TST.ReferenceNodeArchive#4` | `hostTableID` | Layout | Legacy host-table identifier text. |
| `TST.ReferenceNodeArchive#5` | `table_uid` | Layout | Stable UUID of the referenced table. |
| `TST.ReferenceNodeArchive#6` | `range_top_left` | Layout | Stable coordinate of the referenced range's top-left cell. |
| `TST.ReferenceNodeArchive#7` | `range_bottom_right` | Layout | Stable coordinate of the referenced range's bottom-right cell. |
| `TST.ReferenceNodeArchive#8` | `category_ref` | Layout | Category/pivot reference payload. |
| `TST.ReferenceNodeArchive#9` | `uid_range_rect` | Layout | Stable UUID rectangle for the referenced range. |
| `TST.ReferenceNodeArchive#10` | `host_cell_ref` | Layout | Host cell reference for the formula containing this reference. |
| `TST.ReferenceNodeArchive#11` | `spill_range_op_suffix` | Layout | Whether the reference carries a spill-range operator suffix. |

### `TST.SpillOriginRefNodeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.SpillOriginRefNodeArchive#1` | `super` | Layout | Inherited expression-node payload. |
| `TST.SpillOriginRefNodeArchive#2` | `spill_origin_coord` | Layout | Origin coordinate of the spill-producing cell. |

### `TST.StringNodeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.StringNodeArchive#1` | `super` | Layout | Inherited expression-node payload. |
| `TST.StringNodeArchive#2` | `value` | Layout | String literal value. |

### `TST.TokenAttachmentArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TokenAttachmentArchive#1` | `super` | Layout | Inherited graphical-attachment payload. |
| `TST.TokenAttachmentArchive#2` | `expressionNode` | Layout | Reference to the expression node represented by the attachment. |

### `TST.VariableNodeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.VariableNodeArchive#1` | `super` | Layout | Inherited expression-node payload. |
| `TST.VariableNodeArchive#2` | `identifier` | Layout | Variable identifier spelling, when present. |
| `TST.VariableNodeArchive#3` | `symbol` | Layout | Numeric symbol for the variable. |

## Selections and cursor positions

Selection objects can use both positional and stable identifiers.
For example, `TST.SelectionArchive#5` holds an anchor cell while
`TST.SelectionArchive#12` identifies that anchor by UUID. Preserve
the cursor and anchor independently, including in a single rectangle.

### `TST.AutofillSelectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.AutofillSelectionArchive#1` | `source_cell_range` | Layout | Source range used for autofill. |
| `TST.AutofillSelectionArchive#2` | `target_cell_range` | Layout | Target range to receive the autofill. |

### `TST.CollaboratorTableCursorSubselectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CollaboratorTableCursorSubselectionArchive#1` | `cell_uid_list` | Layout | Stable cell-UID region of the collaborator's cursor selection. |
| `TST.CollaboratorTableCursorSubselectionArchive#3` | `selection_type` | Layout | Kind of collaborator selection. |
| `TST.CollaboratorTableCursorSubselectionArchive#4` | `row_column_uid_list` | Layout | Stable UUIDs for selected rows or columns. |

### `TST.ControlCellSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ControlCellSelectionTransformerArchive#1` | `super` | Layout | Inherited table-subselection transformer payload. |
| `TST.ControlCellSelectionTransformerArchive#2` | `cell_uids` | Layout | Stable cell UUID list for selected control cells. |
| `TST.ControlCellSelectionTransformerArchive#3` | `origin_cell_uid` | Layout | Origin cell in stable UUID coordinates. |
| `TST.ControlCellSelectionTransformerArchive#4` | `origin_cell_id` | Layout | Origin cell in coordinate space. |

### `TST.DeathhawkRdar39989167CellSelectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.DeathhawkRdar39989167CellSelectionArchive#1` | `table_info` | Layout | Reference to the table containing the selection. |
| `TST.DeathhawkRdar39989167CellSelectionArchive#2` | `selection_type` | Layout | Kind of cell selection. |
| `TST.DeathhawkRdar39989167CellSelectionArchive#3` | `cell_uid_region` | Layout | Selected region in stable row/column UUID space. |
| `TST.DeathhawkRdar39989167CellSelectionArchive#4` | `base_uid_region` | Layout | Base region from which the selection was extended. |
| `TST.DeathhawkRdar39989167CellSelectionArchive#5` | `anchor_cell_uid` | Layout | Anchor cell in stable UUID coordinates. |
| `TST.DeathhawkRdar39989167CellSelectionArchive#6` | `cursor_cell_uid` | Layout | Cursor cell in stable UUID coordinates. |

### `TST.FormulaSelectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.FormulaSelectionArchive#1` | `super` | Layout | Inherited text-selection payload. |
| `TST.FormulaSelectionArchive#2` | `activeTokenCharIndex` | Layout | Active token character index in the formula editor. |

### `TST.IdempotentSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.IdempotentSelectionTransformerArchive#1` | `archived_selection` | Layout | Reference to the archived selection represented by the transformer. |

### `TST.RegionSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.RegionSelectionTransformerArchive#1` | `super` | Layout | Inherited table-subselection transformer payload. |
| `TST.RegionSelectionTransformerArchive#2` | `cell_uids` | Layout | Stable cell UUID list for the selected region. |
| `TST.RegionSelectionTransformerArchive#3` | `origin_cell_uid` | Layout | Origin cell in stable UUID coordinates. |
| `TST.RegionSelectionTransformerArchive#4` | `anchor_cell_uid` | Layout | Anchor cell in stable UUID coordinates. |
| `TST.RegionSelectionTransformerArchive#5` | `cursor_cell_uid` | Layout | Cursor cell in stable UUID coordinates. |

### `TST.RowColumnSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.RowColumnSelectionTransformerArchive#1` | `super` | Layout | Inherited table-subselection transformer payload. |
| `TST.RowColumnSelectionTransformerArchive#2` | `selection_type` | Layout | Kind of row/column selection. |
| `TST.RowColumnSelectionTransformerArchive#3` | `row_col_uids` | Layout | Stable UUIDs of selected rows or columns. |

### `TST.StockCellSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.StockCellSelectionTransformerArchive#1` | `super` | Layout | Inherited table-subselection transformer payload. |
| `TST.StockCellSelectionTransformerArchive#2` | `cell_uids` | Layout | Stable cell UUID list for selected stock cells. |
| `TST.StockCellSelectionTransformerArchive#3` | `origin_cell_uid` | Layout | Origin cell in stable UUID coordinates. |
| `TST.StockCellSelectionTransformerArchive#4` | `origin_cell_id` | Layout | Origin cell in coordinate space. |

### `TST.StrokeSelectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.StrokeSelectionArchive#1` | `mask` | Layout | Selection mask identifying selected stroke edges. Individual bit meanings are unresolved. |

### `TST.StrokeSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.StrokeSelectionTransformerArchive#1` | `super` | Layout | Inherited table-subselection transformer payload. |
| `TST.StrokeSelectionTransformerArchive#2` | `archived_selection` | Layout | Reference to the archived stroke selection. |

### `TST.TableNameSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TableNameSelectionTransformerArchive#1` | `super` | Layout | Inherited table-subselection transformer payload. |

### `TST.TableSelection`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TableSelection#1` | `cellRange` | Layout | Primary selected cell range. |
| `TST.TableSelection#2` | `extendedCellRange` | Layout | Extended range used while a selection is being extended. |
| `TST.TableSelection#3` | `extendedCellRangeValid` | Layout | Whether the extended range is valid. |
| `TST.TableSelection#4` | `selection_type` | Layout | Kind of table selection, such as row, column, region, or no selection. |

### `TST.TableSubSelectionTransformerBaseArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TableSubSelectionTransformerBaseArchive#1` | `table_info_id_path` | Layout | UUID path identifying the containing table-info object. |

### `TST.WPSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.WPSelectionTransformerArchive#1` | `super` | Layout | Inherited table-subselection transformer payload. |
| `TST.WPSelectionTransformerArchive#2` | `archived_selection` | Layout | Reference to the archived selection represented by the transformer. |
| `TST.WPSelectionTransformerArchive#3` | `origin_cell_uid` | Layout | Origin cell in stable UUID coordinates. |

## Groups, filters and sorting

### `TST.CategoryInfoArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CategoryInfoArchive#1` | `super` | Layout | Inherited drawable/table-info payload. |
| `TST.CategoryInfoArchive#2` | `tableModel` | Layout | Reference to the table model represented by this category object. |

### `TST.ExpandCollapseStateArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ExpandCollapseStateArchive#1` | `uids_collapsed` | Layout | UUIDs of rows or columns currently collapsed. |
| `TST.ExpandCollapseStateArchive#2` | `uids_expanded` | Layout | UUIDs of rows or columns currently expanded. |
| `TST.ExpandCollapseStateArchive#3` | `dimension` | Layout | Axis to which the expand/collapse state applies. |

### `TST.FilterRuleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.FilterRuleArchive#1` | `predicate` | Layout | Current predicate used by the filter. |

### `TST.FilterRulePrePivotArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.FilterRulePrePivotArchive#1` | `predicate` | Layout | Compatibility predicate evaluated before pivot processing. |
| `TST.FilterRulePrePivotArchive#2` | `disabled` | Layout | Whether this filter rule is disabled. |

### `TST.SummaryModelGroupByChangeStateArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.SummaryModelGroupByChangeStateArchive#1` | `cell_map` | Layout | Reference to the cell map affected by the group-by change. |
| `TST.SummaryModelGroupByChangeStateArchive#2` | `summary_row_height_list` | Layout | Summary-row heights after the group-by change. |
| `TST.SummaryModelGroupByChangeStateArchive#3` | `label_row_height_list` | Layout | Summary label-row heights after the group-by change. |
| `TST.SummaryModelGroupByChangeStateArchive#4` | `label_row_visibility_list` | Layout | Visibility values for summary label rows after the change. |

### `TST.TableGroupSortOrderUIDArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TableGroupSortOrderUIDArchive#1` | `group_sort_rules` | Layout | Grouping sort rules in saved order. |

### `TST.TableGroupSortOrderUIDArchive.GroupSortRuleUIDArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TableGroupSortOrderUIDArchive.GroupSortRuleUIDArchive#1` | `grouping_column_uid` | Layout | UUID of the column used to form groups. |
| `TST.TableGroupSortOrderUIDArchive.GroupSortRuleUIDArchive#2` | `column_uid` | Layout | UUID of the column sorted within the groups. |
| `TST.TableGroupSortOrderUIDArchive.GroupSortRuleUIDArchive#3` | `direction` | Layout | Ascending or descending direction for this grouping rule. |

### `TST.TableSortOrderUIDArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TableSortOrderUIDArchive#1` | `type` | Layout | Scope of the UID-based sort, such as the entire table or a row range. |
| `TST.TableSortOrderUIDArchive#2` | `rules` | Layout | UID-based sort rules in precedence order. |

### `TST.TableSortOrderUIDArchive.SortRuleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TableSortOrderUIDArchive.SortRuleArchive#1` | `column_uid` | Layout | UUID of the column used by this sort rule. |
| `TST.TableSortOrderUIDArchive.SortRuleArchive#2` | `direction` | Layout | Ascending or descending direction for this rule. |

## Styles, strokes and annotations

### `TST.Deprecated_StrokePresetDataArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.Deprecated_StrokePresetDataArchive#1` | `deprecated_vertical_stroke` | Layout | Deprecated vertical stroke in this preset. |
| `TST.Deprecated_StrokePresetDataArchive#2` | `deprecated_horizontal_stroke` | Layout | Deprecated horizontal stroke in this preset. |
| `TST.Deprecated_StrokePresetDataArchive#3` | `deprecated_exterior_stroke` | Layout | Deprecated exterior/perimeter stroke in this preset. |
| `TST.Deprecated_StrokePresetDataArchive#5` | `deprecated_visible_mask` | Layout | Deprecated visibility mask. Individual bits are not identified here. |

### `TST.Deprecated_TableStrokeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.Deprecated_TableStrokeArchive#1` | `stroke` | Layout | Deprecated stroke payload for one table edge. |
| `TST.Deprecated_TableStrokeArchive#2` | `background` | Layout | Deprecated background-stroke flag. |
| `TST.Deprecated_TableStrokeArchive#3` | `opacity` | Layout | Deprecated stroke opacity. |
| `TST.Deprecated_TableStrokeArchive#4` | `empty` | Layout | Deprecated empty-stroke marker. |

### `TST.PencilAnnotationArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.PencilAnnotationArchive#1` | `table_info` | Layout | Reference to the table associated with pencil annotations. |
| `TST.PencilAnnotationArchive#2` | `pencil_annotation_storage` | Layout | Reference to stored pencil-annotation data. |

### `TST.PencilAnnotationOwnerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.PencilAnnotationOwnerArchive#3` | `annotations` | Layout | References to pencil-annotation objects owned by this table. |

### `TST.StrokeLayerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.StrokeLayerArchive#1` | `row_column_index` | Layout | Row or column index to which this stroke layer belongs. |
| `TST.StrokeLayerArchive#2` | `stroke_runs` | Layout | Contiguous stroke runs in this layer. |

### `TST.StrokeLayerArchive.StrokeRunArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.StrokeLayerArchive.StrokeRunArchive#1` | `origin` | Layout | Start position of this contiguous stroke run. |
| `TST.StrokeLayerArchive.StrokeRunArchive#2` | `length` | Layout | Number of positions covered by the run. |
| `TST.StrokeLayerArchive.StrokeRunArchive#3` | `stroke` | Layout | Stroke applied to the run. |
| `TST.StrokeLayerArchive.StrokeRunArchive#4` | `order` | Layout | Draw-order value for the run. |

### `TST.StrokePresetListArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.StrokePresetListArchive#2` | `deprecated_preset` | Layout | Repeated legacy stroke-preset records retained for compatibility. |

### `TST.TableStrokePresetArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TableStrokePresetArchive#1` | `index` | Layout | Index of the referenced table-stroke preset. |

### `TST.TableStylePropertiesArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TableStylePropertiesArchive#4` | `deprecated_header_row_separator_stroke` | Layout | Deprecated header row separator stroke. |
| `TST.TableStylePropertiesArchive#5` | `deprecated_header_row_border_stroke` | Layout | Deprecated header row border stroke. |
| `TST.TableStylePropertiesArchive#7` | `deprecated_header_column_border_stroke` | Layout | Deprecated header column border stroke. |
| `TST.TableStylePropertiesArchive#8` | `deprecated_header_column_separator_stroke` | Layout | Deprecated header column separator stroke. |
| `TST.TableStylePropertiesArchive#10` | `deprecated_footer_row_separator_stroke` | Layout | Deprecated footer row separator stroke. |
| `TST.TableStylePropertiesArchive#11` | `deprecated_footer_row_border_stroke` | Layout | Deprecated footer row border stroke. |
| `TST.TableStylePropertiesArchive#12` | `deprecated_table_body_horizontal_border_stroke` | Layout | Deprecated table body horizontal border stroke. |
| `TST.TableStylePropertiesArchive#23` | `deprecated_header_row_horizontal_stroke` | Layout | Deprecated header row horizontal stroke. |
| `TST.TableStylePropertiesArchive#24` | `deprecated_header_row_vertical_stroke` | Layout | Deprecated header row vertical stroke. |
| `TST.TableStylePropertiesArchive#25` | `deprecated_header_column_horizontal_stroke` | Layout | Deprecated header column horizontal stroke. |
| `TST.TableStylePropertiesArchive#26` | `deprecated_header_column_vertical_stroke` | Layout | Deprecated header column vertical stroke. |
| `TST.TableStylePropertiesArchive#27` | `deprecated_footer_row_horizontal_stroke` | Layout | Deprecated footer row horizontal stroke. |
| `TST.TableStylePropertiesArchive#28` | `deprecated_footer_row_vertical_stroke` | Layout | Deprecated footer row vertical stroke. |
| `TST.TableStylePropertiesArchive#29` | `deprecated_table_body_vertical_border_stroke` | Layout | Deprecated table body vertical border stroke. |
| `TST.TableStylePropertiesArchive#30` | `deprecated_table_body_horizontal_stroke` | Layout | Deprecated table body horizontal stroke. |
| `TST.TableStylePropertiesArchive#31` | `deprecated_table_body_vertical_stroke` | Layout | Deprecated table body vertical stroke. |
| `TST.TableStylePropertiesArchive#39` | `table_header_border_visible` | Layout | Whether the table header border is visible. |
| `TST.TableStylePropertiesArchive#40` | `OBSOLETE_master_font_size` | Layout | Obsolete table master font-size value. |

### `TST.ThemePresetsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ThemePresetsArchive#2` | `table_cell_stroke_presets` | Layout | References to table-cell stroke presets supplied by the theme. |

### `TST.WPTableInfoArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.WPTableInfoArchive#1` | `super` | Layout | Inherited table-info payload for a word-processing table. |
| `TST.WPTableInfoArchive#2` | `storage` | Layout | Optional table storage reference. |
