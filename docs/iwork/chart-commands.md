# Chart editing, selection and materials

Start at the [chart drawable](charts.md). A chart operation can identify
the chart by reference or UUID path. For
`TSCH.CommandSetGridValueArchive` the embedded chart command is at
tag 1, the row at 2 and the column at 3. Tags 4 and 5 are the previous
and new binary64 values. This command describes a numeric change. Look
at the underlying typed grid to distinguish a date or duration from an
ordinary number.

## Grid, axes and series

### `TSCH.ChartAxisReferenceLineSparseNonStylesArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartAxisReferenceLineSparseNonStylesArchive#1` | `axis_id` | Layout | Axis whose sparse reference-line settings follow. |
| `TSCH.ChartAxisReferenceLineSparseNonStylesArchive#2` | `reference_line_non_style_items` | Layout | Reference-line settings and UUIDs for this axis. |

### `TSCH.ChartCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartCommandArchive#1` | `super` | Layout | Base command payload from the common command archive. |
| `TSCH.ChartCommandArchive#2` | `chart_info` | Layout | Chart-info reference targeted by the command. |
| `TSCH.ChartCommandArchive#3` | `original_dirty_state` | Layout | Chart dirty flag before the command ran. |
| `TSCH.ChartCommandArchive#4` | `chart_info_id_path` | Layout | UUID path used to resolve the chart-info object. |
| `TSCH.ChartCommandArchive#5` | `is_for_forward_undo_redo` | Layout | Whether this command is being applied in forward undo/redo direction. |

### `TSCH.ChartGarlicLabelFormatUpgrade`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartGarlicLabelFormatUpgrade#1` | `value_prefix` | Layout | Legacy prefix for value-axis labels. |
| `TSCH.ChartGarlicLabelFormatUpgrade#2` | `value_suffix` | Layout | Legacy suffix for value-axis labels. |
| `TSCH.ChartGarlicLabelFormatUpgrade#3` | `value_use_separator` | Layout | Whether legacy value-axis labels use a digit separator. |
| `TSCH.ChartGarlicLabelFormatUpgrade#4` | `horizontal_prefix` | Layout | Legacy prefix for horizontal-axis labels. |
| `TSCH.ChartGarlicLabelFormatUpgrade#5` | `horizontal_suffix` | Layout | Legacy suffix for horizontal-axis labels. |
| `TSCH.ChartGarlicLabelFormatUpgrade#6` | `horizontal_use_separator` | Layout | Whether legacy horizontal-axis labels use a digit separator. |

### `TSCH.ChartGarlicMinMaxUpgrade`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartGarlicMinMaxUpgrade#1` | `horizontal_min` | Layout | Legacy lower bound for the horizontal axis. |
| `TSCH.ChartGarlicMinMaxUpgrade#2` | `horizontal_max` | Layout | Legacy upper bound for the horizontal axis. |
| `TSCH.ChartGarlicMinMaxUpgrade#3` | `value_min` | Layout | Legacy lower bound for the value axis. |
| `TSCH.ChartGarlicMinMaxUpgrade#4` | `value_max` | Layout | Legacy upper bound for the value axis. |

### `TSCH.CommandAddGridColumnsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandAddGridColumnsArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandAddGridColumnsArchive#2` | `column_id` | Layout | UUID of the single column added by the command. |
| `TSCH.CommandAddGridColumnsArchive#3` | `column_id_list` | Layout | UUIDs of all columns added by the command. |
| `TSCH.CommandAddGridColumnsArchive#4` | `column_name_list` | Layout | Names of the columns added by the command. |
| `TSCH.CommandAddGridColumnsArchive#5` | `undo_deletion_start_id` | Layout | Start UUID of the deletion range restored by undo. |
| `TSCH.CommandAddGridColumnsArchive#6` | `undo_deletion_end_id` | Layout | End UUID of the deletion range restored by undo. |

### `TSCH.CommandAddGridRowsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandAddGridRowsArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandAddGridRowsArchive#2` | `row_id` | Layout | UUID of the single row added by the command. |
| `TSCH.CommandAddGridRowsArchive#3` | `row_id_list` | Layout | UUIDs of all rows added by the command. |
| `TSCH.CommandAddGridRowsArchive#4` | `row_name_list` | Layout | Names of the rows added by the command. |
| `TSCH.CommandAddGridRowsArchive#5` | `undo_deletion_start_id` | Layout | Start UUID of the deletion range restored by undo. |
| `TSCH.CommandAddGridRowsArchive#6` | `undo_deletion_end_id` | Layout | End UUID of the deletion range restored by undo. |

### `TSCH.CommandAddReferenceLineArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandAddReferenceLineArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandAddReferenceLineArchive#2` | `axis_id` | Layout | Axis receiving the new reference line. |
| `TSCH.CommandAddReferenceLineArchive#3` | `uuid` | Layout | UUID assigned to the new reference line. |
| `TSCH.CommandAddReferenceLineArchive#4` | `non_style` | Layout | Non-style settings object for the new reference line. |
| `TSCH.CommandAddReferenceLineArchive#5` | `style` | Layout | Style object for the new reference line. |
| `TSCH.CommandAddReferenceLineArchive#6` | `paragraph_styles` | Layout | Paragraph styles used by the new reference line. |
| `TSCH.CommandAddReferenceLineArchive#7` | `rollback_commands` | Layout | Commands retained to roll back the addition. |

### `TSCH.CommandChartApplyTheme`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandChartApplyTheme#1` | `super` | Layout | Base theme-child command payload. |
| `TSCH.CommandChartApplyTheme#2` | `info` | Layout | Chart-info reference receiving the theme. |
| `TSCH.CommandChartApplyTheme#3` | `swap_command` | Layout | Optional style-swap command created by the theme application. |
| `TSCH.CommandChartApplyTheme#4` | `preset` | Layout | Preset reference selected by the theme application. |

### `TSCH.CommandCleanupGeometryArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandCleanupGeometryArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandCleanupGeometryArchive#2` | `info_geometry_command` | Layout | Geometry command reference used during cleanup. |
| `TSCH.CommandCleanupGeometryArchive#3` | `anchor_attachment_command` | Layout | Anchor-attachment command reference used during cleanup. |
| `TSCH.CommandCleanupGeometryArchive#4` | `original_legend_rect` | Layout | Legend rectangle before geometry cleanup. |

### `TSCH.CommandDeleteGridColumnsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandDeleteGridColumnsArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandDeleteGridColumnsArchive#2` | `start_column_id` | Layout | UUID of the first deleted column. |
| `TSCH.CommandDeleteGridColumnsArchive#3` | `end_column_id` | Layout | UUID of the last deleted column. |
| `TSCH.CommandDeleteGridColumnsArchive#4` | `cut_names` | Layout | Names captured for the deleted columns. |
| `TSCH.CommandDeleteGridColumnsArchive#5` | `cut_values` | Layout | Grid values captured for the deleted-column operation. |
| `TSCH.CommandDeleteGridColumnsArchive#6` | `undo_discards_values` | Layout | Whether undo discards the captured values. |
| `TSCH.CommandDeleteGridColumnsArchive#7` | `undo_column_insertion_id` | Layout | Column-insertion UUID used while undoing the deletion. |
| `TSCH.CommandDeleteGridColumnsArchive#8` | `undo_row_insertion_id` | Layout | Row-insertion UUID used while undoing the deletion. |
| `TSCH.CommandDeleteGridColumnsArchive#9` | `undo_column_id_list` | Layout | Column UUIDs restored while undoing the deletion. |
| `TSCH.CommandDeleteGridColumnsArchive#11` | `cut_row_names` | Layout | Row names captured with the deleted-column operation. |
| `TSCH.CommandDeleteGridColumnsArchive#12` | `undo_row_id_list` | Layout | Row UUIDs restored while undoing the deletion. |

### `TSCH.CommandDeleteGridRowsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandDeleteGridRowsArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandDeleteGridRowsArchive#2` | `start_row_id` | Layout | UUID of the first deleted row. |
| `TSCH.CommandDeleteGridRowsArchive#3` | `end_row_id` | Layout | UUID of the last deleted row. |
| `TSCH.CommandDeleteGridRowsArchive#4` | `cut_row_names` | Layout | Names captured for the deleted rows. |
| `TSCH.CommandDeleteGridRowsArchive#5` | `cut_values` | Layout | Grid values captured for the deleted rows. |
| `TSCH.CommandDeleteGridRowsArchive#6` | `undo_discards_values` | Layout | Whether undo discards the captured values. |
| `TSCH.CommandDeleteGridRowsArchive#7` | `undo_column_insertion_id` | Layout | Column-insertion UUID used while undoing the deletion. |
| `TSCH.CommandDeleteGridRowsArchive#8` | `undo_row_insertion_id` | Layout | Row-insertion UUID used while undoing the deletion. |
| `TSCH.CommandDeleteGridRowsArchive#9` | `undo_row_id_list` | Layout | Row UUIDs restored while undoing the deletion. |
| `TSCH.CommandDeleteGridRowsArchive#11` | `cut_column_names` | Layout | Column names captured with the deleted-row operation. |
| `TSCH.CommandDeleteGridRowsArchive#12` | `undo_column_id_list` | Layout | Column UUIDs restored while undoing the deletion. |

### `TSCH.CommandDeleteReferenceLineArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandDeleteReferenceLineArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandDeleteReferenceLineArchive#2` | `axis_id` | Layout | Axis from which the reference line is deleted. |
| `TSCH.CommandDeleteReferenceLineArchive#3` | `uuid` | Layout | UUID of the deleted reference line. |
| `TSCH.CommandDeleteReferenceLineArchive#4` | `non_style` | Layout | Non-style settings object retained for undo. |
| `TSCH.CommandDeleteReferenceLineArchive#5` | `style` | Layout | Style object retained for undo. |
| `TSCH.CommandDeleteReferenceLineArchive#6` | `paragraph_styles` | Layout | Paragraph styles retained for undo. |
| `TSCH.CommandDeleteReferenceLineArchive#7` | `style_swap_command` | Layout | Style-swap command associated with the deletion. |

### `TSCH.CommandInduced3DChartGeometry`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandInduced3DChartGeometry#1` | `super` | Layout | Base command payload for 3-D geometry induced by another edit. |

### `TSCH.CommandInducedReplaceChartGrid`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandInducedReplaceChartGrid#1` | `super` | Layout | Base command payload for a grid replacement induced by another edit. |

### `TSCH.CommandInvalidateWPCaches`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandInvalidateWPCaches#1` | `super` | Layout | Base command payload for invalidating the associated caches. |

### `TSCH.CommandMoveGridColumnsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandMoveGridColumnsArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandMoveGridColumnsArchive#2` | `start_column_id` | Layout | UUID of the first column in the moved range. |
| `TSCH.CommandMoveGridColumnsArchive#3` | `end_column_id` | Layout | UUID of the last column in the moved range. |
| `TSCH.CommandMoveGridColumnsArchive#4` | `after_column_id` | Layout | Column UUID after which the range is inserted. |
| `TSCH.CommandMoveGridColumnsArchive#5` | `undo_after_column_id` | Layout | Undo destination anchor column UUID. |

### `TSCH.CommandMoveGridRowsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandMoveGridRowsArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandMoveGridRowsArchive#2` | `start_row_id` | Layout | UUID of the first row in the moved range. |
| `TSCH.CommandMoveGridRowsArchive#3` | `end_row_id` | Layout | UUID of the last row in the moved range. |
| `TSCH.CommandMoveGridRowsArchive#4` | `after_row_id` | Layout | Row UUID after which the range is inserted. |
| `TSCH.CommandMoveGridRowsArchive#5` | `undo_after_row_id` | Layout | Undo destination anchor row UUID. |

### `TSCH.CommandMutatePropertiesArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandMutatePropertiesArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandMutatePropertiesArchive#2` | `rollback_cmd` | Layout | Reference to the command that restores the prior properties. |
| `TSCH.CommandMutatePropertiesArchive#3` | `generic_property_delta_maps` | Layout | Forward property deltas applied by the command. |
| `TSCH.CommandMutatePropertiesArchive#4` | `paragraph_style_delta_maps` | Layout | Paragraph-style deltas applied by the command. |
| `TSCH.CommandMutatePropertiesArchive#5` | `initiatedOnWeb` | Layout | Whether the mutation was initiated in the web editor. |

### `TSCH.CommandMutatePropertiesArchive.GenericPropertyDeltaMap`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandMutatePropertiesArchive.GenericPropertyDeltaMap#1` | `style_owner_path` | Layout | Style-owner path targeted by these property deltas. |
| `TSCH.CommandMutatePropertiesArchive.GenericPropertyDeltaMap#2` | `forward_map` | Layout | Property values written by the forward operation. |
| `TSCH.CommandMutatePropertiesArchive.GenericPropertyDeltaMap#3` | `reverse_map` | Layout | Property values restored by the reverse operation. |

### `TSCH.CommandMutatePropertiesArchive.GenericPropertyDeltaMap.GenericMapUnion`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandMutatePropertiesArchive.GenericPropertyDeltaMap.GenericMapUnion#2` | `chart_map` | Layout | Forward or reverse chart-property map. |
| `TSCH.CommandMutatePropertiesArchive.GenericPropertyDeltaMap.GenericMapUnion#3` | `legend_map` | Layout | Forward or reverse legend-property map. |
| `TSCH.CommandMutatePropertiesArchive.GenericPropertyDeltaMap.GenericMapUnion#4` | `axis_map` | Layout | Forward or reverse axis-property map. |
| `TSCH.CommandMutatePropertiesArchive.GenericPropertyDeltaMap.GenericMapUnion#5` | `series_map` | Layout | Forward or reverse series-property map. |
| `TSCH.CommandMutatePropertiesArchive.GenericPropertyDeltaMap.GenericMapUnion#6` | `reference_line_map` | Layout | Forward or reverse reference-line property map. |

### `TSCH.CommandReplaceCustomFormatArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandReplaceCustomFormatArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandReplaceCustomFormatArchive#2` | `rollback_cmd` | Layout | Reference to the command that restores the prior custom format. |
| `TSCH.CommandReplaceCustomFormatArchive#3` | `old_format_object` | Layout | Format object before replacement. |
| `TSCH.CommandReplaceCustomFormatArchive#4` | `new_format_object` | Layout | Format object after replacement. |
| `TSCH.CommandReplaceCustomFormatArchive#5` | `forward_mutations` | Layout | Format mutations applied in the forward direction. |
| `TSCH.CommandReplaceCustomFormatArchive#6` | `reverse_mutations` | Layout | Format mutations applied in the reverse direction. |

### `TSCH.CommandReplaceCustomFormatArchive.FormatObjectMutation`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandReplaceCustomFormatArchive.FormatObjectMutation#1` | `style_owner_type` | Layout | Kind of chart style owner receiving the format object. |
| `TSCH.CommandReplaceCustomFormatArchive.FormatObjectMutation#2` | `style_owner_index` | Layout | Index of that style owner when the owner is a collection. |
| `TSCH.CommandReplaceCustomFormatArchive.FormatObjectMutation#3` | `format_object_property` | Layout | Format-object property being replaced. |
| `TSCH.CommandReplaceCustomFormatArchive.FormatObjectMutation#4` | `format_object` | Layout | Format object written by this mutation. |

### `TSCH.CommandReplaceGridValuesArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandReplaceGridValuesArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandReplaceGridValuesArchive#4` | `old_data_rows` | Layout | Grid rows before replacement. |
| `TSCH.CommandReplaceGridValuesArchive#5` | `new_data_rows` | Layout | Grid rows after replacement. |
| `TSCH.CommandReplaceGridValuesArchive#6` | `old_row_names` | Layout | Row names before replacement. |
| `TSCH.CommandReplaceGridValuesArchive#7` | `new_row_names` | Layout | Row names after replacement. |
| `TSCH.CommandReplaceGridValuesArchive#8` | `old_col_names` | Layout | Column names before replacement. |
| `TSCH.CommandReplaceGridValuesArchive#9` | `new_col_names` | Layout | Column names after replacement. |
| `TSCH.CommandReplaceGridValuesArchive#10` | `update_row_uuids` | Layout | Row UUIDs whose existing data is updated. |
| `TSCH.CommandReplaceGridValuesArchive#11` | `update_column_uuids` | Layout | Column UUIDs whose existing data is updated. |
| `TSCH.CommandReplaceGridValuesArchive#12` | `add_row_uuids` | Layout | UUIDs of rows added by the replacement. |
| `TSCH.CommandReplaceGridValuesArchive#13` | `add_column_uuids` | Layout | UUIDs of columns added by the replacement. |
| `TSCH.CommandReplaceGridValuesArchive#14` | `delete_row_uuids` | Layout | UUIDs of rows deleted by the replacement. |
| `TSCH.CommandReplaceGridValuesArchive#15` | `delete_column_uuids` | Layout | UUIDs of columns deleted by the replacement. |
| `TSCH.CommandReplaceGridValuesArchive#16` | `set_series_direction` | Layout | Whether the replacement also changes series direction. |
| `TSCH.CommandReplaceGridValuesArchive#17` | `new_series_direction` | Layout | Series-direction code to use when the replacement changes direction. |

### `TSCH.CommandReplaceImageDataArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandReplaceImageDataArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandReplaceImageDataArchive#2` | `style_swap_command` | Layout | Style-swap command associated with the image replacement. |
| `TSCH.CommandReplaceImageDataArchive#3` | `inverse_chart_style_state` | Layout | Chart style state before the image replacement. |
| `TSCH.CommandReplaceImageDataArchive#4` | `chart_style_state` | Layout | Chart style state after the image replacement. |

### `TSCH.CommandScaleAllTextArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandScaleAllTextArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandScaleAllTextArchive#2` | `rollback_cmd` | Layout | Reference to the command that restores the prior text scale. |
| `TSCH.CommandScaleAllTextArchive#3` | `scale_factor` | Layout | Multiplier applied to chart text sizes. |

### `TSCH.CommandSetCategoryNameArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandSetCategoryNameArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandSetCategoryNameArchive#2` | `categoryIndex` | Layout | Zero-based category index whose name changes. |
| `TSCH.CommandSetCategoryNameArchive#3` | `oldName` | Layout | Category name before the change. |
| `TSCH.CommandSetCategoryNameArchive#4` | `newName` | Layout | Category name after the change. |
| `TSCH.CommandSetCategoryNameArchive#5` | `isMultiDataIndex` | Layout | Whether the category belongs to a multi-data-set view. |

### `TSCH.CommandSetChartTypeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandSetChartTypeArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandSetChartTypeArchive#2` | `new_chart_type` | Layout | Chart type after the forward change. |
| `TSCH.CommandSetChartTypeArchive#3` | `old_chart_type` | Layout | Chart type before the change. |
| `TSCH.CommandSetChartTypeArchive#4` | `rollback_chart_type` | Layout | Chart type used when rolling the change back. |
| `TSCH.CommandSetChartTypeArchive#5` | `row_ids` | Layout | Current data-row UUIDs retained with the chart-type change. |
| `TSCH.CommandSetChartTypeArchive#6` | `column_ids` | Layout | Current data-column UUIDs retained with the chart-type change. |
| `TSCH.CommandSetChartTypeArchive#7` | `old_row_ids` | Layout | Data-row UUIDs from the prior chart-type state. |
| `TSCH.CommandSetChartTypeArchive#8` | `old_column_ids` | Layout | Data-column UUIDs from the prior chart-type state. |
| `TSCH.CommandSetChartTypeArchive#9` | `rollback_row_ids` | Layout | Data-row UUIDs for the rollback state. |
| `TSCH.CommandSetChartTypeArchive#10` | `rollback_column_ids` | Layout | Data-column UUIDs for the rollback state. |
| `TSCH.CommandSetChartTypeArchive#11` | `uses_captured_data` | Layout | Whether captured chart data is used for the change. |
| `TSCH.CommandSetChartTypeArchive#12` | `use_default_data` | Layout | Whether default chart data is used for the change. |

### `TSCH.CommandSetGridDirectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandSetGridDirectionArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandSetGridDirectionArchive#2` | `old_direction` | Layout | Series-direction code before the change. |
| `TSCH.CommandSetGridDirectionArchive#3` | `new_direction` | Layout | Series-direction code after the change. |

### `TSCH.CommandSetGridValueArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandSetGridValueArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandSetGridValueArchive#2` | `rowindex` | Layout | Zero-based row index of the changed grid cell. |
| `TSCH.CommandSetGridValueArchive#3` | `columnindex` | Layout | Zero-based column index of the changed grid cell. |
| `TSCH.CommandSetGridValueArchive#4` | `oldvalue` | Layout | Cell value before the change. |
| `TSCH.CommandSetGridValueArchive#5` | `newvalue` | Layout | Cell value after the change. |

### `TSCH.CommandSetLegendFrameArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandSetLegendFrameArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandSetLegendFrameArchive#2` | `old_legend_frame` | Layout | Legend rectangle before the change. |
| `TSCH.CommandSetLegendFrameArchive#3` | `new_legend_frame` | Layout | Legend rectangle after the change. |

### `TSCH.CommandSetMultiDataSetIndexArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandSetMultiDataSetIndexArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandSetMultiDataSetIndexArchive#2` | `oldindex` | Layout | Selected data-set index before the change. |
| `TSCH.CommandSetMultiDataSetIndexArchive#3` | `newindex` | Layout | Selected data-set index after the change. |

### `TSCH.CommandSetPieWedgeExplosion`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandSetPieWedgeExplosion#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandSetPieWedgeExplosion#2` | `series_indices` | Layout | Series indices whose wedge offsets are set. |
| `TSCH.CommandSetPieWedgeExplosion#3` | `wedge_explosions` | Layout | Wedge offsets after the change, parallel to series_indices. |
| `TSCH.CommandSetPieWedgeExplosion#5` | `old_series_indices` | Layout | Series indices in the prior wedge-offset state. |
| `TSCH.CommandSetPieWedgeExplosion#6` | `old_wedge_explosions` | Layout | Wedge offsets before the change, parallel to old_series_indices. |
| `TSCH.CommandSetPieWedgeExplosion#7` | `rollback_cmd` | Layout | Reference to the command that restores the prior wedge offsets. |

### `TSCH.CommandSetScatterFormatArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandSetScatterFormatArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandSetScatterFormatArchive#3` | `oldformat` | Layout | Scatter-format code before the change. |
| `TSCH.CommandSetScatterFormatArchive#4` | `newformat` | Layout | Scatter-format code after the change. |

### `TSCH.CommandSetSeriesNameArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandSetSeriesNameArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandSetSeriesNameArchive#2` | `seriesIndex` | Layout | Zero-based series index whose name changes. |
| `TSCH.CommandSetSeriesNameArchive#3` | `oldName` | Layout | Series name before the change. |
| `TSCH.CommandSetSeriesNameArchive#4` | `newName` | Layout | Series name after the change. |

### `TSCH.CommandSetSeriesTypeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandSetSeriesTypeArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandSetSeriesTypeArchive#2` | `seriesindex` | Layout | Series index whose type changes. |
| `TSCH.CommandSetSeriesTypeArchive#3` | `oldtype` | Layout | Series-type code before the change. |
| `TSCH.CommandSetSeriesTypeArchive#4` | `newtype` | Layout | Series-type code after the change. |

### `TSCH.ReferenceLineNonStyleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ReferenceLineNonStyleArchive#1` | `super` | Layout | Base style/archive payload for a reference line's non-style settings. |
| `TSCH.ReferenceLineNonStyleArchive#10000` | `current` | Layout | Current generated non-style property payload for the reference line. |

## Chart regions and selections

A selection path can nest another path at
`TSCH.ChartSelectionPathArchive#2`. Read its type before interpreting
the argument list. A selection in the chart data editor addresses the
grid, while a title selection can include a text cursor.

### `TSCH.CDESelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CDESelectionTransformerArchive#1` | `cde_selection` | Layout | Chart-data-editor selection reference transformed by this helper. |

### `TSCH.ChartCDESelectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartCDESelectionArchive#1` | `chart` | Layout | Reference to the chart whose data editor is selected. |
| `TSCH.ChartCDESelectionArchive#2` | `selection_type` | Layout | Data-editor selection kind code. |
| `TSCH.ChartCDESelectionArchive#3` | `row_location` | Layout | First selected data-editor row. |
| `TSCH.ChartCDESelectionArchive#4` | `row_length` | Layout | Number of selected data-editor rows. |
| `TSCH.ChartCDESelectionArchive#5` | `column_location` | Layout | First selected data-editor column. |
| `TSCH.ChartCDESelectionArchive#6` | `column_length` | Layout | Number of selected data-editor columns. |

### `TSCH.ChartDrawableSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartDrawableSelectionTransformerArchive#1` | `super` | Layout | Base drawable-selection transformer payload. |

### `TSCH.ChartRefLineSubselectionTransformerHelperArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartRefLineSubselectionTransformerHelperArchive#1` | `super` | Layout | Base subselection-transformer helper payload. |
| `TSCH.ChartRefLineSubselectionTransformerHelperArchive#2` | `selected_reference_line_uuids` | Layout | UUIDs of the selected reference lines. |

### `TSCH.ChartSelectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartSelectionArchive#1` | `chart` | Layout | Reference to the chart being selected. |
| `TSCH.ChartSelectionArchive#2` | `paths` | Layout | Path chain describing the selected chart component. |
| `TSCH.ChartSelectionArchive#3` | `super` | Layout | Base drawable-selection payload. |

### `TSCH.ChartSelectionPathArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartSelectionPathArchive#1` | `path_type` | Layout | Descriptor of the current path segment. |
| `TSCH.ChartSelectionPathArchive#2` | `sub_selection` | Layout | Nested path for a more specific chart selection. |
| `TSCH.ChartSelectionPathArchive#3` | `arguments` | Layout | Arguments that qualify the path segment, such as an index or axis. |

### `TSCH.ChartSelectionPathArgumentArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartSelectionPathArgumentArchive#1` | `number` | Layout | Numeric index or position argument for the path segment. |
| `TSCH.ChartSelectionPathArgumentArchive#2` | `axis_id` | Layout | Axis role and ordinal used as the path argument. |

### `TSCH.ChartSelectionPathTypeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartSelectionPathTypeArchive#1` | `path_type` | Layout | Symbolic kind of this chart-selection path segment. |
| `TSCH.ChartSelectionPathTypeArchive#2` | `path_name` | Layout | Optional registered or display name for this path segment. |

### `TSCH.ChartSubselectionIdentityTransformerHelperArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartSubselectionIdentityTransformerHelperArchive#1` | `super` | Layout | Base subselection-transformer helper payload. |

### `TSCH.ChartSubselectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartSubselectionTransformerArchive#1` | `selection` | Layout | Selection reference transformed for chart subselection. |
| `TSCH.ChartSubselectionTransformerArchive#2` | `helper` | Layout | Helper reference used to resolve the chart subselection. |

### `TSCH.ChartSubselectionTransformerHelperArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartSubselectionTransformerHelperArchive#1` | `selection` | Layout | Selection reference used by the subselection transformer helper. |

### `TSCH.ChartTextSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartTextSelectionTransformerArchive#1` | `selection` | Layout | Selection reference transformed for chart text editing. |

### `TSCH.CollaboratorCDECursorSubselectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CollaboratorCDECursorSubselectionArchive#1` | `row_location` | Layout | First row of the collaborator's chart-data-editor cursor range. |
| `TSCH.CollaboratorCDECursorSubselectionArchive#2` | `row_length` | Layout | Row span of the collaborator's chart-data-editor cursor range. |
| `TSCH.CollaboratorCDECursorSubselectionArchive#3` | `column_location` | Layout | First column of the collaborator's chart-data-editor cursor range. |
| `TSCH.CollaboratorCDECursorSubselectionArchive#4` | `column_length` | Layout | Column span of the collaborator's chart-data-editor cursor range. |

### `TSCH.CollaboratorChartTitleCursorSubselectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CollaboratorChartTitleCursorSubselectionArchive#1` | `chart_title_selected` | Layout | Whether the collaborator's cursor is on the chart title. |

## Lighting, surfaces and textures

Keep the surface material and lighting model separate. A texture can
point to package image data, while the material describes how the scene
uses it. A texture tiling record describes the image placement on the
surface.

### `TSCH.Chart3DBaseImageTextureTilingArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Chart3DBaseImageTextureTilingArchive#1` | `scale` | Layout | Scale applied to the texture coordinates. |
| `TSCH.Chart3DBaseImageTextureTilingArchive#2` | `rotation` | Layout | Rotation applied to the texture coordinates. |

### `TSCH.Chart3DDiffuseMaterialArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Chart3DDiffuseMaterialArchive#1` | `super` | Layout | Common color and texture payload for the diffuse material component. |
| `TSCH.Chart3DDiffuseMaterialArchive#2` | `tilings` | Layout | Texture-tiling entries for the diffuse material component. |

### `TSCH.Chart3DEmissiveMaterialArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Chart3DEmissiveMaterialArchive#1` | `super` | Layout | Common color and texture payload for the emissive material component. |
| `TSCH.Chart3DEmissiveMaterialArchive#2` | `tilings` | Layout | Texture-tiling entries for the emissive material component. |

### `TSCH.Chart3DEnvironmentMaterialArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Chart3DEnvironmentMaterialArchive#1` | `super` | Layout | Common color and texture payload for the environment material. |
| `TSCH.Chart3DEnvironmentMaterialArchive#2` | `OBSOLETE_tilings` | Layout | Legacy base tiling entries retained for compatibility. |
| `TSCH.Chart3DEnvironmentMaterialArchive#3` | `decalMode` | Layout | Whether the environment textures are used as decals. |
| `TSCH.Chart3DEnvironmentMaterialArchive#4` | `tilings` | Layout | Current texture-tiling entries for the environment material. |

### `TSCH.Chart3DEnvironmentPackageArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Chart3DEnvironmentPackageArchive#1` | `materials` | Layout | Ordered environment materials used by the 3-D scene. |

### `TSCH.Chart3DFillArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Chart3DFillArchive#1` | `lightingmodel` | Layout | Lighting model applied to this 3-D fill. |
| `TSCH.Chart3DFillArchive#2` | `textureset_id` | Native | Texture set name, including spaces and capitalization. Examples include `Rich Metal` and `Blue Paper`. |
| `TSCH.Chart3DFillArchive#3` | `fill_type` | Native | Surface role. Area 1, bar 2, column 3, line 4, pie 5. |
| `TSCH.Chart3DFillArchive#4` | `series_index` | Native | Zero-based series slot in the texture set. The Gradient theme uses 0 through 5. |

### `TSCH.Chart3DFixedFunctionLightingModelArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Chart3DFixedFunctionLightingModelArchive#1` | `materials` | Layout | Material package used by the fixed-function lighting model. |

### `TSCH.Chart3DImageTextureTilingArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Chart3DImageTextureTilingArchive#1` | `super` | Layout | Base texture-coordinate scale and rotation. |
| `TSCH.Chart3DImageTextureTilingArchive#2` | `mode` | Layout | Texture tiling mode. |
| `TSCH.Chart3DImageTextureTilingArchive#3` | `wrap` | Layout | Texture wrapping or projection behavior. |
| `TSCH.Chart3DImageTextureTilingArchive#4` | `face` | Layout | 3-D face set receiving the texture. |
| `TSCH.Chart3DImageTextureTilingArchive#5` | `xposition` | Layout | Horizontal placement of the texture. |
| `TSCH.Chart3DImageTextureTilingArchive#6` | `yposition` | Layout | Vertical placement of the texture. |
| `TSCH.Chart3DImageTextureTilingArchive#7` | `scontinuity` | Layout | Continuity policy along the S texture coordinate. |
| `TSCH.Chart3DImageTextureTilingArchive#8` | `tcontinuity` | Layout | Continuity policy along the T texture coordinate. |
| `TSCH.Chart3DImageTextureTilingArchive#9` | `reveal` | Layout | Whether the texture is revealed on the rendered surface. |

### `TSCH.Chart3DLightingModelArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Chart3DLightingModelArchive#1` | `phong` | Layout | Phong lighting model, when that lighting branch is selected. |
| `TSCH.Chart3DLightingModelArchive#2` | `fixed_function` | Layout | Fixed-function lighting model, when that branch is selected. |
| `TSCH.Chart3DLightingModelArchive#3` | `environment` | Layout | Environment-material package, when environment lighting is selected. |

### `TSCH.Chart3DModulateMaterialArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Chart3DModulateMaterialArchive#1` | `super` | Layout | Common color and texture payload for the modulate material component. |
| `TSCH.Chart3DModulateMaterialArchive#2` | `tilings` | Layout | Texture-tiling entries for the modulate material component. |

### `TSCH.Chart3DPhongLightingModelArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Chart3DPhongLightingModelArchive#1` | `materials` | Layout | Material package used by the Phong lighting model. |

### `TSCH.Chart3DPhongMaterialPackageArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Chart3DPhongMaterialPackageArchive#1` | `emissive` | Layout | Optional emissive material component. |
| `TSCH.Chart3DPhongMaterialPackageArchive#2` | `diffuse` | Layout | Optional diffuse material component. |
| `TSCH.Chart3DPhongMaterialPackageArchive#3` | `modulate` | Layout | Optional modulate material component. |
| `TSCH.Chart3DPhongMaterialPackageArchive#4` | `specular` | Layout | Optional specular material component. |
| `TSCH.Chart3DPhongMaterialPackageArchive#5` | `shininess` | Layout | Optional shininess material component. |

### `TSCH.Chart3DShininessMaterialArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Chart3DShininessMaterialArchive#1` | `super` | Layout | Common color and texture payload for the shininess material component. |
| `TSCH.Chart3DShininessMaterialArchive#2` | `tilings` | Layout | Texture-tiling entries for the shininess material component. |

### `TSCH.Chart3DSpecularMaterialArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Chart3DSpecularMaterialArchive#1` | `super` | Layout | Common color and texture payload for the specular material component. |
| `TSCH.Chart3DSpecularMaterialArchive#2` | `tilings` | Layout | Texture-tiling entries for the specular material component. |

### `TSCH.Chart3DTSPImageDataTextureArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Chart3DTSPImageDataTextureArchive#1` | `database_data` | Layout | Reference to the archive object holding the base texture data. |
| `TSCH.Chart3DTSPImageDataTextureArchive#2` | `database_mipmapdata` | Layout | Reference to the archive object holding mipmap texture data. |
| `TSCH.Chart3DTSPImageDataTextureArchive#3` | `data` | Layout | Package data reference for the base texture bytes. |
| `TSCH.Chart3DTSPImageDataTextureArchive#4` | `mipmapdata` | Layout | Package data reference for the mipmap texture bytes. |

### `TSCH.Chart3DTexturesMaterialArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Chart3DTexturesMaterialArchive#1` | `color` | Layout | Base color vector for the material. |
| `TSCH.Chart3DTexturesMaterialArchive#2` | `textures` | Layout | Image textures contributing to the material. |

### `TSCH.DEPRECATEDChart3DFillArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.DEPRECATEDChart3DFillArchive#1` | `fill` | Layout | Legacy base fill payload paired with the older 3-D fill format. |
| `TSCH.DEPRECATEDChart3DFillArchive#2` | `lightingmodel` | Layout | Lighting model for the older 3-D fill format. |
| `TSCH.DEPRECATEDChart3DFillArchive#3` | `textureset_id` | Layout | Texture-set identifier for the older 3-D fill format. |
| `TSCH.DEPRECATEDChart3DFillArchive#4` | `fill_type` | Layout | Surface role receiving the older 3-D fill. |
| `TSCH.DEPRECATEDChart3DFillArchive#5` | `series_index` | Layout | Series number whose older 3-D fill is being described. |

## Fill sets, property storage and styles

### `TSCH.ChartFillSetArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartFillSetArchive#1` | `identifier` | Layout | Persistent identifier of the fill set. |
| `TSCH.ChartFillSetArchive#2` | `lookup_string` | Layout | Lookup key used to find the fill set. |
| `TSCH.ChartFillSetArchive#3` | `number_of_theme_series_styles` | Layout | Number of theme-series style slots supplied by the fill set. |
| `TSCH.ChartFillSetArchive#4` | `series_styles` | Layout | Ordered references to the series styles supplied by the fill set. |

### `TSCH.ChartsNSArrayOfNSNumberDoubleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartsNSArrayOfNSNumberDoubleArchive#1` | `numbers` | Layout | Ordered double values stored in the chart array wrapper. |

### `TSCH.ChartsNSNumberDoubleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartsNSNumberDoubleArchive#1` | `number_archive` | Layout | Optional boxed double value used by chart archives. |

### `TSCH.CommandApplyFillSetArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandApplyFillSetArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandApplyFillSetArchive#2` | `chart_type` | Layout | Chart type receiving the fill set. |
| `TSCH.CommandApplyFillSetArchive#3` | `fill_set` | Layout | Fill set applied by the command. |
| `TSCH.CommandApplyFillSetArchive#4` | `old_fill_set` | Layout | Fill set replaced by the command. |
| `TSCH.CommandApplyFillSetArchive#5` | `prior_last_applied_fill_set_lookup_string` | Layout | Previous fill-set lookup key. |
| `TSCH.CommandApplyFillSetArchive#6` | `rollback_cmd` | Layout | Reference to the command that restores the prior fill set. |

### `TSCH.CommandChartApplyPreset`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandChartApplyPreset#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandChartApplyPreset#2` | `behavior` | Layout | Preset application behavior, including override handling. |
| `TSCH.CommandChartApplyPreset#3` | `preset` | Layout | Preset applied by the command. |
| `TSCH.CommandChartApplyPreset#4` | `old_preset` | Layout | Preset replaced by the command. |
| `TSCH.CommandChartApplyPreset#5` | `should_apply_swap_tuples` | Layout | Whether the command applies the recorded style-swap tuples. |
| `TSCH.CommandChartApplyPreset#6` | `are_swap_tuples_valid` | Layout | Whether the recorded style-swap tuples are valid. |
| `TSCH.CommandChartApplyPreset#7` | `swap_tuples` | Layout | Style swaps applied with the preset. |
| `TSCH.CommandChartApplyPreset#8` | `inverse_swap_tuples` | Layout | Inverse style swaps used to undo the preset application. |
| `TSCH.CommandChartApplyPreset#9` | `rollback_preset` | Layout | Preset reference used for rollback. |
| `TSCH.CommandChartApplyPreset#10` | `rollback_swap_tuples` | Layout | Style swaps used with the rollback preset. |

### `TSCH.CommandMutatePropertiesArchive.ParagraphStyleDeltaMap`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandMutatePropertiesArchive.ParagraphStyleDeltaMap#1` | `style_owner_path` | Layout | Style-owner path targeted by these paragraph deltas. |
| `TSCH.CommandMutatePropertiesArchive.ParagraphStyleDeltaMap#2` | `paragraph_style_index_property` | Layout | Paragraph-style property slot being changed. |
| `TSCH.CommandMutatePropertiesArchive.ParagraphStyleDeltaMap#3` | `forward_map` | Layout | Paragraph properties written by the forward operation. |
| `TSCH.CommandMutatePropertiesArchive.ParagraphStyleDeltaMap#4` | `reverse_map` | Layout | Paragraph properties restored by the reverse operation. |

### `TSCH.CommandMutatePropertiesArchive.ParagraphStyleDeltaMap.ParagraphStylePropertyMapArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandMutatePropertiesArchive.ParagraphStyleDeltaMap.ParagraphStylePropertyMapArchive#1` | `char_properties` | Layout | Character properties in this paragraph-style delta. |
| `TSCH.CommandMutatePropertiesArchive.ParagraphStyleDeltaMap.ParagraphStylePropertyMapArchive#2` | `para_properties` | Layout | Paragraph properties in this paragraph-style delta. |

### `TSCH.CommandPasteStyleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandPasteStyleArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandPasteStyleArchive#2` | `style_swap_command` | Layout | Style-swap command associated with the paste. |
| `TSCH.CommandPasteStyleArchive#3` | `inverse_chart_style_state` | Layout | Chart style state before the paste. |
| `TSCH.CommandPasteStyleArchive#4` | `chart_style_state` | Layout | Chart style state after the paste. |
| `TSCH.CommandPasteStyleArchive#5` | `shape_style` | Layout | Shape style reference copied with the chart style. |
| `TSCH.CommandPasteStyleArchive#6` | `subselection` | Layout | Chart subselections receiving the pasted style. |

### `TSCH.CommandReplaceThemePresetArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandReplaceThemePresetArchive#1` | `super` | Layout | Base command payload from the common command archive. |
| `TSCH.CommandReplaceThemePresetArchive#2` | `theme` | Layout | Theme reference whose chart preset is being replaced. |
| `TSCH.CommandReplaceThemePresetArchive#3` | `old_preset` | Layout | Theme preset before replacement. |
| `TSCH.CommandReplaceThemePresetArchive#4` | `new_preset` | Layout | Theme preset after replacement. |
| `TSCH.CommandReplaceThemePresetArchive#5` | `identifiers` | Layout | Style references paired with their fill/style identifiers. |
| `TSCH.CommandReplaceThemePresetArchive#6` | `old_preset_index` | Layout | Index of the prior theme preset. |

### `TSCH.CommandReplaceThemePresetArchive.StyleAndIdentifierPair`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandReplaceThemePresetArchive.StyleAndIdentifierPair#1` | `style` | Layout | Style reference associated with the identifier. |
| `TSCH.CommandReplaceThemePresetArchive.StyleAndIdentifierPair#2` | `identifier` | Layout | Fill/style identifier paired with the style reference. |

### `TSCH.CommandSetFontFamilyArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandSetFontFamilyArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandSetFontFamilyArchive#2` | `rollback_cmd` | Layout | Reference to the command that restores the prior font settings. |
| `TSCH.CommandSetFontFamilyArchive#3` | `new_font_family` | Layout | Font family after the change. |
| `TSCH.CommandSetFontFamilyArchive#4` | `old_font_family` | Layout | Font family before the change. |
| `TSCH.CommandSetFontFamilyArchive#5` | `paragraph_style_delta_maps` | Layout | Semantic paragraph-style mutations accompanying the font change. |
| `TSCH.CommandSetFontFamilyArchive#6` | `is_bold` | Layout | Bold state carried with the font-family change. |
| `TSCH.CommandSetFontFamilyArchive#7` | `is_italic` | Layout | Italic state carried with the font-family change. |

### `TSCH.CommandSetFontFamilyArchive.SemanticParagraphStyleMutationMap`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandSetFontFamilyArchive.SemanticParagraphStyleMutationMap#1` | `style_semantic_tag` | Layout | Semantic style slot targeted by this paragraph mutation. |
| `TSCH.CommandSetFontFamilyArchive.SemanticParagraphStyleMutationMap#2` | `paragraph_style_index_property` | Layout | Paragraph-style property slot being changed. |
| `TSCH.CommandSetFontFamilyArchive.SemanticParagraphStyleMutationMap#3` | `forward_map` | Layout | Paragraph properties written by the forward operation. |
| `TSCH.CommandSetFontFamilyArchive.SemanticParagraphStyleMutationMap#4` | `reverse_map` | Layout | Paragraph properties restored by the reverse operation. |

### `TSCH.CommandSetFontFamilyArchive.SemanticParagraphStyleMutationMap.ParagraphStylePropertyMapArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandSetFontFamilyArchive.SemanticParagraphStyleMutationMap.ParagraphStylePropertyMapArchive#1` | `char_properties` | Layout | Character properties in this paragraph-style mutation. |
| `TSCH.CommandSetFontFamilyArchive.SemanticParagraphStyleMutationMap.ParagraphStylePropertyMapArchive#2` | `para_properties` | Layout | Paragraph properties in this paragraph-style mutation. |

### `TSCH.CommandSetFontFamilyArchive.StyleSemanticTag`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandSetFontFamilyArchive.StyleSemanticTag#1` | `swap_type` | Layout | Style slot category targeted by the semantic mutation. |
| `TSCH.CommandSetFontFamilyArchive.StyleSemanticTag#2` | `index` | Layout | Index within that style slot category. |

### `TSCH.CommandStyleSwapArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CommandStyleSwapArchive#1` | `super` | Layout | Base chart-command payload. |
| `TSCH.CommandStyleSwapArchive#2` | `undo_tuples` | Layout | Style-swap tuples changed by this command. |

### `TSCH.PropertyValueStorageContainerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.PropertyValueStorageContainerArchive#1` | `chart_style` | Layout | Saved chart style reference. |
| `TSCH.PropertyValueStorageContainerArchive#2` | `chart_nonstyle` | Layout | Saved chart non-style settings reference. |
| `TSCH.PropertyValueStorageContainerArchive#3` | `legend_style` | Layout | Saved legend style reference. |
| `TSCH.PropertyValueStorageContainerArchive#4` | `legend_nonstyle` | Layout | Saved legend non-style settings reference. |
| `TSCH.PropertyValueStorageContainerArchive#5` | `value_axis_styles` | Layout | Sparse saved references for value-axis styles. |
| `TSCH.PropertyValueStorageContainerArchive#6` | `value_axis_nonstyles` | Layout | Sparse saved references for value-axis non-style settings. |
| `TSCH.PropertyValueStorageContainerArchive#7` | `category_axis_styles` | Layout | Sparse saved references for category-axis styles. |
| `TSCH.PropertyValueStorageContainerArchive#8` | `category_axis_nonstyles` | Layout | Sparse saved references for category-axis non-style settings. |
| `TSCH.PropertyValueStorageContainerArchive#9` | `series_theme_styles` | Layout | Sparse saved references for theme-provided series styles. |
| `TSCH.PropertyValueStorageContainerArchive#10` | `series_private_styles` | Layout | Sparse saved references for private series style overrides. |
| `TSCH.PropertyValueStorageContainerArchive#11` | `series_nonstyles` | Layout | Sparse saved references for series non-style settings. |
| `TSCH.PropertyValueStorageContainerArchive#12` | `paragraph_styles` | Layout | Sparse saved references for chart paragraph styles. |
| `TSCH.PropertyValueStorageContainerArchive#10000` | `property_value_storage_container_reference_lines` | Layout | Saved reference-line settings, styles and theme-style reference. |

### `TSCH.PropertyValueStorageContainerReferenceLinesArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.PropertyValueStorageContainerReferenceLinesArchive#1` | `reference_line_non_styles_map` | Layout | Sparse per-axis reference-line non-style settings. |
| `TSCH.PropertyValueStorageContainerReferenceLinesArchive#2` | `reference_line_styles_map` | Layout | Sparse per-axis reference-line style references. |
| `TSCH.PropertyValueStorageContainerReferenceLinesArchive#3` | `theme_preset_reference_line_style` | Layout | Theme preset style shared by reference lines. |

### `TSCH.StyleOwnerPath`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.StyleOwnerPath#1` | `uuids` | Layout | Ordered UUIDs identifying the nested owner of a style change. |

### `TSCH.StylePasteboardDataArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.StylePasteboardDataArchive#1` | `super` | Layout | Base style/archive payload copied to the pasteboard. |
| `TSCH.StylePasteboardDataArchive#2` | `style_network` | Layout | Chart style overlay references captured for the paste operation. |
| `TSCH.StylePasteboardDataArchive#3` | `copied_from_entire_chart` | Layout | Whether the copied selection covered the entire chart. |

### `TSCH.StyleSwapUndoTupleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.StyleSwapUndoTupleArchive#1` | `chart_info` | Layout | Chart-info reference whose style slot changes. |
| `TSCH.StyleSwapUndoTupleArchive#2` | `swap_type` | Layout | Style slot category being swapped. |
| `TSCH.StyleSwapUndoTupleArchive#3` | `index` | Layout | Index within the selected style collection. |
| `TSCH.StyleSwapUndoTupleArchive#4` | `old_value` | Layout | Style or non-style reference before the swap. |
| `TSCH.StyleSwapUndoTupleArchive#5` | `new_value` | Layout | Style or non-style reference after the swap. |
| `TSCH.StyleSwapUndoTupleArchive#6` | `ref_line_uuid` | Layout | Reference-line UUID when the swapped slot belongs to a reference line. |

### `TSCH.StyleSwapUndoTuplesArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.StyleSwapUndoTuplesArchive#1` | `swap_tuples` | Layout | Style-swap tuples retained for undo or redo. |
