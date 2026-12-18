# Table operations

A command can embed several base messages. A tag number is local to
one level. To trace a currency change through
`TST.CommandSetCurrencyCodeArchive`, start at the outer message.

| Tag path | Payload |
| --- | --- |
| `2` | Currency code, a string |
| `1 → 2` | Cells targeted by the format change |
| `1 → 5` | Intended format type |
| `1 → 1 → 2` | UUID path identifying the table |
| `1 → 1 → 1` | Common command state |

The repeated tag 1 steps traverse embedded messages. No package ID lookup
is needed at those steps. A `TSP.Reference` in a diff or cell map
does require [object resolution](package.md). See [cell values and
selections](table-values.md) for the map payloads.

## Command identity and cell operations

### `TST.CommandApplyCellCommentArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandApplyCellCommentArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandApplyCellCommentArchive#2` | `cell_uid` | Layout | UUID coordinate of the cell whose comment changes. |
| `TST.CommandApplyCellCommentArchive#3` | `old_comment_storage` | Layout | Reference to the prior comment storage. |
| `TST.CommandApplyCellCommentArchive#4` | `new_comment_storage` | Layout | Reference to the new comment storage. |
| `TST.CommandApplyCellCommentArchive#5` | `forward_variant` | Layout | Comment operation variant for the forward direction (base comment, add/edit/delete reply). |
| `TST.CommandApplyCellCommentArchive#6` | `inverse_variant` | Layout | Comment operation variant for the inverse/undo direction. |

### `TST.CommandApplyCellContentsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandApplyCellContentsArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandApplyCellContentsArchive#2` | `cell_diff_map` | Layout | Reference to the cell-difference map containing the forward contents changes. |
| `TST.CommandApplyCellContentsArchive#3` | `rollback_cell_diff_map` | Layout | Reference to the cell-difference map used to roll back the contents change. |
| `TST.CommandApplyCellContentsArchive#4` | `custom_format_keys` | Layout | UUID keys of custom formats needed by the applied cell contents. |
| `TST.CommandApplyCellContentsArchive#5` | `action_string` | Layout | User-facing action description retained with the command. |

### `TST.CommandApplyCellDiffMapArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandApplyCellDiffMapArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandApplyCellDiffMapArchive#2` | `cell_diff_map` | Layout | Reference to the cell-difference map applied by the command. |
| `TST.CommandApplyCellDiffMapArchive#3` | `should_allow_merge_fragments` | Layout | Whether applying the diff may preserve or create merge fragments. |
| `TST.CommandApplyCellDiffMapArchive#4` | `inverse_cell_diff_map` | Layout | Reference to the inverse cell-difference map for undo. |
| `TST.CommandApplyCellDiffMapArchive#5` | `custom_format_keys` | Layout | UUID keys of custom formats needed by the applied diff. |

### `TST.CommandApplyCellMapArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandApplyCellMapArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandApplyCellMapArchive#2` | `redo_cell_map` | Layout | Reference to the cell map applied for redo/forward processing. |
| `TST.CommandApplyCellMapArchive#3` | `undo_cell_map` | Layout | Reference to the cell map used for undo. |
| `TST.CommandApplyCellMapArchive#4` | `undo_formula_rewrite_command` | Layout | Reference to the formula-rewrite command used when undoing this map application. |
| `TST.CommandApplyCellMapArchive#5` | `custom_format_keys` | Layout | UUID keys of custom formats needed by the cell map. |
| `TST.CommandApplyCellMapArchive#6` | `merge_owner_rollback_index` | Layout | Index identifying the merge-owner rollback entry associated with this map application. |
| `TST.CommandApplyCellMapArchive#7` | `is_from_paste` | Layout | Whether the map application came from a paste operation. |
| `TST.CommandApplyCellMapArchive#8` | `formula_rewrite_commands` | Layout | References to formula-rewrite commands associated with the map application. |

### `TST.CommandApplyConcurrentCellMapArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandApplyConcurrentCellMapArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandApplyConcurrentCellMapArchive#2` | `redo_concurrent_cell_map` | Layout | Reference to the concurrent cell map applied for redo/forward processing. |
| `TST.CommandApplyConcurrentCellMapArchive#3` | `undo_concurrent_cell_map` | Layout | Reference to the concurrent cell map used for undo. |
| `TST.CommandApplyConcurrentCellMapArchive#4` | `undo_formula_rewrite_command` | Layout | Reference to the formula-rewrite command used when undoing this map application. |
| `TST.CommandApplyConcurrentCellMapArchive#5` | `custom_format_keys` | Layout | UUID keys of custom formats needed by the cell map. |
| `TST.CommandApplyConcurrentCellMapArchive#6` | `merge_owner_rollback_index` | Layout | Index identifying the merge-owner rollback entry associated with this map application. |
| `TST.CommandApplyConcurrentCellMapArchive#7` | `is_from_paste` | Layout | Whether the map application came from a paste operation. |
| `TST.CommandApplyConcurrentCellMapArchive#8` | `formula_rewrite_commands` | Layout | References to formula-rewrite commands associated with the map application. |

### `TST.CommandChooseTableIdRemapperArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandChooseTableIdRemapperArchive#1` | `super` | Layout | Nested `TSK.CommandArchive` carrying shared command metadata. |
| `TST.CommandChooseTableIdRemapperArchive#2` | `table_id_mapper` | Layout | `TST.MultiTableRemapperArchive` describing table/owner UUID remapping policy. |
| `TST.CommandChooseTableIdRemapperArchive#3` | `formula_rewrite_command_for_undo` | Layout | Reference to formula-rewrite work used by undo. |
| `TST.CommandChooseTableIdRemapperArchive#4` | `apply_and_clear` | Layout | Whether the remapper is applied and then cleared. |

### `TST.CommandDeleteCellContentsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandDeleteCellContentsArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandDeleteCellContentsArchive#2` | `cell_uid_list` | Layout | `TST.CellUIDListArchive` selecting the cells whose contents are deleted. |
| `TST.CommandDeleteCellContentsArchive#3` | `inverse_cell_diff_map` | Layout | Reference to the inverse cell-difference map for restoring deleted contents. |

### `TST.CommandDeleteCellsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandDeleteCellsArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandDeleteCellsArchive#5` | `invalidate_comments` | Layout | Whether comments in the deleted cell region should be invalidated. |
| `TST.CommandDeleteCellsArchive#6` | `invalidate_comments_valid` | Layout | Whether the invalidate-comments value is valid for this command. |
| `TST.CommandDeleteCellsArchive#7` | `cell_uid_region` | Layout | UUID rectangles identifying the cells deleted. |
| `TST.CommandDeleteCellsArchive#8` | `summary_cell_uid_list` | Layout | Summary-cell UUIDs affected by the deletion. |
| `TST.CommandDeleteCellsArchive#9` | `inverse_concurrent_cell_map` | Layout | Reference to the concurrent cell map that reverses the deletion. |

### `TST.CommandExtendTableIDHistoryArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandExtendTableIDHistoryArchive#1` | `super` | Layout | Nested `TSK.CommandArchive` carrying shared command metadata. |
| `TST.CommandExtendTableIDHistoryArchive#2` | `rewrite_spec` | Layout | `TST.FormulaRewriteSpecArchive` describing table-identity reference translation. |
| `TST.CommandExtendTableIDHistoryArchive#3` | `table_uid_history_rollback` | Layout | Table-UUID history mapping used to roll back the extension. |

### `TST.CommandJustForNotifyingArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandJustForNotifyingArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandJustForNotifyingArchive#2` | `change_descriptor_type` | Layout | Numeric change-descriptor type sent to observers. This command carries no cell diff. |

### `TST.CommandMoveCellsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandMoveCellsArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandMoveCellsArchive#2` | `dst_table_info_id_path` | Layout | UUID path identifying the destination table. |
| `TST.CommandMoveCellsArchive#3` | `src_uid_range` | Layout | Source rectangle expressed as column and row UUID lists. |
| `TST.CommandMoveCellsArchive#4` | `dst_uid_range` | Layout | Destination rectangle expressed as column and row UUID lists. |
| `TST.CommandMoveCellsArchive#5` | `table_dimension` | Layout | Row/column dimension along which the move is interpreted. |
| `TST.CommandMoveCellsArchive#6` | `src_cell_map` | Layout | Reference to the source cell map moved by the command. |
| `TST.CommandMoveCellsArchive#7` | `dst_cell_map` | Layout | Reference to the destination cell map produced by the move. |
| `TST.CommandMoveCellsArchive#8` | `dst_cell_styles_container` | Layout | Reference to the destination table’s default-cell-style container. |
| `TST.CommandMoveCellsArchive#9` | `src_undo_cell_map` | Layout | Reference to the source-side cell map used for undo. |
| `TST.CommandMoveCellsArchive#10` | `dst_undo_cell_map` | Layout | Reference to the destination-side cell map used for undo. |
| `TST.CommandMoveCellsArchive#11` | `dst_merge_owner_rollback_index` | Layout | Index identifying the destination merge-owner rollback entry. |
| `TST.CommandMoveCellsArchive#12` | `formula_rewrite_commands` | Layout | References to formula-rewrite commands required by the move. |
| `TST.CommandMoveCellsArchive#13` | `merge_action_to_restore` | Layout | Merge operation that must be restored when undoing the move. |
| `TST.CommandMoveCellsArchive#14` | `comment_cell_uids_to_restore` | Layout | Cell UUIDs whose comments must be restored when undoing the move. |
| `TST.CommandMoveCellsArchive#15` | `comment_storages_to_restore` | Layout | References to comment-storage objects restored by undo. |

### `TST.CommandPostflightSetCellArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandPostflightSetCellArchive#3` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandPostflightSetCellArchive#4` | `childcommandundo` | Layout | Reference to the child-command undo record for the edit. |
| `TST.CommandPostflightSetCellArchive#6` | `editing_cell` | Layout | Cell state before the postflight edit is committed. |
| `TST.CommandPostflightSetCellArchive#7` | `new_cell` | Layout | Cell state after the postflight edit is committed. |
| `TST.CommandPostflightSetCellArchive#8` | `editing_storage` | Layout | Reference to the storage being edited. |
| `TST.CommandPostflightSetCellArchive#9` | `last_column_hit_by_tap` | Layout | Column index most recently hit by the editing tap. |
| `TST.CommandPostflightSetCellArchive#10` | `cell_uid` | Layout | Row/column UUID coordinate of the edited cell. |

### `TST.CommandSetFormulaTokenizationArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetFormulaTokenizationArchive#1` | `super` | Layout | Nested `TSK.CommandArchive` carrying shared command metadata. |
| `TST.CommandSetFormulaTokenizationArchive#2` | `tokenization` | Layout | Whether formula tokenization is enabled. |

### `TST.CommandSetNowArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetNowArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. This command has no additional payload. |

### `TST.CommandSetPencilAnnotationsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetPencilAnnotationsArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandSetPencilAnnotationsArchive#2` | `annotations` | Layout | References to the forward pencil-annotation objects. |
| `TST.CommandSetPencilAnnotationsArchive#3` | `formulas` | Layout | Forward formulas associated with the annotations. |
| `TST.CommandSetPencilAnnotationsArchive#4` | `formula_indexes` | Layout | Indices associating forward formulas with annotation entries. |
| `TST.CommandSetPencilAnnotationsArchive#5` | `inverse_formulas` | Layout | Inverse formulas used to undo the annotation change. |
| `TST.CommandSetPencilAnnotationsArchive#6` | `inverse_formula_indexes` | Layout | Indices associating inverse formulas with annotation entries. |
| `TST.CommandSetPencilAnnotationsArchive#7` | `rollback_index` | Layout | Rollback index for the annotation change. |

### `TST.CommandSetStorageLanguageArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetStorageLanguageArchive#1` | `super` | Layout | Nested `TSK.CommandArchive` carrying shared command metadata. |
| `TST.CommandSetStorageLanguageArchive#2` | `storage` | Layout | Reference to the text storage whose language changes. |
| `TST.CommandSetStorageLanguageArchive#3` | `language` | Layout | Language identifier assigned to the storage range. |
| `TST.CommandSetStorageLanguageArchive#4` | `range_location` | Layout | Start of the affected range in the storage’s native text-index units. The schema does not declare the unit. |
| `TST.CommandSetStorageLanguageArchive#5` | `range_length` | Layout | Length of the affected range in the storage’s native text-index units. The schema does not declare the unit. |
| `TST.CommandSetStorageLanguageArchive#6` | `undo_transaction` | Layout | Text undo transaction for restoring the prior language metadata. |

### `TST.CommandSetStructuredTextImportRecordArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetStructuredTextImportRecordArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandSetStructuredTextImportRecordArchive#2` | `new_import_record` | Layout | Structured-text import record after the change. |
| `TST.CommandSetStructuredTextImportRecordArchive#3` | `old_import_record` | Layout | Structured-text import record before the change, for undo. |

### `TST.CommandSetWasCutArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetWasCutArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandSetWasCutArchive#2` | `from_table_uid` | Layout | Source table UUID associated with the current cut state. |
| `TST.CommandSetWasCutArchive#3` | `prev_from_table_uid` | Layout | Previous source table UUID for undo. |
| `TST.CommandSetWasCutArchive#4` | `was_cut` | Layout | New was-cut state. |
| `TST.CommandSetWasCutArchive#5` | `prev_was_cut` | Layout | Previous was-cut state for undo. |
| `TST.CommandSetWasCutArchive#6` | `from_group_by_uid` | Layout | Source group-by UUID associated with the current cut state. |
| `TST.CommandSetWasCutArchive#7` | `prev_from_group_by_uid` | Layout | Previous source group-by UUID for undo. |

### `TST.CommandTextPreflightInsertCellArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandTextPreflightInsertCellArchive#3` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandTextPreflightInsertCellArchive#6` | `coalesced_textcommand` | Layout | Reference to a text command coalesced with this preflight command. |
| `TST.CommandTextPreflightInsertCellArchive#8` | `postflightcommand` | Layout | Reference to the postflight command completing the cell edit. |
| `TST.CommandTextPreflightInsertCellArchive#9` | `grouped_with_postflight` | Layout | Whether this preflight command is grouped with its postflight command. |
| `TST.CommandTextPreflightInsertCellArchive#10` | `editing_cell` | Layout | Cell state captured during the preflight edit. |
| `TST.CommandTextPreflightInsertCellArchive#11` | `editing_storage` | Layout | Reference to the storage being edited. |
| `TST.CommandTextPreflightInsertCellArchive#12` | `last_column_hit_by_tap` | Layout | Column index most recently hit by the editing tap. |
| `TST.CommandTextPreflightInsertCellArchive#13` | `cell_uid` | Layout | Row/column UUID coordinate of the cell being edited. |
| `TST.CommandTextPreflightInsertCellArchive#14` | `archived_initial_selection_path` | Layout | Selection-path archive captured before the edit. |

### `TST.FormulaEditingCommandGroupArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.FormulaEditingCommandGroupArchive#1` | `super` | Layout | Nested `TSK.ProgressiveCommandGroupArchive` carrying the grouped formula-edit commands. |
| `TST.FormulaEditingCommandGroupArchive#2` | `undoSelectionValid` | Layout | Whether the saved undo selection is valid. |
| `TST.FormulaEditingCommandGroupArchive#3` | `undoSelectionStart` | Layout | Start position of the saved undo selection. |
| `TST.FormulaEditingCommandGroupArchive#4` | `undoSelectionLength` | Layout | Length of the saved undo selection. |
| `TST.FormulaEditingCommandGroupArchive#5` | `undoActiveToken` | Layout | Active formula token in the saved undo selection. |
| `TST.FormulaEditingCommandGroupArchive#6` | `redoSelectionValid` | Layout | Whether the saved redo selection is valid. |
| `TST.FormulaEditingCommandGroupArchive#7` | `redoSelectionStart` | Layout | Start position of the saved redo selection. |
| `TST.FormulaEditingCommandGroupArchive#8` | `redoSelectionLength` | Layout | Length of the saved redo selection. |
| `TST.FormulaEditingCommandGroupArchive#9` | `redoActiveToken` | Layout | Active formula token in the saved redo selection. |

### `TST.FormulaEditingCommandSelectionBehaviorArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.FormulaEditingCommandSelectionBehaviorArchive#1` | `super` | Layout | Nested `TSK.CommandSelectionBehaviorArchive` carrying selection-path and flag state. |
| `TST.FormulaEditingCommandSelectionBehaviorArchive#2` | `undoActiveToken` | Layout | Active formula token restored by undo. |
| `TST.FormulaEditingCommandSelectionBehaviorArchive#3` | `redoActiveToken` | Layout | Active formula token restored by redo. |

### `TST.TableCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TableCommandArchive#1` | `super` | Layout | Nested `TSK.CommandArchive` carrying the shared undo/redo, grouping, remote, and server-origin metadata. |
| `TST.TableCommandArchive#2` | `table_info_id_path` | Layout | UUID path identifying the table targeted by this command, including any containing hierarchy. |
| `TST.TableCommandArchive#3` | `commandname` | Layout | Command name stored for this table command. |
| `TST.TableCommandArchive#4` | `default_cell_styles_container` | Layout | Reference to the table’s default-cell-style container used by the command. |
| `TST.TableCommandArchive#5` | `timestamp` | Layout | Current command timestamp retained with the table command. |
| `TST.TableCommandArchive#6` | `random_seed_lo` | Layout | Low 32 bits of the command’s random seed. |
| `TST.TableCommandArchive#7` | `random_seed_hi` | Layout | High 32 bits of the command’s random seed. |
| `TST.TableCommandArchive#8` | `is_inverse` | Layout | Whether this command record represents the inverse/undo direction. |
| `TST.TableCommandArchive#9` | `old_timestamp` | Layout | Prior command timestamp retained for inverse/undo processing. |
| `TST.TableCommandArchive#10` | `old_random_seed` | Layout | Prior random seed retained for inverse/undo processing. |

### `TST.TableCommandSelectionBehaviorArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TableCommandSelectionBehaviorArchive#1` | `super` | Layout | Nested `TSK.CommandSelectionBehaviorArchive` carrying selection-path and flag state. |
| `TST.TableCommandSelectionBehaviorArchive#2` | `table_info` | Layout | Reference to the table targeted by the selection behavior. |
| `TST.TableCommandSelectionBehaviorArchive#3` | `last_column_uid_hit_by_tap` | Layout | UUID of the last column hit by the editing tap. |
| `TST.TableCommandSelectionBehaviorArchive#4` | `invalidate_comments` | Layout | Numeric comment-invalidation mode/code for the selection behavior. |

## Format changes

### `TST.CommandMutateCellFormatArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandMutateCellFormatArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandMutateCellFormatArchive#2` | `cell_uid_list` | Layout | `TST.CellUIDListArchive` selecting cells whose format is mutated. |
| `TST.CommandMutateCellFormatArchive#3` | `inverse_cell_diff_map` | Layout | Reference to the inverse cell-difference map for undoing the format mutation. |
| `TST.CommandMutateCellFormatArchive#4` | `whole_format_diff_map` | Layout | Reference to a complete format-difference map for the affected cells. |
| `TST.CommandMutateCellFormatArchive#5` | `intended_format_type` | Layout | Numeric format-type code the mutation is intended to set. |

### `TST.CommandReplaceCustomFormatArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandReplaceCustomFormatArchive#1` | `undo_diff_map` | Layout | Reference to the diff map that restores the prior custom format. |
| `TST.CommandReplaceCustomFormatArchive#2` | `commit_diff_map` | Layout | Reference to the diff map committed for the replacement custom format. |
| `TST.CommandReplaceCustomFormatArchive#6` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |

### `TST.CommandSetAutomaticDurationUnitsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetAutomaticDurationUnitsArchive#1` | `super` | Layout | Nested `TST.CommandMutateCellFormatArchive` carrying the affected cells, format diff, and intended format type. |
| `TST.CommandSetAutomaticDurationUnitsArchive#4` | `automatic_units` | Layout | Whether duration formatting uses automatic units. |

### `TST.CommandSetBaseArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetBaseArchive#1` | `super` | Layout | Nested `TST.CommandMutateCellFormatArchive` carrying the affected cells, format diff, and intended format type. |
| `TST.CommandSetBaseArchive#2` | `base` | Layout | Numeric base/radix selected for the format. |

### `TST.CommandSetBasePlacesArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetBasePlacesArchive#1` | `super` | Layout | Nested `TST.CommandMutateCellFormatArchive` carrying the affected cells, format diff, and intended format type. |
| `TST.CommandSetBasePlacesArchive#2` | `base_places` | Layout | Number of base places selected for the format. |

### `TST.CommandSetBaseUseMinusSignArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetBaseUseMinusSignArchive#1` | `super` | Layout | Nested `TST.CommandMutateCellFormatArchive` carrying the affected cells, format diff, and intended format type. |
| `TST.CommandSetBaseUseMinusSignArchive#2` | `base_use_minus_sign` | Layout | Whether base-format negative values use a minus sign. |

### `TST.CommandSetCurrencyCodeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetCurrencyCodeArchive#1` | `super` | Layout | Nested `TST.CommandMutateCellFormatArchive` carrying the affected cells, format diff, and intended format type. |
| `TST.CommandSetCurrencyCodeArchive#2` | `currency_code` | Layout | Currency code selected for the format. |

### `TST.CommandSetDateTimeFormatArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetDateTimeFormatArchive#1` | `super` | Layout | Nested `TST.CommandMutateCellFormatArchive` carrying the affected cells, format diff, and intended format type. |
| `TST.CommandSetDateTimeFormatArchive#2` | `date_format_string` | Layout | Date-format pattern selected for the format. |
| `TST.CommandSetDateTimeFormatArchive#3` | `time_format_string` | Layout | Time-format pattern selected for the format. |

### `TST.CommandSetDurationStyleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetDurationStyleArchive#1` | `super` | Layout | Nested `TST.CommandMutateCellFormatArchive` carrying the affected cells, format diff, and intended format type. |
| `TST.CommandSetDurationStyleArchive#2` | `duration_style` | Layout | Duration display-style code. |

### `TST.CommandSetDurationUnitSmallestLargestArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetDurationUnitSmallestLargestArchive#1` | `super` | Layout | Nested `TST.CommandMutateCellFormatArchive` carrying the affected cells, format diff, and intended format type. |
| `TST.CommandSetDurationUnitSmallestLargestArchive#2` | `smallest_unit` | Layout | Smallest duration unit permitted by the format. |
| `TST.CommandSetDurationUnitSmallestLargestArchive#3` | `largest_unit` | Layout | Largest duration unit permitted by the format. |

### `TST.CommandSetFractionAccuracyArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetFractionAccuracyArchive#1` | `super` | Layout | Nested `TST.CommandMutateCellFormatArchive` carrying the affected cells, format diff, and intended format type. |
| `TST.CommandSetFractionAccuracyArchive#2` | `fraction_accuracy` | Layout | Fraction accuracy setting selected for the format. |

### `TST.CommandSetNegativeNumberStyleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetNegativeNumberStyleArchive#1` | `super` | Layout | Nested `TST.CommandMutateCellFormatArchive` carrying the affected cells, format diff, and intended format type. |
| `TST.CommandSetNegativeNumberStyleArchive#2` | `negative_number_style` | Layout | Numeric style code for displaying negative numbers. |

### `TST.CommandSetNumberOfDecimalPlacesArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetNumberOfDecimalPlacesArchive#1` | `super` | Layout | Nested `TST.CommandMutateCellFormatArchive` carrying the affected cells, format diff, and intended format type. |
| `TST.CommandSetNumberOfDecimalPlacesArchive#2` | `decimal_places` | Layout | Number of decimal places selected for the format. |

### `TST.CommandSetRangeControlMinMaxIncArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetRangeControlMinMaxIncArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandSetRangeControlMinMaxIncArchive#2` | `minimum` | Layout | New minimum value for the cell range control, when present. |
| `TST.CommandSetRangeControlMinMaxIncArchive#3` | `maximum` | Layout | New maximum value for the cell range control, when present. |
| `TST.CommandSetRangeControlMinMaxIncArchive#4` | `increment` | Layout | New increment/step value for the cell range control, when present. |
| `TST.CommandSetRangeControlMinMaxIncArchive#5` | `cell_diff_map` | Layout | Reference to cell-format/control changes caused by the update. |
| `TST.CommandSetRangeControlMinMaxIncArchive#6` | `cell_uid_list` | Layout | `TST.CellUIDListArchive` selecting cells whose range controls change. |
| `TST.CommandSetRangeControlMinMaxIncArchive#7` | `inverse_cell_diff_map` | Layout | Reference to the inverse changes used by undo. |
| `TST.CommandSetRangeControlMinMaxIncArchive#8` | `is_first_commit` | Layout | Whether this is the first commit of the range-control edit. |

### `TST.CommandSetShowThousandsSeparatorArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetShowThousandsSeparatorArchive#1` | `super` | Layout | Nested `TST.CommandMutateCellFormatArchive` carrying the affected cells, format diff, and intended format type. |
| `TST.CommandSetShowThousandsSeparatorArchive#2` | `show_thousands_separator` | Layout | Whether thousands separators are displayed. |

### `TST.CommandSetUseAccountingStyleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetUseAccountingStyleArchive#1` | `super` | Layout | Nested `TST.CommandMutateCellFormatArchive` carrying the affected cells, format diff, and intended format type. |
| `TST.CommandSetUseAccountingStyleArchive#2` | `use_accounting_style` | Layout | Whether accounting-style formatting is used. |

## Merges and axes

A merge can have both an undo map at `TST.CommandMergeArchive#3`
and a commit map at tag 6. Unmerge takes UUID rectangles. For a
transpose, distinguish the original map at tag 3 from the transposed
map at tag 8. The command also retains widths and heights, ineligible
merges and references needed to undo formula rewrites.

### `TST.CommandCategoryResizeColumnOrRowArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandCategoryResizeColumnOrRowArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandCategoryResizeColumnOrRowArchive#2` | `category_row_sizes` | Layout | New sizes for category rows. |
| `TST.CommandCategoryResizeColumnOrRowArchive#3` | `category_row_sizes_for_undo` | Layout | Prior sizes for category rows, used by undo. |
| `TST.CommandCategoryResizeColumnOrRowArchive#4` | `category_label_row_sizes` | Layout | New sizes for category label rows. |
| `TST.CommandCategoryResizeColumnOrRowArchive#5` | `category_label_row_sizes_for_undo` | Layout | Prior sizes for category label rows, used by undo. |
| `TST.CommandCategoryResizeColumnOrRowArchive#6` | `category_column_size` | Layout | New size for the category column. |
| `TST.CommandCategoryResizeColumnOrRowArchive#7` | `category_column_size_for_undo` | Layout | Prior size for the category column, used by undo. |

### `TST.CommandChangeFreezeHeaderStateArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandChangeFreezeHeaderStateArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandChangeFreezeHeaderStateArchive#2` | `direction` | Layout | Table dimension whose freeze-header state changes (row or column). |
| `TST.CommandChangeFreezeHeaderStateArchive#3` | `new_freeze_state` | Layout | New freeze-header enabled state. |
| `TST.CommandChangeFreezeHeaderStateArchive#4` | `prev_freeze_state` | Layout | Previous freeze-header enabled state for undo. |

### `TST.CommandChangeTableAreaForColumnOrRowArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandChangeTableAreaForColumnOrRowArchive#1` | `super` | Layout | Nested `TST.CommandRowColumnRangeArchive` carrying the target rows/columns. |
| `TST.CommandChangeTableAreaForColumnOrRowArchive#2` | `table_area_transition` | Layout | Table-area transition applied to the selected rows/columns, such as header-to-body. |
| `TST.CommandChangeTableAreaForColumnOrRowArchive#3` | `cell_diff_map` | Layout | Reference to cell changes caused by the area transition. |
| `TST.CommandChangeTableAreaForColumnOrRowArchive#4` | `undo_cell_diff_map` | Layout | Reference to cell changes used to undo the area transition. |
| `TST.CommandChangeTableAreaForColumnOrRowArchive#5` | `undo_commands` | Layout | Reference to commands used to undo the area transition. |
| `TST.CommandChangeTableAreaForColumnOrRowArchive#6` | `action_string` | Layout | User-facing action description retained with the command. |

### `TST.CommandHideShowArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandHideShowArchive#1` | `super` | Layout | Nested `TST.CommandRowColumnRangeArchive` carrying the target table and row/column selection. |
| `TST.CommandHideShowArchive#2` | `hide_show_action` | Layout | Hide or show action applied to the selected rows/columns. |
| `TST.CommandHideShowArchive#3` | `hiding_action` | Layout | Numeric hiding-action code accompanying hide_show_action. |
| `TST.CommandHideShowArchive#4` | `hide_show_action_for_undo` | Layout | Hide or show actions required to undo the command, aligned with the selected rows/columns. |

### `TST.CommandInsertColumnsOrRowsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandInsertColumnsOrRowsArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandInsertColumnsOrRowsArchive#2` | `bundle` | Layout | `TST.ColumnRowBundleArchive` describing the inserted rows/columns, order, types, and metadata. |
| `TST.CommandInsertColumnsOrRowsArchive#4` | `undo_commands` | Layout | Reference to commands used to undo the insertion. |
| `TST.CommandInsertColumnsOrRowsArchive#6` | `sort_order` | Layout | Sort order that accompanies the inserted rows/columns. |
| `TST.CommandInsertColumnsOrRowsArchive#7` | `filter_set` | Layout | Reference to the filter set affected by the insertion. |
| `TST.CommandInsertColumnsOrRowsArchive#8` | `should_edge_expand_formula_ranges` | Layout | Whether formula ranges should expand at the inserted edge. |
| `TST.CommandInsertColumnsOrRowsArchive#9` | `was_categorized` | Layout | Whether the table had categories before insertion. |
| `TST.CommandInsertColumnsOrRowsArchive#10` | `undo_order` | Layout | Row/column UUID order used to undo the insertion. |
| `TST.CommandInsertColumnsOrRowsArchive#11` | `src_row_column_uid` | Layout | UUID of the source row/column at the insertion point. |
| `TST.CommandInsertColumnsOrRowsArchive#12` | `opp_row_column_uid` | Layout | UUID of the opposite/adjacent row/column at the insertion point. |
| `TST.CommandInsertColumnsOrRowsArchive#13` | `undo_bundle` | Layout | `TST.ColumnRowBundleArchive` describing the rows/columns restored by undo. |
| `TST.CommandInsertColumnsOrRowsArchive#14` | `group_sort_order` | Layout | Group sort order that accompanies the inserted rows/columns. |
| `TST.CommandInsertColumnsOrRowsArchive#15` | `concurrent_cell_map` | Layout | Reference to the concurrent cell map for inserted rows/columns. |
| `TST.CommandInsertColumnsOrRowsArchive#16` | `categories_cell_map` | Layout | Reference to the category-summary cell map for inserted rows/columns. |
| `TST.CommandInsertColumnsOrRowsArchive#17` | `undo_concurrent_cell_map` | Layout | Reference to the concurrent cell map used to undo insertion. |
| `TST.CommandInsertColumnsOrRowsArchive#18` | `undo_categories_cell_map` | Layout | Reference to the category-summary map used to undo insertion. |

### `TST.CommandInverseMergeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandInverseMergeArchive#1` | `super` | Layout | Nested `TST.CommandApplyCellMapArchive` carrying the inverse cell-map application. |
| `TST.CommandInverseMergeArchive#2` | `merge_source_cell_uid` | Layout | UUID coordinate of the source cell for the inverse merge. |

### `TST.CommandMergeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandMergeArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandMergeArchive#2` | `cell_uid_list` | Layout | `TST.CellUIDListArchive` selecting the cells to merge. |
| `TST.CommandMergeArchive#3` | `undo_cell_map` | Layout | Reference to the cell map used to undo the merge. |
| `TST.CommandMergeArchive#4` | `undo_formula_rewrite_command` | Layout | Reference to formula-rewrite work used by undo. |
| `TST.CommandMergeArchive#5` | `merge_owner_rollback` | Layout | Index identifying merge-owner state to restore on rollback. |
| `TST.CommandMergeArchive#6` | `commit_cell_map` | Layout | Reference to the cell map committed by the merge. |

### `TST.CommandMoveColumnsOrRowsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandMoveColumnsOrRowsArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandMoveColumnsOrRowsArchive#2` | `dest_uid` | Layout | UUID of the destination row/column relative to which the move is made. |
| `TST.CommandMoveColumnsOrRowsArchive#3` | `before` | Layout | Whether moved rows/columns are placed before dest_uid. |
| `TST.CommandMoveColumnsOrRowsArchive#4` | `undo_dest_uid` | Layout | Destination UUID used to reverse the move. |
| `TST.CommandMoveColumnsOrRowsArchive#5` | `undo_before` | Layout | Before/after placement flag used to reverse the move. |
| `TST.CommandMoveColumnsOrRowsArchive#6` | `uids` | Layout | UUIDs of the rows/columns being moved, in move order. |
| `TST.CommandMoveColumnsOrRowsArchive#7` | `direction` | Layout | Whether the moved items are rows or columns. |
| `TST.CommandMoveColumnsOrRowsArchive#8` | `formula_rewrite_command` | Layout | Reference to formula-rewrite work associated with the move. |

### `TST.CommandRemoveColumnsOrRowsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandRemoveColumnsOrRowsArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandRemoveColumnsOrRowsArchive#2` | `bundle` | Layout | `TST.ColumnRowBundleArchive` describing the removed rows/columns, order, types, and metadata. |
| `TST.CommandRemoveColumnsOrRowsArchive#5` | `undo_filter_set` | Layout | Reference to the filter set restored by undo. |
| `TST.CommandRemoveColumnsOrRowsArchive#6` | `undo_sort_order` | Layout | Sort order restored by undo. |
| `TST.CommandRemoveColumnsOrRowsArchive#7` | `formula_rewrite_command_for_undo` | Layout | Reference to the formula-rewrite command used by undo. |
| `TST.CommandRemoveColumnsOrRowsArchive#8` | `inverse_should_edge_expand_formula_ranges` | Layout | Inverse value of the formula-range edge-expansion setting. |
| `TST.CommandRemoveColumnsOrRowsArchive#9` | `undo_order` | Layout | Row/column UUID order used to undo the removal. |
| `TST.CommandRemoveColumnsOrRowsArchive#10` | `undo_group_sort_order` | Layout | Group sort order restored by undo. |
| `TST.CommandRemoveColumnsOrRowsArchive#11` | `concurrent_cell_map` | Layout | Reference to the concurrent cell map for the removed rows/columns. |
| `TST.CommandRemoveColumnsOrRowsArchive#12` | `categories_cell_map` | Layout | Reference to the category-summary cell map for the removal. |
| `TST.CommandRemoveColumnsOrRowsArchive#13` | `undo_concurrent_cell_map` | Layout | Reference to the concurrent cell map used to undo removal. |
| `TST.CommandRemoveColumnsOrRowsArchive#14` | `undo_categories_cell_map` | Layout | Reference to the category-summary map used to undo removal. |

### `TST.CommandResizeColumnOrRowArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandResizeColumnOrRowArchive#1` | `super` | Layout | Nested `TST.CommandRowColumnRangeArchive` carrying the target table and row/column selection. |
| `TST.CommandResizeColumnOrRowArchive#2` | `sizes` | Layout | New size for each selected row or column, in declaration order. |
| `TST.CommandResizeColumnOrRowArchive#3` | `sizes_for_undo` | Layout | Prior size for each selected row or column, in declaration order. |

### `TST.CommandRowColumnRangeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandRowColumnRangeArchive#1` | `super` | Layout | Nested `TST.TableCommandArchive` carrying the target table and row/column selection. |
| `TST.CommandRowColumnRangeArchive#2` | `uids` | Layout | UUIDs of the rows or columns targeted by the command. |
| `TST.CommandRowColumnRangeArchive#3` | `is_row` | Layout | True when `uids` identifies rows, false when it identifies columns. |

### `TST.CommandSetRepeatingHeaderEnabledArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetRepeatingHeaderEnabledArchive#1` | `repeating_header_enabled` | Layout | New repeating-header enabled state. |
| `TST.CommandSetRepeatingHeaderEnabledArchive#2` | `direction` | Layout | Table dimension whose repeating-header state changes. |
| `TST.CommandSetRepeatingHeaderEnabledArchive#3` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandSetRepeatingHeaderEnabledArchive#4` | `prev_repeating_header_enabled` | Layout | Previous repeating-header enabled state for undo. |

### `TST.CommandTransposeTableArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandTransposeTableArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandTransposeTableArchive#2` | `original_table_range` | Layout | Original table range, with explicit row/column coordinates and dimensions. |
| `TST.CommandTransposeTableArchive#3` | `original_cell_map` | Layout | Reference to the cell map before transpose. |
| `TST.CommandTransposeTableArchive#4` | `original_footer_row_count` | Layout | Number of footer rows before transpose. |
| `TST.CommandTransposeTableArchive#5` | `original_column_widths` | Layout | Column widths before transpose, in column order. |
| `TST.CommandTransposeTableArchive#6` | `original_row_heights` | Layout | Row heights before transpose, in row order. |
| `TST.CommandTransposeTableArchive#7` | `ineligible_merge_list` | Layout | Cell ranges whose merges cannot be transposed. |
| `TST.CommandTransposeTableArchive#8` | `transposed_cell_map` | Layout | Reference to the cell map after transpose. |
| `TST.CommandTransposeTableArchive#9` | `undo_formula_rewrite_command` | Layout | Reference to formula-rewrite work used by undo. |
| `TST.CommandTransposeTableArchive#10` | `rich_text_subcommands` | Layout | Reference to rich-text subcommands needed by transpose. |
| `TST.CommandTransposeTableArchive#11` | `column_restore_data` | Layout | Column UUIDs and metadata saved for restoration. |
| `TST.CommandTransposeTableArchive#12` | `row_restore_data` | Layout | Row UUIDs and metadata saved for restoration. |

### `TST.CommandUnmergeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandUnmergeArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandUnmergeArchive#2` | `unmerge_uid_ranges` | Layout | UUID rectangles identifying ranges to unmerge. |
| `TST.CommandUnmergeArchive#3` | `undo_cell_map` | Layout | Reference to the cell map used to undo the unmerge. |
| `TST.CommandUnmergeArchive#4` | `undo_formula_rewrite_command` | Layout | Reference to formula-rewrite work used by undo. |

## Rewriting references

The target of a rewrite might be a filter, a pivot owner, a conditional
style or a formula in a table. Use the enclosing operation to interpret
the [rewrite specification](table-values.md). A coordinate change can
affect expressions outside the cells being moved.

### `TST.CommandRewriteCategoryFormulasArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandRewriteCategoryFormulasArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandRewriteCategoryFormulasArchive#2` | `rewrite_spec` | Layout | `TST.FormulaRewriteSpecArchive` describing the reference translation to perform. |
| `TST.CommandRewriteCategoryFormulasArchive#3` | `formulas_to_rewrite` | Layout | `TSCE.FormulasForUndoArchive` containing formulas whose references are rewritten. |

### `TST.CommandRewriteConditionalStylesForRewriteSpecArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandRewriteConditionalStylesForRewriteSpecArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandRewriteConditionalStylesForRewriteSpecArchive#2` | `rewrite_spec` | Layout | `TST.FormulaRewriteSpecArchive` describing the reference translation to perform. |
| `TST.CommandRewriteConditionalStylesForRewriteSpecArchive#3` | `formulas_to_rewrite` | Layout | Optional `TSCE.FormulasForUndoArchive` containing formulas whose references are rewritten. |
| `TST.CommandRewriteConditionalStylesForRewriteSpecArchive#4` | `conditional_style_sets` | Layout | Cell-reference/object pairs identifying conditional-style sets to rewrite. |

### `TST.CommandRewriteFilterFormulasForRewriteSpecArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandRewriteFilterFormulasForRewriteSpecArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandRewriteFilterFormulasForRewriteSpecArchive#2` | `filter_set` | Layout | Reference to the filter set whose formulas are rewritten. |
| `TST.CommandRewriteFilterFormulasForRewriteSpecArchive#3` | `rewrite_spec` | Layout | `TST.FormulaRewriteSpecArchive` describing the reference translation to perform. |

### `TST.CommandRewriteFilterFormulasForTableResizeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandRewriteFilterFormulasForTableResizeArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |

### `TST.CommandRewriteFormulasForTransposeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandRewriteFormulasForTransposeArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandRewriteFormulasForTransposeArchive#2` | `rewrite_spec` | Layout | `TST.FormulaRewriteSpecArchive` describing the reference translation to perform. |
| `TST.CommandRewriteFormulasForTransposeArchive#3` | `formulas_to_rewrite` | Layout | `TSCE.FormulasForUndoArchive` containing formulas whose references are rewritten. |
| `TST.CommandRewriteFormulasForTransposeArchive#4` | `warningset_map` | Layout | Import-warning sets keyed by cell reference and carried through transpose. |

### `TST.CommandRewriteHiddenStatesForGroupByChangeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandRewriteHiddenStatesForGroupByChangeArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandRewriteHiddenStatesForGroupByChangeArchive#2` | `group_by_change` | Layout | Group-by change information driving hidden-state rewriting. |
| `TST.CommandRewriteHiddenStatesForGroupByChangeArchive#3` | `collapsed_state` | Layout | Expanded/collapsed state retained while hidden states are rewritten. |

### `TST.CommandRewriteMergeFormulasArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandRewriteMergeFormulasArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandRewriteMergeFormulasArchive#2` | `rewrite_spec` | Layout | `TST.FormulaRewriteSpecArchive` describing the reference translation to perform. |
| `TST.CommandRewriteMergeFormulasArchive#3` | `formulas_to_rewrite` | Layout | `TSCE.FormulasForUndoArchive` containing formulas whose references are rewritten. |

### `TST.CommandRewritePencilAnnotationFormulasArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandRewritePencilAnnotationFormulasArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandRewritePencilAnnotationFormulasArchive#2` | `rewrite_spec` | Layout | `TST.FormulaRewriteSpecArchive` describing the reference translation. |
| `TST.CommandRewritePencilAnnotationFormulasArchive#3` | `formulas_to_rewrite` | Layout | `TSCE.FormulasForUndoArchive` containing annotation formulas to rewrite. |
| `TST.CommandRewritePencilAnnotationFormulasArchive#4` | `annotations_for_undo` | Layout | Annotation/index pairs identifying annotations restored by undo. |

### `TST.CommandRewritePencilAnnotationFormulasArchive.AnnotationPair`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandRewritePencilAnnotationFormulasArchive.AnnotationPair#1` | `index` | Layout | Index of the annotation entry. |
| `TST.CommandRewritePencilAnnotationFormulasArchive.AnnotationPair#2` | `annotation` | Layout | Reference to the annotation at index. |

### `TST.CommandRewritePivotOwnerFormulasArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandRewritePivotOwnerFormulasArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandRewritePivotOwnerFormulasArchive#2` | `rewrite_spec` | Layout | `TST.FormulaRewriteSpecArchive` describing the reference translation to perform. |
| `TST.CommandRewritePivotOwnerFormulasArchive#3` | `formulas_to_rewrite` | Layout | `TSCE.FormulasForUndoArchive` containing formulas whose references are rewritten. |

### `TST.CommandRewriteSortOrderForRewriteSpecArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandRewriteSortOrderForRewriteSpecArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandRewriteSortOrderForRewriteSpecArchive#2` | `rewrite_spec` | Layout | `TST.FormulaRewriteSpecArchive` describing the reference translation to perform. |
| `TST.CommandRewriteSortOrderForRewriteSpecArchive#3` | `old_sort_order` | Layout | Prior sort order for undo. |
| `TST.CommandRewriteSortOrderForRewriteSpecArchive#4` | `new_sort_order` | Layout | Updated sort order after formula-reference rewriting. |

### `TST.CommandRewriteSortOrderForTableResizeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandRewriteSortOrderForTableResizeArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandRewriteSortOrderForTableResizeArchive#2` | `old_sort_order` | Layout | Prior sort order before resize-related rewriting. |
| `TST.CommandRewriteSortOrderForTableResizeArchive#3` | `new_sort_order` | Layout | Sort order after resize-related rewriting. |

### `TST.CommandRewriteTableFormulasForRewriteSpecArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandRewriteTableFormulasForRewriteSpecArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandRewriteTableFormulasForRewriteSpecArchive#2` | `rewrite_spec` | Layout | `TST.FormulaRewriteSpecArchive` describing the reference translation to perform. |
| `TST.CommandRewriteTableFormulasForRewriteSpecArchive#3` | `formulas_to_rewrite` | Layout | `TSCE.FormulasForUndoArchive` containing formulas whose references are rewritten. |

### `TST.CommandRewriteTrackedReferencesArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandRewriteTrackedReferencesArchive#1` | `super` | Layout | Nested `TSK.CommandArchive` carrying shared command metadata. |
| `TST.CommandRewriteTrackedReferencesArchive#2` | `rewrite_spec` | Layout | `TST.FormulaRewriteSpecArchive` describing tracked-reference translation. |

## Filters, sorting, categories and pivots

### `TST.CommandCategoryChangeSummaryAggregateType`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandCategoryChangeSummaryAggregateType#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandCategoryChangeSummaryAggregateType#2` | `aggregate_type` | Layout | New aggregate-function type for the summary column. |
| `TST.CommandCategoryChangeSummaryAggregateType#3` | `undo_aggregate_type` | Layout | Prior aggregate-function type for undo. |
| `TST.CommandCategoryChangeSummaryAggregateType#4` | `column_uid` | Layout | UUID of the summary column whose aggregate changes. |
| `TST.CommandCategoryChangeSummaryAggregateType#5` | `group_level` | Layout | Category/group nesting level at which the aggregate changes. |

### `TST.CommandCategoryCollapseExpandGroupArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandCategoryCollapseExpandGroupArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandCategoryCollapseExpandGroupArchive#2` | `is_collapsing` | Layout | True to collapse the group, false to expand it. |
| `TST.CommandCategoryCollapseExpandGroupArchive#3` | `grouping_columns` | Layout | Grouping-column definitions for the affected category groups. |
| `TST.CommandCategoryCollapseExpandGroupArchive#4` | `collapse_state` | Layout | New expanded/collapsed UUID state. |
| `TST.CommandCategoryCollapseExpandGroupArchive#5` | `undo_collapse_state` | Layout | Expanded/collapsed UUID state restored by undo. |

### `TST.CommandCategoryMoveRowsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandCategoryMoveRowsArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandCategoryMoveRowsArchive#2` | `action_type` | Layout | Numeric category-row move action code. |
| `TST.CommandCategoryMoveRowsArchive#3` | `category_row_order` | Layout | Category-row UUID order after the move. |
| `TST.CommandCategoryMoveRowsArchive#4` | `undo_category_row_order` | Layout | Category-row UUID order restored by undo. |
| `TST.CommandCategoryMoveRowsArchive#5` | `cell_diff_map` | Layout | Reference to cell changes caused by the category-row move. |
| `TST.CommandCategoryMoveRowsArchive#6` | `undo_cell_diff_map` | Layout | Reference to cell changes used to undo the category-row move. |
| `TST.CommandCategoryMoveRowsArchive#7` | `grouping_columns` | Layout | Grouping-column definitions governing the moved category rows. |

### `TST.CommandCategorySetGroupingColumnsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandCategorySetGroupingColumnsArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandCategorySetGroupingColumnsArchive#2` | `new_enabled_changing` | Layout | New integer state controlling the grouping-enabled change. |
| `TST.CommandCategorySetGroupingColumnsArchive#3` | `old_enabled_changing` | Layout | Previous integer state controlling the grouping-enabled change. |
| `TST.CommandCategorySetGroupingColumnsArchive#4` | `new_grouping_columns` | Layout | New ordered grouping-column definitions. |
| `TST.CommandCategorySetGroupingColumnsArchive#5` | `old_grouping_columns` | Layout | Previous ordered grouping-column definitions. |
| `TST.CommandCategorySetGroupingColumnsArchive#6` | `restore_base_order` | Layout | Whether undo/restore processing restores base row order. |
| `TST.CommandCategorySetGroupingColumnsArchive#7` | `base_row_order` | Layout | Base row UUID order saved for restore. |
| `TST.CommandCategorySetGroupingColumnsArchive#8` | `undo_restore_base_order` | Layout | Whether the inverse operation restores base row order. |
| `TST.CommandCategorySetGroupingColumnsArchive#9` | `undo_base_row_order` | Layout | Base row UUID order used by undo. |
| `TST.CommandCategorySetGroupingColumnsArchive#10` | `restore_view_order` | Layout | Whether processing restores view row order. |
| `TST.CommandCategorySetGroupingColumnsArchive#11` | `view_row_order` | Layout | View row UUID order saved for restore. |
| `TST.CommandCategorySetGroupingColumnsArchive#12` | `undo_restore_view_order` | Layout | Whether the inverse operation restores view row order. |
| `TST.CommandCategorySetGroupingColumnsArchive#13` | `undo_view_row_order` | Layout | View row UUID order used by undo. |
| `TST.CommandCategorySetGroupingColumnsArchive#14` | `collapse_state` | Layout | UUIDs of groups collapsed in the new state. |
| `TST.CommandCategorySetGroupingColumnsArchive#15` | `undo_collapse_state` | Layout | UUIDs of groups collapsed in the prior/undo state. |
| `TST.CommandCategorySetGroupingColumnsArchive#16` | `summary_change_state` | Layout | Summary-model state after the grouping-column change. |
| `TST.CommandCategorySetGroupingColumnsArchive#17` | `undo_summary_change_state` | Layout | Summary-model state restored by undo. |
| `TST.CommandCategorySetGroupingColumnsArchive#18` | `new_column_aggregates` | Layout | New column aggregate definitions. |
| `TST.CommandCategorySetGroupingColumnsArchive#19` | `old_column_aggregates` | Layout | Previous column aggregate definitions. |
| `TST.CommandCategorySetGroupingColumnsArchive#20` | `undo_set_enabled_rewrite_command` | Layout | Reference to the formula-rewrite command that undoes the enabled-state change. |
| `TST.CommandCategorySetGroupingColumnsArchive#21` | `undo_set_columns_rewrite_command` | Layout | Reference to the formula-rewrite command that undoes the grouping-column change. |
| `TST.CommandCategorySetGroupingColumnsArchive#22` | `force_restore_all_states` | Layout | Whether all saved grouping/order/collapse states must be restored. |
| `TST.CommandCategorySetGroupingColumnsArchive#23` | `cell_diff_map` | Layout | Reference to cell changes caused by the grouping-column change. |
| `TST.CommandCategorySetGroupingColumnsArchive#24` | `undo_cell_diff_map` | Layout | Reference to cell changes used to undo the grouping-column change. |
| `TST.CommandCategorySetGroupingColumnsArchive#25` | `undo_set_group_sort_order_command` | Layout | Reference to the command that undoes group sort-order changes. |

### `TST.CommandCategorySetLabelRowVisibility`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandCategorySetLabelRowVisibility#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandCategorySetLabelRowVisibility#2` | `group_level` | Layout | Category/group nesting level whose label-row visibility changes. |
| `TST.CommandCategorySetLabelRowVisibility#3` | `label_row_visibility` | Layout | New label-row visibility code. |
| `TST.CommandCategorySetLabelRowVisibility#4` | `undo_label_row_visibility` | Layout | Prior label-row visibility code for undo. |

### `TST.CommandCategoryWillChangeGroupValue`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandCategoryWillChangeGroupValue#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandCategoryWillChangeGroupValue#2` | `group_node_uid` | Layout | UUID of the group node whose value changes. |
| `TST.CommandCategoryWillChangeGroupValue#3` | `undo_group_node_uid` | Layout | Prior group-node UUID for undo. |
| `TST.CommandCategoryWillChangeGroupValue#4` | `group_value` | Layout | New group value. |
| `TST.CommandCategoryWillChangeGroupValue#5` | `undo_group_value` | Layout | Prior group value for undo. |
| `TST.CommandCategoryWillChangeGroupValue#6` | `rewrite_command_for_undo` | Layout | Reference to formula-rewrite work used by undo. |

### `TST.CommandPivotHideShowGrandTotalsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandPivotHideShowGrandTotalsArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandPivotHideShowGrandTotalsArchive#2` | `dimension` | Layout | Pivot row/column dimension whose grand totals change. |
| `TST.CommandPivotHideShowGrandTotalsArchive#3` | `is_hiding` | Layout | Whether grand totals are hidden in the new state. |
| `TST.CommandPivotHideShowGrandTotalsArchive#4` | `undo_is_hiding` | Layout | Prior grand-total hidden state for undo. |

### `TST.CommandPivotSetGroupingColumnOptionsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandPivotSetGroupingColumnOptionsArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandPivotSetGroupingColumnOptionsArchive#2` | `grouping_column_uid` | Layout | UUID of the pivot grouping column whose options change. |
| `TST.CommandPivotSetGroupingColumnOptionsArchive#3` | `non_sorting_flag` | Layout | Numeric flag controlling whether the grouping column participates in sorting. |
| `TST.CommandPivotSetGroupingColumnOptionsArchive#4` | `bool_value` | Layout | New boolean grouping-column option value. |
| `TST.CommandPivotSetGroupingColumnOptionsArchive#5` | `undo_bool_value` | Layout | Prior boolean grouping-column option value for undo. |

### `TST.CommandPivotSetPivotRulesArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandPivotSetPivotRulesArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandPivotSetPivotRulesArchive#2` | `new_target_pivot_refresh_uid` | Layout | New UUID identifying the target pivot refresh. |
| `TST.CommandPivotSetPivotRulesArchive#3` | `new_row_groupings` | Layout | New pivot row-grouping definitions. |
| `TST.CommandPivotSetPivotRulesArchive#4` | `old_row_groupings` | Layout | Prior pivot row-grouping definitions for undo. |
| `TST.CommandPivotSetPivotRulesArchive#5` | `new_column_groupings` | Layout | New pivot column-grouping definitions. |
| `TST.CommandPivotSetPivotRulesArchive#6` | `old_column_groupings` | Layout | Prior pivot column-grouping definitions for undo. |
| `TST.CommandPivotSetPivotRulesArchive#7` | `new_aggregates` | Layout | New pivot aggregate definitions. |
| `TST.CommandPivotSetPivotRulesArchive#8` | `old_aggregates` | Layout | Prior pivot aggregate definitions for undo. |
| `TST.CommandPivotSetPivotRulesArchive#9` | `new_flattening_dimension` | Layout | New pivot flattening dimension. |
| `TST.CommandPivotSetPivotRulesArchive#10` | `old_flattening_dimension` | Layout | Prior pivot flattening dimension for undo. |
| `TST.CommandPivotSetPivotRulesArchive#11` | `new_pivot_data_model` | Layout | Reference to the new pivot data model. |
| `TST.CommandPivotSetPivotRulesArchive#12` | `old_pivot_data_model` | Layout | Reference to the prior pivot data model for undo. |
| `TST.CommandPivotSetPivotRulesArchive#13` | `new_pivot_refresh_uid` | Layout | New pivot refresh UUID. |
| `TST.CommandPivotSetPivotRulesArchive#14` | `old_pivot_refresh_uid` | Layout | Prior pivot refresh UUID for undo. |
| `TST.CommandPivotSetPivotRulesArchive#15` | `new_pivot_refresh_timestamp` | Layout | New pivot refresh timestamp. |
| `TST.CommandPivotSetPivotRulesArchive#16` | `old_pivot_refresh_timestamp` | Layout | Prior pivot refresh timestamp for undo. |
| `TST.CommandPivotSetPivotRulesArchive#17` | `new_options_map` | Layout | Reference to the new pivot options map. |
| `TST.CommandPivotSetPivotRulesArchive#18` | `old_options_map` | Layout | Reference to the prior pivot options map for undo. |
| `TST.CommandPivotSetPivotRulesArchive#19` | `new_view_row_order` | Layout | New pivot view row UUID order. |
| `TST.CommandPivotSetPivotRulesArchive#20` | `old_view_row_order` | Layout | Prior pivot view row UUID order for undo. |
| `TST.CommandPivotSetPivotRulesArchive#21` | `new_view_column_order` | Layout | New pivot view column UUID order. |
| `TST.CommandPivotSetPivotRulesArchive#22` | `old_view_column_order` | Layout | Prior pivot view column UUID order for undo. |
| `TST.CommandPivotSetPivotRulesArchive#23` | `new_collapsed_row_groups` | Layout | Newly collapsed pivot row-group UUIDs. |
| `TST.CommandPivotSetPivotRulesArchive#24` | `old_collapsed_row_groups` | Layout | Prior collapsed pivot row-group UUIDs for undo. |
| `TST.CommandPivotSetPivotRulesArchive#25` | `new_collapsed_column_groups` | Layout | Newly collapsed pivot column-group UUIDs. |
| `TST.CommandPivotSetPivotRulesArchive#26` | `old_collapsed_column_groups` | Layout | Prior collapsed pivot column-group UUIDs for undo. |
| `TST.CommandPivotSetPivotRulesArchive#27` | `new_hierarchical_cell_diff_map` | Layout | New hierarchical cell-difference map for the pivot. |
| `TST.CommandPivotSetPivotRulesArchive#28` | `old_hierarchical_cell_diff_map` | Layout | Prior hierarchical cell-difference map for undo. |
| `TST.CommandPivotSetPivotRulesArchive#29` | `formula_rewrite_command_for_undo` | Layout | Reference to formula-rewrite work used by undo. |
| `TST.CommandPivotSetPivotRulesArchive#30` | `new_body_uid_tract` | Layout | New pivot body rectangle expressed as column and row UUID lists. |
| `TST.CommandPivotSetPivotRulesArchive#31` | `old_body_uid_tract` | Layout | Prior pivot body rectangle for undo. |
| `TST.CommandPivotSetPivotRulesArchive#32` | `old_target_pivot_refresh_uid` | Layout | Prior target pivot refresh UUID for undo. |
| `TST.CommandPivotSetPivotRulesArchive#33` | `new_target_pivot_row_column_rule_change_uid` | Layout | New target pivot row/column-rule-change UUID. |
| `TST.CommandPivotSetPivotRulesArchive#34` | `old_target_pivot_row_column_rule_change_uid` | Layout | Prior target pivot row/column-rule-change UUID for undo. |
| `TST.CommandPivotSetPivotRulesArchive#35` | `new_target_pivot_aggregate_rule_change_uid` | Layout | New target pivot aggregate-rule-change UUID. |
| `TST.CommandPivotSetPivotRulesArchive#36` | `old_target_pivot_aggregate_rule_change_uid` | Layout | Prior target pivot aggregate-rule-change UUID for undo. |
| `TST.CommandPivotSetPivotRulesArchive#37` | `is_order_finalized` | Layout | Whether the pivot order has been finalized. |
| `TST.CommandPivotSetPivotRulesArchive#39` | `new_filter_set` | Layout | Reference to the new pivot filter set. |
| `TST.CommandPivotSetPivotRulesArchive#40` | `old_filter_set` | Layout | Reference to the prior pivot filter set for undo. |
| `TST.CommandPivotSetPivotRulesArchive#41` | `use_small_table_limits` | Layout | Whether small-table pivot limits are used. |
| `TST.CommandPivotSetPivotRulesArchive#42` | `setting_filters_enabled` | Layout | New integer filter-enabled setting. |
| `TST.CommandPivotSetPivotRulesArchive#43` | `undo_setting_filters_enabled` | Layout | Prior integer filter-enabled setting for undo. |

### `TST.CommandPivotSortArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandPivotSortArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandPivotSortArchive#2` | `dimension` | Layout | Pivot row/column dimension being sorted. |
| `TST.CommandPivotSortArchive#3` | `column_order` | Layout | Pivot column UUID order after sorting. |
| `TST.CommandPivotSortArchive#4` | `undo_column_order` | Layout | Pivot column UUID order restored by undo. |
| `TST.CommandPivotSortArchive#5` | `row_order` | Layout | Pivot row UUID order after sorting. |
| `TST.CommandPivotSortArchive#6` | `undo_row_order` | Layout | Pivot row UUID order restored by undo. |
| `TST.CommandPivotSortArchive#7` | `target_pivot_row_column_rule_change_uid` | Layout | UUID of the target pivot row/column-rule change. |
| `TST.CommandPivotSortArchive#8` | `target_pivot_aggregate_rule_change_uid` | Layout | UUID of the target pivot aggregate-rule change. |
| `TST.CommandPivotSortArchive#9` | `target_pivot_data_refresh_uid` | Layout | UUID of the target pivot data refresh. |
| `TST.CommandPivotSortArchive#10` | `grouping_column_uid` | Layout | UUID of the grouping column used for sorting, when present. |
| `TST.CommandPivotSortArchive#11` | `sorting_flags` | Layout | New numeric pivot sorting flags. |
| `TST.CommandPivotSortArchive#12` | `undo_sorting_flags` | Layout | Prior numeric pivot sorting flags for undo. |
| `TST.CommandPivotSortArchive#13` | `sorting_aggregate_rule_uid` | Layout | UUID of the aggregate rule used for sorting. |
| `TST.CommandPivotSortArchive#14` | `undo_sorting_aggregate_rule_uid` | Layout | Prior sorting aggregate-rule UUID for undo. |
| `TST.CommandPivotSortArchive#15` | `is_order_finalized` | Layout | Whether the pivot order has been finalized. |

### `TST.CommandSetFilterSetArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetFilterSetArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandSetFilterSetArchive#2` | `new_filter_set` | Layout | Reference to the new filter-set object. |
| `TST.CommandSetFilterSetArchive#3` | `old_filter_set` | Layout | Reference to the prior filter-set object for undo. |
| `TST.CommandSetFilterSetArchive#4` | `rollback_uid_list` | Layout | UUIDs whose filter/hidden state must be rolled back. |

### `TST.CommandSetFilterSetTypeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetFilterSetTypeArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandSetFilterSetTypeArchive#2` | `old_filter_set_type` | Layout | Previous filter-set combination type (all/any) for undo. |
| `TST.CommandSetFilterSetTypeArchive#3` | `new_filter_set_type` | Layout | New filter-set combination type (all/any). |
| `TST.CommandSetFilterSetTypeArchive#4` | `rollback_uid_list` | Layout | UUIDs whose filter/hidden state must be rolled back. |

### `TST.CommandSetFiltersEnabledArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetFiltersEnabledArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandSetFiltersEnabledArchive#2` | `new_filters_enabled` | Layout | New filter-enabled state. |
| `TST.CommandSetFiltersEnabledArchive#3` | `old_filters_enabled` | Layout | Previous filter-enabled state for undo. |
| `TST.CommandSetFiltersEnabledArchive#4` | `rollback_uid_list` | Layout | UUIDs whose hidden/filter state must be rolled back. |

### `TST.CommandSetGroupSortOrderArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetGroupSortOrderArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandSetGroupSortOrderArchive#2` | `old_group_sort_order` | Layout | Previous group sort order for undo. |
| `TST.CommandSetGroupSortOrderArchive#3` | `new_group_sort_order` | Layout | New group sort order. |

### `TST.CommandSetSortOrderArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetSortOrderArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandSetSortOrderArchive#2` | `old_sort_order` | Layout | Previous table sort order for undo. |
| `TST.CommandSetSortOrderArchive#3` | `new_sort_order` | Layout | New table sort order. |

### `TST.CommandSortArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSortArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandSortArchive#2` | `from_row_uids` | Layout | Row UUID order before sorting. |
| `TST.CommandSortArchive#3` | `to_row_uids` | Layout | Row UUID order after sorting. |
| `TST.CommandSortArchive#4` | `formula_rewrite_command` | Layout | Reference to formula-rewrite work associated with sorting. |

## Table appearance, names and styles

### `TST.CommandAddTableStylePresetArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandAddTableStylePresetArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandAddTableStylePresetArchive#2` | `preset_index` | Layout | Index at which the table-style preset is inserted. |
| `TST.CommandAddTableStylePresetArchive#3` | `table_styles` | Layout | Reference to the table-style collection after insertion. |
| `TST.CommandAddTableStylePresetArchive#4` | `send_notification` | Layout | Whether to send the associated style-change notification. |

### `TST.CommandApplyTableStylePresetArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandApplyTableStylePresetArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandApplyTableStylePresetArchive#2` | `preset` | Layout | Reference to the table-style preset being applied. |
| `TST.CommandApplyTableStylePresetArchive#3` | `styles` | Layout | Reference to the styles generated/applied from the preset. |
| `TST.CommandApplyTableStylePresetArchive#4` | `undo_preset` | Layout | Reference to the preset state used by undo. |
| `TST.CommandApplyTableStylePresetArchive#5` | `undo_styles` | Layout | Reference to the styles state used by undo. |
| `TST.CommandApplyTableStylePresetArchive#6` | `cell_diff_map` | Layout | Reference to cell-format changes caused by applying the preset. |
| `TST.CommandApplyTableStylePresetArchive#7` | `undo_cell_diff_map` | Layout | Reference to cell-format changes used to undo preset application. |
| `TST.CommandApplyTableStylePresetArchive#8` | `apply_preset_option` | Layout | Numeric option selecting how the preset is applied. |
| `TST.CommandApplyTableStylePresetArchive#11` | `table_clears_all_flag` | Layout | Whether applying the preset clears all table formatting/state. |
| `TST.CommandApplyTableStylePresetArchive#12` | `undo_table_clears_all_flag` | Layout | Whether undo restores a clear-all table state. |
| `TST.CommandApplyTableStylePresetArchive#13` | `row_col_styles` | Layout | Row/column metadata and styles after applying the preset. |
| `TST.CommandApplyTableStylePresetArchive#14` | `undo_row_col_styles` | Layout | Row/column metadata and styles restored by undo. |
| `TST.CommandApplyTableStylePresetArchive#15` | `change_prop_map_wrapper` | Layout | Reference to the property-change propagation map for the preset. |

### `TST.CommandRemoveTableStylePresetArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandRemoveTableStylePresetArchive#1` | `super` | Layout | Nested `TSK.CommandArchive` carrying shared command metadata. |
| `TST.CommandRemoveTableStylePresetArchive#2` | `theme` | Layout | Reference to the theme containing the removed preset. |
| `TST.CommandRemoveTableStylePresetArchive#3` | `removed_table_styles` | Layout | Reference to the removed table-style collection/preset data. |
| `TST.CommandRemoveTableStylePresetArchive#4` | `preset_id` | Layout | Identifier of the removed preset. |
| `TST.CommandRemoveTableStylePresetArchive#5` | `preset_index_in_theme` | Layout | Position of the removed preset in the theme. |

### `TST.CommandReplaceTableStylePresetArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandReplaceTableStylePresetArchive#1` | `super` | Layout | Nested `TSK.CommandArchive` carrying shared command metadata. |
| `TST.CommandReplaceTableStylePresetArchive#2` | `theme` | Layout | Reference to the theme whose preset is replaced. |
| `TST.CommandReplaceTableStylePresetArchive#3` | `old_table_styles` | Layout | Reference to the prior table-style collection. |
| `TST.CommandReplaceTableStylePresetArchive#4` | `new_table_styles` | Layout | Reference to the replacement table-style collection. |

### `TST.CommandSetTableFontNameArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetTableFontNameArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandSetTableFontNameArchive#2` | `font_name` | Layout | New font family name. |
| `TST.CommandSetTableFontNameArchive#3` | `preserve_face` | Layout | Whether the existing font face is preserved while changing the family. |
| `TST.CommandSetTableFontNameArchive#4` | `previous_font_name` | Layout | Previous font family name for undo. |
| `TST.CommandSetTableFontNameArchive#5` | `previous_table_style` | Layout | Reference to the prior table style. |
| `TST.CommandSetTableFontNameArchive#6` | `previous_text_styles` | Layout | References to prior text styles affected by the change. |
| `TST.CommandSetTableFontNameArchive#7` | `cell_diff_map` | Layout | Reference to cell-format changes caused by the font-name operation. |
| `TST.CommandSetTableFontNameArchive#8` | `inverse_cell_diff_map` | Layout | Reference to cell-format changes used to undo the font-name operation. |

### `TST.CommandSetTableFontSizeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetTableFontSizeArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandSetTableFontSizeArchive#2` | `is_increase` | Layout | True to increase font size, false to decrease it. |
| `TST.CommandSetTableFontSizeArchive#3` | `font_size_diff` | Layout | Signed font-size change applied by the command. |
| `TST.CommandSetTableFontSizeArchive#4` | `font_size_list` | Layout | New font sizes, in the command’s affected-style order. |
| `TST.CommandSetTableFontSizeArchive#5` | `inverse_font_size_list` | Layout | Prior/inverse font sizes, in the corresponding affected-style order. |
| `TST.CommandSetTableFontSizeArchive#6` | `cell_diff_map` | Layout | Reference to cell-format changes caused by the font-size operation. |
| `TST.CommandSetTableFontSizeArchive#7` | `inverse_cell_diff_map` | Layout | Reference to cell-format changes used to undo the font-size operation. |
| `TST.CommandSetTableFontSizeArchive#8` | `styles_container_refresh_done` | Layout | Whether the styles container refresh has already been performed. |

### `TST.CommandSetTableNameArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetTableNameArchive#1` | `newtablename` | Layout | New table name. |
| `TST.CommandSetTableNameArchive#2` | `oldtablename` | Layout | Previous table name, used by undo. |
| `TST.CommandSetTableNameArchive#3` | `newstyle` | Layout | Reference to the new table-name style. |
| `TST.CommandSetTableNameArchive#4` | `oldstyle` | Layout | Reference to the previous table-name style. |
| `TST.CommandSetTableNameArchive#5` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandSetTableNameArchive#6` | `old_shape_style` | Layout | Reference to the prior table-name shape style. |
| `TST.CommandSetTableNameArchive#7` | `new_shape_style` | Layout | Reference to the new table-name shape style. |
| `TST.CommandSetTableNameArchive#8` | `old_table_name_border_enabled` | Layout | Previous table-name border enabled state. |
| `TST.CommandSetTableNameArchive#9` | `new_table_name_border_enabled` | Layout | New table-name border enabled state. |

### `TST.CommandSetTableNameEnabledArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetTableNameEnabledArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandSetTableNameEnabledArchive#2` | `table_name_enabled` | Layout | New table-name visibility/enabled state. |
| `TST.CommandSetTableNameEnabledArchive#3` | `prev_table_name_enabled` | Layout | Previous table-name enabled state for undo. |

### `TST.CommandSetTableNameHeightArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetTableNameHeightArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandSetTableNameHeightArchive#2` | `old_table_name_height` | Layout | Previous table-name height. |
| `TST.CommandSetTableNameHeightArchive#3` | `new_table_name_height` | Layout | New table-name height. |

### `TST.CommandSetTextStyleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetTextStyleArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandSetTextStyleArchive#2` | `cell_diff_map` | Layout | Reference to text-style changes applied to cells. |
| `TST.CommandSetTextStyleArchive#3` | `inverse_cell_diff_map` | Layout | Reference to text-style changes used by undo. |

### `TST.CommandSetTextStylePropertiesArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandSetTextStylePropertiesArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandSetTextStylePropertiesArchive#2` | `cell_diff_map` | Layout | Reference to text-style-property changes applied to cells. |
| `TST.CommandSetTextStylePropertiesArchive#3` | `cell_was_rich_text` | Layout | Per-cell flags recording whether each cell was rich text before the change. |
| `TST.CommandSetTextStylePropertiesArchive#4` | `inverse_cell_diff_map` | Layout | Reference to text-style-property changes used by undo. |

### `TST.CommandStyleCellsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandStyleCellsArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandStyleCellsArchive#2` | `format_properties` | Layout | Reference dictionary of format properties to apply to the selected cells. |
| `TST.CommandStyleCellsArchive#3` | `selection` | Layout | Selection identifying the cells to style. |
| `TST.CommandStyleCellsArchive#4` | `undo_cell_map` | Layout | Reference to the cell map used to undo styling. |
| `TST.CommandStyleCellsArchive#5` | `redo_cell_map` | Layout | Reference to the cell map used for redo/forward styling. |
| `TST.CommandStyleCellsArchive#6` | `text_undo` | Layout | Reference to text-specific undo data for styling. |

### `TST.CommandStyleTableArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CommandStyleTableArchive#1` | `super` | Layout | Table path and command metadata in `TST.TableCommandArchive`. |
| `TST.CommandStyleTableArchive#2` | `format_properties` | Layout | Reference dictionary of table-format properties to apply. |
| `TST.CommandStyleTableArchive#3` | `old_style` | Layout | Previous table-style property changes for undo. |
| `TST.CommandStyleTableArchive#4` | `new_style` | Layout | New table-style property changes. |
