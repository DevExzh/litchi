# Sheet operations and calculation records

Numbers orders its sheets in the [document](numbers.md).
[Formula storage](formulas.md) is shared with Pages and Keynote.
The calculation engine uses owner IDs, table IDs and coordinates,
which can each cover different sets of cells.

Do not assume every base command is at tag 1. In
`TN.CommandDocumentReorderSheetArchive` the first field contains
the rearrangement arguments and the second embeds the command.
`TN.CommandSheetSetStyleArchive` puts the command at tag 1,
the sheet UUID at 2 and the style reference at 3.

## Printing and sheet layout

### `TN.CommandEnterPrintPreviewModeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandEnterPrintPreviewModeArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |

### `TN.CommandExitPrintPreviewModeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandExitPrintPreviewModeArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |

### `TN.CommandSetContentScaleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandSetContentScaleArchive#2` | `old_content_scale` | Layout | Content scale before this change, used as the before value for undo. |
| `TN.CommandSetContentScaleArchive#3` | `content_scale` | Layout | Content scale after this change, expressed as a floating-point scale factor. |
| `TN.CommandSetContentScaleArchive#4` | `sheet_uid` | Layout | UUID of the sheet affected by this operation. |
| `TN.CommandSetContentScaleArchive#5` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `TN.CommandSetContentScaleArchive#6` | `toggled_auto_fit` | Layout | Whether automatic fitting was toggled by this content-scale change. |

### `TN.CommandSetDocumentPaperSize`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandSetDocumentPaperSize#1` | `paper_id` | Layout | Identifier of the paper-size preset selected after the change. |
| `TN.CommandSetDocumentPaperSize#2` | `page_size` | Layout | Page width and height selected after the change. |
| `TN.CommandSetDocumentPaperSize#3` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `TN.CommandSetDocumentPaperSize#4` | `old_paper_id` | Layout | Identifier of the paper-size preset selected before the change. |
| `TN.CommandSetDocumentPaperSize#5` | `old_page_size` | Layout | Page width and height selected before the change. |

### `TN.CommandSetHeaderFooterInsetsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandSetHeaderFooterInsetsArchive#1` | `old_header_inset` | Layout | Header inset before the change, for undo. |
| `TN.CommandSetHeaderFooterInsetsArchive#2` | `old_footer_inset` | Layout | Footer inset before the change, for undo. |
| `TN.CommandSetHeaderFooterInsetsArchive#3` | `header_inset` | Layout | Header inset after the change. |
| `TN.CommandSetHeaderFooterInsetsArchive#4` | `footer_inset` | Layout | Footer inset after the change. |
| `TN.CommandSetHeaderFooterInsetsArchive#5` | `sheet_uid` | Layout | UUID of the sheet affected by this operation. |
| `TN.CommandSetHeaderFooterInsetsArchive#6` | `super` | Layout | Common command state, including transform, grouping and origin flags. |

### `TN.CommandSetPageOrderArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandSetPageOrderArchive#1` | `old_page_order` | Layout | Page-order code before the change. The declared values are top-to-bottom and left-to-right. |
| `TN.CommandSetPageOrderArchive#2` | `page_order` | Layout | Page-order code after the change. The declared values are top-to-bottom and left-to-right. |
| `TN.CommandSetPageOrderArchive#3` | `sheet_uid` | Layout | UUID of the sheet affected by this operation. |
| `TN.CommandSetPageOrderArchive#4` | `super` | Layout | Common command state, including transform, grouping and origin flags. |

### `TN.CommandSetPageOrientationArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandSetPageOrientationArchive#1` | `in_portrait_page_orientation` | Layout | Whether the sheet is portrait-oriented after the change. |
| `TN.CommandSetPageOrientationArchive#2` | `sheet_uid` | Layout | UUID of the sheet affected by this operation. |
| `TN.CommandSetPageOrientationArchive#3` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `TN.CommandSetPageOrientationArchive#4` | `prev_in_portrait_page_orientation` | Layout | Whether the sheet was portrait-oriented before the change. |

### `TN.CommandSetPrintBackgroundsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandSetPrintBackgroundsArchive#1` | `sheet_uid` | Layout | UUID of the sheet affected by this operation. |
| `TN.CommandSetPrintBackgroundsArchive#2` | `print_backgrounds` | Layout | Whether backgrounds are printed after the change. |
| `TN.CommandSetPrintBackgroundsArchive#3` | `old_print_backgrounds` | Layout | Whether backgrounds were printed before the change. |
| `TN.CommandSetPrintBackgroundsArchive#4` | `super` | Layout | Common command state, including transform, grouping and origin flags. |

### `TN.CommandSetPrinterMarginsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandSetPrinterMarginsArchive#1` | `new_print_margins` | Layout | Printer edge insets after the change. |
| `TN.CommandSetPrinterMarginsArchive#2` | `old_print_margins` | Layout | Printer edge insets before the change, for undo. |
| `TN.CommandSetPrinterMarginsArchive#3` | `sheet_uid` | Layout | UUID of the sheet affected by this operation. |
| `TN.CommandSetPrinterMarginsArchive#4` | `super` | Layout | Common command state, including transform, grouping and origin flags. |

### `TN.CommandSetRepeatingHeadersValueArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandSetRepeatingHeadersValueArchive#1` | `show_repeating_headers` | Layout | Whether repeating header rows are enabled after the change. |
| `TN.CommandSetRepeatingHeadersValueArchive#2` | `sheet` | Layout | Reference to the sheet affected by this operation. |
| `TN.CommandSetRepeatingHeadersValueArchive#3` | `super` | Layout | Common command state, including transform, grouping and origin flags. |

### `TN.CommandSetSheetDirectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandSetSheetDirectionArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `TN.CommandSetSheetDirectionArchive#2` | `newDirection` | Layout | Sheet reading-direction enum after the change. The declared values are left-to-right and right-to-left. |
| `TN.CommandSetSheetDirectionArchive#3` | `sheet_uid` | Layout | UUID of the sheet affected by this operation. |
| `TN.CommandSetSheetDirectionArchive#4` | `oldDirection` | Layout | Sheet reading-direction enum before the change, for undo. |

### `TN.CommandSetSheetShouldPrintCommentsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandSetSheetShouldPrintCommentsArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `TN.CommandSetSheetShouldPrintCommentsArchive#2` | `new_should_print_comments` | Layout | Whether comments are printed after the change. |
| `TN.CommandSetSheetShouldPrintCommentsArchive#3` | `sheet_uid` | Layout | UUID of the sheet affected by this operation. |
| `TN.CommandSetSheetShouldPrintCommentsArchive#4` | `old_should_print_comments` | Layout | Whether comments were printed before the change. |

### `TN.CommandSetShowPageNumbersValueArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandSetShowPageNumbersValueArchive#1` | `show_page_numbers` | Layout | Whether page numbers are shown after the change. |
| `TN.CommandSetShowPageNumbersValueArchive#2` | `sheet` | Layout | Reference to the sheet affected by this operation. |
| `TN.CommandSetShowPageNumbersValueArchive#3` | `super` | Layout | Common command state, including transform, grouping and origin flags. |

### `TN.CommandSetStartPageNumberArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandSetStartPageNumberArchive#1` | `old_start_page_number` | Layout | Starting print-page number before the change. |
| `TN.CommandSetStartPageNumberArchive#2` | `start_page_number` | Layout | Starting print-page number after the change. |
| `TN.CommandSetStartPageNumberArchive#3` | `sheet_uid` | Layout | UUID of the sheet affected by this operation. |
| `TN.CommandSetStartPageNumberArchive#4` | `super` | Layout | Common command state, including transform, grouping and origin flags. |

### `TN.CommandSetUsingStartPageNumberArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandSetUsingStartPageNumberArchive#1` | `using_start_page_number` | Layout | Whether an explicit starting page number is enabled after the change. |
| `TN.CommandSetUsingStartPageNumberArchive#2` | `sheet_uid` | Layout | UUID of the sheet affected by this operation. |
| `TN.CommandSetUsingStartPageNumberArchive#3` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `TN.CommandSetUsingStartPageNumberArchive#4` | `prev_using_start_page_number` | Layout | Whether an explicit starting page number was enabled before the change. |

### `TN.CommandSheetSetBackgroundFillArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandSheetSetBackgroundFillArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `TN.CommandSheetSetBackgroundFillArchive#2` | `sheet_id` | Layout | UUID of the sheet whose background fill changed. |
| `TN.CommandSheetSetBackgroundFillArchive#3` | `new_fill` | Layout | Background fill after the change. |
| `TN.CommandSheetSetBackgroundFillArchive#4` | `old_fill` | Layout | Background fill before the change, for undo. |

## Sheet order, forms, charts and selections

### `TN.CanvasSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CanvasSelectionTransformerArchive#1` | `transformer_helper` | Layout | Embedded helper that translates a canvas selection into application-specific selection state. |
| `TN.CanvasSelectionTransformerArchive#2` | `header_storage_uuid_path` | Layout | Optional UUID path identifying stored header state associated with the canvas selection. |

### `TN.ChartSelectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.ChartSelectionArchive#1` | `reference` | Layout | Optional formula-engine range identifying the cells represented by the selected chart. |
| `TN.ChartSelectionArchive#2` | `deprecated_super` | Layout | Legacy chart-selection base payload retained for compatibility. The declaration marks it deprecated. |
| `TN.ChartSelectionArchive#3` | `chart` | Layout | Optional object reference to the selected chart entity. |
| `TN.ChartSelectionArchive#4` | `super` | Layout | Shared drawing selection for the selected chart. |

### `TN.CommandChartMediatorSetEditingState`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandChartMediatorSetEditingState#1` | `super` | Layout | Chart target and common command state. |
| `TN.CommandChartMediatorSetEditingState#3` | `old_formulas` | Layout | Formula-storage snapshot before the chart editing state change. |
| `TN.CommandChartMediatorSetEditingState#4` | `new_formulas` | Layout | Formula-storage snapshot after the chart editing state change. |
| `TN.CommandChartMediatorSetEditingState#5` | `old_direction` | Layout | Chart data-direction code before the edit. |
| `TN.CommandChartMediatorSetEditingState#6` | `new_direction` | Layout | Chart data-direction code after the edit. |
| `TN.CommandChartMediatorSetEditingState#7` | `old_scatter_format` | Layout | Scatter-plot format code before the edit. |
| `TN.CommandChartMediatorSetEditingState#8` | `new_scatter_format` | Layout | Scatter-plot format code after the edit. |
| `TN.CommandChartMediatorSetEditingState#9` | `for_formula_rewrite` | Layout | Marks this command as being performed for a formula-reference rewrite. |

### `TN.CommandChartMediatorSetFormula`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandChartMediatorSetFormula#1` | `super` | Layout | Chart target and common command state. |
| `TN.CommandChartMediatorSetFormula#2` | `model_update_data_type` | Layout | Required code identifying the kind of chart-model update being made. Its code table is not declared here. |
| `TN.CommandChartMediatorSetFormula#3` | `formulae` | Layout | Formula archives written to the selected chart series. |
| `TN.CommandChartMediatorSetFormula#4` | `old_formulae` | Layout | Formula archives that existed before the chart series update and can restore the prior state. |
| `TN.CommandChartMediatorSetFormula#5` | `series_index` | Layout | Index identifying the chart series whose formulas are being changed. |
| `TN.CommandChartMediatorSetFormula#6` | `axis_type` | Layout | Code identifying the chart axis assigned to the formula update. |

### `TN.CommandChartMediatorSetGridDirection`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandChartMediatorSetGridDirection#1` | `super` | Layout | Chart target and common command state. |
| `TN.CommandChartMediatorSetGridDirection#2` | `old_direction` | Layout | Chart data-direction code before the edit. |
| `TN.CommandChartMediatorSetGridDirection#3` | `new_direction` | Layout | Chart data-direction code after the edit. |
| `TN.CommandChartMediatorSetGridDirection#4` | `old_formula_storage` | Layout | Formula-storage snapshot from before the direction or order change. |

### `TN.CommandChartMediatorSetSeriesOrder`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandChartMediatorSetSeriesOrder#1` | `super` | Layout | Chart target and common command state. |
| `TN.CommandChartMediatorSetSeriesOrder#2` | `series_id` | Layout | UUID of the chart series being moved or reordered. |
| `TN.CommandChartMediatorSetSeriesOrder#3` | `preceding_series_id` | Layout | UUID of the series that precedes the moved series in the resulting order. |
| `TN.CommandChartMediatorSetSeriesOrder#4` | `inverse_series_id` | Layout | UUID used by the inverse reorder operation to identify its series. |
| `TN.CommandChartMediatorSetSeriesOrder#5` | `inverse_preceding_series_id` | Layout | Preceding-series UUID used by the inverse reorder operation. |
| `TN.CommandChartMediatorSetSeriesOrder#6` | `undo_current_index` | Layout | Series-order index used by the undo operation before it applies the inverse move. |
| `TN.CommandChartMediatorSetSeriesOrder#7` | `undo_new_index` | Layout | Series-order index used by the undo operation after it applies the inverse move. |
| `TN.CommandChartMediatorSetSeriesOrder#8` | `old_formula_storage` | Layout | Formula-storage snapshot from before the direction or order change. |

### `TN.CommandChartMediatorUpdateForEntityDelete`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandChartMediatorUpdateForEntityDelete#1` | `super` | Layout | Chart target and common command state. |
| `TN.CommandChartMediatorUpdateForEntityDelete#3` | `cmd` | Layout | Optional reference to the entity-deletion command or command data that prompted the chart update. |

### `TN.CommandDocumentInsertSheetArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandDocumentInsertSheetArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `TN.CommandDocumentInsertSheetArchive#2` | `argsList` | Layout | Arguments for the add-identifier operation that inserts the new sheets. |
| `TN.CommandDocumentInsertSheetArchive#3` | `sheets` | Layout | References to the sheets inserted by this command. |
| `TN.CommandDocumentInsertSheetArchive#4` | `allowSameSheetNameAsForms` | Layout | Allows an inserted sheet to use a name that is also used by a form. |
| `TN.CommandDocumentInsertSheetArchive#5` | `custom_format_keys` | Layout | UUIDs of custom formats carried by the inserted content. |
| `TN.CommandDocumentInsertSheetArchive#6` | `drawable_undo_object` | Layout | Optional drawable undo object used to reverse inserted drawable content. |
| `TN.CommandDocumentInsertSheetArchive#7` | `sheet_uistates` | Layout | UI-state snapshots associated with the inserted sheets. |
| `TN.CommandDocumentInsertSheetArchive#8` | `for_paste` | Layout | Marks the sheet insertion as originating from a paste operation. |

### `TN.CommandDocumentRemoveSheetArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandDocumentRemoveSheetArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `TN.CommandDocumentRemoveSheetArchive#2` | `argsList` | Layout | Arguments for the remove-identifier operation that deletes the sheets. |
| `TN.CommandDocumentRemoveSheetArchive#3` | `sheets` | Layout | References to the sheets removed by this command. |
| `TN.CommandDocumentRemoveSheetArchive#4` | `rescueId` | Layout | String key used to recover removed-sheet data when the removal is undone. |
| `TN.CommandDocumentRemoveSheetArchive#5` | `sheet_uistates` | Layout | UI-state snapshots saved for the removed sheets. |
| `TN.CommandDocumentRemoveSheetArchive#6` | `is_undo_paste` | Layout | Marks the sheet removal as the undo side of a paste operation. |

### `TN.CommandDocumentReorderSheetArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandDocumentReorderSheetArchive#1` | `argsList` | Layout | Arguments for the rearrange-identifier operation that changes sheet order. |
| `TN.CommandDocumentReorderSheetArchive#2` | `super` | Layout | Common command state, including transform, grouping and origin flags. |

### `TN.CommandFormChooseTargetTableArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandFormChooseTargetTableArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `TN.CommandFormChooseTargetTableArchive#2` | `table_id` | Layout | UUID of the table chosen as the form target. |
| `TN.CommandFormChooseTargetTableArchive#3` | `previous_table_id` | Layout | UUID of the table that was the form target before this choice. |
| `TN.CommandFormChooseTargetTableArchive#4` | `sheet_name` | Layout | Name of the sheet containing the chosen target table. |
| `TN.CommandFormChooseTargetTableArchive#5` | `previous_sheet_name` | Layout | Name of the sheet containing the former target table. |
| `TN.CommandFormChooseTargetTableArchive#6` | `sheet_id` | Layout | UUID of the sheet containing the chosen target table. |

### `TN.CommandInducedSheetChangeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandInducedSheetChangeArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `TN.CommandInducedSheetChangeArchive#2` | `sheet_changes` | Layout | Sheet-name changes induced by the command, one entry per affected sheet. |

### `TN.CommandReorderSidebarItemChildrenAchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandReorderSidebarItemChildrenAchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `TN.CommandReorderSidebarItemChildrenAchive#2` | `sheet` | Layout | Reference to the sheet affected by this operation. |
| `TN.CommandReorderSidebarItemChildrenAchive#3` | `old_children` | Layout | Child references in their order before the reorder. |
| `TN.CommandReorderSidebarItemChildrenAchive#4` | `new_children` | Layout | Child references in their order after the reorder. |

### `TN.CommandSetSheetNameArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandSetSheetNameArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `TN.CommandSetSheetNameArchive#2` | `newname` | Layout | Sheet name after the change. |
| `TN.CommandSetSheetNameArchive#3` | `sheet_uid` | Layout | UUID of the sheet affected by this operation. |
| `TN.CommandSetSheetNameArchive#4` | `oldname` | Layout | Sheet name before the change, for undo. |

### `TN.CommandSheetInsertDrawablesArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandSheetInsertDrawablesArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `TN.CommandSheetInsertDrawablesArchive#2` | `sheet_id` | Layout | UUID of the sheet receiving the inserted drawables. |
| `TN.CommandSheetInsertDrawablesArchive#3` | `drawables` | Layout | References to the drawables inserted into that sheet. |
| `TN.CommandSheetInsertDrawablesArchive#4` | `args_list` | Layout | Arguments for the add-identifier operation that inserts the drawables. |
| `TN.CommandSheetInsertDrawablesArchive#5` | `forPaste` | Layout | Marks the drawable insertion as originating from a paste operation. |
| `TN.CommandSheetInsertDrawablesArchive#6` | `custom_format_keys` | Layout | UUIDs of custom formats carried by the inserted drawables. |
| `TN.CommandSheetInsertDrawablesArchive#7` | `drawable_undo_object` | Layout | Optional drawable undo object used to reverse the insertion. |
| `TN.CommandSheetInsertDrawablesArchive#9` | `formula_rewrite_command_for_undo` | Layout | Command reference used to rewrite formulas when the drawable insertion is undone. |
| `TN.CommandSheetInsertDrawablesArchive#10` | `saved_next_untitled_resolver_index` | Layout | Next untitled-name resolver index saved before the drawable insertion. |
| `TN.CommandSheetInsertDrawablesArchive#11` | `chart_entity_uid_for_backing_tables` | Layout | Chart entity UUIDs whose backing tables belong to the drawable operation. |
| `TN.CommandSheetInsertDrawablesArchive#12` | `backing_tables` | Layout | References to backing tables associated with the affected charts. |

### `TN.CommandSheetMoveDrawableZOrderArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandSheetMoveDrawableZOrderArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `TN.CommandSheetMoveDrawableZOrderArchive#2` | `sheet_id` | Layout | UUID of the sheet containing the moved drawables. |
| `TN.CommandSheetMoveDrawableZOrderArchive#3` | `args_list` | Layout | Arguments for the rearrange-identifier operation that changes drawable z-order. |

### `TN.CommandSheetRemoveDrawablesArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandSheetRemoveDrawablesArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `TN.CommandSheetRemoveDrawablesArchive#2` | `sheet_id` | Layout | UUID of the sheet from which the drawables were removed. |
| `TN.CommandSheetRemoveDrawablesArchive#3` | `args_list` | Layout | Arguments for the remove-identifier operation that deletes the drawables. |
| `TN.CommandSheetRemoveDrawablesArchive#4` | `drawables` | Layout | References to the drawables removed by the command. |
| `TN.CommandSheetRemoveDrawablesArchive#6` | `chart_entity_uid_for_backing_tables` | Layout | Chart entity UUIDs whose backing tables belong to the drawable operation. |
| `TN.CommandSheetRemoveDrawablesArchive#7` | `backing_table_uids` | Layout | UUIDs of backing tables removed with the affected charts. |

### `TN.CommandSheetSetStyleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.CommandSheetSetStyleArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `TN.CommandSheetSetStyleArchive#2` | `sheet_id` | Layout | UUID of the sheet whose style changed. |
| `TN.CommandSheetSetStyleArchive#3` | `sheet_style` | Layout | Sheet-style reference after the change. |
| `TN.CommandSheetSetStyleArchive#4` | `old_sheet_style` | Layout | Sheet-style reference before the change, for undo. |

### `TN.DocumentSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.DocumentSelectionTransformerArchive#1` | `document_selection` | Layout | Optional reference to the document-level selection being transformed. |

### `TN.FormBuilderSelectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.FormBuilderSelectionArchive#1` | `viewing_record_index` | Layout | Optional index of the record currently shown by the form builder. |

### `TN.FormBuilderSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.FormBuilderSelectionTransformerArchive#1` | `table_uuid` | Layout | UUID of the table associated with the form selection. |
| `TN.FormBuilderSelectionTransformerArchive#2` | `viewing_record_uuid` | Layout | UUID of the record currently shown by the form builder. |
| `TN.FormBuilderSelectionTransformerArchive#3` | `field_uuid` | Layout | UUID of the field currently selected by the form builder. |

### `TN.FormCommandActivityBehaviorArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.FormCommandActivityBehaviorArchive#1` | `super` | Layout | Shared collaboration activity state for this command. |

### `TN.FormSelectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.FormSelectionArchive#1` | `record_index` | Layout | Index of the selected form record in the form's record sequence. |
| `TN.FormSelectionArchive#2` | `field_index` | Layout | Index of the selected form field in the form's field sequence. |

### `TN.FormSheetSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.FormSheetSelectionTransformerArchive#1` | `super` | Layout | Common state used to transform a sheet selection. |
| `TN.FormSheetSelectionTransformerArchive#2` | `table_uuid` | Layout | UUID of the table associated with the form selection. |

### `TN.FormViewerSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.FormViewerSelectionTransformerArchive#1` | `table_uuid` | Layout | UUID of the table displayed by the form viewer. |
| `TN.FormViewerSelectionTransformerArchive#2` | `record_uuid` | Layout | UUID of the record displayed by the form viewer. |
| `TN.FormViewerSelectionTransformerArchive#3` | `field_uuid` | Layout | UUID of the field displayed by the form viewer. |

### `TN.PasteboardNativeStorageArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.PasteboardNativeStorageArchive#1` | `sheet` | Layout | Reference to the sheet affected by this operation. |
| `TN.PasteboardNativeStorageArchive#2` | `ui_state` | Layout | Sheet or document UI-state snapshot. |

### `TN.PlaceholderArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.PlaceholderArchive#1` | `super` | Layout | Drawing and text information for the shape. |

### `TN.SheetChangeBaseArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.SheetChangeBaseArchive#1` | `sheet_id` | Layout | UUID of the sheet affected by the sheet-change record. |

### `TN.SheetChangeSheetNameArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.SheetChangeSheetNameArchive#1` | `super` | Layout | Sheet identity shared by sheet changes. |
| `TN.SheetChangeSheetNameArchive#2` | `sheet_name` | Layout | Sheet name after the recorded change. |

### `TN.SheetSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.SheetSelectionTransformerArchive#1` | `sheet_uuid` | Layout | UUID of the sheet represented by the selection. |
| `TN.SheetSelectionTransformerArchive#2` | `paginated` | Layout | Whether the selection is in paginated print-layout coordinates. |

### `TN.SheetUIStateDictionaryEntryArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.SheetUIStateDictionaryEntryArchive#1` | `sheet` | Layout | Reference to the sheet affected by this operation. |
| `TN.SheetUIStateDictionaryEntryArchive#2` | `sheet_uistate` | Layout | UI-state snapshot for the associated sheet. |

### `TN.UndoRedoStateArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.UndoRedoStateArchive#1` | `ui_state` | Layout | Sheet or document UI-state snapshot. |

### `TNSOS.InducedVerifyDocumentWithServerCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TNSOS.InducedVerifyDocumentWithServerCommandArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `TNSOS.InducedVerifyDocumentWithServerCommandArchive#2` | `sheet_id_list` | Layout | UUIDs of sheets included in the induced server verification request. |
| `TNSOS.InducedVerifyDocumentWithServerCommandArchive#3` | `sheet_id_list_undefined` | Layout | Explicitly marks the sheet list as undefined. |

### `TNSOS.InducedVerifyDrawableZOrdersWithServerCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TNSOS.InducedVerifyDrawableZOrdersWithServerCommandArchive#1` | `super` | Layout | Shared arguments for verifying the stacking order of drawables. |

## Formula records and values

Within `TSCE.FormulaCoordPairsByOwnerArchive`, keep the order of the
entries in tag 3. Each entry starts with column then row. The optional
flag `TSCE.FormulaAtCoordArchive#4` can request reuse of a preceding
formula. Track the previous formula within its owner. A missing
formula with no such context cannot establish a cell value.

### `TSCE.ASTNodeArrayArchive.ASTCategoryLevels`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ASTNodeArrayArchive.ASTCategoryLevels#1` | `AST_column_group_level` | Layout | Unsigned grouping level for the column axis of a category or aggregate expression. |
| `TSCE.ASTNodeArrayArchive.ASTCategoryLevels#2` | `AST_row_group_level` | Layout | Unsigned grouping level for the row axis of a category or aggregate expression. |
| `TSCE.ASTNodeArrayArchive.ASTCategoryLevels#3` | `AST_agg_index_level` | Layout | Optional aggregate-index level selected within the category grouping. |

### `TSCE.ASTNodeArrayArchive.ASTCrossTableCellReferenceNodeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ASTNodeArrayArchive.ASTCrossTableCellReferenceNodeArchive#1` | `row_handle` | Layout | Encoded row handle for the referenced cell in another table. |
| `TSCE.ASTNodeArrayArchive.ASTCrossTableCellReferenceNodeArchive#2` | `column_handle` | Layout | Encoded column handle for the referenced cell in another table. |
| `TSCE.ASTNodeArrayArchive.ASTCrossTableCellReferenceNodeArchive#3` | `row_is_sticky` | Layout | Row-reference stickiness flag. A nonzero value renders the row absolute. |
| `TSCE.ASTNodeArrayArchive.ASTCrossTableCellReferenceNodeArchive#4` | `column_is_sticky` | Layout | Column-reference stickiness flag. A nonzero value renders the column absolute. |
| `TSCE.ASTNodeArrayArchive.ASTCrossTableCellReferenceNodeArchive#5` | `table_id` | Layout | UUID identifying the table containing the referenced cell. |
| `TSCE.ASTNodeArrayArchive.ASTCrossTableCellReferenceNodeArchive#6` | `AST_reference_whitespace_after_sheet_name` | Layout | Whitespace preserved at this boundary in the original cross-table reference spelling. |
| `TSCE.ASTNodeArrayArchive.ASTCrossTableCellReferenceNodeArchive#7` | `AST_reference_whitespace_before_table_name` | Layout | Whitespace preserved at this boundary in the original cross-table reference spelling. |
| `TSCE.ASTNodeArrayArchive.ASTCrossTableCellReferenceNodeArchive#8` | `AST_reference_whitespace_after_table_name` | Layout | Whitespace preserved at this boundary in the original cross-table reference spelling. |
| `TSCE.ASTNodeArrayArchive.ASTCrossTableCellReferenceNodeArchive#9` | `AST_reference_whitespace_before_cell_address` | Layout | Whitespace preserved at this boundary in the original cross-table reference spelling. |

### `TSCE.ASTNodeArrayArchive.ASTLambdaIdentsListArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ASTNodeArrayArchive.ASTLambdaIdentsListArchive#1` | `AST_identifier_string` | Layout | Identifier strings bound by the lambda expression, in declaration order. |
| `TSCE.ASTNodeArrayArchive.ASTLambdaIdentsListArchive#2` | `AST_first_symbol` | Layout | Symbol-table index of the first identifier or function symbol. |
| `TSCE.ASTNodeArrayArchive.ASTLambdaIdentsListArchive#3` | `AST_whitespace_before_idents` | Layout | Whitespace preserved around the lambda identifier list. |
| `TSCE.ASTNodeArrayArchive.ASTLambdaIdentsListArchive#4` | `AST_whitespace_after_idents` | Layout | Whitespace preserved around the lambda identifier list. |

### `TSCE.ASTNodeArrayArchive.ASTLocalCellReferenceNodeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ASTNodeArrayArchive.ASTLocalCellReferenceNodeArchive#1` | `row_handle` | Layout | Encoded row handle for the referenced cell in the current table. |
| `TSCE.ASTNodeArrayArchive.ASTLocalCellReferenceNodeArchive#2` | `column_handle` | Layout | Encoded column handle for the referenced cell in the current table. |
| `TSCE.ASTNodeArrayArchive.ASTLocalCellReferenceNodeArchive#3` | `row_is_sticky` | Layout | Row-reference stickiness flag. A nonzero value renders the row absolute. |
| `TSCE.ASTNodeArrayArchive.ASTLocalCellReferenceNodeArchive#4` | `column_is_sticky` | Layout | Column-reference stickiness flag. A nonzero value renders the column absolute. |

### `TSCE.BooleanCellValueArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.BooleanCellValueArchive#1` | `value` | Layout | Boolean value stored in the cell. |
| `TSCE.BooleanCellValueArchive#2` | `format` | Layout | Number or date-time format payload applied to the cell. |
| `TSCE.BooleanCellValueArchive#3` | `format_is_explicit` | Layout | Whether the cell carries an explicit format. |

### `TSCE.DateCellValueArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.DateCellValueArchive#1` | `value` | Layout | Numeric date/time value stored in the cell. Display and date-time interpretation come from the format. |
| `TSCE.DateCellValueArchive#2` | `format` | Layout | Required number or date-time format payload for the cell. |
| `TSCE.DateCellValueArchive#3` | `format_is_implicit` | Layout | Deprecated flag indicating that the cell format was implicit. |
| `TSCE.DateCellValueArchive#4` | `format_is_explicit` | Layout | Whether the cell carries an explicit format. |

### `TSCE.ErrorCellValueArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ErrorCellValueArchive#1` | `error_type` | Layout | Error-kind code identifying the cell error. |
| `TSCE.ErrorCellValueArchive#3` | `extra_info_int` | Layout | Optional integer detail associated with the cell error. |
| `TSCE.ErrorCellValueArchive#4` | `extra_info_string` | Layout | Optional textual detail associated with the cell error. |
| `TSCE.ErrorCellValueArchive#5` | `extra_info_double` | Layout | Optional floating-point detail associated with the cell error. |

### `TSCE.FormatStructArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.FormatStructArchive#1` | `format_type` | Layout | Format-family code selecting the cell display family. |
| `TSCE.FormatStructArchive#2` | `decimal_places` | Layout | Optional number of decimal places requested by the format. |
| `TSCE.FormatStructArchive#3` | `currency_code` | Layout | Optional currency code used by a currency format. |
| `TSCE.FormatStructArchive#4` | `negative_style` | Layout | Optional code selecting how negative values are displayed. |
| `TSCE.FormatStructArchive#5` | `show_thousands_separator` | Layout | Whether a thousands separator is shown. |
| `TSCE.FormatStructArchive#6` | `use_accounting_style` | Layout | Whether accounting-style alignment and spacing are used. |
| `TSCE.FormatStructArchive#7` | `duration_style` | Layout | Optional duration-style code selecting duration presentation. |
| `TSCE.FormatStructArchive#8` | `base` | Layout | Optional numeric base or radix for a base-format display. |
| `TSCE.FormatStructArchive#9` | `base_places` | Layout | Optional number of places shown in the selected numeric base. |
| `TSCE.FormatStructArchive#10` | `base_use_minus_sign` | Layout | Whether a base-format value uses a minus sign for negatives. |
| `TSCE.FormatStructArchive#11` | `fraction_accuracy` | Layout | Optional accuracy setting for fraction display. |
| `TSCE.FormatStructArchive#12` | `suppress_date_format` | Layout | Whether date formatting is suppressed. |
| `TSCE.FormatStructArchive#13` | `suppress_time_format` | Layout | Whether time formatting is suppressed. |
| `TSCE.FormatStructArchive#14` | `date_time_format` | Layout | Optional date/time format pattern preserved for display. |
| `TSCE.FormatStructArchive#15` | `duration_unit_largest` | Layout | Optional largest or smallest duration unit shown by a duration format. |
| `TSCE.FormatStructArchive#16` | `duration_unit_smallest` | Layout | Optional largest or smallest duration unit shown by a duration format. |

### `TSCE.FormulaAtCoordArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.FormulaAtCoordArchive#1` | `column` | Layout | Column coordinate at which the formula is stored. |
| `TSCE.FormulaAtCoordArchive#2` | `row` | Layout | Row coordinate at which the formula is stored. |
| `TSCE.FormulaAtCoordArchive#3` | `formula` | Layout | Formula body stored at this coordinate or used by this callable object. |
| `TSCE.FormulaAtCoordArchive#4` | `repeat_previous_formula` | Layout | Reuse the preceding formula at this coordinate. |

### `TSCE.FormulaCoordPairsByOwnerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.FormulaCoordPairsByOwnerArchive#1` | `owner_kind` | Layout | Code identifying the kind of formula owner. |
| `TSCE.FormulaCoordPairsByOwnerArchive#2` | `owner_uid` | Layout | UUID of the owner whose coordinate set or state is being indexed. |
| `TSCE.FormulaCoordPairsByOwnerArchive#3` | `formula_at_coords` | Layout | Formula payloads paired with their table coordinates. |

### `TSCE.FormulaRewriteCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.FormulaRewriteCommandArchive#1` | `table_rewrite_command` | Layout | Optional table-rewrite command reference that caused or carries the formula rewrite. |
| `TSCE.FormulaRewriteCommandArchive#2` | `super` | Layout | Optional base command payload for the formula rewrite operation. |

### `TSCE.FormulasForUndoArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.FormulasForUndoArchive#1` | `formulas_for_owner` | Layout | Formula coordinate groups captured so undo can restore formulas for each owner. |

### `TSCE.FunctorArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.FunctorArchive#1` | `formula` | Layout | Formula body used by this callable or lambda-like function object. |
| `TSCE.FunctorArchive#2` | `num_args` | Layout | Number of arguments accepted by the function object. |
| `TSCE.FunctorArchive#3` | `first_symbol` | Layout | Symbol-table index of the first identifier or function symbol. |

### `TSCE.SubFormulaOwnerIDArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.SubFormulaOwnerIDArchive#1` | `base_owner_uid` | Layout | UUID of the base owner from which a derived owner is made. |
| `TSCE.SubFormulaOwnerIDArchive#2` | `owner_kind` | Layout | Code identifying the kind of formula owner. |

## Coordinate spaces and rewrites

A visible row can be a summary row. `TSCE.CoordMapperArchive`
separates the summary and label sets from the base-to-view and
summary-to-view maps. Identify the source coordinate system before
looking up a row or column.

### `TSCE.ColumnOrRowUuidsInfoArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ColumnOrRowUuidsInfoArchive#1` | `is_rows` | Layout | True for row-axis UUIDs and false for column-axis UUIDs. |
| `TSCE.ColumnOrRowUuidsInfoArchive#2` | `table_uid` | Layout | UUID identifying the table that owns or contains this payload. |
| `TSCE.ColumnOrRowUuidsInfoArchive#3` | `cond_style_owner_uid` | Layout | UUID of the conditional-style owner associated with the axis identities. |
| `TSCE.ColumnOrRowUuidsInfoArchive#4` | `group_by_uid` | Layout | UUID of the group-by definition associated with the axis identities. |
| `TSCE.ColumnOrRowUuidsInfoArchive#5` | `uids` | Layout | UUID entries in the indexed collection or rewrite range. |
| `TSCE.ColumnOrRowUuidsInfoArchive#6` | `range_entries` | Layout | Range rewrite entries describing how axis UUID ranges move or resize. |
| `TSCE.ColumnOrRowUuidsInfoArchive#7` | `table_range` | Layout | Table range containing the affected axis positions. |
| `TSCE.ColumnOrRowUuidsInfoArchive#8` | `insert_at_uid` | Layout | UUID at which new axis entries are inserted. |
| `TSCE.ColumnOrRowUuidsInfoArchive#9` | `insert_opposite_uid` | Layout | UUID at the opposite side of the insertion or rewrite. |

### `TSCE.CoordMapperArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CoordMapperArchive#1` | `table_uid` | Layout | UUID identifying the table that owns or contains this payload. |
| `TSCE.CoordMapperArchive#2` | `summary_rows_set` | Layout | Set of summary-row indices in the table view. |
| `TSCE.CoordMapperArchive#3` | `summary_columns_set` | Layout | Set of summary-column indices in the table view. |
| `TSCE.CoordMapperArchive#4` | `label_rows_set` | Layout | Set of label-row indices in the table view. |
| `TSCE.CoordMapperArchive#5` | `base_to_view_row_map` | Layout | Base-to-view coordinate mapping entries for one axis. |
| `TSCE.CoordMapperArchive#6` | `base_to_view_column_map` | Layout | Base-to-view coordinate mapping entries for one axis. |
| `TSCE.CoordMapperArchive#7` | `summary_to_view_row_map` | Layout | Summary-to-view coordinate mapping entries for one axis. |
| `TSCE.CoordMapperArchive#8` | `summary_to_view_column_map` | Layout | Summary-to-view coordinate mapping entries for one axis. |

### `TSCE.CoordMapperArchive.BaseToViewEntry`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CoordMapperArchive.BaseToViewEntry#1` | `base_column_or_row` | Layout | Base row or column index used as the mapping key. |
| `TSCE.CoordMapperArchive.BaseToViewEntry#2` | `view_column_or_row` | Layout | View row or column index corresponding to the base index. |

### `TSCE.CoordMapperArchive.SummaryToViewEntry`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CoordMapperArchive.SummaryToViewEntry#1` | `summary_column_or_row` | Layout | Summary row or column index used as the mapping key. |
| `TSCE.CoordMapperArchive.SummaryToViewEntry#2` | `view_column_or_row` | Layout | View row or column index corresponding to the summary index. |

### `TSCE.GroupByChangeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.GroupByChangeArchive#1` | `change_type` | Layout | Change kind (NONE, GROUP_VALUE_CHANGE, GROUP_DEFINITION_CHANGE, REMOVE_GROUP_LEVEL, ADD_GROUP_LEVEL, PROMOTE, or DEMOTE). |
| `TSCE.GroupByChangeArchive#2` | `group_by_uid` | Layout | UUID of the group-by definition or owner associated with the change. |
| `TSCE.GroupByChangeArchive#3` | `previous_level` | Layout | Grouping level before the change. |
| `TSCE.GroupByChangeArchive#4` | `updated_level` | Layout | Grouping level after the change. |
| `TSCE.GroupByChangeArchive#5` | `previous_to_updated_map` | Layout | UUID map from the previous grouping state to the updated state. |
| `TSCE.GroupByChangeArchive#6` | `updated_to_previous_map` | Layout | UUID map from the updated grouping state back to the previous state. |
| `TSCE.GroupByChangeArchive#7` | `removed_group_uids` | Layout | UUIDs of group nodes removed by the change. |
| `TSCE.GroupByChangeArchive#8` | `grouping_column_changes` | Layout | Per-column grouping-level changes. |

### `TSCE.GroupByChangeArchive.GroupingColumnChangeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.GroupByChangeArchive.GroupingColumnChangeArchive#1` | `old_level` | Layout | Column grouping level before the change. |
| `TSCE.GroupByChangeArchive.GroupingColumnChangeArchive#2` | `new_level` | Layout | Column grouping level after the change. |

### `TSCE.IndexedUidsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.IndexedUidsArchive#1` | `uids` | Layout | UUID entries in the indexed collection or rewrite range. |

### `TSCE.IndexedUidsArchive.IndexedUid`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.IndexedUidsArchive.IndexedUid#1` | `uid_for_index` | Layout | Stable UUID assigned to an entry at an index. |
| `TSCE.IndexedUidsArchive.IndexedUid#2` | `index_for_uid` | Layout | Unsigned index at which the UUID occurs. |

### `TSCE.MergeOriginMovedArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.MergeOriginMovedArchive#1` | `src_column` | Layout | Source column or row coordinate for the moved item, paired by repeated-array position. |
| `TSCE.MergeOriginMovedArchive#2` | `src_row` | Layout | Source column or row coordinate for the moved item, paired by repeated-array position. |
| `TSCE.MergeOriginMovedArchive#3` | `dst_column` | Layout | Destination column or row coordinate for the moved item, paired by repeated-array position. |
| `TSCE.MergeOriginMovedArchive#4` | `dst_row` | Layout | Destination column or row coordinate for the moved item, paired by repeated-array position. |

### `TSCE.MergeSourceArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.MergeSourceArchive#1` | `coord_column` | Layout | Column coordinate of the source cell for a merge. |
| `TSCE.MergeSourceArchive#2` | `coord_row` | Layout | Row coordinate of the source cell for a merge. |

### `TSCE.OwnerUIDMapperArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.OwnerUIDMapperArchive#1` | `table_uid` | Layout | UUID identifying the table that owns or contains this payload. |
| `TSCE.OwnerUIDMapperArchive#2` | `next_table_uid` | Layout | Next table owner UUID after the rewrite. |
| `TSCE.OwnerUIDMapperArchive#3` | `hidden_state_for_rows_owner_uid` | Layout | Current owner UUID for hidden row state. |
| `TSCE.OwnerUIDMapperArchive#4` | `next_hidden_state_for_rows_owner_uid` | Layout | Next owner UUID for hidden row state. |
| `TSCE.OwnerUIDMapperArchive#5` | `hidden_state_for_columns_owner_uid` | Layout | Current owner UUID for hidden column state. |
| `TSCE.OwnerUIDMapperArchive#6` | `next_hidden_state_for_columns_owner_uid` | Layout | Next owner UUID for hidden column state. |
| `TSCE.OwnerUIDMapperArchive#7` | `conditional_style_owner_uid` | Layout | Current owner UUID for conditional styles. |
| `TSCE.OwnerUIDMapperArchive#8` | `next_conditional_style_owner_uid` | Layout | Next owner UUID for conditional styles. |
| `TSCE.OwnerUIDMapperArchive#9` | `sort_rule_reference_tracker_owner_uid` | Layout | Current owner UUID for sort-rule reference tracking. |
| `TSCE.OwnerUIDMapperArchive#10` | `next_sort_rule_reference_tracker_owner_uid` | Layout | Next owner UUID for sort-rule reference tracking. |
| `TSCE.OwnerUIDMapperArchive#11` | `merge_owner_uid` | Layout | Current owner UUID for merge state. |
| `TSCE.OwnerUIDMapperArchive#12` | `next_merge_owner_uid` | Layout | Next owner UUID for merge state. |
| `TSCE.OwnerUIDMapperArchive#15` | `category_aggregates_owner_uid` | Layout | Current owner UUID for category aggregates. |
| `TSCE.OwnerUIDMapperArchive#16` | `next_category_aggregates_owner_uid` | Layout | Next owner UUID for category aggregates. |
| `TSCE.OwnerUIDMapperArchive#17` | `group_by_uid` | Layout | Current group-by definition UUID. |
| `TSCE.OwnerUIDMapperArchive#18` | `next_group_by_uid` | Layout | Next group-by definition UUID. |
| `TSCE.OwnerUIDMapperArchive#19` | `pencil_annotation_owner_uid` | Layout | Current owner UUID for pencil annotations. |
| `TSCE.OwnerUIDMapperArchive#20` | `next_pencil_annotation_owner_uid` | Layout | Next owner UUID for pencil annotations. |

### `TSCE.RegionInfoArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.RegionInfoArchive#1` | `table_uid` | Layout | UUID identifying the table that owns or contains this payload. |
| `TSCE.RegionInfoArchive#2` | `column_uids` | Layout | Indexed UUIDs for the columns in the region. |
| `TSCE.RegionInfoArchive#3` | `row_uids` | Layout | Indexed UUIDs for the rows in the region. |

### `TSCE.RegionMovedInfoArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.RegionMovedInfoArchive#1` | `src_region` | Layout | Description of the source region before the move. |
| `TSCE.RegionMovedInfoArchive#2` | `dst_region` | Layout | Description of the destination region after the move. |
| `TSCE.RegionMovedInfoArchive#3` | `span_rows` | Layout | Whether the moved region spans rows. |
| `TSCE.RegionMovedInfoArchive#4` | `span_columns` | Layout | Whether the moved region spans columns. |
| `TSCE.RegionMovedInfoArchive#5` | `original_src_region` | Layout | Original source-region description retained when the source was transformed. |
| `TSCE.RegionMovedInfoArchive#6` | `final_dest_table_uid` | Layout | UUID of the table containing the final destination. |

### `TSCE.RewriteGroupNodeUIDInfoArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.RewriteGroupNodeUIDInfoArchive#1` | `group_by_uid` | Layout | UUID of the group-by definition or owner associated with the change. |
| `TSCE.RewriteGroupNodeUIDInfoArchive#2` | `group_node_uid_map` | Layout | Map from old group-node UUIDs to replacement UUIDs. |

### `TSCE.RewriteRangeEntryArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.RewriteRangeEntryArchive#1` | `range_location` | Layout | Location of the affected range in the rewritten axis or collection. |
| `TSCE.RewriteRangeEntryArchive#2` | `range_length` | Layout | Length of the affected range. |
| `TSCE.RewriteRangeEntryArchive#3` | `range_uids` | Layout | UUIDs occupying the affected rewritten range. |
| `TSCE.RewriteRangeEntryArchive#4` | `offset` | Layout | Offset applied when the range is moved or rewritten. |

### `TSCE.RewriteTableUIDInfoArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.RewriteTableUIDInfoArchive#1` | `table_uid_map` | Layout | Old-to-new table UUID mappings produced by a table rewrite. |

### `TSCE.RewriteTableUIDInfoArchive.TableUIDMapEntryArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.RewriteTableUIDInfoArchive.TableUIDMapEntryArchive#1` | `prev_table_uid` | Layout | Table UUID before the rewrite. |
| `TSCE.RewriteTableUIDInfoArchive.TableUIDMapEntryArchive#2` | `new_table_uid` | Layout | Table UUID after the rewrite. |

### `TSCE.TableTransposeInfoArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.TableTransposeInfoArchive#3` | `number_of_footer_rows` | Layout | Number of footer rows in the transposed table. |
| `TSCE.TableTransposeInfoArchive#4` | `body_range_for_transposed_table` | Layout | Body range occupied by the transposed table. |

### `TSCE.UuidSetStoreArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.UuidSetStoreArchive#1` | `uuidSet` | Layout | Stored UUID sets, each assigned an index for compact reuse. |

### `TSCE.UuidSetStoreArchive.UuidSet`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.UuidSetStoreArchive.UuidSet#1` | `uuid` | Layout | UUID member of this stored UUID set. |
| `TSCE.UuidSetStoreArchive.UuidSet#2` | `index_of_set` | Layout | Index assigned to this UUID set. |

### `TSCE.ViewTractRefArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ViewTractRefArchive#1` | `table_uid` | Layout | UUID identifying the table that owns or contains this payload. |
| `TSCE.ViewTractRefArchive#2` | `uid_tract` | Layout | Optional UID tract selecting the rows or columns in the view. |
| `TSCE.ViewTractRefArchive#3` | `preserve_flags` | Layout | Optional flags controlling preservation of column or row properties. |
| `TSCE.ViewTractRefArchive#4` | `agg_index_level` | Layout | Optional aggregate-index level for the view. |
| `TSCE.ViewTractRefArchive#5` | `column_group_level` | Layout | Optional signed column- or row-group level for the view. |
| `TSCE.ViewTractRefArchive#6` | `row_group_level` | Layout | Optional signed column- or row-group level for the view. |

## Remote values and stocks

### `TSCE.RemoteDataSpecifierArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.RemoteDataSpecifierArchive#1` | `function_index` | Layout | Function-table index identifying the remote-data function. |
| `TSCE.RemoteDataSpecifierArchive#2` | `symbol` | Layout | Symbol naming the remote-data source, function, or stock. |
| `TSCE.RemoteDataSpecifierArchive#3` | `attribute` | Layout | Attribute code or attribute/value entries selecting a remote-data property. |
| `TSCE.RemoteDataSpecifierArchive#4` | `date` | Layout | Optional date argument associated with the remote-data or stock value. |

### `TSCE.RemoteDataStoreArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.RemoteDataStoreArchive#1` | `value_map` | Layout | Map from remote-data specifiers to cached cell values. |
| `TSCE.RemoteDataStoreArchive#2` | `stocks` | Layout | Cached stock records associated with the remote-data store. |

### `TSCE.RemoteDataValueMapArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.RemoteDataValueMapArchive#1` | `entry` | Layout | Remote-data specifier/value entries in the cache. |

### `TSCE.RemoteDataValueMapArchive.RemoteDataMapEntry`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.RemoteDataValueMapArchive.RemoteDataMapEntry#1` | `specifier` | Layout | Remote-data request descriptor used as the cache key. |
| `TSCE.RemoteDataValueMapArchive.RemoteDataMapEntry#2` | `value` | Layout | Cached cell value returned for the remote-data request. |

### `TSCE.StockArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.StockArchive#1` | `symbol` | Layout | Symbol naming the remote-data source, function, or stock. |
| `TSCE.StockArchive#2` | `date` | Layout | Optional date associated with the stock value. |
| `TSCE.StockArchive#3` | `attribute` | Layout | Attribute/value pairs returned for the stock record. |

### `TSCE.StockArchive.AttributeEntry`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.StockArchive.AttributeEntry#1` | `attribute` | Layout | Attribute code identifying the stock property. |
| `TSCE.StockArchive.AttributeEntry#2` | `value` | Layout | Textual value returned for that stock property. |

## References, spill regions and dependency indexes

### `TSCE.CategoryReferenceArchive.CatRefUidList`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CategoryReferenceArchive.CatRefUidList#1` | `uid` | Layout | UUIDs of category members in the referenced category sequence. |

### `TSCE.CellCoordinateVectorArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CellCoordinateVectorArchive#1` | `cell_coord` | Layout | Cell coordinate in the ordered coordinate vector or dependency entry. |

### `TSCE.CellDependenciesArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CellDependenciesArchive#2` | `num_dirty_cells` | Layout | Optional count of cells currently marked dirty. |

### `TSCE.CellRefSetArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CellRefSetArchive#1` | `owner_entries` | Layout | Owner-to-coordinate-set entries in the cell-reference set. |

### `TSCE.CellRefSetArchive.OwnerEntry`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CellRefSetArchive.OwnerEntry#1` | `owner_uid` | Layout | UUID of the owner whose coordinate set or state is being indexed. |
| `TSCE.CellRefSetArchive.OwnerEntry#2` | `coord_set` | Layout | Coordinate set belonging to the associated owner. |

### `TSCE.CellSpillSizesArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CellSpillSizesArchive#1` | `spills` | Layout | Cell-spill entries describing each spill origin and its footprint. |

### `TSCE.CellSpillSizesArchive.SpillForCell`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CellSpillSizesArchive.SpillForCell#1` | `coordinate` | Layout | Origin coordinate of the cell-spill region. |
| `TSCE.CellSpillSizesArchive.SpillForCell#2` | `spill_size` | Layout | Column-and-row dimensions of the spill footprint starting at the origin. |

### `TSCE.ExpandedCellRefObjectMapArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ExpandedCellRefObjectMapArchive#1` | `cell_ref_object_pair` | Layout | Cell-reference/object pairs that associate expanded references with objects. |

### `TSCE.ExpandedCellRefObjectPairArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ExpandedCellRefObjectPairArchive#1` | `cell_ref` | Layout | Cell reference used as the lookup key. |
| `TSCE.ExpandedCellRefObjectPairArchive#2` | `object` | Layout | Object associated with the cell reference. |

### `TSCE.RTreeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.RTreeArchive#1` | `data_file_id` | Layout | Identifier for the serialized R-tree data payload. |
| `TSCE.RTreeArchive#2` | `data_size` | Layout | Size of the serialized R-tree data payload. |
| `TSCE.RTreeArchive#3` | `data_num_dims` | Layout | Number of coordinate dimensions in each R-tree entry. |
| `TSCE.RTreeArchive#4` | `data_elem_size` | Layout | Size of one serialized R-tree element. |
| `TSCE.RTreeArchive#5` | `data_elem_real_size` | Layout | Populated or real size of one serialized R-tree element. |
| `TSCE.RTreeArchive#6` | `data_max_nodes` | Layout | Maximum number of child entries permitted in an R-tree node. |
| `TSCE.RTreeArchive#7` | `data_min_nodes` | Layout | Minimum number of child entries permitted in an R-tree node. |
| `TSCE.RTreeArchive#8` | `root` | Layout | Root node of the R-tree. |

### `TSCE.RTreeInternalNodeContentsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.RTreeInternalNodeContentsArchive#1` | `min` | Layout | Lower coordinate bounds for the child subtree. |
| `TSCE.RTreeInternalNodeContentsArchive#2` | `max` | Layout | Upper coordinate bounds for the child subtree. |
| `TSCE.RTreeInternalNodeContentsArchive#3` | `child` | Layout | Child R-tree node containing the indexed subtree. |

### `TSCE.RTreeLeafNodeContentsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.RTreeLeafNodeContentsArchive#1` | `min` | Layout | Lower coordinate bounds for the indexed cell reference. |
| `TSCE.RTreeLeafNodeContentsArchive#2` | `max` | Layout | Upper coordinate bounds for the indexed cell reference. |
| `TSCE.RTreeLeafNodeContentsArchive#3` | `cell_reference` | Layout | Cell reference stored at the R-tree leaf. |

### `TSCE.RTreeNodeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.RTreeNodeArchive#1` | `level` | Layout | R-tree node level relative to the leaves. |
| `TSCE.RTreeNodeArchive#2` | `count` | Layout | Number of contents stored in the R-tree node. |
| `TSCE.RTreeNodeArchive#3` | `internal_node_contents` | Layout | Internal-node contents containing child subtrees and their bounds. |
| `TSCE.RTreeNodeArchive#4` | `leaf_node_contents` | Layout | Leaf-node contents containing indexed cell references and their bounds. |

### `TSCE.RangeReferenceArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.RangeReferenceArchive#1` | `table_id` | Layout | UUID identifying the table containing the referenced range. |
| `TSCE.RangeReferenceArchive#2` | `top_left_column` | Layout | Column coordinate of the inclusive top-left corner. |
| `TSCE.RangeReferenceArchive#3` | `top_left_row` | Layout | Row coordinate of the inclusive top-left corner. |
| `TSCE.RangeReferenceArchive#4` | `bottom_right_column` | Layout | Column coordinate of the inclusive bottom-right corner. |
| `TSCE.RangeReferenceArchive#5` | `bottom_right_row` | Layout | Row coordinate of the inclusive bottom-right corner. |

### `TSCE.ReferenceArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ReferenceArchive#1` | `reference_type` | Layout | Reference kind (CELL_REFERENCE, RANGE_REFERENCE, or NAME_DEPENDENCY). |
| `TSCE.ReferenceArchive#2` | `cell_reference` | Layout | Cell-reference payload selected when the reference kind is CELL_REFERENCE. |
| `TSCE.ReferenceArchive#3` | `range_reference` | Layout | Range-reference payload selected when the reference kind is RANGE_REFERENCE. |

### `TSCE.ReferencesToDirtyArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ReferencesToDirtyArchive#1` | `to_dirty_owner_ids` | Layout | Owner IDs whose dependent state must be marked dirty. |
| `TSCE.ReferencesToDirtyArchive#2` | `to_dirty_cells` | Layout | Internal cell references that must be marked dirty. |
| `TSCE.ReferencesToDirtyArchive#3` | `to_dirty_cells_additional` | Layout | Internal cell references that must be marked dirty. |
| `TSCE.ReferencesToDirtyArchive#4` | `to_dirty_range_refs` | Layout | Range references whose dependent cells must be reconsidered. |
| `TSCE.ReferencesToDirtyArchive#6` | `calc_in_progress_cells` | Layout | Cells currently in calculation that are tracked as dirty. |
| `TSCE.ReferencesToDirtyArchive#7` | `to_update_precedents_cells` | Layout | Cells whose precedent relationships need updating. |

### `TSCE.SpanningDependenciesArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.SpanningDependenciesArchive#1` | `column` | Layout | Columns that provide the dependency span. |
| `TSCE.SpanningDependenciesArchive#2` | `range_context` | Layout | Dependency range context (DEFAULT or INCLUDE_HEADERS). |
| `TSCE.SpanningDependenciesArchive#3` | `cell` | Layout | Explicit cell references participating in the dependency span. |
| `TSCE.SpanningDependenciesArchive#6` | `referring_column_to_local_cells` | Layout | Column-to-cell dependency entries for local or remote references. |
| `TSCE.SpanningDependenciesArchive#7` | `referring_column_to_remote_cells` | Layout | Column-to-cell dependency entries for local or remote references. |

### `TSCE.SpanningDependenciesArchive.ReferringColumnToLocalCells`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.SpanningDependenciesArchive.ReferringColumnToLocalCells#1` | `column` | Layout | Column whose span points to local cells. |
| `TSCE.SpanningDependenciesArchive.ReferringColumnToLocalCells#2` | `range_context` | Layout | Dependency range context (DEFAULT or INCLUDE_HEADERS). |
| `TSCE.SpanningDependenciesArchive.ReferringColumnToLocalCells#3` | `cell_coordinate` | Layout | Local cell coordinates reached from the column. |

### `TSCE.SpanningDependenciesArchive.ReferringColumnToRemoteCells`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.SpanningDependenciesArchive.ReferringColumnToRemoteCells#1` | `column` | Layout | Column whose span points to remote cells. |
| `TSCE.SpanningDependenciesArchive.ReferringColumnToRemoteCells#2` | `range_context` | Layout | Dependency range context (DEFAULT or INCLUDE_HEADERS). |
| `TSCE.SpanningDependenciesArchive.ReferringColumnToRemoteCells#3` | `internal_cell_reference` | Layout | Internal references reached from the column. |

### `TSCE.VolatileDependenciesArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.VolatileDependenciesArchive#1` | `volatile_time_cell_column` | Layout | Column coordinates of cells volatile because they depend on time. |
| `TSCE.VolatileDependenciesArchive#2` | `volatile_time_cell_row` | Layout | Row coordinates paired by repeated-array position with volatile_time_cell_column. |
| `TSCE.VolatileDependenciesArchive#3` | `volatile_random_cell_column` | Layout | Column coordinates of cells volatile because they depend on randomness. |
| `TSCE.VolatileDependenciesArchive#4` | `volatile_random_cell_row` | Layout | Row coordinates paired by repeated-array position with volatile_random_cell_column. |
| `TSCE.VolatileDependenciesArchive#5` | `volatile_location_cell_column` | Layout | Column coordinates of cells volatile because they depend on location. |
| `TSCE.VolatileDependenciesArchive#6` | `volatile_location_cell_row` | Layout | Row coordinates paired by repeated-array position with volatile_location_cell_column. |
| `TSCE.VolatileDependenciesArchive#7` | `volatile_compass_cell_column` | Layout | Column coordinates of cells volatile because they depend on compass state. |
| `TSCE.VolatileDependenciesArchive#8` | `volatile_compass_cell_row` | Layout | Row coordinates paired by repeated-array position with volatile_compass_cell_column. |
| `TSCE.VolatileDependenciesArchive#9` | `calculated_dependency_cell_column` | Layout | Column coordinates of calculated dependency cells. |
| `TSCE.VolatileDependenciesArchive#10` | `calculated_dependency_cell_row` | Layout | Row coordinates paired by repeated-array position with calculated_dependency_cell_column. |
| `TSCE.VolatileDependenciesArchive#11` | `volatile_geometry_cell` | Layout | Coordinates of cells volatile because they depend on geometry. |
| `TSCE.VolatileDependenciesArchive#13` | `volatile_geometry_cell_reference` | Layout | References to cells volatile because they depend on geometry. |
| `TSCE.VolatileDependenciesArchive#15` | `volatile_locale_cell_column` | Layout | Column coordinates of cells volatile because they depend on locale. |
| `TSCE.VolatileDependenciesArchive#16` | `volatile_locale_cell_row` | Layout | Row coordinates paired by repeated-array position with volatile_locale_cell_column. |
| `TSCE.VolatileDependenciesArchive#17` | `volatile_sheet_table_name_cell_column` | Layout | Column coordinates of cells volatile because they depend on the sheet or table name. |
| `TSCE.VolatileDependenciesArchive#18` | `volatile_sheet_table_name_cell_row` | Layout | Row coordinates paired by repeated-array position with volatile_sheet_table_name_cell_column. |
| `TSCE.VolatileDependenciesArchive#19` | `volatile_remote_data_cell_column` | Layout | Column coordinates of cells volatile because they depend on remote data. |
| `TSCE.VolatileDependenciesArchive#20` | `volatile_remote_data_cell_row` | Layout | Row coordinates paired by repeated-array position with volatile_remote_data_cell_column. |

### `TSCE.WholeOwnerDependenciesArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.WholeOwnerDependenciesArchive#1` | `dependent_cell` | Layout | Dependent internal cell reference belonging to the owner. |
