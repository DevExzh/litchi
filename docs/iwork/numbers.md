# Numbers

A sheet is a drawing surface. Each table on it has its own grid, address
space, name, formula identity and styles. Two different cells called B2
can exist on one sheet. Keep the sheet, table and coordinate together.

## Finding the grid

Start with object 1, message type 1, in `Index/Document.iwa`. Select
the Numbers namespace before decoding it. Keynote also uses type 1.
Resolve each sheet in field 1 in order. Walk the sheet's field 2. A
drawable of type 6000 has its own position and refers to a type 6001
model via field 2. Continue at [Table layout](tables.md) for the
dimensions and [Cell records](cells.md) for the data.

For a concrete example, compare `table-relocation-native.numbers`
with `table-relocation-native-resaved.numbers` in
`test-data/iwork/numbers/`. Both use sheet IDs 904475 and 905488.

| Record | First file | Second file |
| --- | --- | --- |
| Sheet 1 drawable references | 904712, 905221 | 905221 |
| Sheet 2 drawable references | 905520 | 905520, 904712 |
| Table 1 drawable → model | 904712 → 904538 | 904712 → 904538 |
| Destination table drawable → model | 905520 → 905523 | 905520 → 905523 |

The first sheet keeps the image. Table 1 changes sheet and its B2 value
changes too. The model's table UUID survives the move. Its archive ID
happens to survive here too. Follow references anew after a save.
The sidebar has separate tree nodes whose identifiers change on save.
Reconstructing the sheet by scanning the sidebar would lose the image.

```sh
src=test-data/iwork/numbers/table-relocation-native
python3 -m tools.iwork diff "$src.numbers" "$src-resaved.numbers" --type 2
python3 -m tools.iwork cells "$src-resaved.numbers" --model 904538 --cell B2
```

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.DocumentArchive#1` | `sheets` | Native | Ordered links to sheet objects. Two occurrences can lead to sheets with independent tables of the same name. |
| `TN.DocumentArchive#3` | `calculation_engine` | Layout | Direct calculation engine link. Modern packages can use field 8 and the inherited engine instead. |
| `TN.DocumentArchive#4` | `stylesheet` | Native | Stylesheet reference, type 401. Resolve style IDs here. |
| `TN.DocumentArchive#5` | `sidebar_order` | Native | Root of the sidebar tree, type 205. Its sheet and table nodes have their own IDs. |
| `TN.DocumentArchive#6` | `theme` | Native | Spreadsheet theme link, type 12009. |
| `TN.DocumentArchive#7` | `uistate` | Layout | Inline view state. Also look for a separate view-state root. |
| `TN.DocumentArchive#8` | `super` | Native | Embedded application document. Its field 4 leads to the shared calculation engine. |
| `TN.DocumentArchive#9` | `custom_format_list` | Layout | Direct custom format collection. Look for an inherited collection as well. |
| `TN.DocumentArchive#10` | `printer_id` | Layout | Printer identifier for physical output. |
| `TN.DocumentArchive#11` | `paper_id` | Native | Paper identifier. The string `na-letter` accompanies a 612 by 792 point page. |
| `TN.DocumentArchive#12` | `page_size` | Native | Sheet paper dimensions in points before orientation and margins. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.FormBasedSheetArchive#1` | `super` | Layout | Embedded sheet properties of a form. |
| `TN.FormBasedSheetArchive#2` | `table_id` | Layout | UUID of the table to which the form is bound. Resolve in the table namespace. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.TreeNode#1` | `name` | Layout | Optional display name of the tree node. |
| `TSK.TreeNode#2` | `children` | Native | Ordered child references back to tree nodes. |
| `TSK.TreeNode#3` | `object` | Native | Underlying object. For a sheet node this resolves to the sheet. A table child resolves to a table drawable. |

## Sheet and print layout

In a Numbers 14.4 sheet with two tables, the first table had two header
rows, one footer row and frozen row and column headers. Those properties
belong to the table models. Each print header and footer list on the
sheet had three links to type 2001 text storages, even where no running
text was visible. Keep all slots in order, including the empty ones.
A reference count of three alone does not identify the alignment of
an individual slot.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.SheetArchive#1` | `name` | Native | Sheet tab name. |
| `TN.SheetArchive#2` | `drawable_infos` | Native | Ordered links to drawables. Table, chart, image and movie objects can share this list. |
| `TN.SheetArchive#3` | `in_portrait_page_orientation` | Native | Portrait flag for printing. Interpret with the document paper size. |
| `TN.SheetArchive#4` | `show_repeating_headers` | Layout | Repeat headers when printing across pages. Frozen table panes have separate controls. |
| `TN.SheetArchive#5` | `show_page_numbers` | Native | Print page numbers. |
| `TN.SheetArchive#6` | `is_autofit_on` | Native | Automatic scaling switch. Check it before treating field 7 as the chosen print scale. |
| `TN.SheetArchive#7` | `content_scale` | Native | Print scale factor stored as binary32. A scale of 72 percent is approximately 0.72000003. |
| `TN.SheetArchive#8` | `page_order` | Native | Print traversal. Zero runs top to bottom. One runs left to right. |
| `TN.SheetArchive#10` | `print_margins` | Native | Four print margins in points, for example 54 at top and bottom and 36 at left and right. |
| `TN.SheetArchive#11` | `using_start_page_number` | Native | Enables the explicit first page number. False can coexist with a stored value of 1. |
| `TN.SheetArchive#12` | `start_page_number` | Native | Starting page number when enabled. |
| `TN.SheetArchive#13` | `page_header_inset` | Native | Inset for running headers in points. Independent of the top print margin. |
| `TN.SheetArchive#14` | `page_footer_inset` | Native | Inset for running footers in points. |
| `TN.SheetArchive#15` | `header_storage` | Layout | Single header text storage link. |
| `TN.SheetArchive#16` | `footer_storage` | Layout | Single footer text storage link. |
| `TN.SheetArchive#17` | `userDefinedGuideStorage` | Native | User-defined guides on this canvas, type 3047. |
| `TN.SheetArchive#18` | `headers` | Native | Ordered header text storage links. |
| `TN.SheetArchive#19` | `footers` | Native | Ordered footer text storage links. |
| `TN.SheetArchive#20` | `uses_single_header_footer` | Native | Single header and footer mode. False occurs with the three-slot lists. |
| `TN.SheetArchive#21` | `layout_direction` | Native | Layout direction, left to right for zero and right to left for one. Page order has its own enum. |
| `TN.SheetArchive#22` | `style` | Native | Style of the sheet canvas, type 12050. |
| `TN.SheetArchive#23` | `print_backgrounds` | Native | Whether backgrounds print. |
| `TN.SheetArchive#24` | `should_print_comments` | Native | Whether comments print. This is separate from comment visibility in the editor. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.EdgeInsetsArchive#1` | `top` | Native | Distance from the top edge. |
| `TSD.EdgeInsetsArchive#2` | `left` | Native | Distance from the left edge. |
| `TSD.EdgeInsetsArchive#3` | `bottom` | Native | Distance from the bottom edge. |
| `TSD.EdgeInsetsArchive#4` | `right` | Native | Distance from the right edge. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.SheetStyleArchive#1` | `super` | Native | Embedded base style with identity and inheritance. |
| `TN.SheetStyleArchive#2` | `override_count` | Native | Override count. A style containing a single fill has count one. |
| `TN.SheetStyleArchive#3` | `sheet_properties` | Native | Visual properties of the sheet. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.SheetStylePropertiesArchive#1` | `fill` | Native | Canvas background fill. Print visibility is a separate sheet setting. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.ThemeArchive#1` | `super` | Native | Embedded theme shared with the style system. |
| `TN.ThemeArchive#2` | `prototypes` | Layout | References to prototype objects for the theme. |

## View state and cell selection

Follow the inherited application's field 5 to type 210, then its field 1
to type 12026. Several versions of the per-sheet view can accompany that
object. See [type-zero payloads](package.md#type-zero-payloads). Selection
and scroll position are editor state. A cell with a saved selection can be
blank and a sheet without a saved selection can contain data.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.ViewStateArchive#1` | `view_state_root` | Native | Link to the application view. Can target a Numbers UI state, Pages view-state root or Keynote UI state. |
| `TSK.ViewStateArchive#2` | `document_revision_sequence` | Layout | Document revision sequence associated with this view. |
| `TSK.ViewStateArchive#3` | `document_revision_identifier` | Layout | Revision identity associated with this view. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.UIStateArchive#1` | `active_sheet_index` | Native | Zero-based active sheet index into the ordered sheet list. Required in the base UI state. |
| `TN.UIStateArchive#2` | `selected_info` | Layout | Direct selected drawable link. |
| `TN.UIStateArchive#3` | `sheet_uistate_dictionary_entry` | Layout | Per-sheet view entries keyed by a sheet reference. |
| `TN.UIStateArchive#4` | `table_selection` | Layout | Embedded table selection. Also inspect the selection path. |
| `TN.UIStateArchive#5` | `editing_sheet_index` | Layout | Index of the sheet used for editing. Preserve the difference between zero and an absent index. |
| `TN.UIStateArchive#6` | `document_mode` | Native | Stored application mode. Preserve unfamiliar values. |
| `TN.UIStateArchive#7` | `edit_mode_sheet_uistate_dictionary_entry` | Layout | Editor-specific per-sheet entries. |
| `TN.UIStateArchive#8` | `table_editing_mode` | Layout | Table editor mode. |
| `TN.UIStateArchive#9` | `form_focused_record_index` | Layout | Record with focus in a form. |
| `TN.UIStateArchive#10` | `form_focused_field_index` | Layout | Field with focus in a form. |
| `TN.UIStateArchive#11` | `in_chart_mode` | Layout | Chart-editing mode flag. |
| `TN.UIStateArchive#12` | `chart_selection` | Layout | Active chart selection. |
| `TN.UIStateArchive#13` | `sheet_selection` | Layout | Direct sheet selection link. |
| `TN.UIStateArchive#14` | `inspector_pane_visible` | Native | Visibility of the inspector pane. |
| `TN.UIStateArchive#15` | `inspector_pane_view_mode` | Native | Inspector content. Zero selects formatting and one selects filtering. |
| `TN.UIStateArchive#16` | `selected_quick_calc_functions` | Layout | Functions selected for the quick calculation display. |
| `TN.UIStateArchive#17` | `removed_all_quick_calc_functions` | Native | Explicitly removing all quick calculations can be distinguished from having no saved choice. |
| `TN.UIStateArchive#18` | `show_canvas_guides` | Native | Canvas guide visibility. |
| `TN.UIStateArchive#19` | `shows_comments` | Native | Editor comment visibility, independent of whether the sheet prints comments. |
| `TN.UIStateArchive#20` | `desktop_window_origin` | Native | Saved window origin in desktop coordinates. |
| `TN.UIStateArchive#21` | `desktop_window_size` | Native | Saved size of the window. |
| `TN.UIStateArchive#22` | `desktop_screen_size` | Native | Screen size associated with the window state. |
| `TN.UIStateArchive#23` | `chart_ui_state` | Layout | Application chart editor state. |
| `TN.UIStateArchive#24` | `selection_path` | Native | Current selection path shared across views. |
| `TN.UIStateArchive#25` | `inspector_pane_autohidden` | Native | Whether the editor automatically hid the inspector. |
| `TN.UIStateArchive#26` | `shows_sidebar` | Layout | Earlier sidebar visibility flag. |
| `TN.UIStateArchive#27` | `shows_rulers` | Native | Ruler visibility. |
| `TN.UIStateArchive#28` | `uuid_sheet_uistate_dictionary` | Native | Repeated sheet views keyed by sheet UUID. Can be replaced as a unit by a difference payload. |
| `TN.UIStateArchive#29` | `freehand_drawing_toolkit_state` | Native | Link to the freehand drawing controls. |
| `TN.UIStateArchive#30` | `selection_path_transformer` | Layout | Reference to the selection path transformer. |
| `TN.UIStateArchive#31` | `editing_disabled` | Native | Editing state of this view. Do not infer document protection from this field. |
| `TN.UIStateArchive#32` | `sidebar_visible` | Native | Sidebar visibility in the saved view. |
| `TN.UIStateArchive#33` | `sidebar_width` | Native | Sidebar width. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.UUIDSheetUIStateDictionaryArchive#1` | `sheet_uuid` | Native | Stable sheet key. Keep both halves of the UUID. |
| `TN.UUIDSheetUIStateDictionaryArchive#2` | `sheet_uistate` | Native | View parameters associated with this sheet. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.SheetUIStateArchive#1` | `view_scale` | Native | View magnification as a factor, for example 1.25 for 125 percent zoom. This differs from print scale. |
| `TN.SheetUIStateArchive#2` | `scroll_position` | Native | Scroll position for this view. |
| `TN.SheetUIStateArchive#3` | `previous_view_scale` | Native | Previous magnification. |
| `TN.SheetUIStateArchive#4` | `scroll_position_is_unscaled` | Layout | Whether to interpret scroll positions in unscaled coordinates. |
| `TN.SheetUIStateArchive#5` | `previous_scroll_position` | Native | Scroll position for the previous view. |
| `TN.SheetUIStateArchive#6` | `scroll_position_valid` | Native | Validity of the current scroll point. |
| `TN.SheetUIStateArchive#7` | `previous_scroll_position_valid` | Native | Validity of the previous scroll point. |
| `TN.SheetUIStateArchive#8` | `visible_size` | Native | Current visible extent. |
| `TN.SheetUIStateArchive#9` | `previous_visible_size` | Native | Previous visible extent. |
| `TN.SheetUIStateArchive#10` | `device_idiom` | Native | Device class for these view parameters. |
| `TN.SheetUIStateArchive#11` | `selection_path` | Native | Selection path in the sheet view. |
| `TN.SheetUIStateArchive#12` | `selection_path_transformer` | Layout | Reference to a transformer for that path. |

In `basic.numbers` the current selection path points to five objects.
Their successive types are 219, 12028, 3045, 3061 and 6030. The first
payload is empty. Its exact declaration is unresolved. Type 12028 points
to a sheet. The next two point to the **same table drawable** using
different tags. The last step chooses a range within the table.

In Numbers 14.4 an empty type 6283 record can follow type 6030 at
index 5. This extra step occurs with a checkbox, slider, stepper,
rating or pop-up menu in focus. Explicitly selecting the same cell
as a range can omit it. Both current and per-sheet paths can have
this suffix. Its position is consistent with the empty declaration
`TST.ControlCellSelectionArchive`. An empty payload cannot establish
the name by itself. Read the [control key](tables.md#interactive-cells)
in the packed cell even when the marker is absent.

Types 3045 and 3061 are structural matches for the canvas and drawable
selection declarations respectively. The distinction also holds when
the selected object is an image, chart or movie. An empty 3045 is
possible. Preserve the path when only the table contents change.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.SelectionPathArchive#1` | `ordered_selections` | Native | Ordered links from outer to more specific selections. The applicable object types depend on the application. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.SheetSelectionArchive#1` | `sheet` | Native | Sheet reference, type 2. |
| `TN.SheetSelectionArchive#2` | `paginated` | Native | Page-based mode of the selection. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.CanvasSelectionArchive#1` | `infos` | Native | Selected drawable references in the canvas, including tables and images. |
| `TSD.CanvasSelectionArchive#2` | `container` | Layout | Parent container link. |
| `TSD.CanvasSelectionArchive#3` | `non_interactive_infos` | Layout | Drawables selected without interactive editing. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.DrawableSelectionArchive#2` | `infos` | Native | Links to selected drawable objects in the next selection step. |
| `TSD.DrawableSelectionArchive#3` | `non_interactive_infos` | Layout | Additional non-interactive selections. |

The selection for B4 has a zero-based column of 1 and row of 3.
Its compact word is `0x00010003`, or `03 00 01 00` on disk. A
single-cell extent in the example is `0x00010001`. The high half holds
the column and the low half the row for this coordinate. Retain expanded
coordinates for larger ranges and stable IDs across insertions. This
packing is specific to this coordinate field. Tile offsets and formula
reference offsets use other encodings.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.SelectionArchive#1` | `tableModel` | Layout | Direct table model link. Check the drawable reference too. |
| `TST.SelectionArchive#4` | `selection_type` | Native | Selection kind. Values 1 and 2 denote row and column, 6 a region and 7 no selection. The other declared values are deprecated. |
| `TST.SelectionArchive#5` | `anchor_cell` | Native | Anchor coordinate in the table. |
| `TST.SelectionArchive#6` | `cell_ranges` | Native | Selected rectangles as origins and extents. |
| `TST.SelectionArchive#7` | `base_ranges` | Layout | Base rectangles used by the selection. |
| `TST.SelectionArchive#8` | `cursor_cell` | Native | Cursor cell, which can differ from the anchor. |
| `TST.SelectionArchive#9` | `table_info` | Native | Reference to the selected table info, type 6000. Its field 2 identifies the model. |
| `TST.SelectionArchive#10` | `cell_uid_region` | Native | Selected region in stable row and column identifiers. |
| `TST.SelectionArchive#11` | `base_uid_region` | Native | Base region in stable identifiers. |
| `TST.SelectionArchive#12` | `anchor_cell_uid` | Native | Anchor expressed with stable identifiers. |
| `TST.SelectionArchive#13` | `cursor_cell_uid` | Native | Cursor expressed with stable identifiers. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CellUIDRegionArchive#1` | `cell_uid_ranges` | Native | Repeated rectangles in the row and column UUID space. |
