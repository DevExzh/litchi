# Charts

A modern chart is a drawing object (IWA type `5021`). The drawing base
provides the frame and transform. Its extension `10000` contains a
`TSCH.ChartArchive` **inside the same payload**. Decode the extension
before following object references. A chart preset in a theme can exist
even if there is no chart on a page, sheet or slide. The older
`TSCH.PreUFF` records have a separate layout.

## Grid order and series

Read `TSCH.ChartArchive#7` as a matrix. Use the wire order of the
repeated rows, then of the values in each row. The chart's series
direction changes the interpretation of the matrix. It never instructs
the protobuf reader to transpose the bytes.

For example, Keynote 14.4 stores these two inputs as follows.

| Direction in field 5 | Shape of field 7 | Raw rows of values | Series names for a column chart |
| --- | --- | --- | --- |
| 1, by row | 2 × 3 | `[-2.5, 12, 3.75]`, `[7, -1.25, 22]` | `Row_A`, `Longer_Row_B` |
| 2, by column | 3 × 2 | `[-2.5, 12]`, `[3.75, 7]`, `[-1.25, 22]` | `North_Value`, `South_Value` |

The second column series in the second grid is `[12, 7, 22]`. The
value `-1.25` is in row 2, column 0 (zero based). Its path from the
drawable is `10000 → 7 → 3[2] → 1[0] → 1`. The last tag has wire
type 1 and the eight bytes `00 00 00 00 00 00 f4 bf`, an IEEE 754
double in little-endian order. Rows and columns also have individual
UUID strings. Preserve those identities during a reorder.

To see the effect of field 5 in isolation, keep both rows fixed at
`[-4.5, 11.25, 3.75]` and `[8.5, -1.5, 22.125]`. With field 5
equal to 1, a column chart has two series across three categories. With
value 2 it has three series across two categories. For example, the
middle series is `[11.25, -1.5]`. The six doubles occur in the same
order in both files.

The following chart families retained the same complete matrices,
including negative numbers and all the values in the pie chart source.
A chart can render a subset. The **stored** grid alone does not determine
which data points are visible.

| Family | 2D tag value | 3D tag value |
| --- | --- | --- |
| Column (vertical bar) | 1 | 12 |
| Bar (horizontal bar) | 2 | 13 |
| Line | 3 | 14 |
| Area | 4 | 15 |
| Pie | 5 | 16 |
| Stacked column | 6 | 17 |
| Stacked bar | 7 | 18 |
| Stacked area | 8 | 19 |
| Scatter | 9 | — |

These numbers are values of `ChartArchive#1`. The separate scatter
format can be present for **every** family, including a pie. Use the
chart type first. In scatter mode a shared X series can supply the
coordinates for several Y series.

In a column-grouped scatter plot with rows `[-4.5, 11.25]`, `[3.75, 8.5]`
and `[-1.5, 22.125]`, the left column supplies X and the right supplies
Y. A row-grouped pie with the two fixed rows above kept all six values
but showed two wedges, approximately 35% and 65%. Those proportions
match the magnitudes 4.5 and 8.5 in the first column of this particular
grid. Do not discard unused grid entries when editing a pie.

### Keynote scripting codes

The numeric codes in the Keynote 14.4 scripting dictionary for
`add chart` use another numbering system. For example, a
`vertical_bar_2d` script value of 0 produces chart type 1, and a
`pie_2d` value of 7 produces chart type 5. These are the observed
translations for the available script choices.

| Scripting code | 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| Chart type | 1 | 6 | 2 | 7 | 3 | 4 | 8 | 5 | 9 |

| Scripting code | 12 | 13 | 14 | 15 | 16 | 17 | 18 | 19 |
| --- | --- | --- | --- | --- | --- | --- | --- | --- |
| Chart type | 12 | 17 | 13 | 18 | 14 | 15 | 19 | 16 |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartDrawableArchive#1` | `super` | Native | Drawing base with geometry, transforms and a possible comment. |
| `TSCH.ChartDrawableArchive#10000` | `unity` | Native | Embedded modern chart model, registered as the unity extension. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartGridArchive#1` | `row_name` | Native | Row labels in grid order. These supply series names when grouping by row. |
| `TSCH.ChartGridArchive#2` | `column_name` | Native | Column labels in grid order. These supply series names when grouping by column. |
| `TSCH.ChartGridArchive#3` | `grid_row` | Native | Repeated physical rows, independent of the grouping direction. |
| `TSCH.ChartGridArchive#4` | `idMap` | Native | Separate row and column identities paired with zero-based positions. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.GridRow#1` | `value` | Native | Repeated values across this row. Preserve an empty value's position. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.GridValue#1` | `numeric_value` | Native | Numeric sample encoded as an IEEE 754 double. Negative and fractional values are preserved. |
| `TSCH.GridValue#2` | `date_value_1_0` | Layout | Earlier date representation. Retain its original tag during round trips. |
| `TSCH.GridValue#3` | `duration_value` | Layout | Duration sample. Distinguish an interval from a point on the calendar. |
| `TSCH.GridValue#4` | `date_value` | Layout | Date sample in the newer date representation. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartGridArchive.ChartGridRowColumnIdMap#1` | `row_id_map` | Native | Map of stable row identities to current row numbers. |
| `TSCH.ChartGridArchive.ChartGridRowColumnIdMap#2` | `column_id_map` | Native | Independent map of column identities to current column numbers. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartGridArchive.ChartGridRowColumnIdMap.Entry#1` | `uniqueId` | Native | UUID string for one row or column. Separate grids with the same values can use different UUIDs. |
| `TSCH.ChartGridArchive.ChartGridRowColumnIdMap.Entry#2` | `index` | Native | Zero-based coordinate along the indicated axis. |

## Chart model

The style and non-style pairs refer to separate objects. A drawing can
carry six default series styles, two value axis styles and one category
axis style while plotting just two series. Never use the length of the
style list as the data series count.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartArchive#1` | `chart_type` | Native | Chart family and dimensionality. See the table above and the full ChartType enum. |
| `TSCH.ChartArchive#2` | `scatter_format` | Native | X-coordinate organization. Value 2 (shared X) also occurs on non-scatter charts. |
| `TSCH.ChartArchive#3` | `legend_frame` | Native | Legend rectangle, separate from the enclosing chart frame. |
| `TSCH.ChartArchive#4` | `preset` | Native | Reference to the chart preset, type 5020. |
| `TSCH.ChartArchive#5` | `series_direction` | Native | Selects grouping by row (1) or column (2). Preserve unknown (0) separately. |
| `TSCH.ChartArchive#6` | `contains_default_data` | Layout | Identifies default chart data when populated. |
| `TSCH.ChartArchive#7` | `grid` | Native | Embedded grid with labels, values and identity maps. A linked chart can have both this field and a mediator. |
| `TSCH.ChartArchive#8` | `mediator` | Native | Optional link to a host data mediator. Numbers uses type 12006. |
| `TSCH.ChartArchive#9` | `chart_style` | Native | Chart style reference to type 5022. |
| `TSCH.ChartArchive#10` | `chart_non_style` | Native | Chart-specific settings reference to type 5023. |
| `TSCH.ChartArchive#11` | `legend_style` | Native | Legend style reference to type 5024. |
| `TSCH.ChartArchive#12` | `legend_non_style` | Native | Legend-specific settings reference to type 5025. |
| `TSCH.ChartArchive#13` | `value_axis_styles` | Native | Ordered value axis styles (5026). Includes a second slot even on simple column charts. |
| `TSCH.ChartArchive#14` | `value_axis_nonstyles` | Native | Corresponding value axis settings (5027). |
| `TSCH.ChartArchive#15` | `category_axis_styles` | Native | Category axis styles (5026), using the same record type as value axes. |
| `TSCH.ChartArchive#16` | `category_axis_nonstyles` | Native | Corresponding category axis settings (5027). |
| `TSCH.ChartArchive#17` | `series_theme_styles` | Native | Palette of series styles (5028). Includes unused styles. |
| `TSCH.ChartArchive#18` | `series_private_styles` | Native | Sparse private style overrides. A count of zero is valid with populated series. |
| `TSCH.ChartArchive#19` | `series_non_styles` | Native | Sparse series settings. Preserve the sparse indexes when aligning to the source grid. |
| `TSCH.ChartArchive#20` | `paragraph_styles` | Native | Paragraph style references (2022) for chart text. Distinct from grid label strings. |
| `TSCH.ChartArchive#21` | `multidataset_index` | Native | Stored data set index. Zero occurs on simple charts. |
| `TSCH.ChartArchive#22` | `needs_calc_engine_deferred_import_action` | Native | Deferred calculation import flag, false in ordinary Keynote charts. |
| `TSCH.ChartArchive#23` | `owned_preset` | Native | Optional chart-owned preset (5020), separate from the selected preset in field 4. |
| `TSCH.ChartArchive#24` | `is_dirty` | Native | Saved dirty flag. It can be explicitly false with a full grid. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartArchive#10000` | `preset_index_for_pasteboard` | Layout | Pasteboard preset position. Do not interpret this as a document object ID. |
| `TSCH.ChartArchive#10001` | `preset_uuid_for_pasteboard` | Layout | Pasteboard preset UUID for matching a preset at the destination. |
| `TSCH.ChartArchive#10002` | `scene3d_settings_constant_depth` | Native | 3D depth compatibility setting. Also present on flat charts. |
| `TSCH.ChartArchive#10003` | `custom_format_list_for_pasteboard` | Layout | Reference to portable custom formatting definitions. |
| `TSCH.ChartArchive#10004` | `last_applied_fill_set_lookup_string` | Layout | Lookup key for the most recently applied fill set. |
| `TSCH.ChartArchive#10005` | `reference_lines` | Native | Reference-line styles, settings and optional theme preset. |
| `TSCH.ChartArchive#10010` | `garlic_min_max_upgrade` | Layout | Migration state for older axis limits. |
| `TSCH.ChartArchive#10011` | `garlic_label_format_upgrade` | Layout | Migration state for older label formats. |
| `TSCH.ChartArchive#10021` | `upgraded_to_ui_state` | Layout | Records migration of editor state out of the chart model. |
| `TSCH.ChartArchive#10023` | `appearance_preserved_for_preset` | Native | Compatibility flag for preserving preset appearance. |
| `TSCH.ChartArchive#10024` | `supports_proportional_bended_callout_lines` | Native | Compatibility flag for proportional bent label connectors. |
| `TSCH.ChartArchive#10025` | `deprecated_supports_rounded_corners` | Layout | Older rounded-corner capability. Keep separate from the replacement flag. |
| `TSCH.ChartArchive#10026` | `supports_rounded_corners` | Native | Rounded-corner capability. The actual radii live in style fields. |
| `TSCH.ChartArchive#10027` | `supports_series_value_label_spacing` | Native | Capability for series-specific value label spacing. |
| `TSCH.ChartArchive#10028` | `supports_series_error_bar_spacing` | Native | Capability for series-specific error bar spacing. |
| `TSCH.ChartArchive#10029` | `supports_stacked_summary_labels` | Native | Capability for stacked summary labels, also true in charts without stacks. |
| `TSCH.ChartArchive#10030` | `cached_data_formatter_persistable_style_objects` | Native | Snapshot of format objects for axes, individual series and summary labels. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.RectArchive#1` | `origin` | Native | Origin point of this rectangle. Interpret it in the coordinate space of the owner. |
| `TSCH.RectArchive#2` | `size` | Native | Width and height, separate from origin. |

## Numbers links and cached grid

A Numbers chart can store both the source formulas and a displayable
grid. Follow `ChartArchive#8` to `TN.ChartMediatorArchive`. Treat
a populated formula set as a second source of meaning. Changing only
the embedded numeric grid can leave it inconsistent with the next
recalculation. An empty set of formula lists can coexist with a
mediator, so its presence alone is insufficient to identify linked data.

A row-oriented source with two series and four columns carries two data
formulas, two row-label formulas, four column-label formulas and direction
1. A data formula can be a row reference with cross-table information.
Apply the [expression rules](formulas.md) before interpreting the
coordinates. Keep label references separate from numeric data references.

In `test-data/iwork/numbers/chart-data-native.numbers`, start at chart
drawable 905656. Follow the model in extension 10000 and its field 8 to
mediator 905699 (type 12006). The UUID text in mediator field 2 matches
the UUID in dependency object 905663 (type 4008). This owner has
kind 2, internal number 22 and a field 11 reference back to the drawable.
Its C1 coordinate reads A2 on the source grid, owner 6. Both storage
forms refer to the same input. In `Index/CalculationEngine.iwa` the
inline record starts at byte 3495, and its copy in object 905689
starts at byte 4103. Each occupies 14 bytes including framing.

```sh
python3 -m tools.iwork dependencies test-data/iwork/numbers/chart-data-native.numbers --owner 22 --host C1
```

The chart has its own [calculation coordinates](formulas.md#trace-a-saved-precedent).
Treating its C1 as a source grid address would select a different cell.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.ChartMediatorArchive#1` | `super` | Native | Shared mediator state with local and remote series indexes. |
| `TN.ChartMediatorArchive#2` | `entity_id` | Native | Entity UUID string. This is independent of the mediator's integer archive identifier. |
| `TN.ChartMediatorArchive#3` | `formulas` | Native | Formula sets for the numeric series and the two label axes. |
| `TN.ChartMediatorArchive#4` | `columns_are_series` | Layout | Legacy series orientation flag. Check formula direction and chart orientation separately. |
| `TN.ChartMediatorArchive#5` | `is_registered_with_calc_engine` | Layout | Registration state with the calculation engine when present. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartMediatorArchive#1` | `info` | Layout | Optional back-reference to chart information. |
| `TSCH.ChartMediatorArchive#2` | `local_series_indexes` | Native | Local series indexes. The value 4294967295 occurs as a sentinel even on populated charts. |
| `TSCH.ChartMediatorArchive#3` | `remote_series_indexes` | Native | Remote series indexes. Observed 0, 1 and 2 alongside zero, one and two data formulas respectively. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TN.ChartMediatorFormulaStorage#1` | `data_formulae` | Native | Source expressions for the data series. A row expression can cover multiple samples. |
| `TN.ChartMediatorFormulaStorage#3` | `row_label_formulae` | Native | Source expressions for row labels in grid order. |
| `TN.ChartMediatorFormulaStorage#4` | `col_label_formulae` | Native | Source expressions for column labels in grid order. |
| `TN.ChartMediatorFormulaStorage#5` | `direction` | Native | Direction code. Linked examples use 1 or 2. Empty sets can store 0. |
| `TN.ChartMediatorFormulaStorage#6` | `error_custom_pos_formulae` | Layout | Sources of positive custom error magnitudes. |
| `TN.ChartMediatorFormulaStorage#7` | `error_custom_neg_formulae` | Layout | Sources of negative custom error magnitudes. |
| `TN.ChartMediatorFormulaStorage#8` | `error_custom_pos_scatterX_formulae` | Layout | Positive error expressions for the horizontal dimension of scatter charts. |
| `TN.ChartMediatorFormulaStorage#9` | `error_custom_neg_scatterX_formulae` | Layout | Negative error expressions for the horizontal dimension of scatter charts. |
| `TN.ChartMediatorFormulaStorage#10` | `scheme` | Native | Formula scheme discriminator. Zero occurs with both empty and populated sets. |

## Axes, lines and format caches

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartAxisIDArchive#1` | `axis_type` | Native | Axis role. Use the AxisType enum, including special roles for pie, size and polar charts. |
| `TSCH.ChartAxisIDArchive#2` | `ordinal` | Native | Ordinal within that role. Preserve it along with the role when matching an axis. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartReferenceLinesArchive#1` | `reference_line_non_styles_map` | Layout | Per-axis reference line settings and identity. |
| `TSCH.ChartReferenceLinesArchive#2` | `reference_line_styles_map` | Layout | Per-axis sparse lists of style references. |
| `TSCH.ChartReferenceLinesArchive#3` | `theme_preset_reference_line_style` | Native | Shared theme style for reference lines, type 5030. Can occur without individual lines. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartAxisReferenceLineNonStylesArchive#1` | `axis_id` | Layout | Axis hosting the following lines. |
| `TSCH.ChartAxisReferenceLineNonStylesArchive#2` | `reference_line_non_style_items` | Layout | Per-line settings in this axis's collection. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartReferenceLineNonStyleItem#1` | `non_style` | Layout | Object holding the line's non-style properties. |
| `TSCH.ChartReferenceLineNonStyleItem#2` | `uuid` | Layout | UUID for tracking the line independently of its position. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartAxisReferenceLineStylesArchive#1` | `axis_id` | Layout | Axis for which these styles apply. |
| `TSCH.ChartAxisReferenceLineStylesArchive#2` | `reference_line_styles` | Layout | Position-addressed style references. Do not compact missing slots. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CachedDataFormatterPersistableStyleObjects#1` | `axis_data_formatter_list` | Native | Saved format assignments indexed by axis identity. |
| `TSCH.CachedDataFormatterPersistableStyleObjects#2` | `series_data_formatter_list` | Native | Saved format assignments indexed by series number. |
| `TSCH.CachedDataFormatterPersistableStyleObjects#3` | `summary_label_style_object` | Native | Format object used for summary labels. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CachedAxisDataFormatterPersistableStyleObject#1` | `axis_id` | Native | Pair of axis role and ordinal. |
| `TSCH.CachedAxisDataFormatterPersistableStyleObject#2` | `style_object` | Native | Embedded TSK format structure used to render axis values. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.CachedSeriesDataFormatterPersistableStyleObject#1` | `series_index` | Native | Index of the target series. |
| `TSCH.CachedSeriesDataFormatterPersistableStyleObject#2` | `style_object` | Native | Embedded TSK format structure used to render that series. |

## Editor state

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartUIState#1` | `chart` | Native | Link back to the chart drawable (5021). |
| `TSCH.ChartUIState#2` | `cde_last_row_selected` | Native | Last selected row of the chart data editor. |
| `TSCH.ChartUIState#3` | `cde_last_col_selected` | Native | Last selected column of the chart data editor. |
| `TSCH.ChartUIState#4` | `cde_last_row_count` | Native | Remembered editor row count. Derive the current grid shape from its data. |
| `TSCH.ChartUIState#5` | `cde_last_col_count` | Native | Remembered editor column count. |
| `TSCH.ChartUIState#6` | `cde_use_full_keyboard` | Native | Saved keyboard preference for this editor. |
| `TSCH.ChartUIState#7` | `multi_data_set_index` | Native | Editor's multi-data-set selection. |
| `TSCH.ChartUIState#8` | `is_valid_multi_data_set_index` | Native | Whether field 7 carries a valid choice. |
| `TSCH.ChartUIState#10022` | `upgraded_from_model` | Layout | Marks state moved here from the chart model. |

## Trace a chart label to its font

A chart can have several point sizes even when it has just one visible
title. To trace the title, start with the chart's own list of paragraph
styles. A theme preset has a separate list. In the Numbers example below,
the chart's title and summary label select the same slot.

```sh
python3 -m tools.iwork chart-fonts test-data/iwork/numbers/chart-arrangement-native.numbers --chart 905656 --json
```

1. Read extension 10000 of chart drawable 905656. Follow field 9 of the
   embedded chart to style 904201 (type 5022).
2. Read field 20 in the style's extension 10000. In the decompressed
   `Index/DocumentStylesheet.iwa`, the key `a0 01` precedes the byte
   `0d` at offset 26647. The value 13 selects the fourteenth entry of
   the chart's repeated field 20. Find that entry at offset 6637 in
   `Index/CalculationEngine.iwa`. Its bytes are `a2 01 04 08 a2 98 37`.
   Here `a2 01` is a length-delimited field, `04` is the length and
   `08` starts field 1 of the reference. The varint `a2 98 37` at
   offset 6641 identifies paragraph style 904226 (type 2022).
3. Enter field 11 of the paragraph style and read
   [character property 3](text.md#character-properties). Starting one
   byte before offset 28755 in the decompressed
   `Index/DocumentStylesheet.iwa`, the bytes are `1d 00 00 40 41`.
   The key `1d` gives tag 3 and wire type 5. The following four bytes
   encode 12 points as a little-endian float.

The same chart uses slot 19 for an axis label default. At offset 30981
the four bytes `00 00 00 42` encode 32 points. A single font size
cannot describe the whole chart.

The command emits one row per zero-based slot in field 20. Keep repeated
references in place. Each role gives the style group, its position,
the referenced style, and the source style and tag of the index. Private
series positions come from explicit sparse indices in field 18. A row
with no roles has no matching index in the chart, legend, axis or series
styles examined here. A role can describe a hidden label, an unused
series style or a different chart family.

For each property, follow `TSS.StyleArchive#3` until a value is present
or the parent chain ends. The JSON `sources` map records the object
that supplied each value. The pairs of `_member` and `_offset` fields
locate the first value byte in the decompressed member. The `index`
pair identifies the role's slot number, `reference` identifies the
paragraph style ID and `size` identifies the float. Absent properties stay
absent. A false `bold` or `italic` flag overrides an inherited true
value. A true `font_name_null` clears an inherited font name and
produces `"name": null`. The command reports stored settings without
choosing a display font or applying a rich-text run override.

## Presets and style overlays

Look up the preset and the current styles separately. The same style
record type can be shared among charts or attached privately to one
series. Each modern style wrapper contains a `TSS.StyleArchive` base
and a `10000` extension with the actual settings. Resolve the base's
parent chain for absent fields. A present `false`, zero or empty
reference can therefore be significant. Paragraph style indices are
positions in a style collection, distinct from object IDs. Keep their
owning preset or chart with them when resolving text.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartPresetsArchive#1` | `chart_presets` | Native | Ordered references to the available presets (5020). |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartStylePreset#1` | `chart_style` | Native | Base chart appearance (5022). |
| `TSCH.ChartStylePreset#2` | `legend_style` | Native | Base legend appearance (5024). |
| `TSCH.ChartStylePreset#3` | `value_axis_styles` | Native | Value-axis style slots (5026), including secondary axes. |
| `TSCH.ChartStylePreset#4` | `category_axis_styles` | Native | Category-axis style slots (5026). |
| `TSCH.ChartStylePreset#5` | `series_styles` | Native | Palette of reusable series styles (5028). |
| `TSCH.ChartStylePreset#6` | `paragraph_styles` | Native | Paragraph styles (2022) used by titles, labels and other chart text. |
| `TSCH.ChartStylePreset#7` | `uuid` | Native | Stable preset UUID when supplied. Distinct from the numeric archive identifier. |
| `TSCH.ChartStylePreset#10000` | `preset_reference_line_styles` | Native | Container for the preset's reference-line styles. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartPresetReferenceLineStylesArchive#1` | `reference_line_styles` | Native | Reference-line styles (5030) available to this preset. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartStyleArchive#1` | `super` | Native | Style identity, owning stylesheet and optional inheritance. |
| `TSCH.ChartStyleArchive#10000` | `current` | Native | Current chart appearance in the generated chart style schema. |
| `TSCH.ChartStyleArchive#10001` | `chart_supports_series_summary_labels` | Native | Compatibility marker for series summary labels. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartNonStyleArchive#1` | `super` | Native | Style base for this instance's chart settings. |
| `TSCH.ChartNonStyleArchive#10000` | `current` | Native | Chart options and title overrides. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Generated.ChartNonStyleArchive#20` | `tschchartinfodefaultshowlegend` | Native | Whether to show the legend. Its style can still exist when hidden. |
| `TSCH.Generated.ChartNonStyleArchive#21` | `tschchartinfodefaultshowtitle` | Native | Whether to draw the title, independent of the stored title string. |
| `TSCH.Generated.ChartNonStyleArchive#22` | `tschchartinfodefaultskiphiddendata` | Native | Whether hidden source data is skipped. |
| `TSCH.Generated.ChartNonStyleArchive#23` | `tschchartinfodefaulttitle` | Native | Literal title text. This can survive changes to visibility. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Generated.ChartStyleArchive#1` | `tschchartinfodefault3dchartopacity` | Native | Opacity assigned to 3D charts. A stored value of 1 is opaque. |
| `TSCH.Generated.ChartStyleArchive#2` | `tschchartinfoarea3dlightingpackage` | Native | Lighting setup for three-dimensional areas. |
| `TSCH.Generated.ChartStyleArchive#3` | `tschchartinfobar3dlightingpackage` | Native | Lighting setup for three-dimensional bars. |
| `TSCH.Generated.ChartStyleArchive#4` | `tschchartinfocolumn3dlightingpackage` | Native | Lighting setup for three-dimensional columns. |
| `TSCH.Generated.ChartStyleArchive#5` | `tschchartinfodefault3dlightingpackage` | Native | Default lighting package when there is no applicable family override. |
| `TSCH.Generated.ChartStyleArchive#6` | `tschchartinfoline3dlightingpackage` | Native | Lighting setup for three-dimensional lines. |
| `TSCH.Generated.ChartStyleArchive#7` | `tschchartinfopie3dlightingpackage` | Native | Lighting setup for three-dimensional pies. |
| `TSCH.Generated.ChartStyleArchive#8` | `tschchartinfodefaultbackgroundfill` | Native | Default chart background fill. The Basic Black theme can store an explicit zero-length fill here. The plot grid has a separate field at tag 14. |
| `TSCH.Generated.ChartStyleArchive#10` | `tschchartinfodefaultborderopacity` | Native | Opacity applied to the chart border. |
| `TSCH.Generated.ChartStyleArchive#11` | `tschchartinfodefaultbordershadow` | Native | Border shadow parameters. These can be present with the border hidden. |
| `TSCH.Generated.ChartStyleArchive#12` | `tschchartinfodefaultborderstroke` | Native | Border outline, including its color and width. |
| `TSCH.Generated.ChartStyleArchive#13` | `tschchartinfodefaultcombinelayers` | Native | Whether chart layers are combined. |
| `TSCH.Generated.ChartStyleArchive#14` | `tschchartinfodefaultgridbackgroundfill` | Native | Fill behind the plotted grid. |
| `TSCH.Generated.ChartStyleArchive#15` | `tschchartinfodefaultgridbackgroundopacity` | Native | Opacity of the plot background. |
| `TSCH.Generated.ChartStyleArchive#16` | `tschchartinfodefaultinterbargap` | Native | Gap between bars in a cluster. The White preset stores 10 here. |
| `TSCH.Generated.ChartStyleArchive#17` | `tschchartinfodefaultintersetgap` | Native | Gap between successive clusters. The same preset stores 40 here. |
| `TSCH.Generated.ChartStyleArchive#18` | `tschchartinfodefaultshowborder` | Native | Visibility switch for the chart border. |
| `TSCH.Generated.ChartStyleArchive#20` | `tschchartinfodefaulttitleparagraphstyleindex` | Native | Paragraph style index for the title. |
| `TSCH.Generated.ChartStyleArchive#21` | `tschchartinfodefaultdatasetnameparagraphstyleindex` | Native | Paragraph style index for data set names. |
| `TSCH.Generated.ChartStyleArchive#30` | `tschchartinfodefaultsummarylabelparagraphstyleindex` | Native | Paragraph style index for summary labels. |
| `TSCH.Generated.ChartStyleArchive#31` | `tschchartinfodefaultsummarylabelvaluelabelspacing` | Native | Spacing mode for summary value labels. |
| `TSCH.Generated.ChartStyleArchive#32` | `tschchartinfodefaultsummarylabeloffset` | Native | Offset applied to summary labels. A preset stores 6. |
| `TSCH.Generated.ChartStyleArchive#122` | `tschchartinfodefaultroundedcornerradius` | Native | Corner radius. Zero is valid even when rounded corners are supported. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.LegendStyleArchive#1` | `super` | Native | Legend style identity and inheritance. |
| `TSCH.LegendStyleArchive#10000` | `current` | Native | Legend box and label appearance. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.LegendNonStyleArchive#1` | `super` | Native | Style base for legend-specific settings. |
| `TSCH.LegendNonStyleArchive#10000` | `current` | Native | Instance settings container. Can be an empty message. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Generated.LegendStyleArchive#1` | `tschlegendmodeldefaultfill` | Native | Legend box background. |
| `TSCH.Generated.LegendStyleArchive#2` | `tschlegendmodeldefaultlabelparagraphstyleindex` | Native | Paragraph style index for entry labels. |
| `TSCH.Generated.LegendStyleArchive#3` | `tschlegendmodeldefaultopacity` | Native | Opacity of the legend. |
| `TSCH.Generated.LegendStyleArchive#4` | `tschlegendmodeldefaultshadow` | Layout | Drop shadow for the legend box. |
| `TSCH.Generated.LegendStyleArchive#5` | `tschlegendmodeldefaultstroke` | Native | Stroke around the legend. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ReferenceLineStyleArchive#1` | `super` | Native | Reference-line style identity and inheritance. |
| `TSCH.ReferenceLineStyleArchive#10000` | `current` | Native | Stroke, shadow and label style selections. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Generated.ReferenceLineStyleArchive#1` | `tschreferencelinedefaultstroke` | Native | Line stroke across the plot. |
| `TSCH.Generated.ReferenceLineStyleArchive#2` | `tschreferencelinedefaultshadow` | Native | Shadow associated with the line. |
| `TSCH.Generated.ReferenceLineStyleArchive#3` | `tschreferencelinedefaultlabelparagraphstyleindex` | Native | Paragraph style index for the name of the line. |
| `TSCH.Generated.ReferenceLineStyleArchive#4` | `tschreferencelinedefaultvaluelabelparagraphstyleindex` | Native | Separate paragraph style index for its numeric value. |

### 3D chart textures

In Keynote's Gradient theme, a series style (type 5028) holds a current
block at tag 10000. Within the block, tags 6 through 10 hold fills for
area, bar, column, line and pie respectively. Follow extension 100 of
each `TSD.FillArchive` to a `TSCH.Chart3DFillArchive`. The same series
slot in the same texture set uses surface types 1 through 5 in that order.

For example, this fill selects the area surface of series slot 0.
The field key `a2 06` selects extension 100, the next byte `10`
gives a 16-byte message and field 2 contains the ten bytes of `Rich Metal`.
The other four surfaces change the value after `18`. The final `20 00`
is an explicit zero series index.

```sh
python3 -m tools.iwork decode TSD.FillArchive 'a2 06 10 12 0a 52 69 63 68 20 4d 65 74 61 6c 18 01 20 00'
```

The six texture sets `Rich Metal`, `Blue Paper`, `Slate`, `Wood`,
`Gray Paper` and `Fun` each have six series slots. These are preset
choices. Their presence in the theme does not imply that a slide
contains a chart or uses all six slots.

## 3D lighting

Lighting lives in the preset even in a package containing only flat
charts. Dispatch on the light-specific submessage. An entry called
`Directional Key` in a `Soft Light` package actually carries a point
light at `(-50, 90, 100, 0)`. Its display name is a poor type test.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Chart3DLightingPackageArchive#1` | `name` | Native | Preset display name, for example Soft Light. |
| `TSCH.Chart3DLightingPackageArchive#2` | `lights` | Native | Ordered light definitions. A typical set has four entries. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Chart3DLightArchive#1` | `name` | Native | Light name within the preset. |
| `TSCH.Chart3DLightArchive#2` | `ambient_color` | Native | Ambient color vector. |
| `TSCH.Chart3DLightArchive#3` | `diffuse_color` | Native | Diffuse color vector. |
| `TSCH.Chart3DLightArchive#4` | `specular_color` | Native | Specular color vector for highlights. |
| `TSCH.Chart3DLightArchive#5` | `intensity` | Native | Intensity multiplier, including fractional values such as 0.4. |
| `TSCH.Chart3DLightArchive#6` | `attenuation` | Native | Attenuation vector. Preserve all four components. |
| `TSCH.Chart3DLightArchive#7` | `coordinate_space` | Native | Coordinate space discriminator for the light transform. |
| `TSCH.Chart3DLightArchive#8` | `enabled` | Native | Whether this light contributes to the scene. |
| `TSCH.Chart3DLightArchive#9` | `point_light` | Native | Point source with a position. |
| `TSCH.Chart3DLightArchive#10` | `directional_light` | Native | Directional source with a direction vector. |
| `TSCH.Chart3DLightArchive#11` | `spot_light` | Native | Spotlight with position, direction, cutoff and falloff. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Chart3DVectorArchive#1` | `x` | Native | First component, X for a position or direction. |
| `TSCH.Chart3DVectorArchive#2` | `y` | Native | Second component, Y for a position or direction. |
| `TSCH.Chart3DVectorArchive#3` | `z` | Native | Third component, Z for a position or direction. |
| `TSCH.Chart3DVectorArchive#4` | `w` | Native | Fourth component. Both 0 and 1 occur. Keep the role of the enclosing vector. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Chart3DPointLightArchive#1` | `position` | Native | Source position in the selected coordinate space. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Chart3DDirectionalLightArchive#1` | `direction` | Native | Orientation of the parallel light rays. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Chart3DSpotLightArchive#1` | `position` | Native | Apex of the beam. |
| `TSCH.Chart3DSpotLightArchive#2` | `direction` | Native | Beam direction. |
| `TSCH.Chart3DSpotLightArchive#3` | `cutoff` | Native | Cutoff parameter defining the beam boundary. |
| `TSCH.Chart3DSpotLightArchive#4` | `dropoff` | Native | Angular dropoff parameter. |

## Axis settings

Read the two role-specific columns of the style through their own
settings. For example, a value axis can draw major gridlines while the
category axis has a stored stroke with gridline display disabled. Neither
a stroke nor a title string implies that it is visible.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartAxisStyleArchive#1` | `super` | Native | Axis style base, including the optional parent. |
| `TSCH.ChartAxisStyleArchive#10000` | `current` | Native | Axis drawing defaults and label style positions. |
| `TSCH.ChartAxisStyleArchive#10001` | `axis_supports_radar` | Native | Capability for radar axes. Also occurs in presets for rectangular charts. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartAxisNonStyleArchive#1` | `super` | Native | Style base of the axis settings. |
| `TSCH.ChartAxisNonStyleArchive#10000` | `current` | Native | Axis-specific counts, label and title overrides. |
| `TSCH.ChartAxisNonStyleArchive#10001` | `axis_supports_custom_number_format` | Native | Custom number format compatibility flag. |
| `TSCH.ChartAxisNonStyleArchive#10002` | `axis_supports_custom_date_format` | Native | Custom date format compatibility flag. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Generated.ChartAxisNonStyleArchive#5` | `tschchartaxisvaluenumberofmajorgridlines` | Native | Requested major gridline count on the value axis. |
| `TSCH.Generated.ChartAxisNonStyleArchive#6` | `tschchartaxisvaluenumberofminorgridlines` | Native | Requested minor gridline count on the value axis. |
| `TSCH.Generated.ChartAxisNonStyleArchive#9` | `tschchartaxiscategoryshowlabels` | Native | Category label visibility override. |
| `TSCH.Generated.ChartAxisNonStyleArchive#10` | `tschchartaxisdefaultshowlabels` | Native | Default label visibility when there is no role-specific setting. |
| `TSCH.Generated.ChartAxisNonStyleArchive#11` | `tschchartaxisvalueshowlabels` | Native | Value label visibility override. |
| `TSCH.Generated.ChartAxisNonStyleArchive#13` | `tschchartaxiscategoryshowtitle` | Native | Whether to display the category axis title. |
| `TSCH.Generated.ChartAxisNonStyleArchive#14` | `tschchartaxisvalueshowtitle` | Native | Whether to display the value axis title. |
| `TSCH.Generated.ChartAxisNonStyleArchive#15` | `tschchartaxiscategorytitle` | Native | Category axis title text. |
| `TSCH.Generated.ChartAxisNonStyleArchive#16` | `tschchartaxisvaluetitle` | Native | Value axis title text. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Generated.ChartAxisStyleArchive#1` | `tschchartaxiscategory3dgridlineopacity` | Native | 3D category gridline opacity. |
| `TSCH.Generated.ChartAxisStyleArchive#2` | `tschchartaxisvalue3dgridlineopacity` | Native | 3D value gridline opacity. |
| `TSCH.Generated.ChartAxisStyleArchive#3` | `tschchartaxiscategory3dgridlinestroke` | Native | 3D category gridline stroke. |
| `TSCH.Generated.ChartAxisStyleArchive#4` | `tschchartaxisvalue3dgridlinestroke` | Native | 3D value gridline stroke. |
| `TSCH.Generated.ChartAxisStyleArchive#5` | `tschchartaxiscategoryhorizontalspacing` | Native | Horizontal spacing parameter for category labels. |
| `TSCH.Generated.ChartAxisStyleArchive#6` | `tschchartaxiscategorylabelparagraphstyleindex` | Native | Paragraph style index for category labels. |
| `TSCH.Generated.ChartAxisStyleArchive#7` | `tschchartaxisdefaultlabelparagraphstyleindex` | Native | Default paragraph style index for axis labels. |
| `TSCH.Generated.ChartAxisStyleArchive#8` | `tschchartaxisvaluelabelparagraphstyleindex` | Native | Paragraph style index for value labels. |
| `TSCH.Generated.ChartAxisStyleArchive#9` | `tschchartaxiscategorylabelsorientation` | Native | Category label orientation. A horizontal preset stores zero. |
| `TSCH.Generated.ChartAxisStyleArchive#11` | `tschchartaxisvaluelabelsorientation` | Native | Orientation of the value labels. |
| `TSCH.Generated.ChartAxisStyleArchive#12` | `tschchartaxiscategorymajorgridlineopacity` | Native | Opacity of major category gridlines. |
| `TSCH.Generated.ChartAxisStyleArchive#13` | `tschchartaxisvaluemajorgridlineopacity` | Native | Opacity of major value gridlines. |
| `TSCH.Generated.ChartAxisStyleArchive#14` | `tschchartaxiscategorymajorgridlineshadow` | Native | Shadow for major category gridlines. |
| `TSCH.Generated.ChartAxisStyleArchive#15` | `tschchartaxisvaluemajorgridlineshadow` | Native | Shadow for major value gridlines. |
| `TSCH.Generated.ChartAxisStyleArchive#16` | `tschchartaxiscategorymajorgridlinestroke` | Native | Major category gridline stroke. |
| `TSCH.Generated.ChartAxisStyleArchive#17` | `tschchartaxisvaluemajorgridlinestroke` | Native | Major value gridline stroke. |
| `TSCH.Generated.ChartAxisStyleArchive#18` | `tschchartaxiscategoryminorgridlineopacity` | Native | Opacity of minor category gridlines. |
| `TSCH.Generated.ChartAxisStyleArchive#19` | `tschchartaxisvalueminorgridlineopacity` | Native | Opacity of minor value gridlines. |
| `TSCH.Generated.ChartAxisStyleArchive#20` | `tschchartaxiscategoryminorgridlineshadow` | Native | Shadow for minor category gridlines. |
| `TSCH.Generated.ChartAxisStyleArchive#21` | `tschchartaxisvalueminorgridlineshadow` | Native | Shadow for minor value gridlines. |
| `TSCH.Generated.ChartAxisStyleArchive#22` | `tschchartaxiscategoryminorgridlinestroke` | Native | Minor category gridline stroke. |
| `TSCH.Generated.ChartAxisStyleArchive#23` | `tschchartaxisvalueminorgridlinestroke` | Native | Minor value gridline stroke. |
| `TSCH.Generated.ChartAxisStyleArchive#24` | `tschchartaxiscategoryshowaxis` | Native | Whether to draw the category axis line. |
| `TSCH.Generated.ChartAxisStyleArchive#25` | `tschchartaxisvalueshowaxis` | Native | Whether to draw the value axis line. |
| `TSCH.Generated.ChartAxisStyleArchive#26` | `tschchartaxiscategoryshowlastlabel` | Native | Whether to include the last category label. |
| `TSCH.Generated.ChartAxisStyleArchive#27` | `tschchartaxiscategoryshowmajorgridlines` | Native | Major category gridline visibility. |
| `TSCH.Generated.ChartAxisStyleArchive#28` | `tschchartaxisvalueshowmajorgridlines` | Native | Major value gridline visibility. |
| `TSCH.Generated.ChartAxisStyleArchive#29` | `tschchartaxiscategoryshowmajortickmarks` | Native | Major tick visibility on the category axis. |
| `TSCH.Generated.ChartAxisStyleArchive#30` | `tschchartaxisvalueshowmajortickmarks` | Native | Major tick visibility on the value axis. |
| `TSCH.Generated.ChartAxisStyleArchive#31` | `tschchartaxisvalueshowminimumlabel` | Native | Whether the minimum value receives a label. |
| `TSCH.Generated.ChartAxisStyleArchive#32` | `tschchartaxiscategoryshowminorgridlines` | Native | Minor category gridline visibility. |
| `TSCH.Generated.ChartAxisStyleArchive#33` | `tschchartaxisvalueshowminorgridlines` | Native | Minor value gridline visibility. |
| `TSCH.Generated.ChartAxisStyleArchive#34` | `tschchartaxiscategoryshowminortickmarks` | Native | Minor tick visibility on the category axis. |
| `TSCH.Generated.ChartAxisStyleArchive#35` | `tschchartaxisvalueshowminortickmarks` | Native | Minor tick visibility on the value axis. |
| `TSCH.Generated.ChartAxisStyleArchive#36` | `tschchartaxiscategorytickmarklocation` | Native | Location code for ticks relative to the category axis, including 2 and 3. |
| `TSCH.Generated.ChartAxisStyleArchive#37` | `tschchartaxisvaluetickmarklocation` | Native | Corresponding value-axis tick position, including 1 and 3. |
| `TSCH.Generated.ChartAxisStyleArchive#38` | `tschchartaxiscategorytitleparagraphstyleindex` | Native | Paragraph style index for the category axis title. |
| `TSCH.Generated.ChartAxisStyleArchive#39` | `tschchartaxisdefaulttitleparagraphstyleindex` | Native | Default paragraph style index for an axis title. |
| `TSCH.Generated.ChartAxisStyleArchive#40` | `tschchartaxisvaluetitleparagraphstyleindex` | Native | Paragraph style index for the value axis title. |
| `TSCH.Generated.ChartAxisStyleArchive#41` | `tschchartaxiscategoryverticalspacing` | Native | Vertical spacing parameter for category labels. |
| `TSCH.Generated.ChartAxisStyleArchive#44` | `tschchartaxispolarcategoryshowmajorgridlines` | Native | Separate major gridline visibility for a polar category axis. |

## Series settings

A series style carries options for several chart families at once.
Choose the applicable family after resolving the chart type. Retain
the inactive options when changing an individual property. In
particular, a marker can have an explicit fill as well as flags that
select the series fill or stroke as its color source.

Several marker sizes contain `0x7f7fffff` (the largest finite
binary32 value). Treat this as a special size value. The samples do
not establish the exact rule for computing an automatic size.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartSeriesStyleArchive#1` | `super` | Native | Series style base with optional parent. |
| `TSCH.ChartSeriesStyleArchive#10000` | `current` | Native | Drawing properties for this palette entry or private series override. |
| `TSCH.ChartSeriesStyleArchive#10001` | `series_supports_donut` | Native | Compatibility flag for doughnut series. |
| `TSCH.ChartSeriesStyleArchive#10002` | `series_supports_radar` | Native | Compatibility flag for radar series. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.ChartSeriesNonStyleArchive#1` | `super` | Native | Series-specific settings base. |
| `TSCH.ChartSeriesNonStyleArchive#10000` | `current` | Native | Individual series settings, separate from its palette appearance. |
| `TSCH.ChartSeriesNonStyleArchive#10001` | `series_supports_custom_number_format` | Native | Custom number format compatibility flag. |
| `TSCH.ChartSeriesNonStyleArchive#10002` | `series_supports_custom_date_format` | Native | Custom date format compatibility flag. |
| `TSCH.ChartSeriesNonStyleArchive#10003` | `series_supports_callout_lines` | Native | Callout line compatibility flag. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Generated.ChartSeriesNonStyleArchive#63` | `tschchartseriespiewedgeexplosion` | Native | Displacement of a pie wedge away from the center. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.Generated.ChartSeriesStyleArchive#1` | `tschchartseriesdefaulterrorbarlineend` | Native | End cap shape of error bars. |
| `TSCH.Generated.ChartSeriesStyleArchive#2` | `tschchartseriesdefaulterrorbarlineendscatterx` | Native | Independent end cap for horizontal scatter error bars. |
| `TSCH.Generated.ChartSeriesStyleArchive#3` | `tschchartseriesdefaulterrorbarshadow` | Native | Shadow applied to error bars. |
| `TSCH.Generated.ChartSeriesStyleArchive#4` | `tschchartseriesdefaulterrorbarstroke` | Native | Stroke of error bars. |
| `TSCH.Generated.ChartSeriesStyleArchive#5` | `tschchartseriesdefaulterrorbarstrokescatterx` | Native | Stroke for scatter X error bars. |
| `TSCH.Generated.ChartSeriesStyleArchive#6` | `tschchartseries3dareafill` | Native | 3D area surface fill. |
| `TSCH.Generated.ChartSeriesStyleArchive#7` | `tschchartseries3dbarfill` | Native | 3D horizontal bar surface fill. |
| `TSCH.Generated.ChartSeriesStyleArchive#8` | `tschchartseries3dcolumnfill` | Native | 3D column surface fill. |
| `TSCH.Generated.ChartSeriesStyleArchive#9` | `tschchartseries3dlinefill` | Native | 3D line surface fill. |
| `TSCH.Generated.ChartSeriesStyleArchive#10` | `tschchartseries3dpiefill` | Native | 3D pie wedge fill. |
| `TSCH.Generated.ChartSeriesStyleArchive#11` | `tschchartseriesareafill` | Native | Flat area fill under the series. |
| `TSCH.Generated.ChartSeriesStyleArchive#12` | `tschchartseriesbarfill` | Native | Horizontal bar fill. |
| `TSCH.Generated.ChartSeriesStyleArchive#13` | `tschchartseriescolumnfill` | Native | Column fill. |
| `TSCH.Generated.ChartSeriesStyleArchive#14` | `tschchartseriesdefaultfill` | Native | General series fill. |
| `TSCH.Generated.ChartSeriesStyleArchive#15` | `tschchartseriesmixedareafill` | Native | Area fill for the area component of a mixed chart. |
| `TSCH.Generated.ChartSeriesStyleArchive#16` | `tschchartseriesmixedcolumnfill` | Native | Column fill for the column component of a mixed chart. |
| `TSCH.Generated.ChartSeriesStyleArchive#17` | `tschchartseriespiefill` | Native | Pie wedge fill. |
| `TSCH.Generated.ChartSeriesStyleArchive#18` | `tschchartseriesarealabelparagraphstyleindex` | Native | Area label paragraph style index. |
| `TSCH.Generated.ChartSeriesStyleArchive#19` | `tschchartseriesbarlabelparagraphstyleindex` | Native | Bar label paragraph style index. |
| `TSCH.Generated.ChartSeriesStyleArchive#20` | `tschchartseriesdefaultlabelparagraphstyleindex` | Native | Default label paragraph style index. |
| `TSCH.Generated.ChartSeriesStyleArchive#21` | `tschchartserieslinelabelparagraphstyleindex` | Native | Line label paragraph style index. |
| `TSCH.Generated.ChartSeriesStyleArchive#22` | `tschchartseriesmixedlabelparagraphstyleindex` | Native | Mixed chart label paragraph style index. |
| `TSCH.Generated.ChartSeriesStyleArchive#23` | `tschchartseriespielabelparagraphstyleindex` | Native | Pie label paragraph style index. |
| `TSCH.Generated.ChartSeriesStyleArchive#24` | `tschchartseriesdefaultopacity` | Native | Series opacity. The opaque presets store 1. |
| `TSCH.Generated.ChartSeriesStyleArchive#25` | `tschchartseriesareaoutsidelabelparagraphstyleindex` | Native | Paragraph style index for labels outside the area. |
| `TSCH.Generated.ChartSeriesStyleArchive#26` | `tschchartseriesbaroutsidelabelparagraphstyleindex` | Native | Paragraph style index for labels outside bars. |
| `TSCH.Generated.ChartSeriesStyleArchive#27` | `tschchartseriesdefaultoutsidelabelparagraphstyleindex` | Native | Default outside label paragraph style index. |
| `TSCH.Generated.ChartSeriesStyleArchive#28` | `tschchartseriesmixedoutsidelabelparagraphstyleindex` | Native | Outside label paragraph style index for mixed charts. |
| `TSCH.Generated.ChartSeriesStyleArchive#29` | `tschchartseriespieoutsidelabelparagraphstyleindex` | Native | Outside label paragraph style index for pies. |
| `TSCH.Generated.ChartSeriesStyleArchive#30` | `tschchartseries3dareashadow` | Native | 3D area shadow. |
| `TSCH.Generated.ChartSeriesStyleArchive#31` | `tschchartseries3dbarshadow` | Native | 3D bar shadow. |
| `TSCH.Generated.ChartSeriesStyleArchive#32` | `tschchartseries3dcolumnshadow` | Native | 3D column shadow. |
| `TSCH.Generated.ChartSeriesStyleArchive#33` | `tschchartseries3dlineshadow` | Native | 3D line shadow. |
| `TSCH.Generated.ChartSeriesStyleArchive#34` | `tschchartseries3dpieshadow` | Native | 3D pie shadow. |
| `TSCH.Generated.ChartSeriesStyleArchive#35` | `tschchartseriesareashadow` | Native | Area shadow. |
| `TSCH.Generated.ChartSeriesStyleArchive#36` | `tschchartseriesbarshadow` | Native | Bar shadow. |
| `TSCH.Generated.ChartSeriesStyleArchive#37` | `tschchartseriesbubbleshadow` | Native | Bubble shadow. |
| `TSCH.Generated.ChartSeriesStyleArchive#39` | `tschchartserieslineshadow` | Native | Line shadow. |
| `TSCH.Generated.ChartSeriesStyleArchive#40` | `tschchartseriesmixedareashadow` | Native | Shadow for areas in mixed charts. |
| `TSCH.Generated.ChartSeriesStyleArchive#41` | `tschchartseriesmixedcolumnshadow` | Native | Shadow for columns in mixed charts. |
| `TSCH.Generated.ChartSeriesStyleArchive#42` | `tschchartseriesmixedlineshadow` | Native | Shadow for lines in mixed charts. |
| `TSCH.Generated.ChartSeriesStyleArchive#43` | `tschchartseriespieshadow` | Native | Pie shadow. |
| `TSCH.Generated.ChartSeriesStyleArchive#44` | `tschchartseriesscattershadow` | Native | Scatter shadow. |
| `TSCH.Generated.ChartSeriesStyleArchive#45` | `tschchartseriesareastroke` | Native | Outline of a filled area. |
| `TSCH.Generated.ChartSeriesStyleArchive#46` | `tschchartseriesbarstroke` | Native | Bar outline. |
| `TSCH.Generated.ChartSeriesStyleArchive#47` | `tschchartseriesbubblestroke` | Native | Bubble outline. |
| `TSCH.Generated.ChartSeriesStyleArchive#48` | `tschchartserieslinestroke` | Native | Stroke joining line points. |
| `TSCH.Generated.ChartSeriesStyleArchive#49` | `tschchartseriesmixedareastroke` | Native | Area outline in a mixed chart. |
| `TSCH.Generated.ChartSeriesStyleArchive#50` | `tschchartseriesmixedcolumnstroke` | Native | Column outline in a mixed chart. |
| `TSCH.Generated.ChartSeriesStyleArchive#51` | `tschchartseriesmixedlinestroke` | Native | Connecting line stroke in a mixed chart. |
| `TSCH.Generated.ChartSeriesStyleArchive#52` | `tschchartseriespiestroke` | Native | Pie wedge boundary stroke. |
| `TSCH.Generated.ChartSeriesStyleArchive#53` | `tschchartseriesscatterstroke` | Native | Scatter series stroke. |
| `TSCH.Generated.ChartSeriesStyleArchive#54` | `tschchartseriesareasymbolfill` | Native | Fill inside area markers. |
| `TSCH.Generated.ChartSeriesStyleArchive#55` | `tschchartseriesbubblesymbolfill` | Native | Fill inside bubble markers. |
| `TSCH.Generated.ChartSeriesStyleArchive#56` | `tschchartserieslinesymbolfill` | Native | Fill inside line markers. |
| `TSCH.Generated.ChartSeriesStyleArchive#57` | `tschchartseriesmixedareasymbolfill` | Native | Fill inside mixed area markers. |
| `TSCH.Generated.ChartSeriesStyleArchive#58` | `tschchartseriesmixedlinesymbolfill` | Native | Fill inside mixed line markers. |
| `TSCH.Generated.ChartSeriesStyleArchive#59` | `tschchartseriesscattersymbolfill` | Native | Fill inside scatter markers. |
| `TSCH.Generated.ChartSeriesStyleArchive#60` | `tschchartseriesareasymbolfilluseseriesfill` | Native | Use the series fill inside area markers. |
| `TSCH.Generated.ChartSeriesStyleArchive#61` | `tschchartserieslinesymbolfilluseseriesfill` | Native | Use the series fill inside line markers. |
| `TSCH.Generated.ChartSeriesStyleArchive#62` | `tschchartseriesmixedareasymbolfilluseseriesfill` | Native | Use the series fill inside mixed area markers. |
| `TSCH.Generated.ChartSeriesStyleArchive#64` | `tschchartseriesareasymbolfilluseseriesstroke` | Native | Use the series stroke as the area marker fill. |
| `TSCH.Generated.ChartSeriesStyleArchive#65` | `tschchartseriesbubblesymbolfilluseseriesstroke` | Native | Use the series stroke as the bubble fill. |
| `TSCH.Generated.ChartSeriesStyleArchive#66` | `tschchartserieslinesymbolfilluseseriesstroke` | Native | Use the series stroke as the line marker fill. |
| `TSCH.Generated.ChartSeriesStyleArchive#67` | `tschchartseriesmixedareasymbolfilluseseriesstroke` | Native | Use the series stroke as the mixed area marker fill. |
| `TSCH.Generated.ChartSeriesStyleArchive#68` | `tschchartseriesmixedlinesymbolfilluseseriesstroke` | Native | Use the series stroke as the mixed line marker fill. |
| `TSCH.Generated.ChartSeriesStyleArchive#69` | `tschchartseriesscattersymbolfilluseseriesstroke` | Native | Use the series stroke as the scatter marker fill. |
| `TSCH.Generated.ChartSeriesStyleArchive#70` | `tschchartseriesareasymbolsize` | Native | Area marker size, including the maximum-float special value. |
| `TSCH.Generated.ChartSeriesStyleArchive#71` | `tschchartserieslinesymbolsize` | Native | Line marker size. |
| `TSCH.Generated.ChartSeriesStyleArchive#72` | `tschchartseriesmixedareasymbolsize` | Native | Mixed area marker size. |
| `TSCH.Generated.ChartSeriesStyleArchive#73` | `tschchartseriesmixedlinesymbolsize` | Native | Mixed line marker size. |
| `TSCH.Generated.ChartSeriesStyleArchive#74` | `tschchartseriesscattersymbolsize` | Native | Scatter marker size. |
| `TSCH.Generated.ChartSeriesStyleArchive#75` | `tschchartseriesareasymbolstroke` | Native | Area marker outline. |
| `TSCH.Generated.ChartSeriesStyleArchive#76` | `tschchartseriesbubblesymbolstroke` | Native | Bubble marker outline. |
| `TSCH.Generated.ChartSeriesStyleArchive#77` | `tschchartserieslinesymbolstroke` | Native | Line marker outline. |
| `TSCH.Generated.ChartSeriesStyleArchive#78` | `tschchartseriesmixedareasymbolstroke` | Native | Mixed area marker outline. |
| `TSCH.Generated.ChartSeriesStyleArchive#79` | `tschchartseriesmixedlinesymbolstroke` | Native | Mixed line marker outline. |
| `TSCH.Generated.ChartSeriesStyleArchive#80` | `tschchartseriesscattersymbolstroke` | Native | Scatter marker outline. |
| `TSCH.Generated.ChartSeriesStyleArchive#81` | `tschchartseriesdefaulttrendlineequationopacity` | Native | Opacity of the trendline equation text. |
| `TSCH.Generated.ChartSeriesStyleArchive#82` | `tschchartseriesdefaulttrendlineequationparagraphstyleindex` | Native | Paragraph style index of the equation. |
| `TSCH.Generated.ChartSeriesStyleArchive#83` | `tschchartseriesdefaulttrendlinersquaredopacity` | Native | Opacity of the coefficient of determination label. |
| `TSCH.Generated.ChartSeriesStyleArchive#84` | `tschchartseriesdefaulttrendlinersquaredparagraphstyleindex` | Native | Paragraph style index of the R² label. |
| `TSCH.Generated.ChartSeriesStyleArchive#85` | `tschchartseriesdefaulttrendlineshadow` | Native | Trendline shadow. |
| `TSCH.Generated.ChartSeriesStyleArchive#86` | `tschchartseriesdefaulttrendlinestroke` | Native | Trendline stroke. |
| `TSCH.Generated.ChartSeriesStyleArchive#87` | `tschchartseriesareavaluelabelposition` | Native | Area value label position code. The sampled preset stores 8. |
| `TSCH.Generated.ChartSeriesStyleArchive#88` | `tschchartseriesbarvaluelabelposition` | Native | Bar value label position code. The sampled preset stores 4. |
| `TSCH.Generated.ChartSeriesStyleArchive#90` | `tschchartseriesdefaultvaluelabelposition` | Native | Fallback value label position code. A preset stores 5. |
| `TSCH.Generated.ChartSeriesStyleArchive#91` | `tschchartserieslinevaluelabelposition` | Native | Line value label position code. |
| `TSCH.Generated.ChartSeriesStyleArchive#92` | `tschchartseriesmixedareavaluelabelposition` | Native | Mixed area value label position code. |
| `TSCH.Generated.ChartSeriesStyleArchive#93` | `tschchartseriesmixedcolumnvaluelabelposition` | Native | Mixed column value label position code. |
| `TSCH.Generated.ChartSeriesStyleArchive#94` | `tschchartseriesmixedlinevaluelabelposition` | Native | Mixed line value label position code. |
| `TSCH.Generated.ChartSeriesStyleArchive#95` | `tschchartseriesscattervaluelabelposition` | Native | Scatter value label position code. |
| `TSCH.Generated.ChartSeriesStyleArchive#96` | `tschchartseriesstackedareavaluelabelposition` | Native | Stacked area value label position code. |
| `TSCH.Generated.ChartSeriesStyleArchive#97` | `tschchartseriesstackedbarvaluelabelposition` | Native | Stacked bar value label position code. |
| `TSCH.Generated.ChartSeriesStyleArchive#98` | `tschchartseriesdefaulterrorbarspacing` | Native | Error bar spacing parameter. |
| `TSCH.Generated.ChartSeriesStyleArchive#99` | `tschchartseriesdefaulterrorbarspacingscatterx` | Native | Spacing for scatter X error bars. |
| `TSCH.Generated.ChartSeriesStyleArchive#100` | `tschchartseriesdefaultvaluelabelspacing` | Native | Series value label spacing parameter. |
| `TSCH.Generated.ChartSeriesStyleArchive#128` | `tschchartseriesdefaultcalloutlinestrokestyle` | Native | Stroke for label callout lines. |
| `TSCH.Generated.ChartSeriesStyleArchive#152` | `tschchartseriesdonutlabelparagraphstyleindex` | Native | Paragraph style index for doughnut labels. |
| `TSCH.Generated.ChartSeriesStyleArchive#153` | `tschchartseriesdonutoutsidelabelparagraphstyleindex` | Native | Paragraph style index for outside doughnut labels. |
| `TSCH.Generated.ChartSeriesStyleArchive#165` | `tschchartseriesradarareafill` | Native | Fill inside the radar polygon. |
| `TSCH.Generated.ChartSeriesStyleArchive#167` | `tschchartseriesradarlabelparagraphstyleindex` | Native | Paragraph style index for radar labels. |
| `TSCH.Generated.ChartSeriesStyleArchive#168` | `tschchartseriesradaroutsidelabelparagraphstyleindex` | Native | Paragraph style index for outside radar labels. |
| `TSCH.Generated.ChartSeriesStyleArchive#169` | `tschchartseriesradarareashadow` | Native | Shadow of the radar polygon. |
| `TSCH.Generated.ChartSeriesStyleArchive#172` | `tschchartseriesradarareastroke` | Native | Outline of the radar polygon. |
| `TSCH.Generated.ChartSeriesStyleArchive#175` | `tschchartseriesradarareasymbolfill` | Native | Radar marker fill. |
| `TSCH.Generated.ChartSeriesStyleArchive#177` | `tschchartseriesradarareasymbolfilluseseriesfill` | Native | Use the series fill inside radar markers. |
| `TSCH.Generated.ChartSeriesStyleArchive#179` | `tschchartseriesradarareasymbolfilluseseriesstroke` | Native | Use the series stroke as the radar marker fill. |
| `TSCH.Generated.ChartSeriesStyleArchive#181` | `tschchartseriesradarareasymbolsize` | Native | Radar marker size. |
| `TSCH.Generated.ChartSeriesStyleArchive#183` | `tschchartseriesradarareasymbolstroke` | Native | Radar marker outline. |
| `TSCH.Generated.ChartSeriesStyleArchive#185` | `tschchartseriesradarareavaluelabelposition` | Native | Radar value label position code. |
| `TSCH.Generated.ChartSeriesStyleArchive#188` | `tschchartseriesradarareafilluseseriesstroke` | Native | Derive the radar area fill from the series stroke. |
| `TSCH.Generated.ChartSeriesStyleArchive#189` | `tschchartseriesradarareafilluseseriesstrokealphamultiplier` | Native | Alpha multiplier for a stroke-derived radar fill. A preset stores approximately 0.15. |
