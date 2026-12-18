# Reading earlier chart layouts

The `TSCH.PreUFF` namespace describes an earlier representation.
Identify the enclosing message first. Do not dispatch by tag or the
text of a property name alone. See [charts](charts.md) for the current
layout and [property changes](properties.md) for the shared style roles.

Consider a single numeric sample. The old row field
`TSCH.PreUFF.ChartGridArchive.ValueRow#1` uses key `09` followed by
eight bytes for a double. In `TSCH.GridRow` an ordinary numeric value
uses an embedded message. Its outer key is `0a` and its length is
nine bytes when the only inner field is that double. Both representations
below encode 1.0.

| Container | Bytes for one sample |
| --- | --- |
| Earlier row | `09 00 00 00 00 00 00 f0 3f` |
| Current row | `0a 09 09 00 00 00 00 00 00 f0 3f` |

Compare the direction, labels and grid values separately. The direction
moves to the chart. A present but empty current value message is not an
encoded double with value zero.

## Model, data and legend

### `TSCH.PreUFF.ChartGridArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.PreUFF.ChartGridArchive#1` | `direction` | Layout | Raw series direction. The current chart stores `TSCH.SeriesDirection` at `TSCH.ChartArchive#5`. |
| `TSCH.PreUFF.ChartGridArchive#2` | `row_name` | Layout | Row labels in physical grid order. Compare `TSCH.ChartGridArchive#1` `row_name`. |
| `TSCH.PreUFF.ChartGridArchive#3` | `column_name` | Layout | Column labels in physical grid order. Compare `TSCH.ChartGridArchive#2` `column_name`. |
| `TSCH.PreUFF.ChartGridArchive#4` | `value_row` | Layout | Legacy rows of numeric doubles. Compare `TSCH.ChartGridArchive#3` `grid_row` with a typed `TSCH.GridValue` sequence. |
| `TSCH.PreUFF.ChartGridArchive#6` | `dirty` | Layout | Grid dirty flag. The current flag at `TSCH.ChartArchive#24` applies to the chart as a whole. |

### `TSCH.PreUFF.ChartGridArchive.ValueRow`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.PreUFF.ChartGridArchive.ValueRow#1` | `value` | Layout | One binary64 sample per occurrence. In a current row, wrap a numeric sample in `TSCH.GridValue#1` under `TSCH.GridRow#1`. |

### `TSCH.PreUFF.ChartInfoArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.PreUFF.ChartInfoArchive#1` | `super` | Layout | Drawing geometry and shared drawable state in the embedded `TSD.DrawableArchive`. Compare `TSCH.ChartDrawableArchive#1`. |
| `TSCH.PreUFF.ChartInfoArchive#2` | `chart_model` | Layout | Embedded model for the grid, scatter settings and data sets. These roles now reside on `TSCH.ChartArchive`. |
| `TSCH.PreUFF.ChartInfoArchive#3` | `style` | Layout | Chart style reference. Compare `TSCH.ChartArchive#9` `chart_style`. |
| `TSCH.PreUFF.ChartInfoArchive#4` | `chart_type` | Layout | Chart family and dimensionality. Compare `TSCH.ChartArchive#1` `chart_type`. |
| `TSCH.PreUFF.ChartInfoArchive#5` | `legend_model` | Layout | Embedded legend. See `TSCH.ChartArchive#3` for its frame, `TSCH.ChartArchive#11` for the style and `TSCH.ChartArchive#12` for settings. |
| `TSCH.PreUFF.ChartInfoArchive#6` | `inner_chart_frame` | Layout | Inner chart rectangle, separate from the outer drawable geometry. |
| `TSCH.PreUFF.ChartInfoArchive#7` | `value_axis_styles` | Layout | Value-axis style references. Compare `TSCH.ChartArchive#13` `value_axis_styles`. |
| `TSCH.PreUFF.ChartInfoArchive#8` | `category_axis_styles` | Layout | Category-axis style references. Compare `TSCH.ChartArchive#15` `category_axis_styles`. |
| `TSCH.PreUFF.ChartInfoArchive#9` | `value_axis_nonstyles` | Layout | Value-axis non-style references. Compare `TSCH.ChartArchive#14` `value_axis_nonstyles`. |
| `TSCH.PreUFF.ChartInfoArchive#10` | `category_axis_nonstyles` | Layout | Category-axis non-style references. Compare `TSCH.ChartArchive#16` `category_axis_nonstyles`. |
| `TSCH.PreUFF.ChartInfoArchive#11` | `series_theme_styles` | Layout | Series theme style references. Compare `TSCH.ChartArchive#17` `series_theme_styles`. |
| `TSCH.PreUFF.ChartInfoArchive#12` | `series_private_styles` | Layout | Sparse private series style references. Compare `TSCH.ChartArchive#18` `series_private_styles`. |
| `TSCH.PreUFF.ChartInfoArchive#13` | `series_non_styles` | Layout | Sparse series non-style references. Compare `TSCH.ChartArchive#19` `series_non_styles`. |
| `TSCH.PreUFF.ChartInfoArchive#14` | `non_style` | Layout | Chart non-style reference. Compare `TSCH.ChartArchive#10` `chart_non_style`. |
| `TSCH.PreUFF.ChartInfoArchive#15` | `mediator` | Layout | Chart data mediator reference. Compare `TSCH.ChartArchive#8` `mediator`. |
| `TSCH.PreUFF.ChartInfoArchive#16` | `cde_preview_origin` | Layout | Preview origin in the chart data editor. |
| `TSCH.PreUFF.ChartInfoArchive#17` | `chart_style_preset` | Layout | Chart style preset reference. Normally corresponds to `TSCH.ChartArchive#4` `preset`. Inspect `TSCH.ChartArchive#23` `owned_preset` separately. |
| `TSCH.PreUFF.ChartInfoArchive#18` | `paragraph_styles` | Layout | Chart paragraph style references. Compare `TSCH.ChartArchive#20` `paragraph_styles`. |
| `TSCH.PreUFF.ChartInfoArchive#19` | `last_row_sected_in_the_cde` | Layout | Last row selected in the chart data editor. |
| `TSCH.PreUFF.ChartInfoArchive#20` | `last_column_sected_in_the_cde` | Layout | Last column selected in the chart data editor. |
| `TSCH.PreUFF.ChartInfoArchive#21` | `chart_style_preset_index` | Layout | Chart style preset index. The modern index in `TSCH.ChartArchive#10000` applies specifically to the pasteboard. |
| `TSCH.PreUFF.ChartInfoArchive#22` | `needs_calc_engine_deferred_import_action` | Layout | Deferred calculation import flag. Compare `TSCH.ChartArchive#22` `needs_calc_engine_deferred_import_action`. |

### `TSCH.PreUFF.ChartModelArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.PreUFF.ChartModelArchive#1` | `info` | Layout | Reference to chart information. The model can also occur inside the information object. |
| `TSCH.PreUFF.ChartModelArchive#2` | `grid` | Layout | Required external grid reference. Resolve it before comparing to the embedded `TSCH.ChartArchive#7`. |
| `TSCH.PreUFF.ChartModelArchive#3` | `series_types` | Layout | Per-series chart type codes. Keep their order even when the chart also specifies an overall type. |
| `TSCH.PreUFF.ChartModelArchive#4` | `scatter_format` | Layout | Raw scatter layout code. Current `TSCH.ChartArchive#2` declares an enum with separate and shared X coordinates. |
| `TSCH.PreUFF.ChartModelArchive#5` | `inline_grid` | Layout | Optional grid stored inside the model. The required grid reference at tag 2 is independent. |
| `TSCH.PreUFF.ChartModelArchive#6` | `multidataset_index` | Layout | Stored data set index. Compare `TSCH.ChartArchive#21` `multidataset_index`. |

### `TSCH.PreUFF.LegendModelArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.PreUFF.LegendModelArchive#1` | `info` | Layout | Reference associated with this legend. The target class is unspecified. |
| `TSCH.PreUFF.LegendModelArchive#2` | `frame` | Layout | Legend rectangle. Compare `TSCH.ChartArchive#3` `legend_frame`. |
| `TSCH.PreUFF.LegendModelArchive#3` | `style` | Layout | Legend style reference. Compare `TSCH.ChartArchive#11` `legend_style`. |
| `TSCH.PreUFF.LegendModelArchive#4` | `non_style` | Layout | Legend non-style reference. Compare `TSCH.ChartArchive#12` `legend_non_style`. |

## Chart number formats

Map the display family by meaning. For example, `TSCH.NumberValueType`
uses 1 for currency. The current [format](formats.md) uses 257 for
currency in `TSK.FormatStructArchive#1`. Both use a varint at tag 1.
Copying that varint into a current format changes the interpretation.

The earlier fraction-accuracy enum uses −3 for up to three denominator
digits. The current unsigned representation uses 4294967293. Preserve
the choice of denominator when converting the value. A missing accuracy
and an explicit zero remain distinct.

### `TSCH.PreUFF.ChartsNumberFormatArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.PreUFF.ChartsNumberFormatArchive#1` | `value_type` | Layout | Display family from `TSCH.NumberValueType`. Convert by meaning. Currency has code 1 in this enum. Compare `TSK.FormatStructArchive#1`. |
| `TSCH.PreUFF.ChartsNumberFormatArchive#2` | `format_string` | Layout | Custom pattern string. Compare `TSK.FormatStructArchive#18`. |
| `TSCH.PreUFF.ChartsNumberFormatArchive#3` | `decimal_places` | Layout | Number of places after the decimal separator. Compare `TSK.FormatStructArchive#2`. |
| `TSCH.PreUFF.ChartsNumberFormatArchive#4` | `currency_code` | Layout | Currency code. Compare `TSK.FormatStructArchive#3`. |
| `TSCH.PreUFF.ChartsNumberFormatArchive#5` | `negative_style` | Layout | Sign and color treatment for negative values. Compare `TSK.FormatStructArchive#4`. |
| `TSCH.PreUFF.ChartsNumberFormatArchive#6` | `show_thousands_separator` | Layout | Switch for digit grouping. Compare `TSK.FormatStructArchive#5`. |
| `TSCH.PreUFF.ChartsNumberFormatArchive#7` | `fraction_accuracy` | Layout | Denominator or accuracy rule from `TSCH.FractionAccuracy`. A negative value limits the number of digits. Compare `TSK.FormatStructArchive#11`. |
| `TSCH.PreUFF.ChartsNumberFormatArchive#8` | `suffix_string` | Layout | Literal suffix after the displayed value. |
| `TSCH.PreUFF.ChartsNumberFormatArchive#9` | `base` | Layout | Radix of the displayed number. Compare `TSK.FormatStructArchive#8`. |
| `TSCH.PreUFF.ChartsNumberFormatArchive#10` | `base_places` | Layout | Digit width in this radix. Compare `TSK.FormatStructArchive#9`. |
| `TSCH.PreUFF.ChartsNumberFormatArchive#11` | `base_use_minus_sign` | Layout | Use a minus sign for negative numbers in this radix. Compare `TSK.FormatStructArchive#10`. |
| `TSCH.PreUFF.ChartsNumberFormatArchive#12` | `use_accounting_style` | Layout | Accounting alignment for currency. Compare `TSK.FormatStructArchive#6`. |
| `TSCH.PreUFF.ChartsNumberFormatArchive#13` | `is_custom` | Layout | Whether this format is custom. |
| `TSCH.PreUFF.ChartsNumberFormatArchive#14` | `scale_factor` | Layout | Scale factor applied for display. Compare `TSK.FormatStructArchive#19`. |
| `TSCH.PreUFF.ChartsNumberFormatArchive#15` | `interstitial_strings` | Layout | Literals inserted between parts of the pattern. Compare `TSK.FormatStructArchive#32`. |
| `TSCH.PreUFF.ChartsNumberFormatArchive#16` | `interstitial_string_insertion_indexes` | Layout | Set of positions for those literals. Compare `TSK.FormatStructArchive#33`. |
| `TSCH.PreUFF.ChartsNumberFormatArchive#17` | `index_from_right_of_last_digit_placeholder` | Layout | Index of the last digit placeholder measured from the right. Compare `TSK.FormatStructArchive#31`. |
| `TSCH.PreUFF.ChartsNumberFormatArchive#18` | `is_text_format` | Layout | Whether the pattern formats text. |
| `TSCH.PreUFF.ChartsNumberFormatArchive#19` | `minimum_integer_width` | Layout | Minimum integer width. Compare `TSK.FormatStructArchive#28`. |
| `TSCH.PreUFF.ChartsNumberFormatArchive#20` | `decimal_width` | Layout | Fractional part width. Compare `TSK.FormatStructArchive#27`. |
| `TSCH.PreUFF.ChartsNumberFormatArchive#21` | `number_of_non_space_integer_placeholder_digits` | Layout | Integer digit placeholders excluding spaces. Compare `TSK.FormatStructArchive#29`. |
| `TSCH.PreUFF.ChartsNumberFormatArchive#22` | `number_of_non_space_decimal_placeholder_digits` | Layout | Fractional digit placeholders excluding spaces. Compare `TSK.FormatStructArchive#30`. |
| `TSCH.PreUFF.ChartsNumberFormatArchive#23` | `format_name` | Layout | Display name of the format. |
| `TSCH.PreUFF.ChartsNumberFormatArchive#24` | `prefix_string` | Layout | Literal prefix before the displayed value. |

## Style bases and deprecated properties

These fields include inherited style information and separate defaults
and overrides for different chart families. Several old 3D effects have
no single current counterpart. Keep their original presence and type.
For fields with a matching current property, the [field index](index.md)
links the corresponding declarations and indicates type changes.

### `TSCH.PreUFF.ChartAxisNonStyleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.PreUFF.ChartAxisNonStyleArchive#1` | `super` | Layout | Style identity and inheritance in the embedded `TSS.StyleArchive`. Compare `TSCH.ChartAxisNonStyleArchive#1`. |

### `TSCH.PreUFF.ChartAxisStyleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.PreUFF.ChartAxisStyleArchive#1` | `super` | Layout | Style identity and inheritance in the embedded `TSS.StyleArchive`. Compare `TSCH.ChartAxisStyleArchive#1`. |

### `TSCH.PreUFF.ChartNonStyleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.PreUFF.ChartNonStyleArchive#1` | `super` | Layout | Style identity and inheritance in the embedded `TSS.StyleArchive`. Compare `TSCH.ChartNonStyleArchive#1`. |
| `TSCH.PreUFF.ChartNonStyleArchive#25` | `tschchartinfodefaultdeprecatedagainmainfontnamedsize` | Layout | Named size code on the chart settings. The style has a separate code in `TSCH.PreUFF.ChartStyleArchive#25`. |
| `TSCH.PreUFF.ChartNonStyleArchive#320` | `tschchartinfodefaultdeprecated3dlightingpackage` | Layout | 3D lighting package used as a default. |
| `TSCH.PreUFF.ChartNonStyleArchive#321` | `tschchartinfocolumndeprecated3dlightingpackage` | Layout | 3D lighting package for column charts. |
| `TSCH.PreUFF.ChartNonStyleArchive#322` | `tschchartinfobardeprecated3dlightingpackage` | Layout | 3D lighting package for bar charts. |
| `TSCH.PreUFF.ChartNonStyleArchive#323` | `tschchartinfolinedeprecated3dlightingpackage` | Layout | 3D lighting package for line charts. |
| `TSCH.PreUFF.ChartNonStyleArchive#324` | `tschchartinfoareadeprecated3dlightingpackage` | Layout | 3D lighting package for area charts. |
| `TSCH.PreUFF.ChartNonStyleArchive#325` | `tschchartinfopiedeprecated3dlightingpackage` | Layout | 3D lighting package for pie charts. |

### `TSCH.PreUFF.ChartSeriesNonStyleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.PreUFF.ChartSeriesNonStyleArchive#1` | `super` | Layout | Style identity and inheritance in the embedded `TSS.StyleArchive`. Compare `TSCH.ChartSeriesNonStyleArchive#1`. |

### `TSCH.PreUFF.ChartSeriesStyleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.PreUFF.ChartSeriesStyleArchive#1` | `super` | Layout | Style identity and inheritance in the embedded `TSS.StyleArchive`. Compare `TSCH.ChartSeriesStyleArchive#1`. |
| `TSCH.PreUFF.ChartSeriesStyleArchive#60` | `tschchartseriespiedeprecatedserieslabelson` | Layout | Whether to display the pie series labels. |
| `TSCH.PreUFF.ChartSeriesStyleArchive#300` | `tschchartseriesdefaultdeprecated3dfill` | Layout | 3D series fill used as a default. |
| `TSCH.PreUFF.ChartSeriesStyleArchive#301` | `tschchartseriesbardeprecated3dfill` | Layout | 3D series fill for bar charts. |
| `TSCH.PreUFF.ChartSeriesStyleArchive#302` | `tschchartseriescolumndeprecated3dfill` | Layout | 3D series fill for column charts. |
| `TSCH.PreUFF.ChartSeriesStyleArchive#303` | `tschchartserieslinedeprecated3dfill` | Layout | 3D series fill for line charts. |
| `TSCH.PreUFF.ChartSeriesStyleArchive#304` | `tschchartseriesareadeprecated3dfill` | Layout | 3D series fill for area charts. |
| `TSCH.PreUFF.ChartSeriesStyleArchive#305` | `tschchartseriespiedeprecated3dfill` | Layout | 3D series fill for pie charts. |

### `TSCH.PreUFF.ChartStyleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.PreUFF.ChartStyleArchive#1` | `super` | Layout | Style identity and inheritance in the embedded `TSS.StyleArchive`. Compare `TSCH.ChartStyleArchive#1`. |
| `TSCH.PreUFF.ChartStyleArchive#24` | `tschchartinfodefaultdeprecatedmainfontfamily` | Layout | Family name of the main chart font. |
| `TSCH.PreUFF.ChartStyleArchive#25` | `tschchartinfodefaultdeprecatedmainfontnamedsize` | Layout | Named size code for the main chart font. Preserve it separately from a point size. |
| `TSCH.PreUFF.ChartStyleArchive#30` | `tschchartinfodefaultdeprecatedtrendlineequationparagraphstyleindex` | Layout | Paragraph style index of the trendline equation label. |
| `TSCH.PreUFF.ChartStyleArchive#31` | `tschchartinfodefaultdeprecatedtrendlinersquaredparagraphstyleindex` | Layout | Paragraph style index of the trendline R² label. |
| `TSCH.PreUFF.ChartStyleArchive#32` | `tschchartinfodefaultdeprecatedtrendlineequationshadow` | Layout | Shadow of the trendline equation label. |
| `TSCH.PreUFF.ChartStyleArchive#33` | `tschchartinfodefaultdeprecatedtrendlinersquaredshadow` | Layout | Shadow of the trendline R² label. |
| `TSCH.PreUFF.ChartStyleArchive#34` | `tschchartinfodefaultdeprecatedtrendlineequationopacity` | Layout | Opacity of the trendline equation label. |
| `TSCH.PreUFF.ChartStyleArchive#35` | `tschchartinfodefaultdeprecatedtrendlinersquaredopacity` | Layout | Opacity of the trendline R² label. |
| `TSCH.PreUFF.ChartStyleArchive#308` | `tschchartinfobardeprecated3dshadow` | Layout | 3D shadow for bar charts. |
| `TSCH.PreUFF.ChartStyleArchive#309` | `tschchartinfocolumndeprecated3dshadow` | Layout | 3D shadow for column charts. |
| `TSCH.PreUFF.ChartStyleArchive#310` | `tschchartinfolinedeprecated3dshadow` | Layout | 3D shadow for line charts. |
| `TSCH.PreUFF.ChartStyleArchive#311` | `tschchartinfoareadeprecated3dshadow` | Layout | 3D shadow for area charts. |
| `TSCH.PreUFF.ChartStyleArchive#312` | `tschchartinfopiedeprecated3dshadow` | Layout | 3D shadow for pie charts. |
| `TSCH.PreUFF.ChartStyleArchive#326` | `tschchartinfodefaultdeprecated3dbeveledges` | Layout | 3D edge bevel switch used as a default. |
| `TSCH.PreUFF.ChartStyleArchive#327` | `tschchartinfopiedeprecated3dbeveledges` | Layout | 3D edge bevel switch for pie charts. |
| `TSCH.PreUFF.ChartStyleArchive#328` | `tschchartinfobardeprecated3dbeveledges` | Layout | 3D edge bevel switch for bar charts. |
| `TSCH.PreUFF.ChartStyleArchive#329` | `tschchartinfocolumndeprecated3dbeveledges` | Layout | 3D edge bevel switch for column charts. |
| `TSCH.PreUFF.ChartStyleArchive#330` | `tschchartinfodefaultdeprecated3dbarshape` | Layout | 3D bar shape code used as a default. |

### `TSCH.PreUFF.LegendNonStyleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.PreUFF.LegendNonStyleArchive#1` | `super` | Layout | Style identity and inheritance in the embedded `TSS.StyleArchive`. Compare `TSCH.LegendNonStyleArchive#1`. |

### `TSCH.PreUFF.LegendStyleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCH.PreUFF.LegendStyleArchive#1` | `super` | Layout | Style identity and inheritance in the embedded `TSS.StyleArchive`. Compare `TSCH.LegendStyleArchive#1`. |
