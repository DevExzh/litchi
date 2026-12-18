# Table styles and conditional formats

A table's appearance comes from defaults for the region, inherited
styles and cell-specific overrides. The primary paths are independent.

| Item | Starting point | Destination |
| --- | --- | --- |
| Overall table appearance | Model field 3 | Type 6003, table style |
| Region's cell defaults | Model fields 18–21 | Type 6004, cell style |
| Region's text defaults | Model fields 24–27 | Type 2022, paragraph style |
| Per-cell geometry and fill | Version 5 bit 5 | Style-list key → type 6004 |
| Per-cell text | Version 5 bit 6 | Style-list key → type 2022 |
| Conditional overrides | Version 5 bit 7 | Conditional style list |
| Number or date presentation | Format slots | [Format list](formats.md) |

Resolve keys through the selected table's data store. Then follow the
parent link in each `TSS.StyleArchive`, retaining the nearest explicit
property on that path. Treat a missing override, an explicit false and
a cleared fill separately. Never replace an entire parent style to
edit a single cell.

## How individual properties are encoded

In a Numbers 14.4 grid with one header column, text wrapped by default,
top alignment and four points of padding, the following controls
produce distinct records. Field paths begin at the indicated style
object. The same style list can contain both object types.

| Property | Type | Field path | Example |
| --- | --- | --- | --- |
| Horizontal alignment | 2022 | 12 → 1 | Right 1, center 2, justified 3 |
| Vertical alignment | 6004 | 11 → 8 | Top 0, bottom 2 |
| Wrapping off | 6004 | 11 → 3 | Explicit false |
| Font name | 2022 | 11 → 5 | Courier New stored as `CourierNewPSMT` |
| Font color | 2022 | 11 → 7 and 11 → 46 | Color plus matching text fill |
| Cell background | 6004 | 11 → 1 | Fill containing a color |
| Padding | 6004 | 11 → 9 | Left, top, right, bottom |

A cell with horizontal centering, bottom alignment, a font change,
blue text and a yellow background stores **both** style keys. In this
grid the cell style has two overrides and the paragraph style has
three. The mirrored color and text fill count together. The wrap
setting inherited from the body already satisfies a request for
wrapping, so the resulting style can omit that property. The same
applies to top alignment.

Scripting color components need not be stored as a simple division by
65535. A request for `(65535, 0, 0)` produced sRGB components
approximately `(1, 0.1491, 0, 1)` in the font color and its companion
fill. Use the [color model and color space](drawing.md) in the file.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CellStyleArchive#1` | `super` | Native | Style identity and inheritance. Local variations link back to the region style. |
| `TST.CellStyleArchive#10` | `override_count` | Native | Count of explicit cell property overrides. The parent may supply further values. |
| `TST.CellStyleArchive#11` | `cell_properties` | Native | Embedded cell properties. Text formatting has a separate style object. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CellStylePropertiesArchive#1` | `cell_fill` | Native | Cell background fill. An empty fill message occurs on the body style. |
| `TST.CellStylePropertiesArchive#3` | `text_wrap` | Native | Wrap text within the cell when true. An explicit false disables inherited wrapping. |
| `TST.CellStylePropertiesArchive#4` | `deprecated_top_stroke` | Layout | Older top edge representation. |
| `TST.CellStylePropertiesArchive#5` | `deprecated_right_stroke` | Layout | Older right edge representation. |
| `TST.CellStylePropertiesArchive#6` | `deprecated_bottom_stroke` | Layout | Older bottom edge representation. |
| `TST.CellStylePropertiesArchive#7` | `deprecated_left_stroke` | Layout | Older left edge representation. |
| `TST.CellStylePropertiesArchive#8` | `vertical_alignment` | Native | Vertical placement code. Top is 0, middle 1 and bottom 2. |
| `TST.CellStylePropertiesArchive#9` | `padding` | Native | Padding from the four cell edges to the text container. |
| `TST.CellStylePropertiesArchive#10` | `top_stroke` | Layout | Local stroke on the top edge. |
| `TST.CellStylePropertiesArchive#11` | `right_stroke` | Layout | Local stroke on the right edge. |
| `TST.CellStylePropertiesArchive#12` | `bottom_stroke` | Layout | Local stroke on the bottom edge. |
| `TST.CellStylePropertiesArchive#13` | `left_stroke` | Layout | Local stroke on the left edge. |

## Presets and region defaults

A theme can store many presets. An active table can keep a variation
of a preset's style and per-region references in its own model.
Resolve the placed table first. Unused presets do not establish that
a category, a footer or a pivot is present.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ThemePresetsArchive#1` | `table_style_presets` | Native | Table style preset references (6008). |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TableStylePresetArchive#1` | `index` | Layout | Optional preset position. |
| `TST.TableStylePresetArchive#2` | `image` | Layout | Image reference for the preset preview. |
| `TST.TableStylePresetArchive#3` | `style_network` | Native | Link to the preset's network of region styles (6247). |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TableStyleNetworkArchive#1` | `body_text_style` | Native | Body paragraph style (2022). |
| `TST.TableStyleNetworkArchive#2` | `header_row_text_style` | Native | Paragraph style for header rows. |
| `TST.TableStyleNetworkArchive#3` | `header_column_text_style` | Native | Paragraph style for header columns. |
| `TST.TableStyleNetworkArchive#4` | `footer_row_text_style` | Native | Paragraph style for footer rows. |
| `TST.TableStyleNetworkArchive#5` | `body_cell_style` | Native | Body cell style (6004). |
| `TST.TableStyleNetworkArchive#6` | `header_row_style` | Native | Header row cell style. |
| `TST.TableStyleNetworkArchive#7` | `header_column_style` | Native | Header column cell style. |
| `TST.TableStyleNetworkArchive#8` | `footer_row_style` | Native | Footer row cell style. |
| `TST.TableStyleNetworkArchive#9` | `table_style` | Native | Overall table style (6003). |
| `TST.TableStyleNetworkArchive#10` | `table_name_style` | Native | Paragraph style for the table name. |
| `TST.TableStyleNetworkArchive#11` | `table_name_shape_style` | Native | Shape style of the table name container (2025). |
| `TST.TableStyleNetworkArchive#12` | `preset_id` | Native | Preset identity attached to this style network. |
| `TST.TableStyleNetworkArchive#13` | `category_level_1_text_style` | Native | Paragraph style for first-level category summaries. |
| `TST.TableStyleNetworkArchive#14` | `category_level_2_text_style` | Native | Paragraph style for second-level category summaries. |
| `TST.TableStyleNetworkArchive#15` | `category_level_3_text_style` | Native | Paragraph style for third-level category summaries. |
| `TST.TableStyleNetworkArchive#16` | `category_level_4_text_style` | Native | Paragraph style for fourth-level category summaries. |
| `TST.TableStyleNetworkArchive#17` | `category_level_5_text_style` | Native | Paragraph style for fifth-level category summaries. |
| `TST.TableStyleNetworkArchive#18` | `category_level_1_style` | Native | Cell style for first-level category summaries. |
| `TST.TableStyleNetworkArchive#19` | `category_level_2_style` | Native | Cell style for second-level category summaries. |
| `TST.TableStyleNetworkArchive#20` | `category_level_3_style` | Native | Cell style for third-level category summaries. |
| `TST.TableStyleNetworkArchive#21` | `category_level_4_style` | Native | Cell style for fourth-level category summaries. |
| `TST.TableStyleNetworkArchive#22` | `category_level_5_style` | Native | Cell style for fifth-level category summaries. |
| `TST.TableStyleNetworkArchive#23` | `label_level_1_text_style` | Native | Paragraph style for first-level category labels. |
| `TST.TableStyleNetworkArchive#24` | `label_level_2_text_style` | Native | Paragraph style for second-level category labels. |
| `TST.TableStyleNetworkArchive#25` | `label_level_3_text_style` | Native | Paragraph style for third-level category labels. |
| `TST.TableStyleNetworkArchive#26` | `label_level_4_text_style` | Native | Paragraph style for fourth-level category labels. |
| `TST.TableStyleNetworkArchive#27` | `label_level_5_text_style` | Native | Paragraph style for fifth-level category labels. |
| `TST.TableStyleNetworkArchive#28` | `label_level_1_style` | Native | Cell style for first-level category labels. |
| `TST.TableStyleNetworkArchive#29` | `label_level_2_style` | Native | Cell style for second-level category labels. |
| `TST.TableStyleNetworkArchive#30` | `label_level_3_style` | Native | Cell style for third-level category labels. |
| `TST.TableStyleNetworkArchive#31` | `label_level_4_style` | Native | Cell style for fourth-level category labels. |
| `TST.TableStyleNetworkArchive#32` | `label_level_5_style` | Native | Cell style for fifth-level category labels. |
| `TST.TableStyleNetworkArchive#33` | `pivot_body_summary_row_style` | Native | Summary-row cells in the body of a pivot. |
| `TST.TableStyleNetworkArchive#34` | `pivot_body_summary_column_style` | Native | Summary-column cells in a pivot body. |
| `TST.TableStyleNetworkArchive#35` | `pivot_header_column_summary_style` | Native | Summary cells in a pivot header column. |

## Rules and borders

A stroke can be stored even when its corresponding visibility flag is
off. The table has separate outer, inner, header, footer, category and
pivot rules. A table style that overrides only the preset list can
inherit the actual drawing strokes from a parent style.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TableStyleArchive#1` | `super` | Native | Style identity, stylesheet and optional parent. |
| `TST.TableStyleArchive#10` | `override_count` | Native | Count of settings overridden locally. |
| `TST.TableStyleArchive#11` | `table_properties` | Native | Table-wide drawing and behavior settings. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TableStylePropertiesArchive#1` | `banded_rows` | Native | Enable alternating row fill. The fill can exist when this is off. |
| `TST.TableStylePropertiesArchive#2` | `banded_fill` | Native | Fill for the banded rows. |
| `TST.TableStylePropertiesArchive#21` | `behaves_like_spreadsheet` | Native | Spreadsheet behavior flag on this style. |
| `TST.TableStylePropertiesArchive#22` | `auto_resize` | Native | Automatic resizing preference. |
| `TST.TableStylePropertiesArchive#32` | `stroke_preset_list` | Native | Collection of selectable stroke presets. |
| `TST.TableStylePropertiesArchive#33` | `v_strokes_visible` | Native | Vertical rule visibility. |
| `TST.TableStylePropertiesArchive#34` | `h_strokes_visible` | Native | Horizontal rule visibility. |
| `TST.TableStylePropertiesArchive#35` | `hr_separator_visible` | Native | Separator visibility for header rows. |
| `TST.TableStylePropertiesArchive#36` | `hc_separator_visible` | Native | Separator visibility for header columns. |
| `TST.TableStylePropertiesArchive#37` | `footer_separator_visible` | Native | Separator visibility for footer rows. |
| `TST.TableStylePropertiesArchive#38` | `table_border_visible` | Native | Outer table border visibility. |
| `TST.TableStylePropertiesArchive#41` | `master_font_family` | Native | Base font family. Individual text styles can override it. |
| `TST.TableStylePropertiesArchive#42` | `table_hc_divider_visible` | Native | Header-column divider flag. Preserve separately from the separator in field 36. |
| `TST.TableStylePropertiesArchive#43` | `table_hr_divider_visible` | Native | Header-row divider flag. |
| `TST.TableStylePropertiesArchive#44` | `table_footer_divider_visible` | Native | Footer divider flag. |
| `TST.TableStylePropertiesArchive#45` | `writing_direction` | Native | Table writing direction code. The left-to-right grid stores 0. |
| `TST.TableStylePropertiesArchive#46` | `header_row_separator_stroke` | Native | Rule separating the header row region from the body. |
| `TST.TableStylePropertiesArchive#47` | `header_row_border_stroke` | Native | Outer edge stroke of the header rows. |
| `TST.TableStylePropertiesArchive#48` | `header_row_horizontal_stroke` | Native | Rules between header rows. |
| `TST.TableStylePropertiesArchive#49` | `header_row_vertical_stroke` | Native | Vertical rules within the header rows. |
| `TST.TableStylePropertiesArchive#50` | `header_column_border_stroke` | Native | Outer edge stroke of the header columns. |
| `TST.TableStylePropertiesArchive#51` | `header_column_separator_stroke` | Native | Rule separating the header columns from the body. |
| `TST.TableStylePropertiesArchive#52` | `header_column_horizontal_stroke` | Native | Horizontal rules within the header columns. |
| `TST.TableStylePropertiesArchive#53` | `header_column_vertical_stroke` | Native | Rules between header columns. |
| `TST.TableStylePropertiesArchive#54` | `footer_row_separator_stroke` | Native | Rule separating the footer from the body. |
| `TST.TableStylePropertiesArchive#55` | `footer_row_border_stroke` | Native | Outer edge stroke of the footer. |
| `TST.TableStylePropertiesArchive#56` | `footer_row_horizontal_stroke` | Native | Horizontal rules within the footer. |
| `TST.TableStylePropertiesArchive#57` | `footer_row_vertical_stroke` | Native | Vertical rules within the footer. |
| `TST.TableStylePropertiesArchive#58` | `table_body_horizontal_border_stroke` | Native | Horizontal outer edges of the body. |
| `TST.TableStylePropertiesArchive#59` | `table_body_vertical_border_stroke` | Native | Vertical outer edges of the body. |
| `TST.TableStylePropertiesArchive#60` | `table_body_horizontal_stroke` | Native | Interior horizontal body rules. |
| `TST.TableStylePropertiesArchive#61` | `table_body_vertical_stroke` | Native | Interior vertical body rules. |
| `TST.TableStylePropertiesArchive#62` | `category_level1_top_stroke` | Native | Top edge of a first-level category. |
| `TST.TableStylePropertiesArchive#63` | `category_level2_top_stroke` | Native | Top edge of a second-level category. |
| `TST.TableStylePropertiesArchive#64` | `category_level3_top_stroke` | Native | Top edge of a third-level category. |
| `TST.TableStylePropertiesArchive#65` | `category_level4_top_stroke` | Native | Top edge of a fourth-level category. |
| `TST.TableStylePropertiesArchive#66` | `category_level5_top_stroke` | Native | Top edge of a fifth-level category. |
| `TST.TableStylePropertiesArchive#67` | `category_level1_bottom_stroke` | Native | Bottom edge of a first-level category. |
| `TST.TableStylePropertiesArchive#68` | `category_level2_bottom_stroke` | Native | Bottom edge of a second-level category. |
| `TST.TableStylePropertiesArchive#69` | `category_level3_bottom_stroke` | Native | Bottom edge of a third-level category. |
| `TST.TableStylePropertiesArchive#70` | `category_level4_bottom_stroke` | Native | Bottom edge of a fourth-level category. |
| `TST.TableStylePropertiesArchive#71` | `category_level5_bottom_stroke` | Native | Bottom edge of a fifth-level category. |
| `TST.TableStylePropertiesArchive#72` | `category_level1_interior_stroke` | Native | Interior rules of a first-level category. |
| `TST.TableStylePropertiesArchive#73` | `category_level2_interior_stroke` | Native | Interior rules of a second-level category. |
| `TST.TableStylePropertiesArchive#74` | `category_level3_interior_stroke` | Native | Interior rules of a third-level category. |
| `TST.TableStylePropertiesArchive#75` | `category_level4_interior_stroke` | Native | Interior rules of a fourth-level category. |
| `TST.TableStylePropertiesArchive#76` | `category_level5_interior_stroke` | Native | Interior rules of a fifth-level category. |
| `TST.TableStylePropertiesArchive#77` | `category_level1_label_separator_stroke` | Native | Separator beside a first-level category label. |
| `TST.TableStylePropertiesArchive#78` | `category_level2_label_separator_stroke` | Native | Separator beside a second-level category label. |
| `TST.TableStylePropertiesArchive#79` | `category_level3_label_separator_stroke` | Native | Separator beside a third-level category label. |
| `TST.TableStylePropertiesArchive#80` | `category_level4_label_separator_stroke` | Native | Separator beside a fourth-level category label. |
| `TST.TableStylePropertiesArchive#81` | `category_level5_label_separator_stroke` | Native | Separator beside a fifth-level category label. |
| `TST.TableStylePropertiesArchive#82` | `table_body_pivot_group_horizontal_stroke` | Native | Horizontal pivot group rule in the body. |
| `TST.TableStylePropertiesArchive#83` | `table_body_pivot_group_vertical_stroke` | Native | Vertical pivot group rule in the body. |
| `TST.TableStylePropertiesArchive#84` | `table_body_pivot_deemphasis_horizontal_stroke` | Native | De-emphasized horizontal pivot body rule. |
| `TST.TableStylePropertiesArchive#85` | `table_body_pivot_emphasis_vertical_stroke` | Native | Emphasized vertical pivot body rule. |
| `TST.TableStylePropertiesArchive#86` | `header_column_pivot_group_horizontal_stroke` | Native | Horizontal pivot group rule in header columns. |
| `TST.TableStylePropertiesArchive#87` | `header_column_pivot_group_deemphasis_stroke` | Native | De-emphasized pivot group rule in header columns. |
| `TST.TableStylePropertiesArchive#88` | `header_column_pivot_separator_stroke` | Native | Pivot separator in header columns. |
| `TST.TableStylePropertiesArchive#89` | `header_row_pivot_group_vertical_stroke` | Native | Vertical pivot group rule in header rows. |
| `TST.TableStylePropertiesArchive#90` | `header_row_pivot_group_deemphasis_stroke` | Native | De-emphasized pivot group rule in header rows. |
| `TST.TableStylePropertiesArchive#91` | `header_row_pivot_title_stroke` | Native | Pivot title rule in header rows. |
| `TST.TableStylePropertiesArchive#92` | `footer_row_pivot_group_vertical_stroke` | Native | Vertical pivot group rule in the footer. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.StrokePresetListArchive#1` | `count` | Native | Declared number of presets. A native table uses 15. |
| `TST.StrokePresetListArchive#3` | `preset` | Native | Presets in their saved order. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.StrokePresetDataArchive#1` | `horizontal_stroke` | Native | Horizontal stroke for the preset. |
| `TST.StrokePresetDataArchive#2` | `vertical_stroke` | Native | Vertical stroke for the preset. |
| `TST.StrokePresetDataArchive#3` | `exterior_stroke` | Native | Perimeter stroke for the preset. |
| `TST.StrokePresetDataArchive#4` | `visible_mask` | Native | Visibility mask. Values include 1, 2, 4, 8, 16, 32 and combinations up to 63. Individual bit roles are unresolved. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.StrokeSidecarArchive#1` | `max_order` | Native | Highest ordering value associated with stroke layers. |
| `TST.StrokeSidecarArchive#2` | `column_count` | Native | Column extent of the stroke sidecar. |
| `TST.StrokeSidecarArchive#3` | `row_count` | Native | Row extent of the stroke sidecar. |
| `TST.StrokeSidecarArchive#4` | `left_column_stroke_layers` | Layout | Layers on left column edges. |
| `TST.StrokeSidecarArchive#5` | `right_column_stroke_layers` | Layout | Layers on right column edges. |
| `TST.StrokeSidecarArchive#6` | `top_row_stroke_layers` | Layout | Layers on top row edges. |
| `TST.StrokeSidecarArchive#7` | `bottom_row_stroke_layers` | Layout | Layers on bottom row edges. |

## Conditional highlighting

A cell's conditional style key selects an entry in the conditional
style list. Follow that entry's object reference to type 6010. Rule
order matters. Current and compatibility rule lists can describe
the same rules. They must not be concatenated.

In `test-data/iwork/numbers/volatile-highlight-native-second.numbers`,
the first cell with two rules holds “today” followed by “tomorrow”.
The other two cells share a single-rule object. Both forms of each
rule use the same predicate code in this example.

| Code | Condition | Lower bound, inclusive | Upper bound, exclusive |
| --- | --- | --- | --- |
| 17 | Date is today | `TODAY()` | `TODAY()` + 86,400 seconds |
| 19 | Date is tomorrow | `TODAY()` + 86,400 seconds | `TODAY()` + 172,800 seconds |

In the [postfix expressions](formulas.md), node 63 names the linked
cell, function 154 supplies TODAY and duration nodes hold the offsets.
Node 8 compares the lower bound, node 9 compares the upper bound and
function 7 combines them with AND. Keep these expressions separate
from the cell's own value or formula. A volatile rule can change
appearance even when that value stays fixed.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ConditionalStyleSetArchive#1` | `ruleCount` | Native | Number of logical rules, counting equivalent representations once. |
| `TST.ConditionalStyleSetArchive#2` | `rules_prepivot` | Native | Compatibility rules in precedence order. |
| `TST.ConditionalStyleSetArchive#3` | `rules` | Native | Container for the current rules. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ConditionalStyleSetArchive.ConditionalStyleRules#1` | `rule` | Native | Repeated current rule records. Preserve their order. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ConditionalStyleSetArchive.ConditionalStyleRule#1` | `predicate` | Native | Predicate with typed arguments and a calculation expression. |
| `TST.ConditionalStyleSetArchive.ConditionalStyleRule#2` | `cell_style` | Native | Cell appearance to apply (6004), including any highlight background. |
| `TST.ConditionalStyleSetArchive.ConditionalStyleRule#3` | `text_style` | Native | Text appearance to apply (2022). |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ConditionalStyleSetArchive.ConditionalStyleRulePrePivot#1` | `predicate` | Native | Compatibility predicate with indexed parameters. |
| `TST.ConditionalStyleSetArchive.ConditionalStyleRulePrePivot#2` | `cell_style` | Native | Cell style reference in the compatibility form. |
| `TST.ConditionalStyleSetArchive.ConditionalStyleRulePrePivot#3` | `text_style` | Native | Text style reference in the compatibility form. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.FormulaPredicateArchive#1` | `predicate_type` | Native | Condition code. The date rules above use 17 and 19. |
| `TST.FormulaPredicateArchive#2` | `qualifier1` | Native | First qualifier. Both date rules use zero. |
| `TST.FormulaPredicateArchive#3` | `qualifier2` | Native | Second qualifier, also zero for those rules. |
| `TST.FormulaPredicateArchive#4` | `param_value0` | Native | Argument zero. The date rules use a relative reference to the current cell. |
| `TST.FormulaPredicateArchive#5` | `param_value1` | Native | Argument one. An unused slot can be present with argument type zero. |
| `TST.FormulaPredicateArchive#6` | `param_value2` | Native | Argument two. Also explicitly unused in those rules. |
| `TST.FormulaPredicateArchive#7` | `formula` | Native | Expression implementing the test. |
| `TST.FormulaPredicateArchive#8` | `for_conditional_style` | Native | Conditional-style discriminator, true on the observed highlight predicates. |
| `TST.FormulaPredicateArchive#9` | `host_table_uid` | Layout | Optional stable table identity of the host. |
| `TST.FormulaPredicateArchive#10` | `host_column_uid` | Layout | Optional stable host column identity. |
| `TST.FormulaPredicateArchive#11` | `host_row_uid` | Layout | Optional stable host row identity. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.FormulaPredicatePrePivotArchive#1` | `formula` | Native | Compatibility expression. The corresponding current formula is in field 7 of the newer predicate. |
| `TST.FormulaPredicatePrePivotArchive#2` | `predicate_type` | Native | Condition code in the older form. |
| `TST.FormulaPredicatePrePivotArchive#3` | `qualifier1` | Native | First qualifier. |
| `TST.FormulaPredicatePrePivotArchive#4` | `qualifier2` | Native | Second qualifier. |
| `TST.FormulaPredicatePrePivotArchive#5` | `param_index1` | Native | Index of argument one. An unused parameter can have index −1. |
| `TST.FormulaPredicatePrePivotArchive#6` | `param_index2` | Native | Index of argument two. |
| `TST.FormulaPredicatePrePivotArchive#7` | `param_index0` | Native | Index of argument zero, stored after the other two parameter indexes. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.FormulaPredArgArchive#1` | `arg_type` | Native | Argument kind. Zero occurs on an unused slot and 4 on a relative cell reference. |
| `TST.FormulaPredArgArchive#2` | `arg_value` | Layout | Literal argument payload. |
| `TST.FormulaPredArgArchive#3` | `base_cell_ref` | Layout | Base cell reference for a coordinate-dependent argument. |
| `TST.FormulaPredArgArchive#4` | `relative_cell_ref` | Native | Relative reference. A (0, 0) displacement selects the rule's host in the example. |
| `TST.FormulaPredArgArchive#5` | `category_ref` | Layout | Reference to an aggregate within a category. |
| `TST.FormulaPredArgArchive#6` | `uid_tract_list` | Layout | UID-based tract list for a collection of cells. |
| `TST.FormulaPredArgArchive#7` | `host_cell_coord` | Layout | Host coordinate anchoring a relative argument. |
| `TST.FormulaPredArgArchive#8` | `preserve_row` | Native | Row preservation flag on the argument. |
| `TST.FormulaPredArgArchive#9` | `preserve_column` | Native | Column preservation flag on the argument. |
| `TST.FormulaPredArgArchive#10` | `list_entries` | Layout | Values for a list-valued predicate. |
| `TST.FormulaPredArgArchive#11` | `view_tract_ref` | Layout | View-based tract reference. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.FormulaPredArgDataArchive#1` | `double_value` | Layout | Binary64 argument. |
| `TST.FormulaPredArgDataArchive#2` | `decimal_low` | Layout | Low word of a decimal argument. |
| `TST.FormulaPredArgDataArchive#3` | `decimal_high` | Layout | High word including decimal sign and exponent. |
| `TST.FormulaPredArgDataArchive#4` | `string_value` | Layout | Literal string. |
| `TST.FormulaPredArgDataArchive#5` | `date_value` | Layout | Calendar value. |
| `TST.FormulaPredArgDataArchive#6` | `duration_timeinterval` | Layout | Duration as a time interval. |
| `TST.FormulaPredArgDataArchive#7` | `duration_units` | Layout | Unit selection associated with a duration. |
| `TST.FormulaPredArgDataArchive#8` | `boolean_value` | Layout | Boolean argument. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.RelativeCellRefArchive#1` | `relative_row_offset` | Native | Row displacement from the host cell. |
| `TSCE.RelativeCellRefArchive#2` | `relative_column_offset` | Native | Column displacement from the host cell. |
| `TSCE.RelativeCellRefArchive#3` | `table_uid` | Native | Identity of the referenced table. |
| `TSCE.RelativeCellRefArchive#4` | `preserve_column` | Native | Preserve the column coordinate when adapting the reference. |
| `TSCE.RelativeCellRefArchive#5` | `preserve_row` | Native | Preserve the row coordinate when adapting the reference. |
| `TSCE.RelativeCellRefArchive#6` | `is_spanning_column` | Native | Column-spanning flag. False for the single-cell relative reference. |
| `TSCE.RelativeCellRefArchive#7` | `is_spanning_row` | Native | Row-spanning flag. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CellReferenceArchive#1` | `column` | Layout | Column coordinate. |
| `TSCE.CellReferenceArchive#2` | `row` | Layout | Row coordinate. |
| `TSCE.CellReferenceArchive#3` | `table_id` | Layout | Table identity in four 32-bit words. |
