# Categories and pivot tables

A pivot table has several models and several orders. The visible table
is the place to start. It carries the **view** model, a separate
**pivot data** model, a **summary** model and references for ordering.
The original source table has its own identity. Resolving just one
table model can produce a plausible but incomplete result.

## Following a pivot

In `test-data/iwork/numbers/pivot-all-summary-functions-native.numbers`,
the source columns are Region, Product and Amount. The pivot places
Region on rows and Product on columns. These numeric object IDs are
local to that file.

| Starting object | Tag path | Destination | Purpose |
| --- | --- | --- | --- |
| TableInfo 906403 | 2 | TableModel 906406 | View cells and their saved results |
| TableModel 906406 | 85 | PivotOwner 906562 | Row, column and value declarations |
| TableInfo 906403 | 15 | TableModel 906378 | Pivot data |
| TableModel 906378 | 86 | CategoryOwnerRef 906578 | Active grouping directory |
| CategoryOwnerRef 906578 | 1, repeated | GroupBy 909202 and 909203 | Product then Region, and Region alone |
| TableInfo 906403 | 4 | SummaryModel 906466 | Separate summary storage |
| TableInfo 906403 | 5 | CategoryOrder 906503 | Category position map |
| TableInfo 906403 | 17 | PivotOrder 906504 | Pivot position map |

The view model's category directory instead leads to disabled grouping
906584. Its UUID is also present in `TableInfoArchive#7`. Do not stop
there. For this pivot, follow `TableInfoArchive#15` to reach the two
enabled groups. A type 6373 object elsewhere in the calculation engine
need not belong to this view.

In pivot data model 906378, `TST.TableModelArchive#90` contains
three separate varints in column order. Region and Product are 3 and
Amount is 2. These match the body cells' [value kinds](cells.md).
The text label at C1 has kind 3 even though the amounts below it
have kind 2. The type of the header alone would misclassify the column.

```sh
python3 -m tools.iwork inspect test-data/iwork/numbers/pivot-all-summary-functions-native.numbers --object 906378 --find pivot_value_types
python3 -m tools.iwork cells test-data/iwork/numbers/pivot-all-summary-functions-native.numbers --model 906378 --resolve
```

## Definition

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.PivotOwnerArchive#2` | `pivot_owner_uid` | Native | Identity of the pivot definition, distinct from the source table UUID. |
| `TST.PivotOwnerArchive#3` | `grouping_columns_for_rows` | Native | Grouping column declarations on the row axis. Region in the example. |
| `TST.PivotOwnerArchive#4` | `grouping_columns_for_columns` | Native | Grouping column declarations on the column axis. Product in the example. |
| `TST.PivotOwnerArchive#5` | `aggregate_columns` | Native | Ordered declarations of value columns and summary functions. |
| `TST.PivotOwnerArchive#6` | `flattening_dimension` | Native | Flattening axis code. The example stores 1 with measures arranged across columns. |
| `TST.PivotOwnerArchive#7` | `is_empty_pivot` | Native | Empty-pivot flag. False in the populated view. |
| `TST.PivotOwnerArchive#8` | `source_table_uid` | Native | UUID of the table providing the input data. |
| `TST.PivotOwnerArchive#9` | `refresh_timestamp` | Native | Last refresh timestamp stored as a floating-point number. |
| `TST.PivotOwnerArchive#10` | `grpg_col_options_map` | Native | Link to grouping options (6374). The object can be an empty message. |
| `TST.PivotOwnerArchive#11` | `hide_grand_total_rows` | Native | Hide the grand-total rows when true. |
| `TST.PivotOwnerArchive#12` | `source_table_name` | Native | Stored source table name. Match identities using field 8 when names collide. |
| `TST.PivotOwnerArchive#13` | `hide_grand_total_columns` | Native | Hide the grand-total columns when true. |
| `TST.PivotOwnerArchive#17` | `formula_store` | Native | Pivot-specific formula store. Separate from the formulas in visible cells. |
| `TST.PivotOwnerArchive#18` | `refresh_uid` | Native | Refresh identity, distinct from the pivot and source UUIDs. |
| `TST.PivotOwnerArchive#19` | `row_column_rule_change_uid` | Native | Identity associated with changes to row or column grouping rules. |
| `TST.PivotOwnerArchive#20` | `aggregate_rule_change_uid` | Native | Identity associated with aggregate rule changes. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.GroupColumnListArchive#1` | `group_column` | Native | Grouping columns in nesting order along one axis. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.GroupColumnArchive#1` | `column_uid` | Native | UUID of the original source column supplying the values. |
| `TST.GroupColumnArchive#2` | `grouping_type` | Native | Grouping operation code. The plain text groupings in the example use 0. |
| `TST.GroupColumnArchive#3` | `grouping_functor` | Layout | Optional function used to transform source values into grouping keys. |
| `TST.GroupColumnArchive#4` | `grouping_column_uid` | Native | Identity of this particular grouping rule, separate from the source column. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ColumnAggregateListArchive#1` | `aggregates` | Native | Repeated value declarations in presentation order. One source column can be used many times. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.ColumnAggregateArchive#1` | `column_uid` | Native | Source column UUID, shared by all thirteen Amount summaries in the example. |
| `TST.ColumnAggregateArchive#2` | `level` | Native | Level associated with the declaration. Zero also occurs for summaries used in deeper groups. |
| `TST.ColumnAggregateArchive#3` | `agg_type` | Native | Aggregate operation code. See the table below. |
| `TST.ColumnAggregateArchive#4` | `show_as_type` | Native | Display calculation applied to the aggregate. Zero in the unmodified numeric examples. |
| `TST.ColumnAggregateArchive#5` | `column_aggregate_uid` | Native | UUID of this value declaration. Distinguishes multiple summaries of a common column. |
| `TST.ColumnAggregateArchive#6` | `running_total_group_column_uid` | Layout | Grouping identity used when calculating a running total. |

### Aggregate codes

For Widget in North, the two input amounts are 10 and 70. The
declarations in field 5 of the pivot owner and the enabled groupings
use the following order. The names come from the value headers. Count,
Count All and Unique have distinct codes even when the sample yields
the same value for each.

| Code | Operation | Result |
| --- | --- | --- |
| 2 | Sum | 80 |
| 18 | Average | 40 |
| 1 | Count All | 2 |
| 5 | Maximum | 70 |
| 4 | Minimum | 10 |
| 13 | Count | 2 |
| 14 | Count Unique | 2 |
| 19 | Median | 40 |
| 21 | Product | 700 |
| 26 | Sample standard deviation (STDEV) | 42.42640687119285 |
| 28 | Population standard deviation (STDEVP) | 30 |
| 30 | Sample variance (VAR) | 1800 |
| 32 | Population variance (VARP) | 900 |

A category expression carries the operation code. The declaration has
a separate UUID and a formula can additionally contain a function ID.
Never substitute any one of these for another. A numeric code with an
unknown operation should remain opaque.

## Group trees and formulas

The first active tree contains a root, two product parents and six
product–region leaves. The second contains a root and three regions.
The roots have no displayed group value. Keep them when addressing
totals. A region name such as North occurs in several nodes. Use the
node UUID and its grouping to disambiguate them.

Each of these thirteen nodes has **one** aggregate coordinate for the
Amount source column. All thirteen summary operations at that node
share it. An enumeration of the available category expressions thus
has 169 entries, independent of the size of the displayed table. A
position in a sorted enumeration does not give the position of a cell
in the view.

A [category expression](formulas.md) is a type 66 node with the
reference under field 39. For an absolute leaf, follow the grouping
UUID, input column UUID, operation code, depth and group UUID together.
Depth 0 is the root. In the first tree, products are level 1 and their
regions are level 2. The aggregate-index level can carry 65535 even
when the group depth is 2.

The grouping's `owner_index` classifies an owner in the calculation
engine. In the example, 205 and 206 map to **internal** owner IDs 102
and 103. The view's West sum at zero-based row 4, column 1 has edges
to owner 102 at row 0, columns 1 and 8. These are calculation
coordinates. Looking for the source amounts at those displayed cell
positions would select unrelated values.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CategoryOwnerArchive#1` | `owner_uid` | Native | Identity of the inline category owner. |
| `TST.CategoryOwnerArchive#2` | `group_by` | Native | Inline grouping definition, including disabled compatibility forms. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CategoryOwnerRefArchive#1` | `group_by` | Native | Repeated links to grouping records (6373). Check the enabled flag on each target. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.GroupByArchive#1` | `group_by_uid` | Native | Grouping UUID used in category expressions. |
| `TST.GroupByArchive#2` | `group_column` | Native | Ordered grouping columns. Two entries specify Product then Region in the example. |
| `TST.GroupByArchive#3` | `group_node_root` | Native | Inline root. A referenced root can coexist with it. |
| `TST.GroupByArchive#4` | `aggregator` | Native | Inline source-column aggregators. |
| `TST.GroupByArchive#5` | `column_agg_type` | Native | Value declarations. The same Amount column occurs with thirteen different operations. |
| `TST.GroupByArchive#6` | `is_enabled` | Native | Enabled flag. A disabled grouping can still have a UUID, root and owner. |
| `TST.GroupByArchive#7` | `indirect_agg_type_change_formula` | Native | Calculation coordinate tracking indirect aggregate-type changes. |
| `TST.GroupByArchive#8` | `grouping_columns_formula` | Native | Coordinate tracking grouping columns. |
| `TST.GroupByArchive#9` | `aggs_in_group_root_formula` | Native | Coordinate for aggregates at the root. |
| `TST.GroupByArchive#10` | `grouping_column_headers_formula` | Native | Coordinate for grouping-column headers. |
| `TST.GroupByArchive#11` | `column_order_changed_formula` | Native | Coordinate tracking changes in column order. |
| `TST.GroupByArchive#12` | `row_order_changed_formula` | Native | Coordinate tracking changes in row order. |
| `TST.GroupByArchive#13` | `row_order_changed_ignoring_recalc_formula` | Native | Row-order tracking coordinate that excludes recalculation events. |
| `TST.GroupByArchive#14` | `owner_index` | Native | Owner kind used to select the calculation engine owner. Resolve its internal ID separately. |
| `TST.GroupByArchive#15` | `row_uid_lookup` | Native | Row identity lookup table shared by group nodes. |
| `TST.GroupByArchive#16` | `hidden_states_changed_formula` | Native | Coordinate tracking changes to hidden states. |
| `TST.GroupByArchive#17` | `aggregator_ref` | Native | Reference to a source-column aggregator (6382). |
| `TST.GroupByArchive#18` | `group_node_root_ref` | Native | Root group node reference (6383). Follow its child edges with a visited set. |

When both inline and referenced forms are present, compare identities
before collecting nodes. Traversing both as independent trees can
double-count every group.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.GroupByArchive.GroupNodeArchive#1` | `group_uid` | Native | Stable node identity. Only interpret it within its grouping. |
| `TST.GroupByArchive.GroupNodeArchive#3` | `child` | Native | Inline children in tree order. |
| `TST.GroupByArchive.GroupNodeArchive#4` | `row_uid` | Layout | Direct row UUIDs in representations without the indexed lookup. |
| `TST.GroupByArchive.GroupNodeArchive#5` | `agg_formula_coords` | Native | Coordinates for aggregate sources at this node. Multiple operations can use the same coordinate. |
| `TST.GroupByArchive.GroupNodeArchive#6` | `format_manager` | Native | Group key and its related formatting information. The root can carry an empty manager. |
| `TST.GroupByArchive.GroupNodeArchive#7` | `group_cell_value` | Native | Typed node label, for example the text North. May be absent on the root. |
| `TST.GroupByArchive.GroupNodeArchive#8` | `row_indexes` | Native | Set of source row positions belonging to this group. |
| `TST.GroupByArchive.GroupNodeArchive#9` | `row_lookup_uids` | Native | Set of indexes into the row UUID lookup. |
| `TST.GroupByArchive.GroupNodeArchive#10` | `child_ref` | Native | Repeated child references to type 6383, absent at leaves. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.GroupByArchive.GroupNodeArchive.FormatManagerArchive#1` | `cell_value` | Native | Typed grouping value to format. |
| `TST.GroupByArchive.GroupNodeArchive.FormatManagerArchive#2` | `formats` | Native | Candidate display formats for the grouping value. |
| `TST.GroupByArchive.GroupNodeArchive.FormatManagerArchive#3` | `row_sets` | Layout | Older row sets containing individual UUIDs. |
| `TST.GroupByArchive.GroupNodeArchive.FormatManagerArchive#4` | `row_uid_lookup_sets` | Native | Row membership for the corresponding formats using the shared UID lookup. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.GroupByArchive.GroupNodeArchive.FormatManagerArchive.RowSetArchive#1` | `row_uids` | Layout | UUIDs selecting the rows belonging to this format. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.UidLookupListArchive#1` | `uuids` | Native | Ordered UUID table. Interpret lookup indexes in the context of the containing grouping. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.IndexSetArchive#1` | `entries` | Native | Repeated singleton or range records. Keep the coordinate system supplied by the owner. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.IndexSetArchive.IndexSetEntry#1` | `range_begin` | Native | First member. An entry with only this field denotes one position. |
| `TSCE.IndexSetArchive.IndexSetEntry#2` | `range_end` | Native | Inclusive last member. The root's interval 1 through 12 includes all twelve input rows. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.GroupByArchive.AggregatorArchive#1` | `column_uid` | Native | UUID of the column supplying values, Amount in the example. |
| `TST.GroupByArchive.AggregatorArchive#2` | `agg_node` | Native | Tree of aggregate coordinates and accumulator states. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.GroupByArchive.AggNodeArchive#1` | `formula_coord` | Native | Internal formula coordinate that anchors this accumulator. |
| `TST.GroupByArchive.AggNodeArchive#2` | `accum` | Native | Partial values and counts for this group. |
| `TST.GroupByArchive.AggNodeArchive#3` | `child` | Native | Accumulators below this group in tree order. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.AccumulatorArchive#1` | `bool_count` | Layout | Number of Boolean inputs. |
| `TST.AccumulatorArchive#2` | `number_count` | Native | Count of numeric inputs. The example root counts twelve. |
| `TST.AccumulatorArchive#3` | `date_count` | Layout | Number of calendar date inputs. |
| `TST.AccumulatorArchive#4` | `duration_count` | Layout | Number of duration inputs. |
| `TST.AccumulatorArchive#5` | `string_count` | Layout | Number of string inputs. |
| `TST.AccumulatorArchive#6` | `min_value` | Native | Minimum as a typed calculation value. |
| `TST.AccumulatorArchive#7` | `max_value` | Native | Maximum as a typed calculation value. |
| `TST.AccumulatorArchive#8` | `number_total_value` | Native | Sum of numeric inputs with type and format information. |
| `TST.AccumulatorArchive#9` | `first_date_seen` | Layout | Reference date for accumulating date values. |
| `TST.AccumulatorArchive#10` | `total_secs_since_ref_date` | Layout | Running total in seconds relative to the date origin. |
| `TST.AccumulatorArchive#11` | `secs_to_add` | Native | Stored seconds adjustment. A numeric-only accumulator can retain this field. |
| `TST.AccumulatorArchive#12` | `bool_true_count` | Layout | Number of true Boolean inputs. |
| `TST.AccumulatorArchive#13` | `error_count` | Layout | Error count for the accumulator. |
| `TST.AccumulatorArchive#14` | `is_circular_ref` | Layout | Circular-reference state. |
| `TST.AccumulatorArchive#15` | `product_value` | Native | Product of the values, kept separately from the sum. |
| `TST.AccumulatorArchive#16` | `no_content_count` | Layout | Count of empty inputs. |

## Calculation values and reverse links

These embedded values can accompany a group node or an accumulator.
The type numbers use their own enumeration. For example, 4 denotes
a number here, whereas a decimal cell in a version 5 tile can use 2.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CellValueArchive#1` | `cell_value_type` | Native | Value type. The declared codes are 1 nil, 2 Boolean, 3 date, 4 number and 5 string. |
| `TSCE.CellValueArchive#2` | `boolean_value` | Layout | Boolean payload. |
| `TSCE.CellValueArchive#3` | `date_value` | Layout | Calendar payload. |
| `TSCE.CellValueArchive#4` | `number_value` | Native | Numeric payload, including an optional decimal and format. |
| `TSCE.CellValueArchive#5` | `string_value` | Native | Text payload with optional pattern-matching metadata. |
| `TSCE.CellValueArchive#6` | `error_value` | Layout | Error information when carried by this value. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.NumberCellValueArchive#1` | `value` | Native | Binary64 value of an accumulated or grouped number. |
| `TSCE.NumberCellValueArchive#2` | `unit_index` | Native | Unit index. Plain amounts in the example use 0. |
| `TSCE.NumberCellValueArchive#3` | `format` | Native | Number presentation as a format structure. |
| `TSCE.NumberCellValueArchive#4` | `format_is_implicit` | Layout | Legacy implicit-format marker. |
| `TSCE.NumberCellValueArchive#5` | `currency_code` | Layout | Currency code associated with a monetary value. |
| `TSCE.NumberCellValueArchive#6` | `format_is_explicit` | Native | Explicit-format marker. A format can be stored when this is false. |
| `TSCE.NumberCellValueArchive#7` | `decimal_low` | Native | Low word of the decimal form of the value. |
| `TSCE.NumberCellValueArchive#8` | `decimal_high` | Native | High word of the decimal form, including the exponent and sign. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.StringCellValueArchive#1` | `value` | Native | String, including category names such as North. |
| `TSCE.StringCellValueArchive#2` | `format` | Native | Associated format. Text entries can have type 260. |
| `TSCE.StringCellValueArchive#3` | `format_is_implicit` | Layout | Legacy implicit-format marker. |
| `TSCE.StringCellValueArchive#4` | `format_is_explicit` | Native | Whether the format was chosen explicitly. |
| `TSCE.StringCellValueArchive#5` | `is_regex` | Native | Whether the string represents a regular expression. |
| `TSCE.StringCellValueArchive#6` | `is_case_sensitive_regex` | Native | Case sensitivity for regular-expression matching. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.GroupByNodeMapArchive#1` | `refs_for_group_by` | Native | Reverse reference sets grouped by grouping identity. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.GroupByNodeMapArchive.GroupNodesForGroupBy#1` | `group_by_uid` | Native | UUID of the grouping definition. |
| `TSCE.GroupByNodeMapArchive.GroupNodesForGroupBy#2` | `refs_for_group_node` | Native | References grouped by individual node identity within that grouping. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.GroupByNodeMapArchive.CellRefsForGroupNode#1` | `group_node_uid` | Native | UUID of the group node. |
| `TSCE.GroupByNodeMapArchive.CellRefsForGroupNode#3` | `cell_refs` | Native | Set of internal calculation cells referring to that node. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.PreserveColumnRowFlagsArchive#1` | `begin_row_is_absolute` | Native | Absolute row at the start of the reference. |
| `TSCE.PreserveColumnRowFlagsArchive#2` | `begin_column_is_absolute` | Native | Absolute column at the start of the reference. |
| `TSCE.PreserveColumnRowFlagsArchive#3` | `end_row_is_absolute` | Native | Absolute row at the end of the reference. |
| `TSCE.PreserveColumnRowFlagsArchive#4` | `end_column_is_absolute` | Native | Absolute column at the end of the reference. |

## Summary and display order

Read the summary's data store using the same [tile rules](cells.md)
as a regular table, scoped to the summary's own lists. An identifier
from one data store can occur in another. Apply the [position
maps](tables.md) belonging to the correct model and view.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.PivotOrderArchive#1` | `uid_map` | Native | Pivot view's own row and column identity map (6267). |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.CategoryOrderArchive#1` | `table_info` | Native | Back-reference to the placed table (6000). |
| `TST.CategoryOrderArchive#2` | `uid_map` | Native | Category view's identity map (6267). It can be empty while the pivot order is populated. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.SummaryModelArchive#1` | `table_info` | Native | Back-reference to the table information object. |
| `TST.SummaryModelArchive#2` | `data_store` | Native | Embedded summary data store with its own headers, tiles and local keys. |
| `TST.SummaryModelArchive#3` | `column_row_uids` | Native | Row and column identity map for this summary. |
| `TST.SummaryModelArchive#4` | `aggregate_formula_owner_uuid` | Native | UUID for the aggregate formula owner. |
| `TST.SummaryModelArchive#5` | `summary_cell_vendor` | Native | Link to the summary cell vendor (6317). |
| `TST.SummaryModelArchive#10` | `category_column_width` | Native | Width of the category label column, for example 80. |
| `TST.SummaryModelArchive#11` | `summary_row_level_1_height` | Layout | Older first-level summary row height. |
| `TST.SummaryModelArchive#12` | `summary_row_level_2_height` | Layout | Older second-level summary row height. |
| `TST.SummaryModelArchive#13` | `summary_row_level_3_height` | Layout | Older third-level summary row height. |
| `TST.SummaryModelArchive#14` | `summary_row_level_4_height` | Layout | Older fourth-level summary row height. |
| `TST.SummaryModelArchive#15` | `summary_row_level_5_height` | Layout | Older fifth-level summary row height. |
| `TST.SummaryModelArchive#16` | `summary_label_row_level_1_height` | Layout | Older first-level label row height. |
| `TST.SummaryModelArchive#17` | `summary_label_row_level_2_height` | Layout | Older second-level label row height. |
| `TST.SummaryModelArchive#18` | `summary_label_row_level_3_height` | Layout | Older third-level label row height. |
| `TST.SummaryModelArchive#19` | `summary_label_row_level_4_height` | Layout | Older fourth-level label row height. |
| `TST.SummaryModelArchive#20` | `summary_label_row_level_5_height` | Layout | Older fifth-level label row height. |
| `TST.SummaryModelArchive#21` | `label_row_visibility_1` | Layout | Older first-level label visibility. |
| `TST.SummaryModelArchive#22` | `label_row_visibility_2` | Layout | Older second-level label visibility. |
| `TST.SummaryModelArchive#23` | `label_row_visibility_3` | Layout | Older third-level label visibility. |
| `TST.SummaryModelArchive#24` | `label_row_visibility_4` | Layout | Older fourth-level label visibility. |
| `TST.SummaryModelArchive#25` | `label_row_visibility_5` | Layout | Older fifth-level label visibility. |
| `TST.SummaryModelArchive#26` | `summary_row_height_list` | Native | Summary row heights by level. Six slots occur even with shallower trees. |
| `TST.SummaryModelArchive#27` | `label_row_height_list` | Native | Corresponding heights of label rows. |
| `TST.SummaryModelArchive#28` | `label_row_visibility_list` | Native | Visibility of label rows by level. |
| `TST.SummaryModelArchive#29` | `group_sort_order` | Native | Group sort settings keyed by identities. An empty message is valid. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.SummaryCellVendorArchive#1` | `table_info` | Native | Back-reference to the table that owns the summary. |
| `TST.SummaryCellVendorArchive#2` | `entries` | Layout | Optional list of cells associated with wildcard and column UUIDs. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.SummaryCellVendorArchive.SummaryCellEntry#1` | `wildcardUID` | Layout | Wildcard identifier for this summary entry. |
| `TST.SummaryCellVendorArchive.SummaryCellEntry#2` | `columnUID` | Layout | Column identifier paired with the wildcard. |
| `TST.SummaryCellVendorArchive.SummaryCellEntry#3` | `cell` | Layout | Inline cell for this combination. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.PivotGroupingColumnOptionsMapArchive#1` | `uids` | Layout | IDs of the grouping columns carrying options. |
| `TST.PivotGroupingColumnOptionsMapArchive#2` | `flags` | Layout | Option flags corresponding to the stored IDs. |
| `TST.PivotGroupingColumnOptionsMapArchive#4` | `aggregate_rule_uids` | Layout | IDs of aggregate rules associated with the options. |
