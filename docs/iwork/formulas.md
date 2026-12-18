# Formulas and the calculation engine

The portable parts of a calculation are the expression, its host coordinates,
a saved result or error, and a graph describing what depends on what.
These are stored separately. Numbers, Pages tables and Keynote tables use
the same calculation messages.

## From a cell to an expression

In a version 5 [cell](cells.md), mask bit 9 supplies a 32-bit key.
Follow `TST.DataStore#6` to a [data list](tables.md) of kind 3.
Find the entry with that key, including segments, and read its field 5.
The expression consists of a `TSCE.FormulaArchive` containing an array
of nodes. Keys can have gaps and can be shared. Decode the formula in
the context of the cell containing the key.

For `test-data/iwork/numbers/cell-value-native.numbers` the list is
object 905028. The grid is in tile 905023. The following two cells use
consecutive keys in reverse grid order.

| Host | Version 5 kind | Mask | Key | Stored expression | Result |
| --- | --- | --- | --- | --- | --- |
| B6 | 2 | `0x00083201` | 3 | B2, 1, add | Decimal 43.5 at byte 12 |
| B7 | 8 | `0x00000200` | 2 | 1, 0, divide | Error in the calculation engine |

B6 also has number formatting and a comment. Its formula key is at byte
28. B7 has no decimal, so its key is at byte 12. Assuming a numeric
cache for every formula would read past the end of B7.

```sh
f=test-data/iwork/numbers/cell-value-native.numbers
python3 -m tools.iwork cells "$f" --cell B6 --both
python3 -m tools.iwork inspect "$f" --object 905028
python3 -m tools.iwork inspect "$f" --type 4008 --find cell_errors
```

A merge owner can have its own formula store, for example a SUM over
the merged rectangle. Chart formulas can be stored in a mediator.
Keep each key in the scope of its owner.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.FormulaArchive#1` | `AST_node_array` | Native | Stored expression as an ordered array of typed nodes. |
| `TSCE.FormulaArchive#2` | `host_column` | Layout | Host column component where the formula includes an explicit origin. |
| `TSCE.FormulaArchive#3` | `host_row` | Layout | Host row component. |
| `TSCE.FormulaArchive#4` | `host_column_is_negative` | Layout | Negative sign for the host column. |
| `TSCE.FormulaArchive#5` | `host_row_is_negative` | Layout | Negative sign for the host row. |
| `TSCE.FormulaArchive#6` | `translation_flags` | Layout | Translation and reference-mode flags. |
| `TSCE.FormulaArchive#7` | `host_table_uid` | Layout | Stable identity of the host table. |
| `TSCE.FormulaArchive#8` | `host_column_uid` | Layout | Stable identity of the host column. |
| `TSCE.FormulaArchive#9` | `host_row_uid` | Layout | Stable identity of the host row. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.FormulaTranslationFlagsArchive#1` | `excel_import_translation` | Layout | Marks translation from an Excel formula. |
| `TSCE.FormulaTranslationFlagsArchive#2` | `number_to_date_coercion_removal_translation` | Layout | Records a change to implicit number-to-date conversion. |
| `TSCE.FormulaTranslationFlagsArchive#3` | `contains_uid_form_references` | Layout | Signals the presence of UID-based references. |
| `TSCE.FormulaTranslationFlagsArchive#4` | `contains_frozen_references` | Layout | Signals references whose relative movement has been frozen. |
| `TSCE.FormulaTranslationFlagsArchive#5` | `returns_percent_formatted` | Layout | Identifies output formatted as a percentage. |

## Evaluating the node sequence

Ordinary arithmetic uses postfix order. Push literals and references as
they occur. For a binary operation take the **right** operand from the
top of the stack, then the left operand. For a function consume the
declared argument count and restore source order. An empty argument
occupies a position. Preserve deferred subexpressions, scope boundaries
and whitespace nodes. A reader that lacks those rules can expose the
node stream and the cached result independently.

| Node type | Interpretation |
| --- | --- |
| 1–6 | Addition, subtraction, multiplication, division, exponentiation and concatenation respectively. |
| 7–12 | Greater, greater or equal, less, less or equal, equal and unequal respectively. |
| 13–15 | Unary minus, unary plus and percent. |
| 16 | Function with numeric ID and argument count. |
| 17–21 | Number, Boolean, string, date and duration. Dates and durations can also be function results. |
| 22–26 | Empty argument, token, array, list and deferred node array. |
| 27–31 | Older local and cross-table references, colon range, broken reference and unknown function. |
| 32–36 | Append or prepend whitespace, begin or end a deferred expression, or an axis-based cell reference. |
| 45, 46, 48 | Range, broken reference and reference using stable identifiers. |
| 52–57 | Binding, variable, end of scope, lambda and lambda deferred-expression boundaries. |
| 63–65 | Linked cell, column and row references. |
| 66–70 | Category, tract range, view tract, intersection and spill range. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ASTNodeArrayArchive#1` | `AST_node` | Native | Nodes in stored order. Preserve repetitions, including consecutive identical literals. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#1` | `AST_node_type` | Native | Node type. Interpret only the operands associated with this discriminator. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#2` | `AST_function_node_index` | Native | Numeric function identifier in the iWork function registry. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#3` | `AST_function_node_numArgs` | Native | Number of arguments consumed by a function node. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#4` | `AST_number_node_number` | Native | Binary64 representation of a numeric literal. Fields 42 and 43 can supply the exact decimal. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#5` | `AST_boolean_node_boolean` | Native | Boolean literal. A present zero denotes false. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#6` | `AST_string_node_string` | Native | String literal as UTF-8. The display formula must handle quotes separately. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#7` | `AST_date_node_dateNum` | Layout | Date serial held by a literal date node. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#8` | `AST_duration_node_unitNum` | Native | Magnitude of a literal duration in the indicated unit. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#9` | `AST_duration_node_unit` | Native | Unit used for the duration magnitude. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#10` | `AST_token_node_boolean` | Layout | Boolean associated with a token node. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#11` | `AST_array_node_numCol` | Layout | Number of columns in an array literal. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#12` | `AST_array_node_numRow` | Layout | Number of rows in an array literal. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#13` | `AST_list_node_numArgs` | Layout | Argument count of a list node. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#14` | `AST_thunk_node_array` | Layout | Nested node array for a deferred expression. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#15` | `AST_local_cell_reference_node_reference` | Layout | Earlier local cell reference with row and column handles. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#16` | `AST_cross_table_cell_reference_node_reference` | Layout | Earlier cross-table reference with handles and a table identifier. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#17` | `AST_unknown_function_node_string` | Native | Name of a function the writer could not identify, such as `TEXT` on node kind 31. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#18` | `AST_unknown_function_node_numArgs` | Native | Number of operands consumed by the unrecognized function. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#19` | `AST_date_node_suppress_date_format` | Layout | Suppress date formatting for this date literal. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#20` | `AST_date_node_suppress_time_format` | Layout | Suppress time formatting for this date literal. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#21` | `AST_date_node_date_time_format` | Layout | Combined date and time format of the literal. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#22` | `AST_duration_node_style` | Native | Duration presentation style. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#23` | `AST_duration_node_duration_unit_largest` | Native | Largest displayed duration unit. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#24` | `AST_duration_node_duration_unit_smallest` | Native | Smallest displayed duration unit. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#25` | `AST_whitespace` | Layout | Original whitespace associated with the node. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#26` | `AST_column` | Native | Column coordinate and its absolute flag. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#27` | `AST_row` | Native | Row coordinate and its independent absolute flag. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#28` | `AST_cross_table_reference_extra_info` | Native | Cross-table target identity and optional spacing around the qualified reference. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#29` | `AST_duration_node_use_automatic_units` | Native | Automatically select duration units for display. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#30` | `AST_uid_coordinate` | Layout | Reference expressed in stable column and row identifiers. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#33` | `AST_sticky_bits` | Native | Absolute flags for both ends and both axes of a range. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#34` | `AST_let_identifier` | Layout | Name introduced by a local binding. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#35` | `AST_let_whitespace` | Layout | Whitespace associated with that binding. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#36` | `AST_let_is_continuation` | Layout | Continuation flag for a binding sequence. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#37` | `AST_symbol` | Layout | Name used by a variable or symbol node. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#38` | `AST_tract_list` | Native | Tracts expressed as stable row and column identities, including deleted targets in kind 46. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#39` | `AST_category_ref` | Native | Category reference, including its owning table and group information. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#40` | `AST_colon_tract` | Native | Relative or absolute intervals for both axes of a range. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#41` | `AST_frozen_sticky_bits` | Layout | Frozen copy of range endpoint flags. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#42` | `AST_number_node_decimal_low` | Native | Low 64 bits of a decimal literal. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#43` | `AST_number_node_decimal_high` | Native | High 64 bits of the same literal, including sign and biased exponent. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#44` | `AST_category_levels` | Layout | Grouping levels for category calculations. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#45` | `AST_lambda_idents` | Layout | Identifiers of lambda arguments. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#46` | `AST_range_context` | Layout | Context flag for a range-valued expression. |
| `TSCE.ASTNodeArrayArchive.ASTNodeArchive#47` | `upgrade_node_type` | Layout | Alternate node discriminator for an upgrade. Retain both discriminators when rewriting. |

### Unrecognized functions

In Numbers 14.4 the expression `=TEXT(1234.5,"#,##0.00")` in M17
of `volatile-functions.numbers` retains its two arguments as a number
and a string. The following node stores a name and arity even though
the function could not be evaluated. Reading its expression does not
require an entry in the numeric function table.

| Bytes | Meaning |
| --- | --- |
| `08 1f` | Field 1, node kind 31 (`UNKNOWN_FUNCTION_NODE`). |
| `8a 01 04 54 45 58 54` | Field 17, four UTF-8 bytes spelling `TEXT`. |
| `90 01 02` | Field 18, two arguments. A postfix reader takes both from its operand stack in source order. |

```sh
python3 -m tools.iwork decode TSCE.ASTNodeArrayArchive.ASTNodeArchive '08 1f 8a 01 04 54 45 58 54 90 01 02'
python3 -m tools.iwork cells test-data/iwork/numbers/volatile-functions.numbers --cell M17 --resolve
```

### Decimal literals

Read fields 42 and 43 as **two unsigned varints**, then form
`B = low + (high << 64)`. Apply the [decimal rule](cells.md#decimal-value)
to that integer. Their original wire bytes are variable-length integers.
A cell's corresponding 16-byte decimal uses fixed-width little-endian
storage. Keep field 4 as well.

| Literal | Low word | High word | Power of ten |
| --- | --- | --- | --- |
| 100 | 100 | `0x3040000000000000` | 0 |
| 2026 | 2026 | `0x3040000000000000` | 0 |
| 305.71 | 30571 | `0x303c000000000000` | −2 |
| 1.005 | 1005 | `0x303a000000000000` | −3 |
| 1.0049999999 | 10049999999 | `0x302c000000000000` | −10 |

For example, the formula `=B2+C2/100` in D2 stores relative columns
−2 and −1, both at row offset 0. Its postfix sequence contains the two
references, a number node, division and addition. The number node
stores the double 100 in field 4, and the pair **100 × 10⁰** in
fields 42 and 43. The same decimal can also be written **1 × 10²**.
When comparing decimal values, remove trailing coefficient zeros and
increase the exponent by the same count. Check the sign separately,
including for zero. Rounding both decimals to a double first can erase
a difference in the last digits. Preserve the original representation
when a formula stays unchanged.

### Formula text and scale

Numbers 14.4 can show a shorter formula than the numeric payload would
suggest. These examples pair the input expression, Numbers' returned
formula, and the AST coefficient and exponent. The column with the key
is local to the example table's formula list.

| Input | Returned formula | Key | Coefficient | Exponent |
| --- | --- | --- | --- | --- |
| `=0` | `=0` | 1 | 0 | 0 |
| `=0.0` | `=0` | 3 | 0 | −1 |
| `=0.00` | `=0` | 4 | 0 | −2 |
| `=100` | `=100` | 7 | 100 | 0 |
| `=100.0` | `=100` | 8 | 1000 | −1 |
| `=100.00` | `=100` | 9 | 10000 | −2 |
| `=1.20` | `=1.2` | 11 | 120 | −2 |
| `=0.0100` | `=0.01` | 12 | 100 | −4 |
| `=1E2` | `=100` | 15 | 1 | 2 |
| `=1.00E2` | `=100` | 7 | 100 | 0 |
| `=10E2` | `=1000` | 17 | 10 | 2 |
| `=9007199254740993` | `=9007199254740990` | 20 | 900719925474099 | 1 |

Two cells share key 7. Its reference count is 2. The formula list preserves
enough information to distinguish the keys for `=0`, `=0.0` and `=0.00`
even though their cached results all have coefficient and exponent zero.
For `=-0`, the literal is a positive zero followed by a unary minus
(node 13). The text shown by the app, the stored literal and the cached
result each answer a different question.

In the last row, rounding already affects the returned formula and the
saved decimal. A decimal128 container by itself does not guarantee that
a writer retained every input digit. Keep full precision for literals
that are actually present.

### Deferred branches of IF

For `=IF(B2,"ready","wait")` in C2 the node array contains eight
entries. Read integer coordinates with ZigZag decoding. The first
reference moves one column left, keeping the row fixed.

| Position | Kind in field 1 | Remaining fields in the node |
| --- | --- | --- |
| 0 | 36, cell reference | Column 26 has coordinate −1 and absolute false. Row 27 has coordinate 0 and absolute false. |
| 1 | 34, begin thunk | None |
| 2 | 19, string | Field 6 contains the five UTF-8 bytes of `ready`. |
| 3 | 35, end thunk | None |
| 4 | 34, begin thunk | None |
| 5 | 19, string | Field 6 contains the four UTF-8 bytes of `wait`. |
| 6 | 35, end thunk | None |
| 7 | 16, function | Field 2 is 62 (IF). Field 3 is 3, counting the condition and both branches. |

The delimiters mark expressions to evaluate on demand. For example,
`=IF(FALSE,1/0,3)` stores both number nodes and the division node in
the first pair. Its result is 3 with no error. Evaluating every node
as soon as it is read would incorrectly produce a division error.
Literal Boolean arms use kind 18 and field 5. Numeric arms use kind 17
with the binary64 and decimal128 representations described above.

The function determines which arguments have delimiters. In the
following examples `[x]` means node 34, the complete postfix expression
for `x`, then node 35. The brackets are not part of the formula text.

| Expression | Stored arguments before the function node | Function ID |
| --- | --- | --- |
| `IF(p,a)` | `p [a]` | 62 |
| `IF(p,IF(q,a,b),c)` | `p [q [a] [b] IF(3)] [c]` | 62 |
| `IFS(p,a,q,b,TRUE,c)` | `p [a] [q] [b] [TRUE] [c]` | 313 |
| `CHOOSE(2,a,b,c)` | `2 [a] [b] [c]` | 19 |
| `IFERROR(x,y)` | `x y` | 235 |
| `AND(p,TRUE)` | `p TRUE` | 7 |
| `OR(p,FALSE)` | `p FALSE` | 102 |

Keep the argument count. A two-argument `IF(p,"yes")` returns Boolean
false when `p` is false. It does not return empty text. A mixed formula
such as `IF(p,"text",9)` can switch between a string key and a decimal
cache. Selecting an error branch can instead leave kind 8, the formula
key, and an error in the calculation engine. These changes can all
leave the formula-list entry itself untouched.

For a direct reference in the condition, a numeric zero and a blank
cell select the false branch. Positive and negative nonzero numbers,
including fractions, select the true branch. Inspect the packed kind
before writing. A checkbox can carry a Boolean with a control key,
while a plain cell can contain decimal 1 or 0.

The literal bytes belong to the formula itself. The selected text is
also stored as a key in bit 3 of the [packed cell](cells.md). If three
formulas and two plain cells share `ready`, its entry has reference
count 5. Switching all three results to `wait` drops the first count
to 2. An existing entry for a plain `wait` rises from 1 to 4. All
three formula IDs, expressions and format slots stay fixed. A selected
`""` still has a key and a zero-length string entry. Clearing an
ordinary cell can remove its stored value entirely.

When a count reaches zero, its list entry can disappear. A later save
can restore the old key without reducing `nextListID`. Reconstruct
counts by following all live keys in the table, including formula
caches, before retiring an entry.

### Function identifiers

The same number can mean different things as a node type, function
identifier or list key. For example, the postfix expression for
`DATE(2026,2,3)` uses three number nodes followed by type 16 with
function ID 39 and arity 3. A cached date can accompany this sequence.

| ID | Function | ID | Function | ID | Function |
| --- | --- | --- | --- | --- | --- |
| 4 | ACOS | 12 | ATAN2 | 30 | COUNT |
| 33 | COUNTIF | 39 | DATE | 53 | FIND |
| 62 | IF | 76 | LEFT | 77 | LEN |
| 78 | LN | 87 | MID | 93 | MODE |
| 122 | REPLACE | 123 | REPT | 124 | RIGHT |
| 126 | ROUND | 127 | ROUNDDOWN | 128 | ROUNDUP |
| 131 | SEARCH | 139 | SQRT | 144 | SUBSTITUTE |
| 146 | SUMPRODUCT | 152 | TIME | 157 | TRUNC |
| 168 | SUM | 235 | IFERROR | 328 | TEXTJOIN |

For example, `FIND("B","abcB")` returns 4 while
`SEARCH("B","abcB")` returns 2. Both calls consume two arguments.
Only the function identifier distinguishes the two operators.

The library's full lookup table is `FORMULA_FUNCTIONS` in
`crates/litchi-numbers-wire/src/function_map.rs`. Preserve unknown
numeric IDs. The ability to name a function does not establish its
recalculation semantics.

## References and ranges

For node type 36 decode column and row separately. The numeric component
is a **ZigZag-encoded signed 32-bit integer**, even for a positive
absolute coordinate. If the axis is absolute, use the decoded zero-based
value. Otherwise add it to the zero-based position of the host. Resolve
the destination table before checking the resulting bounds. An omitted
axis can describe an entire row or column. Preserve the distinction
between an omitted component and an explicit offset of zero.

In the B6 example the stored column offset is 0 and the row offset is −4.
On the wire the row message is `08 07 10 00`. Tag 1 has varint 7
which decodes to −4, and tag 2 explicitly says relative. From column 1,
row 5 this reaches column 1, row 1, or B2. An absolute B2 would store
column 1 and row 1, with both absolute flags set. Its two axis messages
would each be `08 02 10 01`.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ASTNodeArrayArchive.ASTColumnCoordinateArchive#1` | `column` | Native | Signed column index or offset. Decode ZigZag before applying the host coordinate. |
| `TSCE.ASTNodeArrayArchive.ASTColumnCoordinateArchive#2` | `absolute` | Native | True selects an absolute column. The default is relative. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ASTNodeArrayArchive.ASTRowCoordinateArchive#1` | `row` | Native | Signed row index or offset. Positive offsets move down. |
| `TSCE.ASTNodeArrayArchive.ASTRowCoordinateArchive#2` | `absolute` | Native | True selects an absolute row. The default is relative. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ASTNodeArrayArchive.ASTCrossTableReferenceExtraInfoArchive#1` | `table_id` | Native | Target table identity in the four-word UUID representation. |
| `TSCE.ASTNodeArrayArchive.ASTCrossTableReferenceExtraInfoArchive#2` | `AST_reference_whitespace_after_sheet_name` | Layout | Whitespace following the sheet name. |
| `TSCE.ASTNodeArrayArchive.ASTCrossTableReferenceExtraInfoArchive#3` | `AST_reference_whitespace_before_table_name` | Layout | Whitespace before the table name. |
| `TSCE.ASTNodeArrayArchive.ASTCrossTableReferenceExtraInfoArchive#4` | `AST_reference_whitespace_after_table_name` | Layout | Whitespace following the table name. |
| `TSCE.ASTNodeArrayArchive.ASTCrossTableReferenceExtraInfoArchive#5` | `AST_reference_whitespace_before_cell_address` | Layout | Whitespace before the cell address. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ASTNodeArrayArchive.ASTUidCoordinateArchive#1` | `column_uid` | Layout | Stable column identifier, resolved through the table UID map. |
| `TSCE.ASTNodeArrayArchive.ASTUidCoordinateArchive#2` | `row_uid` | Layout | Stable row identifier. |
| `TSCE.ASTNodeArrayArchive.ASTUidCoordinateArchive#3` | `column_absolute` | Layout | Absolute addressing of the column. |
| `TSCE.ASTNodeArrayArchive.ASTUidCoordinateArchive#4` | `row_absolute` | Layout | Absolute addressing of the row. |

A range can consist of two reference operands and a colon operator or a
single tract node (type 67). Tracts describe intervals per axis. In a
Numbers 14.4 merge of A1 through E1 the absolute column interval has
begin 0 and end 4. The absolute row interval has begin 0 and no end.
All four endpoint flags are true. This short form represents five cells
in one row. Preserve the independent flags on mixed references.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ASTNodeArrayArchive.ASTColonTractArchive#1` | `relative_column` | Native | Relative column intervals. |
| `TSCE.ASTNodeArrayArchive.ASTColonTractArchive#2` | `relative_row` | Native | Relative row intervals. |
| `TSCE.ASTNodeArrayArchive.ASTColonTractArchive#3` | `absolute_column` | Native | Absolute column intervals. |
| `TSCE.ASTNodeArrayArchive.ASTColonTractArchive#4` | `absolute_row` | Native | Absolute row intervals. |
| `TSCE.ASTNodeArrayArchive.ASTColonTractArchive#5` | `preserve_rectangular` | Native | Keep the range rectangular, default true. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ASTNodeArrayArchive.ASTColonTractArchive.ASTColonTractRelativeRangeArchive#1` | `range_begin` | Native | Initial offset as an ordinary signed int32 varint. Do not use the single-axis ZigZag rule here. |
| `TSCE.ASTNodeArrayArchive.ASTColonTractArchive.ASTColonTractRelativeRangeArchive#2` | `range_end` | Native | Inclusive final offset. A single position can omit the end. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ASTNodeArrayArchive.ASTColonTractArchive.ASTColonTractAbsoluteRangeArchive#1` | `range_begin` | Native | First zero-based position. |
| `TSCE.ASTNodeArrayArchive.ASTColonTractArchive.ASTColonTractAbsoluteRangeArchive#2` | `range_end` | Native | Last included position. A single position can omit the end. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ASTNodeArrayArchive.ASTStickyBits#1` | `begin_row_is_absolute` | Native | Absolute row at the beginning of the range. |
| `TSCE.ASTNodeArrayArchive.ASTStickyBits#2` | `begin_column_is_absolute` | Native | Absolute column at the beginning. |
| `TSCE.ASTNodeArrayArchive.ASTStickyBits#3` | `end_row_is_absolute` | Native | Absolute row at the end. |
| `TSCE.ASTNodeArrayArchive.ASTStickyBits#4` | `end_column_is_absolute` | Native | Absolute column at the end. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ASTNodeArrayArchive.ASTCategoryReferenceArchive#1` | `category_ref` | Native | Category reference payload for node type 66. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CategoryReferenceArchive#1` | `group_by_uid` | Native | Identity of the grouping to which this expression refers. |
| `TSCE.CategoryReferenceArchive#2` | `column_uid` | Native | Stable identity of the column to aggregate. |
| `TSCE.CategoryReferenceArchive#3` | `aggregate_type` | Native | Aggregate operation code. |
| `TSCE.CategoryReferenceArchive#4` | `group_level` | Native | Level in the group hierarchy. |
| `TSCE.CategoryReferenceArchive#6` | `group_uids` | Layout | Explicit selection of group identifiers. |
| `TSCE.CategoryReferenceArchive#7` | `preserve_flags` | Native | Column and row preservation flags. |
| `TSCE.CategoryReferenceArchive#8` | `relative_column` | Layout | Relative column adjustment. |
| `TSCE.CategoryReferenceArchive#9` | `relative_group_uid` | Layout | Relative group identity. |
| `TSCE.CategoryReferenceArchive#10` | `absolute_group_uid` | Native | Absolute group identity. |
| `TSCE.CategoryReferenceArchive#11` | `option_refers_to_pivot_rows` | Layout | Whether this reference addresses a pivot row. |
| `TSCE.CategoryReferenceArchive#12` | `option_refers_to_pivot_columns` | Layout | Whether this reference addresses a pivot column. |
| `TSCE.CategoryReferenceArchive#13` | `agg_index_level` | Native | Level for the aggregate index. |
| `TSCE.CategoryReferenceArchive#14` | `option_show_aggregate_name` | Layout | Whether to show the aggregate name. |

## Engine and owners

The shared application document (`TSA.DocumentArchive`) refers to
the engine through tag 4. The engine's field 2 holds the dependency
tracker **inline**. Its field 3 instead references the named-reference
manager (type 4003). In a typical table graph there are at least four
different identifiers to preserve.

| Scope | Example in `cell-value-native.numbers` |
| --- | --- |
| Archive object | Dependency owner 905102, type 4008 |
| Internal owner number | 2, in field 2 of that object |
| Model | Table model 905051, type 6001, with its own persistent UUID |
| List key | 3 for the B6 expression |

Use the tracker map to translate between a persistent owner identity
and an internal number. Neither is the archive ID of the drawable.
A dependency owner may represent a category, filter, hidden state,
merge, spill or chart. A count of engine formulas is not a count of
cells containing expressions.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CalculationEngineArchive#1` | `base_date_1904` | Layout | Earlier base-date switch. |
| `TSCE.CalculationEngineArchive#2` | `dependency_tracker` | Native | Embedded dependency tracker. Follow its field 6 to owner records. |
| `TSCE.CalculationEngineArchive#3` | `named_reference_manager` | Native | Named-reference manager link, type 4003. |
| `TSCE.CalculationEngineArchive#4` | `excel_import_date_mode` | Native | Excel import date mode. Values 1, 2 and 3 mean 1900, legacy 1900 and legacy 1904 respectively. This is independent of native cell date storage. |
| `TSCE.CalculationEngineArchive#5` | `saved_locale_identifier_for_4_2` | Native | Saved compatibility locale. |
| `TSCE.CalculationEngineArchive#6` | `document_random_seed` | Native | Document random seed used by calculations. |
| `TSCE.CalculationEngineArchive#7` | `uuid_reference_map` | Native | UUID-to-reference mapping for stable references. |
| `TSCE.CalculationEngineArchive#9` | `document_timestamp` | Native | Floating-point document time value. Preserve it when comparing cached time-dependent results. |
| `TSCE.CalculationEngineArchive#10` | `document_timezone` | Native | Document time zone used for calculations. |
| `TSCE.CalculationEngineArchive#11` | `table_uid_history` | Layout | Table UUID rewrite history. |
| `TSCE.CalculationEngineArchive#12` | `remote_data_store` | Layout | Link to the store for remote data. |
| `TSCE.CalculationEngineArchive#13` | `group_node_map` | Native | Map of grouping nodes. |
| `TSCE.CalculationEngineArchive#14` | `header_name_manager` | Native | Link to the table header-name manager, type 6366. |
| `TSCE.CalculationEngineArchive#15` | `refs_to_dirty` | Layout | References awaiting invalidation. |
| `TSCE.CalculationEngineArchive#16` | `saved_locale_identifier` | Native | Saved locale identifier. It can coexist with an earlier locale field. |
| `TSCE.CalculationEngineArchive#17` | `begin_tracking_names_legacy_nrm` | Layout | Beginning of a legacy name-tracking interval. |
| `TSCE.CalculationEngineArchive#18` | `end_tracking_names_legacy_nrm` | Layout | End of that interval. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.DependencyTrackerArchive#1` | `formula_owner_info` | Native | Inline owner descriptions in an earlier representation. |
| `TSCE.DependencyTrackerArchive#2` | `dirty_leaf` | Layout | Pending dirty cells represented with external table UUIDs. |
| `TSCE.DependencyTrackerArchive#3` | `owner_id_map` | Native | Translation between internal numbers and owner UUIDs. |
| `TSCE.DependencyTrackerArchive#4` | `internal_dirty_leaf` | Layout | Pending dirty cells using internal owner numbers. |
| `TSCE.DependencyTrackerArchive#5` | `number_of_formulas` | Native | Number of formulas known to the engine across owner families. |
| `TSCE.DependencyTrackerArchive#6` | `formula_owner_dependencies` | Native | References to the separate dependency owners, type 4008. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.OwnerIDMapArchive#1` | `map_entry` | Native | Repeated pairs of identifiers. |
| `TSCE.OwnerIDMapArchive#2` | `unregistered_internal_owner_id` | Native | Unregistered internal owner numbers. After deleting a duplicated Keynote slide with a table, an ID can move here while other entries retain their numbers. Exclude these numbers from active lookups. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.OwnerIDMapArchive.OwnerIDMapArchiveEntry#1` | `internal_owner_id` | Native | Number used inside engine edges. |
| `TSCE.OwnerIDMapArchive.OwnerIDMapArchiveEntry#2` | `owner_id` | Native | Persistent owner identity. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.FormulaOwnerDependenciesArchive#1` | `formula_owner_uid` | Native | Persistent identity of this owner as two 64-bit UUID halves. |
| `TSCE.FormulaOwnerDependenciesArchive#2` | `internal_formula_owner_id` | Native | Internal owner number. |
| `TSCE.FormulaOwnerDependenciesArchive#3` | `owner_kind` | Native | Role of this calculation owner. For example, 1 is a table grid, 2 a chart, 5 a merge owner and 200 the header name manager. Field 2 holds the separate internal number used by edges. |
| `TSCE.FormulaOwnerDependenciesArchive#4` | `cell_dependencies` | Native | Inline cell dependencies. A formula with no precedents may have an empty edge message. |
| `TSCE.FormulaOwnerDependenciesArchive#5` | `range_dependencies` | Native | Inline range dependencies. |
| `TSCE.FormulaOwnerDependenciesArchive#6` | `volatile_dependencies` | Native | Dependencies on volatile calculations. |
| `TSCE.FormulaOwnerDependenciesArchive#7` | `spanning_column_dependencies` | Native | Spanning references on the column axis. Table extents can be present even with no active reference. |
| `TSCE.FormulaOwnerDependenciesArchive#8` | `spanning_row_dependencies` | Native | Spanning references on the row axis. |
| `TSCE.FormulaOwnerDependenciesArchive#9` | `whole_owner_dependencies` | Native | Whole-owner dependencies. |
| `TSCE.FormulaOwnerDependenciesArchive#10` | `cell_errors` | Native | Simple and enhanced error entries, which can occur alongside a cell with no error list key. |
| `TSCE.FormulaOwnerDependenciesArchive#11` | `formula_owner` | Native | Reference to the formula-owning object, for example a table drawable (6000) or chart (5021). |
| `TSCE.FormulaOwnerDependenciesArchive#12` | `base_owner_uid` | Native | Identity from which a derived owner takes its UUID. The low half of the derived identity is the low half of the base plus the kind in the examples below. The base can be absent from the owner map. |
| `TSCE.FormulaOwnerDependenciesArchive#13` | `tiled_cell_dependencies` | Native | Links to tiled cell dependencies, alongside field 4. |
| `TSCE.FormulaOwnerDependenciesArchive#14` | `uuid_references` | Native | References to other table UUIDs and stable coordinates. |
| `TSCE.FormulaOwnerDependenciesArchive#15` | `tiled_range_dependencies` | Native | Range precedent tile links. |
| `TSCE.FormulaOwnerDependenciesArchive#16` | `spill_range_sizes` | Native | Stored spill extents for array results. |

### Join a table to its calculation owners

Start at the document's embedded `TSA.DocumentArchive`. Its field 4
links the calculation engine (4000). In the engine's field 2, read the
tracker's owner map (3) and its dependency object references (6).

1. Convert the table and owner identities to the same [UUID byte
   order](package.md). A textual table ID, four unsigned 32-bit words
   and two unsigned 64-bit halves can encode the same 16 bytes.
2. In the owner map, match the **whole** UUID and recover the internal
   number. Keep unregistered numbers separate. Zero can be a live number.
3. Follow the tracker's references to type 4008. Both the UUID in field
   1 and the number in field 2 must agree. Ignore unrelated objects that
   happen to share the same number in another package.
4. For the ordinary grid, the drawable in field 11 leads back to the
   model through `TST.TableInfoArchive#2`. A dependent owner uses
   field 12 to name the grid UUID. A [pivot data model](pivot.md)
   can instead have the view as its base, with the view's drawable
   linking to the data model at tag 15.

For example, `test-data/iwork/numbers/volatile-highlight-native.numbers`
has these identities on model 904538. The path starts at
`TST.TableModelArchive`. The role comes from the path. The two numeric
columns are local to the example.

| Role | Tag path | Representation | Internal number | Dependency object |
| --- | --- | --- | --- | --- |
| Grid | 1 | UUID string | 6 | 904993 |
| Conditional styles | 39 | Four words | 9 | 904990 |
| Merges | 47 → 1 | Four words | 11 | 904988 |
| Hidden states | 70 → 1 | Two halves | 7 | 904992 |
| Pencil annotations | 82 → 1 | Four words | 10 | 904989 |
| `haunted_owner` | 84 → 1 | Two halves | 14 | 904985 |
| Spill | 93 → 1 | Two halves | 21 | 905259 |

```sh
python3 -m tools.iwork owners test-data/iwork/numbers/volatile-highlight-native.numbers --model 904538
python3 -m tools.iwork owners test-data/iwork/pages/floating-table.pages --json
python3 -m tools.iwork owners test-data/iwork/keynote/slide-table-read-native.key
```

`owners` lists these paths when present in a modern table. It reports
unmapped UUIDs and conflicting entries without guessing the owner from
its position. Other owners, including chart and category owners, can
share the same engine. For older inline owners, read
`TSCE.DependencyTrackerArchive#1` directly.

### Owner kinds and base identities

Use `owners --engine` to list owner numbers independently of any one
model. Check the role against the UUID in the corresponding object.
The examples below use `chart-data-native.numbers` and
`pivot-all-summary-functions-native.numbers` in `test-data/iwork/numbers`.
The number in the second column is local to the indicated document.

| Kind | Internal number | Role | Where the same UUID appears |
| --- | --- | --- | --- |
| 1 | Chart file, 6 | Ordinary grid | `TST.TableModelArchive#1` |
| 2 | Chart file, 22 | Chart | `TN.ChartMediatorArchive#2` |
| 3 | Chart file, 9 | Conditional styles | `TST.TableModelArchive#39` |
| 4 | Chart file, 7 | Hidden rows | Row extent at model path 70 → 2 → 3 → 1. Also the hidden-state owner at 70 → 1 in this file. |
| 5 | Chart file, 11 | Merges | `TST.MergeOwnerArchive#1` under model field 47 |
| 6 | Chart file, 12 | Sort-rule references | Model path 45 → 1 links to `TSCE.TrackedReferenceStoreArchive#1` |
| 7 | Chart file, 20 | Named references | `TST.HeaderNameMgrArchive#2` and the store linked from `TSCE.NamedReferenceManagerArchive#1` |
| 8 | Chart file, 13 | Grouping | `TST.TableInfoArchive#7` and `TST.GroupByArchive#1` |
| 9 | Chart file, 16 | Summary aggregates | `TST.SummaryModelArchive#4` |
| 10 | Chart file, 10 | Pencil annotations | `TST.PencilAnnotationOwnerArchive#1` under model field 82 |
| 11 | Chart file, 8 | Hidden columns | Column extent at model path 70 → 2 → 2 → 1 |
| 12 | Chart file, 21 | Spill | `TSCE.SpillOwnerArchive#1` under model field 93 |
| 17 | Pivot file, 47 | Pivot | `TST.PivotOwnerArchive#2` |
| 35 | Chart file, 14 | `haunted_owner` | `TSCE.HauntedOwnerArchive#1` under model field 84 |
| 100 | Pivot file, 27 | Pivot data grid | `TST.TableModelArchive#1` on the data model selected by table info field 15 |
| 200 | Chart file, 15 | Header names | `TST.HeaderNameMgrArchive#1` |
| 205, 206 | Pivot file, 102 and 103 | Pivot groupings | `TST.GroupByArchive#1` in each grouping. Field 14 carries the corresponding kind. |

Treat these as observed associations. For a grouping, read the saved
[owner index](pivot.md#group-trees-and-formulas) even when its value is
unfamiliar. The kind alone cannot identify a table or a specific owner.

Check the tracker links independently. For example, in
`chart-data-edited-native.numbers` the sort-rule store on model 113 is
object 272, whose UUID differs from the kind 6 dependency UUID. The
header manager in object 243 has an all-zero named-reference UUID even
though the engine has a kind 7 owner. A link to a tracked-reference
store and an entry in the owner map each have their own identity.

When a base is present, split its UUID bytes into two little-endian
64-bit words. In these files, adding field 3 to the **first** word
and keeping the second yields the UUID in field 1. For example, grid
`68b384c7-9e7f-4b90-a1f5-067b81524a6a` has merge owner
`6db384c7-9e7f-4b90-a1f5-067b81524a6a`. The first byte increases by
five. The pivot grouping with kind 205 uses the pivot data grid as its
base, so the addition carries into the second byte. The header name
manager uses the base pair (466, 0) and has pair (666, 0). Its base
does not require a separate row in the owner map.

Use this arithmetic as a consistency check. The inspector reports
`different` on disagreement and `overflow` if addition would exceed
64 bits. Carry into the other word is unverified. Always use the saved
UUID and map for lookups.

```sh
python3 -m tools.iwork owners test-data/iwork/numbers/chart-data-native.numbers --engine
python3 -m tools.iwork owners test-data/iwork/numbers/pivot-all-summary-functions-native.numbers --engine --json
```

### Follow the owner back to a drawable

In `chart-data-native.numbers`, the following two type 4008 messages
are in `Index/CalculationEngine.iwa`. Each field 11 contains a
`TSP.Reference`. Its identifier selects the drawable. The owner number
in field 2 instead selects a calculation address space.

| Object | Field 2 | Field 3 | Field 11 offset | Field 11 bytes | Drawable |
| --- | --- | --- | --- | --- | --- |
| 904993 | 6 | 1 | 2601 | `5a 04 08 88 9c 37` | Table 904712, type 6000 |
| 905663 | 22 | 2 | 3867 | `5a 04 08 b8 a3 37` | Chart 905656, type 5021 |

The offsets count bytes in the decompressed member. The second example
starts with `5a` (field 11, wire type 2) and `04` (four bytes). Inside,
`08` selects field 1 of the reference and `b8 a3 37` is the varint for
905656. Both drawable references are weak in this file. The object
references in `TSP.MessageInfo#5` list the dependency tiles and omit
the drawables. Follow the payload even when the header omits the link.

```sh
python3 -m tools.iwork decode TSCE.FormulaOwnerDependenciesArchive '10 16 18 02 5a 04 08 b8 a3 37'
```

This short message combines fields 2, 3 and 11. The intervening fields
in the original hold dependencies. The chart's C1 reads the table's A2,
so an edit can require updating both the grid and the chart cache.

## Edges and saved results

A cell record names the **formula host** and lists **precedents**.
For example, an IF formula in B13 that reads B6 has column 1 and
row 12. Its edge lists contain row 5 and column 1. The formula node's
relative row is −7. These are three representations of one relationship.
To refresh formulas after writing B6, traverse this relation in reverse.

A Numbers 14.4 grid with four formula cells stores all four cell records
both inline and in a type 4009 tile. The rows for a date constructor
with literal arguments and for `1/0` have an empty field 6. The two
copies of the IF record describe the same dependency. Check consistency
before treating them as a single edge. This is a calculation tile,
independent of the version 5 cell-value tile.

### Trace a saved precedent

```sh
python3 -m tools.iwork dependencies test-data/iwork/numbers/text-formula-with-number.numbers --owner 6 --host H2
python3 -m tools.iwork dependencies test-data/iwork/numbers/pivot-all-summary-functions-native.numbers --owner 48 --host AB3 --json
```

The first example has two empty cell records for H2 and two range
records reading B2:B6 on owner 6. The inline range stores inclusive
bounds (1, 1) through (1, 5) in column, row order. The tile stores
the origin (1, 1) and a height of 5. Width defaults to 1.
The second example has a tile record for owner 48 at AB3 that reads
owner 103 at J1. These are engine coordinates. They need not
correspond to visible worksheet addresses.

The command follows the document's tracker and its type 4008 owner
records. Each line identifies a physical record. Offsets are in the
decompressed member and include the field key and length prefix.
An owner number before `!` selects the grid or other coordinate space
of an input. Text shows up to 32 inputs per record. JSON includes all
of them and preserves repetitions. Rectangles stay compact.

Compare the cell and range records separately for each host.
`match` means the two representations have equal input records,
including multiplicity, cycle flags, calculated-precedent flags and
dirty counts. `conflict` means both representations exist but
disagree. `inline only` and `tile only` identify single representations.
The inspector does not infer missing inputs from expressions, resolve
spans or volatile triggers as ordinary edges, or evaluate formulas.
An empty cell record alone cannot establish that the formula is constant.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CellDependenciesExpandedArchive#1` | `cell_record` | Native | Repeated records with explicit host coordinates. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CellDependenciesTiledArchive#1` | `cell_record_tiles` | Native | References to type 4009 calculation tiles. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CellRecordTileArchive#1` | `internal_owner_id` | Native | Internal owner number, comparable to field 2 on the enclosing dependency owner. |
| `TSCE.CellRecordTileArchive#2` | `tile_column_begin` | Native | First column of the calculation tile. |
| `TSCE.CellRecordTileArchive#3` | `tile_row_begin` | Native | First row of the calculation tile. |
| `TSCE.CellRecordTileArchive#4` | `cell_records` | Native | Cell dependency records. Compare their coordinates with the inline representation. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CellRecordExpandedArchive#1` | `column` | Native | Formula host column. |
| `TSCE.CellRecordExpandedArchive#2` | `row` | Native | Formula host row. |
| `TSCE.CellRecordExpandedArchive#3` | `dirty_self_plus_precedents_count` | Layout | Dirty count including the cell and its precedents. |
| `TSCE.CellRecordExpandedArchive#4` | `is_in_a_cycle` | Layout | Cycle membership flag. |
| `TSCE.CellRecordExpandedArchive#5` | `has_calculated_precedents` | Native | Calculated-precedent flag. Set on the host cells for `OFFSET`, `INDIRECT` and `REFERENCE.NAME` in the volatile function example. A direct reference can omit it. |
| `TSCE.CellRecordExpandedArchive#6` | `expanded_edges` | Native | Incoming references for the expression. The message can be present but empty. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ExpandedEdgesArchive#1` | `edge_without_owner_rows` | Native | Same-owner input rows, paired by index with field 2. |
| `TSCE.ExpandedEdgesArchive#2` | `edge_without_owner_columns` | Native | Same-owner input columns. |
| `TSCE.ExpandedEdgesArchive#3` | `edge_with_owner_rows` | Native | Rows for inputs with explicit owners. |
| `TSCE.ExpandedEdgesArchive#4` | `edge_with_owner_columns` | Native | Columns paired with field 3. |
| `TSCE.ExpandedEdgesArchive#5` | `internal_owner_id_for_edge` | Native | Internal owner number for each field 3 and field 4 pair. |

Reject a partial tuple. In the first group the row and column sequences
must have equal lengths. In the second group all three sequences must have
equal lengths. Pair by occurrence number **within a field**. A protobuf
writer can interleave fields or group them by tag.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.RangeDependenciesArchive#2` | `back_dependency` | Native | References from formula coordinates to ranges. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.RangeBackDependencyArchive#1` | `cell_coord_row` | Native | Row of the source cell. |
| `TSCE.RangeBackDependencyArchive#2` | `cell_coord_column` | Native | Column of the source cell. |
| `TSCE.RangeBackDependencyArchive#3` | `range_reference` | Layout | Range reference with an external identity. |
| `TSCE.RangeBackDependencyArchive#4` | `internal_range_reference` | Native | Range reference using an internal owner number. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.RangeDependenciesTiledArchive#1` | `range_precedents_tile` | Native | Links to type 4010 range tiles. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.RangePrecedentsTileArchive#1` | `to_owner_id` | Native | Internal number of the owner containing the target rectangles. |
| `TSCE.RangePrecedentsTileArchive#2` | `from_to_range` | Native | Formula-host and precedent-rectangle pairs. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.RangePrecedentsTileArchive.FromToRangeArchive#1` | `from_coord` | Native | Formula-host coordinate in the source owner. |
| `TSCE.RangePrecedentsTileArchive.FromToRangeArchive#2` | `refers_to_rect` | Native | Input rectangle in the target owner. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CellCoordinateArchive#1` | `packedData` | Layout | Compact coordinate word in the earlier layout. |
| `TSCE.CellCoordinateArchive#2` | `column` | Native | Zero-based column. A column and a row use separate tags here. |
| `TSCE.CellCoordinateArchive#3` | `row` | Native | Zero-based row. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CellRectArchive#1` | `origin` | Native | Top-left coordinate. |
| `TSCE.CellRectArchive#2` | `size` | Native | Rectangle dimensions, expressed as counts. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ColumnRowSize#1` | `num_columns` | Native | Number of columns. |
| `TSCE.ColumnRowSize#2` | `num_rows` | Native | Number of rows. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.RangeCoordinateArchive#1` | `top_left_column` | Native | First column included. |
| `TSCE.RangeCoordinateArchive#2` | `top_left_row` | Native | First row included. |
| `TSCE.RangeCoordinateArchive#3` | `bottom_right_column` | Native | Last column included. |
| `TSCE.RangeCoordinateArchive#4` | `bottom_right_row` | Native | Last row included. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.SpanningDependenciesExpandedArchive#1` | `coord_refers_to_spans` | Native | References spanning an axis, indexed by host and table context. |
| `TSCE.SpanningDependenciesExpandedArchive#2` | `total_range_for_table` | Native | Entire table including header and footer regions. |
| `TSCE.SpanningDependenciesExpandedArchive#3` | `body_range_for_table` | Native | Body bounds excluding headers and footers. |

### Volatile formula sets

Follow the [calculation owner](#join-a-table-to-its-calculation-owners)
to field 6 of its type 4008 record. This message indexes dependencies
by trigger. The numbers inside a coordinate set are local to an owner.
Keep ordinary links between cells separate from these triggers.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.VolatileDependenciesExpandedArchive#1` | `volatile_time_cells` | Native | Cells sensitive to time. The set can include conditional highlighting on dates even without a formula in the packed cell. |
| `TSCE.VolatileDependenciesExpandedArchive#2` | `volatile_random_cells` | Native | Random-value dependencies including `RAND` and `RANDBETWEEN`. |
| `TSCE.VolatileDependenciesExpandedArchive#3` | `volatile_locale_cells` | Native | Locale dependencies. Examples include `DAYNAME`, `MONTHNAME` and `DOLLAR`. |
| `TSCE.VolatileDependenciesExpandedArchive#4` | `volatile_sheet_table_name_cells` | Native | Name-sensitive cells. Even `INDIRECT("C2")` can appear here without an explicit table name. |
| `TSCE.VolatileDependenciesExpandedArchive#5` | `volatile_remote_data_cells` | Native | Set of cells depending on remote data. A present zero-length submessage encodes an empty set. |
| `TSCE.VolatileDependenciesExpandedArchive#7` | `volatile_geometry_cell_refs` | Native | Geometry dependencies grouped by internal owner ID. Examples include `ROWS`, `COLUMNS` and `OFFSET`. |

Tags 1 through 5 each store a `TSCE.CellCoordSetArchive`. Its repeated
field 1 groups a column number (1) with a row set (2). Each row entry
has a zero-based first index and an optional **inclusive** last index.
Tag 7 instead wraps each coordinate set in an owner entry. The entry's
field 1 gives the internal owner number and field 2 contains the set.
Resolve the owner before interpreting the coordinates.

Numbers 14.4 writes the following random set for three adjacent formulas
in C2 through C4 and two more in C6 and C8. The first line includes the
outer key and size, then the column entry and row set.

```text
12 14  0a 12  08 02  12 0e
0a 04  08 01  10 03
0a 02  08 05
0a 02  08 07
```

The first interval is 1 through 3. The following two entries are
singletons 5 and 7. A set of time formulas at the same rows in D has
the same row bytes, with outer key `0a` and column `08 03`.

```sh
python3 -m tools.iwork decode TSCE.VolatileDependenciesExpandedArchive '12 14 0a 12 08 02 12 0e 0a 04 08 01 10 03 0a 02 08 05 0a 02 08 07'
```

A reference to a cell containing `RAND()` does not automatically add
the dependent cell to the random set. In
`test-data/iwork/numbers/volatile-functions.numbers`, `DAY(TODAY())`
appears in the time set. `ROW(C2)` and `COLUMN(C2)` appear in the
geometry set, while `ROW()` and `COLUMN()` do not. `REFERENCE.NAME(C2,2)`
returns the sheet and table names but appears only in the geometry set.
Replacing the trigger formulas with scalars left six explicit empty sets, encoded as
`0a 00 12 00 1a 00 22 00 2a 00 3a 00`. A saved set can also belong
to a conditional style.

In `test-data/iwork/numbers/volatile-highlight-native.numbers`, dates in
A2 through A4 share conditional style set 906613. A rule there uses
function 154 (`TODAY`). The cells have date values and conditional style
keys. None needs a formula key of its own. Dependency object 904990
records column 0, row start 1 and inclusive row end 3 in its time set.
An empty neighboring set can be present as a zero-length submessage.

```sh
python3 -m tools.iwork cells test-data/iwork/numbers/volatile-highlight-native.numbers --resolve
python3 -m tools.iwork inspect test-data/iwork/numbers/volatile-highlight-native.numbers --object 906613 --find AST_function_node_index
python3 -m tools.iwork inspect test-data/iwork/numbers/volatile-highlight-native.numbers --object 904990 --find volatile_time_cells
python3 -m tools.iwork owners test-data/iwork/numbers/volatile-highlight-native.numbers --volatile
python3 -m tools.iwork owners test-data/iwork/numbers/volatile-functions.numbers --model 904538 --volatile
python3 -m tools.iwork cells test-data/iwork/numbers/volatile-functions.numbers --cell M14 --resolve
```

Here `9!A2:A4` means A2 through A4 in internal owner 9. The number
before `!` comes from the owner map. The output includes the offset
of each set's field key in the decompressed member. JSON gives the
payload length and total interval count. Each set shows up to 32 intervals.

## Error records

In the B7 example, field 10 on owner 905102 contains these bytes.
The offsets are relative to the payload of field 10.

```text
00  0a 08  0a 04 10 01 18 06  10 01
0a  12 0a  0a 04 10 01 18 06  12 02 08 05
```

The first line is an 8-byte simple error record following a two-byte key
and length. Its coordinate has column 1 and row 6. Field 2 is the value
1, meaning ERROR. The second line has the same coordinate and a nested
two-byte error object whose field 1 is 5. This combination accompanies
division by zero. The version 5 record has kind 8 and a formula key
without a separate error key. An implementation that inspects only
the error list in the table data store misses the detail here.

Match by coordinates. There can also be enhanced records carrying
warnings or a link to an originating cell without a simple partner.
Keep their contents intact. A scalar edit can leave an unrelated
error unchanged if both the engine entries and the error cell remain
consistent. Recalculating an affected formula can require updating
several representations, including interned strings. Leaving a stale
value in an unevaluated formula can show the wrong result on reopen.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CellErrorsArchive#1` | `errors` | Native | Basic cell positions and error classes. |
| `TSCE.CellErrorsArchive#2` | `enhanced_errors` | Native | Detailed errors, indirect causes and warnings. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CellErrorsArchive.ErrorForCell#1` | `coordinate` | Native | Coordinate of the failing formula. |
| `TSCE.CellErrorsArchive.ErrorForCell#2` | `error_flavor` | Native | Coarse class. Zero is none, 1 generic error, 2 reference error, 3 circular reference and 4 unsupported function. |
| `TSCE.CellErrorsArchive.ErrorForCell#3` | `err_due_to_cell` | Native | Other cell that caused the error. For propagated errors, its internal owner and coordinate also appear in the enhanced entry. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CellErrorsArchive.EnhancedErrorForCell#1` | `coordinate` | Native | Affected cell coordinate. |
| `TSCE.CellErrorsArchive.EnhancedErrorForCell#2` | `error` | Native | Detailed error payload. |
| `TSCE.CellErrorsArchive.EnhancedErrorForCell#3` | `err_due_to_cell` | Native | Link to the causal cell when the error originates elsewhere. |
| `TSCE.CellErrorsArchive.EnhancedErrorForCell#4` | `sorted_warnings` | Native | Ordered warning details for this cell. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ErrorArchive#1` | `error_type_code` | Native | Specific error type. The plain division-by-zero example carries code 5. |
| `TSCE.ErrorArchive#2` | `error_info_dictionary` | Native | Supplemental key and value entries. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ErrorArchive.ErrorDictionaryEntry#1` | `error_key` | Native | Key selecting additional context for the error, such as the function name. |
| `TSCE.ErrorArchive.ErrorDictionaryEntry#2` | `value_for_key_string` | Native | Text value such as the function name or a referenced range. |
| `TSCE.ErrorArchive.ErrorDictionaryEntry#3` | `value_for_key_number` | Native | Numeric value such as a permitted lower bound. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.InternalCellReferenceArchive#1` | `coordinate` | Native | Coordinate of the referenced cell. |
| `TSCE.InternalCellReferenceArchive#2` | `owner_id` | Native | Internal owner number in the engine map. |

## Reference tracking

The named-reference manager (4003) can lead to a tracked-reference store
(4004). Its repeated field 3 contains **tracked references**. Each has
an AST array at tag 1 and a formula ID at tag 2. There is no enclosing
`TSCE.FormulaArchive` on this route. In particular, tracing the
reference expression uses `3 → 1 → 1` to reach a node within the
store. This differs from reading inline owner descriptions in the
dependency tracker.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.NamedReferenceManagerArchive#1` | `reference_tracker` | Native | Tracker object link, type 4004. |
| `TSCE.NamedReferenceManagerArchive#2` | `names_by_tracked_reference_by_table` | Layout | Per-table collections mapping names to tracked references. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.TrackedReferenceStoreArchive#1` | `uuid` | Native | Persistent identity of the reference store. |
| `TSCE.TrackedReferenceStoreArchive#2` | `tracked_reference` | Layout | Earlier representation with links to separate objects. |
| `TSCE.TrackedReferenceStoreArchive#3` | `contained_tracked_reference` | Native | Embedded reference expressions and their identifiers. |
| `TSCE.TrackedReferenceStoreArchive#4` | `contained_expanded_tracked_reference` | Layout | Embedded references carrying explicit formula positions. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.TrackedReferenceArchive#1` | `ast` | Native | Node array for the tracked reference. |
| `TSCE.TrackedReferenceArchive#2` | `formula_id` | Native | Formula identifier within this store. Zero occurs and must be retained. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ExpandedTrackedReferenceArchive#1` | `ast` | Layout | Reference node array. |
| `TSCE.ExpandedTrackedReferenceArchive#2` | `formula_column` | Layout | Formula column. |
| `TSCE.ExpandedTrackedReferenceArchive#3` | `formula_row` | Layout | Formula row. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.NamesByTrackedReferenceArchive#1` | `table_id` | Layout | Identity of the table that supplies the name scope. |
| `TSCE.NamesByTrackedReferenceArchive#2` | `name_tracked_reference_pair` | Layout | Pairs of names and tracked references. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.NameTrackedReferencePair#1` | `name` | Layout | Reference name. |
| `TSCE.NameTrackedReferencePair#2` | `tracked_reference` | Layout | Direct link to a tracked reference. |
| `TSCE.NameTrackedReferencePair#3` | `tracked_reference_id` | Layout | Numeric identifier in the reference store. |

## Inline dependency records

There are two places to look for owner data. A tracker can embed owners
at tag 1 and can point to external owners at tag 6. Follow the enclosing
field's type. The compact records below belong to tag 1. The expanded
records above can also refer to separate dependency tiles. A table's
own cell tile uses an independent numbering system.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.FormulaOwnerInfoArchive#1` | `formula_owner_id` | Native | Identity in the four-word CFUUID representation. |
| `TSCE.FormulaOwnerInfoArchive#2` | `cell_dependencies` | Native | Cell dependencies embedded directly in the owner. |
| `TSCE.FormulaOwnerInfoArchive#3` | `range_dependencies` | Native | Range dependencies embedded directly in the owner. |
| `TSCE.FormulaOwnerInfoArchive#4` | `volatile_dependencies` | Native | Volatile inputs, evaluated even without an ordinary cell edit. |
| `TSCE.FormulaOwnerInfoArchive#5` | `spanning_column_dependencies` | Native | Dependencies spanning columns. |
| `TSCE.FormulaOwnerInfoArchive#6` | `spanning_row_dependencies` | Native | Dependencies spanning rows. |
| `TSCE.FormulaOwnerInfoArchive#7` | `formula_owner` | Layout | Optional reference to the object that hosts the formulas. |
| `TSCE.FormulaOwnerInfoArchive#8` | `whole_owner_dependencies` | Native | Whole-owner dependency container. It can be empty. |
| `TSCE.FormulaOwnerInfoArchive#9` | `cell_errors` | Native | Per-coordinate error and warning container. It can be present with no entries. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CellDependenciesArchive#1` | `cell_record` | Native | One cell record per represented coordinate within this owner. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CellRecordArchive#1` | `column` | Native | Zero-based column within the owner. |
| `TSCE.CellRecordArchive#2` | `row` | Native | Zero-based row within the owner. |
| `TSCE.CellRecordArchive#3` | `dirty_self_plus_precedents_count` | Layout | Outstanding dirty count including the cell and its precedents. |
| `TSCE.CellRecordArchive#4` | `is_in_a_cycle` | Layout | Flag identifying a cell in a calculation cycle. |
| `TSCE.CellRecordArchive#5` | `edge` | Layout | Individual edges with explicit coordinates, direction and optional owner. |
| `TSCE.CellRecordArchive#6` | `contains_a_formula` | Native | Formula-present bit. A false flag is distinct from the absence of a dependency record. |
| `TSCE.CellRecordArchive#7` | `has_calculated_precedents` | Layout | Earlier calculated-precedent flag. Establish cache freshness separately. |
| `TSCE.CellRecordArchive#8` | `calculate_precedents_on_next_recalc` | Layout | Request to calculate precedents on the next recalculation. |
| `TSCE.CellRecordArchive#9` | `edges` | Native | Compact edge container. |
| `TSCE.CellRecordArchive#10` | `translate_for_excel_import_on_next_recalc` | Layout | Deferred translation for an imported Excel formula. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.EdgeArchive#1` | `column` | Layout | Edge column. |
| `TSCE.EdgeArchive#2` | `row` | Layout | Edge row. |
| `TSCE.EdgeArchive#3` | `is_precedent` | Layout | True for an input to the cell in the enclosing record. |
| `TSCE.EdgeArchive#4` | `owner_id` | Layout | Identity of the other owner if the edge crosses an owner boundary. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.EdgesArchive#9` | `packed_edge_without_owner` | Native | Repeated unsigned edge words with no explicit owner. The bit partition is unresolved. |
| `TSCE.EdgesArchive#10` | `packed_edge_with_owner` | Layout | Edge words paired with separate owner identities. |
| `TSCE.EdgesArchive#11` | `owner_id_for_edge` | Layout | Owners represented as four-word CFUUID values. |
| `TSCE.EdgesArchive#12` | `internal_owner_id_for_edge` | Layout | Owners represented as engine-local numbers. |

For example, an inline owner in `basic.key` has a record at column 0,
row 1 with the formula flag set. Its nested field 9 contains one field
9 with the unsigned value `0x01000000`. The protobuf bytes of that
inner field are `48 80 80 80 08`. An edge word like this cannot safely
be interpreted as a physical cell address using the cell-tile rules.

## Spans and sets of references

A reference can name a single area, a whole axis or a sparse set.
Preserve the owner of each group even when the same coordinates
occur under several owners. An extent on the row axis has a different
meaning from the same numbers on the column axis.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.InternalRangeReferenceArchive#1` | `owner_id` | Native | Engine-local owner number of the referenced range. |
| `TSCE.InternalRangeReferenceArchive#2` | `range` | Native | Range coordinates in that owner's coordinate system. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.SpanningDependenciesArchive#4` | `total_range_for_deleted_table` | Native | Outer range for a deleted table. Both corners can hold the extreme coordinate pair shown below. |
| `TSCE.SpanningDependenciesArchive#5` | `body_range_for_deleted_table` | Native | Body range for a deleted table. The same extreme coordinate pair occurs here. |

These two ranges can both contain the same four extreme coordinates.
For example, the earlier spanning records in the calculation engine of
`test-data/iwork/keynote/media-audio-comment-duplicate-native.key` use
`08 ff ff 01 10 ff ff ff ff 07 18 ff ff 01 20 ff ff ff ff 07`.
The two corners both decode to column 32767, row 2147483647.
Treat this pair as a possible sentinel. It gives no evidence that a live
table extends to those coordinates.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.SpanningDependenciesExpandedArchive.CellCoordRefersToExtents#1` | `coordinate` | Native | Coordinate of the referring cell. |
| `TSCE.SpanningDependenciesExpandedArchive.CellCoordRefersToExtents#2` | `ranges_by_table_context` | Native | Grouped spans for each referenced owner and header policy. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.SpanningDependenciesExpandedArchive.ExtentRangeWithTableWithContext#1` | `owner_id` | Native | Internal owner number of the table that supplies the extent. |
| `TSCE.SpanningDependenciesExpandedArchive.ExtentRangeWithTableWithContext#2` | `range_context` | Native | Range policy. The default is 0. Code 1 includes headers. |
| `TSCE.SpanningDependenciesExpandedArchive.ExtentRangeWithTableWithContext#3` | `ranges` | Native | List of intervals along the axis selected by the enclosing dependency field. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.SpanningDependenciesExpandedArchive.ExtentRange#1` | `extent_begin` | Native | First position along the selected axis. A singleton can omit the end. |
| `TSCE.SpanningDependenciesExpandedArchive.ExtentRange#2` | `extent_end` | Native | Last position when the interval has an explicit end. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.WholeOwnerDependenciesExpandedArchive#1` | `dependent_cells` | Native | Cells dependent on the owner as a whole, grouped by their own internal owner numbers. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.InternalCellRefSetArchive#1` | `owner_entries` | Native | Repeated groups of coordinates sharing one internal owner. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.InternalCellRefSetArchive.OwnerEntry#1` | `owner_id` | Native | Internal owner number. Resolve it in the owner map for this engine. |
| `TSCE.InternalCellRefSetArchive.OwnerEntry#2` | `coord_set` | Native | Sparse coordinates within that owner. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CellCoordSetArchive#1` | `column_entries` | Native | Column groups. Each group can describe many cells. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.CellCoordSetArchive.ColumnEntry#1` | `column` | Native | Column index in the owner's address space. |
| `TSCE.CellCoordSetArchive.ColumnEntry#2` | `row_set` | Native | Set of row indices within this column, encoded in index intervals. |

The row encoding is the [index set](pivot.md) used for pivot membership
as well. Expand only within the selected owner's bounds. A chart's
calculation coordinates can refer to its own data cache.

### References by identity

A reference set can instead store both axes as UUIDs. For example, uses
of a header name can track the same identities through a sort. Resolve
axis identities in the [table UID map](tables.md) before looking for
a particular displayed cell.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.UidCellRefSetArchive#1` | `owner_entries` | Native | Reference groups keyed by owner UUID. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.UidCellRefSetArchive.OwnerEntry#1` | `owner_uid` | Native | Persistent owner identity. |
| `TSCE.UidCellRefSetArchive.OwnerEntry#2` | `coord_set` | Native | Coordinates expressed as pairs of axis identities. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.UidCoordSetArchive#1` | `column_entries` | Native | One group per column identity. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.UidCoordSetArchive.ColumnEntry#1` | `column` | Native | Column UUID. |
| `TSCE.UidCoordSetArchive.ColumnEntry#2` | `row_set` | Native | Repeated row UUIDs paired with this column. |

The engine can index references in both directions. In
`chart-caption-native.numbers`, a type 4008 object uses tag 14 to
associate coordinates with a table identity. The engine's tag 7
indexes that identity back to a set of coordinates under internal
owner 22. The UUID appears in both messages, while 22 is local to
the engine. The first column group includes the singleton row 0.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.UuidReferenceMapArchive#1` | `cell_refs_for_uuid` | Native | Reverse index grouped by the referenced identity. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.UuidReferenceMapArchive.CellRefsForUuid#1` | `uuid` | Native | UUID used as the lookup key. |
| `TSCE.UuidReferenceMapArchive.CellRefsForUuid#2` | `cell_ref` | Layout | Individual referring cells with internal owner numbers. |
| `TSCE.UuidReferenceMapArchive.CellRefsForUuid#3` | `cell_refs` | Native | Referring cells grouped by owner, then column and row set. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.UuidReferencesArchive#1` | `table_refs` | Native | References grouped by table owner. |
| `TSCE.UuidReferencesArchive#2` | `table_uuid_refs` | Native | References grouped first by table owner and then by a second UUID. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.UuidReferencesArchive.TableRef#1` | `owner_uuid` | Native | UUID of the referenced owner. |
| `TSCE.UuidReferencesArchive.TableRef#2` | `coord_set` | Native | Coordinates associated with this table reference. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.UuidReferencesArchive.TableWithUuidRef#1` | `owner_uuid` | Native | Referenced table's UUID. |
| `TSCE.UuidReferencesArchive.TableWithUuidRef#2` | `uuid_refs` | Native | Groups for individual UUIDs within that owner. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.UuidReferencesArchive.UuidRef#1` | `uuid` | Native | UUID within the enclosing table group. |
| `TSCE.UuidReferencesArchive.UuidRef#2` | `coord_set` | Native | Coordinates associated with that UUID. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.HauntedOwnerArchive#1` | `owner_uid` | Native | Auxiliary owner UUID in table-model tag 84. Its activation rules are unresolved. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.SpillOwnerArchive#1` | `owner_uid` | Native | Auxiliary owner UUID in table-model tag 93 for spilled results. Presence alone does not establish that a formula spills. |

## Error codes and successful results with warnings

The basic and enhanced lists can differ in length and order. Join
entries on **owner, column and row**. A Numbers 14.4 example with
11 failing cells has 11 basic entries and 20 enhanced entries. The
nine extra entries contain warnings alongside successful results.
A nonempty diagnostic list alone cannot distinguish success from an
error.

| Detailed error code | Example expression | Meaning in this example |
| --- | --- | --- |
| 5 | `=1/0` | Division by zero |
| 8 | `="abc"+2` | An argument has the wrong type |
| 13 | `=D12+1` when D12 contains `=1/0` | Upstream error propagated through a reference |
| 22 | `=FIND("z","abc")` and `=SEARCH("z","abc")` | Requested occurrence absent |
| 24 | `=SQRT(-1)`, `=LN(0)` and `=ACOS(2)` | Argument outside the function's domain |
| 29 | `=B14+TIME(1,15,0)` with B14 equal to `TIME(4,30,0)` | Addition of two time values failed |
| 44 | `=VALUE("abc")` | Text could not be converted to a value |
| 62 | `=MODE(2,2,B3)` with empty B3 | Empty argument in this calculation |

Treat the examples as observations. They do not establish the full
set of conditions for each code. The error dictionary can refine
the interpretation. For `SQRT(-1)`, `TSCEFunctionNameKey` carries
`SQRT`, `TSCEArgument1Key` is 1, `TSCELowerBoundKey` is 0 and
`TSCELowerBoundInclusiveKey` is 1. Match on the key string.
The order of entries can vary.

### Propagation

Suppose D12 contains `=1/0`, D13 contains `=D12+1` and D14 contains
`=D12*2`. All three physical cells have kind 8 with a formula key and
no cached scalar. In a table with internal owner 6 the engine records
the following coordinates.

| Cell | (Column, row) | Basic flavor | Enhanced code | Cause (owner, column, row) |
| --- | --- | --- | --- | --- |
| D12 | (3, 11) | 1 | 5 | Absent |
| D13 | (3, 12) | 2 | 13 | (6, 3, 11) |
| D14 | (3, 13) | 2 | 13 | (6, 3, 11) |

Both representations of each propagated error point to D12. The
error dictionary also gives `kTSCECellRectKey` as `D12:D12`
and `kTSCECellRangeOwnerUIDKey` as the table UUID. An
`IFERROR(D12,"caught")` cell instead has a cached text result
`caught` with no error or warning for its own coordinate.

### Warnings

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.WarningArchive#1` | `warning_type` | Native | Warning code. Code 107 accompanies Boolean coercion in numeric argument positions. |
| `TSCE.WarningArchive#2` | `warning_info_dictionary` | Layout | Supplemental dictionary entries describing the warning. |
| `TSCE.WarningArchive#3` | `range_ref` | Layout | Range associated with this warning when present. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.WarningArchive.WarningDictionaryEntry#1` | `warning_key` | Layout | Dictionary key for the warning context. |
| `TSCE.WarningArchive.WarningDictionaryEntry#2` | `value_for_key_string` | Layout | Text value for that key. |
| `TSCE.WarningArchive.WarningDictionaryEntry#3` | `value_for_key_number` | Layout | Double-precision numeric value for that key. |

| Expression | Cached value | Warning |
| --- | --- | --- |
| `=TRUE+1` | 2 | 107 |
| `="7"+2` | 9 | Absent |
| `=RIGHT("abcdef",TRUE)` | `f` | 107 |
| `=RIGHT("abcdef","3")` | `def` | Absent |
| `=REPLACE("ABCDEF",TRUE,2,"x")` | `xCDEF` | 107 |
| `=REPLACE("ABCDEF",3,TRUE,"x")` | `ABxDEF` | 107 |
| `=SUBSTITUTE("abc",TRUE,"x")` | `abc` | Absent |
| `=TRUE=1` | False | Absent |

The warning-only entries for these cells carry tag 4 without a tag 2
error. Tag 3 can contain an owner number absent from the engine's map
and a row outside the table. Preserve it as an uninterpreted field in
that case. Following it as a formula dependency would introduce a
spurious edge.

For a modern document, `cells --resolve` looks up the shared calculation
engine and its dependency tracker. It follows each type 4008 owner's
tag 11 to the table drawable and that drawable's tag 2 to the model.
The owner UUID must also match the table ID. This excludes other owners
using the same drawable. The JSON `diagnostics` entries give the engine
owner number, object ID, member and byte span. They use the absolute
cell address even when the cell and diagnostics are in different tiles.
A missing entry can also mean this route was unavailable.

## Deleted targets

Deleting a referenced column can preserve the formula at its shifted
host. In a table with columns A through D, a reference from D4 to C4
can become a broken reference in C4 after deleting column C. Interpreting
the old column position as a fresh reference would make the cell refer
to itself.

In this case Numbers 14.4 changes the reference node to kind 46
(`REFERENCE_ERROR_WITH_UIDS`) and displays `#REF!`. Fields 26 and 27
carry 32767 and 2147483647 with both absolute flags false. These are
sentinels. Field 38 preserves the old column UUID and the row UUID.
The deleted column UUID can be absent from the active
[axis map](tables.md) while surviving in this tract and the engine's
UUID reference map. The other nodes, including references to surviving
columns, can still have ordinary coordinates.

To see the retained identities and flags, read the formula list in
the detached object from the table after deletion.

```sh
python3 -m tools.iwork inspect test-data/iwork/numbers/deleted-column-formulas.iwa --app numbers --find AST_tract_list
```

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ASTNodeArrayArchive.ASTUidTractList#1` | `tract` | Native | Ordered tracts for one reference. Each tract has its own set of row and column identities. |
| `TSCE.ASTNodeArrayArchive.ASTUidTractList#2` | `sticky_bits` | Native | Absolute flags for the original endpoints. The node can separately carry field 33. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ASTNodeArrayArchive.ASTUidTract#1` | `columnUids` | Native | Column identities. A deleted column can still occur here. |
| `TSCE.ASTNodeArrayArchive.ASTUidTract#2` | `rowUids` | Native | Row identities paired with the columns of this tract. |
| `TSCE.ASTNodeArrayArchive.ASTUidTract#3` | `is_range_ref` | Native | Distinguishes a range reference from a single cell, even if only one coordinate survives. |
| `TSCE.ASTNodeArrayArchive.ASTUidTract#4` | `purpose` | Native | Role of the identities. Value 0 includes the listed identities. Preserve separate pre-merge, exclusion and active sets. |
| `TSCE.ASTNodeArrayArchive.ASTUidTract#5` | `preserve_rectangular` | Native | Preserve the rectangular extent of the reference as the axes change. Defaults to true. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCE.ASTNodeArrayArchive.ASTUidList#1` | `uid` | Native | Repeated axis UUIDs, each stored as lower and upper halves. |
