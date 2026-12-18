# Property changes

A stored style describes the value in the document. A property change
describes an operation on that style. The two messages have separate
field numbers and can use different wire types. The field catalog links
the operations, undefined flags and corresponding stored fields in both
directions. These links describe the declared layout. Command histories
and application-specific conflict resolution can add further rules.

## Reading a Boolean change

Consider bold text. `TSWP.CharacterStylePropertiesArchive#1` stores
the bold value. The corresponding operation is field 9 of
`TSWPSOS.CharacterStylePropertyChangeSetArchive`, and its undefined
flag is field 10. Field 9 holds a `TSSSOS.SpecBoolArchive`. Open its
field 1 to get `TSSSOS.SpecSetBoolArchive`, with two required Booleans.

| Outer operation | Setter value in field 1 | Setter `unset` in field 2 | Interpretation |
| --- | --- | --- | --- |
| Absent | — | — | No value supplied by this operation. Check the undefined flag separately. |
| Present, no setter | — | — | Empty wrapper. No explicit reset is encoded. |
| Present with setter | false | false | Set bold off. |
| Present with setter | true | false | Set bold on. |
| Present with setter | Either | true | Remove the local setting. An inherited value can become visible. |

For example, the complete bytes `4a 06 0a 04 08 00 10 00` carry
a false value with no reset. Changing the final byte to `01` requests
a reset. The two bytes `50 01` carry only the undefined flag. Preserve
both the presence and the value of that flag. The declarations do not
determine priority when a mask and a setter disagree.

`python3 -m tools.iwork schema 'TSWPSOS.CharacterStylePropertyChangeSetArchive#9'`
shows both related tags. The JSON form names linked fields in `related`.
Values there use the same `message#tag` syntax as the lookup command.

## Composite values and arrays

In `TSDSOS.SpecFillArchive`, fields 1 through 3 can change the solid
color, gradient angle or image fill technique. Field 4 carries a
whole-fill operation. Its inner `fill` is optional and `unset` is
required. Retain the other fill components when changing just the angle.
[Drawing](drawing.md) describes the stored fill.

For list-level arrays, the change-set mask applies to the outer
operation. The nested setter can also have a repeated array, its own
undefined flag and a reset flag. Proto2 cannot distinguish absent and
empty repeated data solely by counting elements. Keep the enclosing
operation and the masks when interpreting that count.

A `super` field embeds a separate change set. For example, the
paragraph style's first field holds character changes. Paragraph
alignment occupies tags 2 and 3 in the combined block and tags 1 and
2 in the paragraph-specific block. Find the operation by its declared
name in the owning message before pairing it with its adjacent mask.

## Mapping changes to stored properties

| Family | Change set | Stored block | Interpretation |
| --- | --- | --- | --- |
| Text | `TSWPSOS.CharacterStylePropertyChangeSetArchive#27` | `TSWP.CharacterStylePropertiesArchive#21` | The operation calls the property `text_shadow`. The stored name is `shadow`. |
| Paragraph | `TSWPSOS.ParagraphStylePropertyChangeSetArchive#50` | `TSWP.ParagraphStylePropertiesArchive#26` | The setter for widow control carries a signed integer. Storage uses a Boolean. |
| Table | `TSTSOS.TableStylePropertyChangeSetArchive#51` | `TST.TableStylePropertiesArchive#36` | Header column separator visibility. The stored name is `hc_separator_visible`. |
| Slide | `KNSOS.MotionBackgroundStylePropertyChangeSetArchive#41` | `KN.MotionBackgroundStylePropertiesArchive#16` | The palette offset setter uses an integer, while the stored value is a double. |
| Chart | `TSCHSOS.ChartSeriesStylePropertyChangeSetArchive#23` | `TSCH.Generated.ChartSeriesStyleArchive#7` | The `bar3d_fill` operation corresponds to the 3D bar series fill. |
| Chart | `TSCHSOS.ChartSeriesNonStylePropertyChangeSetArchive#33` | `TSCH.Generated.ChartSeriesNonStyleArchive#2` | Custom negative error-bar data uses a nested array of doubles. |

For [charts](charts.md), follow the generated block in the `current`
extension. Match within that block. Series names can move `3d` before
the chart family. Several double-valued operations have a stored
single-precision float. Check the numeric domain and encode the target
type separately.

The catalog leaves a stored counterpart unresolved for font size deltas,
classic list text indents, the table cell type operation, and three table
visibility flags for header-row verticals, header-column horizontals and
footer verticals. A similarly named divider is insufficient evidence for
the mapping.

Keep three other forms of state distinct. Static styles can have a
local `*_null` flag. An omitted property can inherit its parent value.
An [archive difference](package.md) can remove a field by explicit path.
Neither a missing operation nor an omitted field in a partial update
implies deletion.

## Resolving a generic chart key

A key such as `tschchartaxismajorgridlineopacity` names a property
shared by several roles. First identify the owner, then the role and
the style or non-style block. Use that block's own field numbers.

For example, field 13 of `TSCH.Generated.ChartAxisGenericPropertyMapArchive`
has two possible concrete targets in `TSCH.Generated.ChartAxisStyleArchive`.
Field 12 there is the category-axis opacity and field 13 is the
value-axis opacity. Both are floats. A copy based on equal field numbers
would choose the value axis for both.

The placement of `3d` matters. In `tschchartinfoarea3dlightingpackage`
the area role selects a 3D lighting property. For series fills, the
3D qualification is part of the role. Retain numeric qualifiers such
as `1_0` and `2_3` in the generic property name.

### Earlier chart number formats

Names that agree in the old and current blocks can have different
field numbers and different types. These legacy fields use
`TSCH.PreUFF.ChartsNumberFormatArchive`. The corresponding current
fields use `TSK.FormatStructArchive`. Reconstruct formatting from the
individual settings before writing a value to the other type.

| Property | Earlier block and tag | Current block and tag |
| --- | --- | --- |
| Axis default | `TSCH.PreUFF.ChartAxisNonStyleArchive#13` | `TSCH.Generated.ChartAxisNonStyleArchive#42` |
| Series default | `TSCH.PreUFF.ChartSeriesNonStyleArchive#10` | `TSCH.Generated.ChartSeriesNonStyleArchive#98` |
| Pie | `TSCH.PreUFF.ChartSeriesNonStyleArchive#52` | `TSCH.Generated.ChartSeriesNonStyleArchive#99` |
| Stacked percentage | `TSCH.PreUFF.ChartSeriesNonStyleArchive#90` | `TSCH.Generated.ChartSeriesNonStyleArchive#25` |

Use the linked fields to navigate the schema. A name match does not
establish identical behavior or a safe edit. Preserve legacy-only settings
such as deprecated family-specific 3D fills.
