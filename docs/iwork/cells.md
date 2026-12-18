# Cell records

Tables in Numbers sheets, Pages documents and Keynote slides share
`TST.Tile` storage. Each level changes the unit of addressing.

1. Resolve `TST.TableModelArchive#4` to its embedded `TST.DataStore`.
2. Read `TST.DataStore#3` and follow the tile references.
3. Find a row by its **tile-local** index.
4. Locate the column in an array of two-byte unsigned offsets.
5. Decode the selected cell record. Resolve list keys in this table's
   data store. A cell key has no package-wide meaning.

## Tile positions

For ordinary row strips, let `S` be the stored tile size and `t` the
entry's tile ID. The zero-based table row is `t × S + tile_row_index`.
A tile ID is the strip number. The adjacent object reference locates
the actual component. ZIP order and object-ID order can both disagree
with strip order.

With `S = 256`, a 520-row table uses strip numbers 0, 1 and 2.
The last strip can have stored row indices 0 and 7 only. They select
display rows 513 and 520. A sparse strip with just those records has
`numrows = 2`. Treating record ordinal 1 as the second row index would
incorrectly place the last value on row 514.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TileStorage#1` | `tiles` | Native | Directory of strip numbers and object links. Sort by strip number to visit in row order. |
| `TST.TileStorage#2` | `tile_size` | Native | Stride in logical rows between strip origins. Native tables commonly store 256. |
| `TST.TileStorage#3` | `should_use_wide_rows` | Native | Storage-wide indication of wide rows. Read the individual row's offset flag for its byte decoding. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TileStorage.Tile#1` | `tileid` | Native | Zero-based strip index in this table. Multiply by tile size for the first logical row. |
| `TST.TileStorage.Tile#2` | `tile` | Native | Object link to a type 6002 tile. The reference number is independent of the strip index. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.Tile#1` | `maxColumn` | Native | Legacy maximum-column slot. Native version 5 tiles can store zero here even with populated columns. |
| `TST.Tile#2` | `maxRow` | Native | Legacy maximum-row slot. It can be zero in a populated version 5 tile. |
| `TST.Tile#3` | `numCells` | Native | Legacy cell count. It can be zero while individual rows have nonzero cell counts. |
| `TST.Tile#4` | `numrows` | Native | Number of represented row records. Gaps in row indices do not add to this number. |
| `TST.Tile#5` | `rowInfos` | Native | Repeated rows with independent sparse offsets. The row index is explicit. |
| `TST.Tile#6` | `storage_version` | Native | Storage version, including 5 for current packed cells. |
| `TST.Tile#7` | `last_saved_in_BNC` | Native | Indicates a save using the newer cell representation. |
| `TST.Tile#8` | `should_use_wide_rows` | Native | Wide-row indication on the tile. A 264-column table can still occupy one tile across its full width. |

## Row offsets

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TST.TileRowInfo#1` | `tile_row_index` | Native | Zero-based row index relative to the tile origin. |
| `TST.TileRowInfo#2` | `cell_count` | Native | Number of populated offset entries. Includes records carrying only formatting. |
| `TST.TileRowInfo#3` | `cell_storage_buffer_pre_bnc` | Native | Compatibility cell buffer. May contain empty legacy records or a marker even when field 6 has values. |
| `TST.TileRowInfo#4` | `cell_offsets_pre_bnc` | Native | Compatibility offsets paired with field 3. |
| `TST.TileRowInfo#5` | `storage_version` | Native | Row storage version. The selected cell's first byte also carries a version. |
| `TST.TileRowInfo#6` | `cell_storage_buffer` | Native | Concatenated packed cell records, with no protobuf keys between them. |
| `TST.TileRowInfo#7` | `cell_offsets` | Native | Little-endian unsigned 16-bit offsets into field 6. Each array position is a column. |
| `TST.TileRowInfo#8` | `has_wide_offsets` | Native | When true, multiply each populated offset word by four to get a byte position. The words themselves are still 16 bits. |

Use the modern pair 6 and 7 when both are present. Otherwise use the
complete compatible pair 3 and 4. Never take offsets from a different
pair than the buffer they index. In a native narrow row the old buffer
can contain 12-byte empty version 4 cells. A wide row can have the same
four bytes `f0 9f a4 a0` in both old fields. Those are placeholders
when the modern pair supplies the stored records.

Each offset word `ffff` is an absent column. Check for the sentinel
before scaling the offset. A cell ends at the next populated offset or
the end of the matching storage buffer. Start positions must increase
and remain within that buffer. Empty columns between two records consume
offset words but no cell bytes. Some narrow arrays have 255 words even
for a two-column table. A wide array may end after its last stored column.

In `test-data/iwork/numbers/wide-text.numbers` each row belongs to
the same 264-column table. The offset vectors in field 7 have different
lengths. Columns after each vector are empty within the declared width.
Count populated words across the entire vector before looking up a
missing cell. A populated word beyond the table width is invalid.

| Row | Field 7 bytes | Offset words | Last stored cell | Field 6 bytes |
| --- | --- | --- | --- | --- |
| 1 | 512 | 256 | IV1 | 48 |
| 2 | 520 | 260 | IZ2 | 120 |
| 3 | 522 | 261 | JA3 | 72 |
| 4 | 528 | 264 | JD4 | 24 |

For example, the words `0000 ffff 0006` in a wide row represent A at byte
0, B absent and C at byte 24. The six bytes on disk are
`00 00 ff ff 06 00`. A record with kind zero and style slots is different
from a missing offset.

## Version 5 header

Integer slots and floating-point payloads here are little-endian.
The following offsets are relative to the **start of one cell**.

| Byte | Width | Interpretation |
| --- | --- | --- |
| 0 | 1 | Storage version, `05`. |
| 1 | 1 | Stored value kind. A formula normally uses the kind of its saved result. |
| 2 | 4 | Retain these header bytes. Their full meaning is unresolved. |
| 6 | 2 | Explicit-format flags, independent of slot presence. |
| 8 | 4 | Presence mask selecting the ordered slots below. |
| 12 | Variable | First present slot. Missing slots take no space. |

| Kind | Interpretation |
| --- | --- |
| 0 | Empty value. The record may still carry formatting, a comment or other state. |
| 2 | Number. Native decimal values, percentages and fractions can share this kind. |
| 3 | Text with a string-list key. Newlines and emoji are in the list entry's UTF-8 string. |
| 5 | Date and time in seconds from the reference date. |
| 6 | Boolean. Native checkbox values use binary64 zero and one. |
| 7 | Duration in seconds. A day and twelve hours occupies the numeric value 129600. |
| 8 | Error. A formula can be present without a separate error-list slot. |
| 9 | Rich text when it carries a rich-text key. Numeric variants also exist. Inspect the presence mask. |
| 10 | Alternate numeric kind, including currency with a decimal and currency format. |

## Presence mask

Read in ascending bit order for version 5. The width is in bytes. With
the exception of the first three slots these are unsigned 32-bit words.
IDs below are local keys in the corresponding list. Some roles are known
from the shared layout even when their exact UI behavior is unresolved.

| Bit | Mask (hex) | Width | Meaning |
| --- | --- | --- | --- |
| 0 | `000001` | 16 | Decimal coefficient, exponent and sign. |
| 1 | `000002` | 8 | Binary64 number, Boolean or duration, according to kind. |
| 2 | `000004` | 8 | Binary64 date seconds from 2001-01-01 00:00:00. |
| 3 | `000008` | 4 | String key, `TST.DataStore#4`. |
| 4 | `000010` | 4 | Rich-text payload key, `TST.DataStore#17`. |
| 5 | `000020` | 4 | Cell style key, `TST.DataStore#5`. |
| 6 | `000040` | 4 | Text style key in the style list. |
| 7 | `000080` | 4 | Conditional style key, `TST.DataStore#18`. |
| 8 | `000100` | 4 | Applied conditional rule slot. |
| 9 | `000200` | 4 | Formula key, `TST.DataStore#6`. The scalar slots can coexist as a cache. |
| 10 | `000400` | 4 | Control specification key, `TST.DataStore#21`. |
| 11 | `000800` | 4 | [Formula error key](#rejected-formulas), `TST.DataStore#12`. |
| 12 | `001000` | 4 | Active format family. |
| 13 | `002000` | 4 | Number format key. |
| 14 | `004000` | 4 | Currency format key. |
| 15 | `008000` | 4 | Date and time format key. |
| 16 | `010000` | 4 | Duration format key. |
| 17 | `020000` | 4 | Text format key. |
| 18 | `040000` | 4 | [Boolean format key](formats.md#boolean-values-and-checkboxes), also used by checkboxes. |
| 19 | `080000` | 4 | Comment key, `TST.DataStore#19`. |
| 20 | `100000` | 4 | [Import warning word](tables.md#conversion-warnings), present on formulas flagged by a transpose. Preserve the value. |

The modern format list is `TST.DataStore#22`. A cell can retain
secondary format IDs, such as a number format alongside a duration.
A value of zero in the explicit flags can coexist with a usable
format ID. Do not infer the display from the kind byte alone.

| Active format family | Explicit flags (hex) | Example |
| --- | --- | --- |
| 1, number | `0001` | `0.375` displayed as `37.5%` through a percentage format. |
| 2, currency | `0802` | A decimal `1234.5` can display as `$1234.50`. |
| 3, date/time | `0008` | `789059045` encodes 2026-01-02 15:04:05 in the table's calendar representation. |
| 4, duration | `0004` | `5400` seconds represents 90 minutes. |
| 5, text | `0080` | A numeric-looking string stays in the string list. |
| 6, Boolean | `0000` | A literal or formula result can carry format type 1 with no control. |
| 6, checkbox | `0020` | A control key and a Boolean value are independent slots. |

These are common shapes. A retained number format can add bit zero to
the explicit flags. Date seconds in a table can represent a local
wall-clock value. Preserve the stored number when moving between time
zones unless the document specifies a conversion.

## Decimal value

For the finite layout used by native Numbers cells, interpret the 16 bytes
as an unsigned little-endian integer `B`. The coefficient is the low 113
bits. The next 14 bits are the biased exponent. Bit 127 is the sign.

```text
coefficient = B & ((1 << 113) - 1)
biased      = (B >> 113) & 0x3fff
value       = (-1)^(B >> 127) × coefficient × 10^(biased - 6176)
```

Use this expression for the ordinary finite form with `biased < 0x3000`
and at most 34 coefficient digits. Retain other encodings as raw bytes.
Rounding to binary64 during decoding can discard precision. The coefficient
and exponent also retain details such as the difference between `84.250`
and `84.25`. A signed zero can display simply as zero.

## Worked record

A 44-byte cell carrying a formula result, a numeric format and a comment
can have this exact layout.

```text
+00  05 02 00 00 00 00 00 00 01 32 08 00
+12  87 00 00 00 00 00 00 00 00 00 00 00 00 00 3e 30
+28  01 00 00 00
+32  01 00 00 00
+36  02 00 00 00
+40  02 00 00 00
```

The mask `0x00083201` selects bits 0, 9, 12, 13 and 19. The decimal
coefficient is 135 and the exponent is −1, giving the saved result 13.5.
Formula key 1 and format family 1 are independent. Format key 2 and
comment key 2 select entries from different lists. Replacing the
formula by its scalar loses the expression. Removing the whole record
also loses the comment.

## Rejected formulas

An error cell can contain the input that Numbers rejected. In
`cross-table-errors.numbers`, G2 occupies 16 bytes at offset 2154 in
the decompressed `Index/Tables/Tile.iwa`.

```text
+00  05 08 00 00 00 00 00 00 00 08 00 00   version 5, error, mask 00000800
+12  01 00 00 00                           formula error key 1
```

1. Bit 11 selects the [error list](tables.md#formula-error-text). In
   table model 904538, `TST.DataStore#12` points to object 904484.
2. Select the type 5 list entry with key 1. Its field 4 points directly
   to object 905386, a `TSWP.StorageArchive` (2001).
3. Concatenate the UTF-8 strings in storage field 3 in wire order.
   The result is `SUM(B2:Other::B2)`. Keep this input as error text.

Bit 9 is clear, so G2 has no formula key. In the adjacent F2, mask
`00003201` selects formula key 3 and the decimal result 102 along with
the display format. An evaluated formula can itself have kind 8. Use
the presence of the formula slot to distinguish that case.

```sh
python3 -m tools.iwork cells test-data/iwork/numbers/cross-table-errors.numbers --cell G2 --resolve --json
```

## Numeric value with a text menu

In `test-data/iwork/numbers/tiled-controls.numbers` the tile stride is
256. Cell C260 has zero-based table coordinates (259, 2), so its strip
is 1 and its row within that strip is 3. The active row buffer holds
these 44 bytes at offset 1756 in the decompressed member
`Index/Tables/Tile-905204.iwa`.

```text
+00  05 02 00 00 00 00 80 00 01 34 02 00   version 5, number, marker 0080, mask 00023401
+12  02 00 00 00 00 00 00 00 00 00 00 00 00 00 40 30   decimal 2
+28  04 00 00 00                           control key 4
+32  01 00 00 00                           family 1
+36  01 00 00 00                           number format key 1
+40  03 00 00 00                           text format key 3
```

The [control list](tables.md#interactive-cells) is object 904499. Key 4
selects interaction 7 and points to model 905328. The model's four
entries are nil, `Item 1`, `Item 2` and `Item 3`. The current display is
`2`. Treat the decimal as a value. Using it to index the label array
would change what the user sees.

Format list 904498 has five references to key 1, including C260, and
one to key 3. The two entries have format types 256 and 260. Removing
one of the format slots without updating the corresponding count
breaks the table even if the cell still displays the same value.

In `test-data/iwork/numbers/tiled-popup.numbers` the same address
has a 28-byte text record, kind 3 and mask `0x00021408`. It uses a
string key at +12, control key at +16, family 5 at +20 and text format
key at +24. Its saved string is `Choice B`. Both cells have the same
explicit marker. Dispatch on the kind and mask before following keys.

```sh
python3 -m tools.iwork cells test-data/iwork/numbers/tiled-controls.numbers --cell C260 --resolve
python3 -m tools.iwork inspect test-data/iwork/numbers/tiled-controls.numbers --type 6206
python3 -m tools.iwork cells test-data/iwork/numbers/tiled-popup.numbers --cell C260 --resolve
```

## Earlier layouts

Versions 0 and 1 use eight header bytes with a two-byte presence mask
at offset 4. Versions 2 through 4 use twelve header bytes with a four-byte
mask at offset 4. The kind byte is offset 2 in versions 0 through 3
and offset 1 in version 4. The following list gives the slot order used
by the compatibility decoder. Numbers are **bit indices**, in read order.

```text
1, 7, 10, 11, 2, 3, 8, 9, 12, 13, 4, 5, 6, 16, 19, 17, 18, 20, 21, 22, 23
```

Bits 5 and 6 are eight-byte binary64 number and date slots. Other listed
slots use four bytes. Bit 3 selects a formula, 8 an error, 9 rich text,
12 a comment and 4 a plain string. Preserve the other words, unknown
mask bits and the tail verbatim. This ordering differs from version 5.
The presence of an old buffer alongside a modern one does not establish
that its values are current.
