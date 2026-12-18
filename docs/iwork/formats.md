# Cell formats and locale

A numeric value does not say how a cell should appear. For example,
a percentage, a fraction and a star rating can all use decimal cell
type 2. Read the [packed record](cells.md), select its format key,
look up that key in the [table's lists](tables.md), then interpret
the embedded format. For an interactive cell also read the control
specification.

## Finding the format

1. Read the version 5 presence mask at byte 8. Its bit positions
   count from the least significant bit, starting at zero.
2. Starting at byte 12, walk preceding present slots at their defined
   widths. Bit 12 selects a four-byte `cell_format_kind` slot.
   Its offset depends on the preceding slots. Leave the family
   unspecified when the slot is absent.
3. Use that family to select the primary format bit below. If present,
   read its four-byte little-endian key at the corresponding slot.
4. Resolve the **same table's** modern FORMAT list (data store field 22,
   list type 2). Match `ListEntry#1` by key. The stored format is
   `ListEntry#6`. A legacy list can coexist in data store field 11.
5. Interpret `TSK.FormatStructArchive#1`. For a custom format,
   resolve field 41 through the document registry below.

| Family in slot 12 | Primary bit | Typical explicit marker at bytes 6–7 | Examples |
| --- | --- | --- | --- |
| 1 | 13 | `0x0001` | Number, percentage, scientific, fraction, star rating |
| 2 | 14 | `0x0802` | Currency |
| 3 | 15 | `0x0008` | Date and time |
| 4 | 16 | `0x0004` | Duration |
| 5 | 17 | `0x0080` | Text |
| 6 | 18 | `0x0020` | Boolean, checkbox |

A zero explicit marker can coexist with a populated format slot.
An automatic number and an explicitly formatted number can share
the same key. Currency and duration can additionally retain a generic
number key in bit 13. Keep both keys. Corresponding explicit marker
combinations include `0x0803` and `0x0005`.

A [pop-up menu with a saved number](cells.md#numeric-value-with-a-text-menu)
can instead use family 1, marker `0x0080` and **both** slots 13 and 17.
Count both live keys when updating a shared format. The control key
belongs to a separate list.

## Display families

These are **format type values** in field 1. They are distinct from
the cell value type, family slot, entry key and interaction code.

| Type | Interpretation | Related format fields |
| --- | --- | --- |
| 1 | Automatic Boolean | Type alone in the observed entries |
| 256 | Number | 2, 4, 5 |
| 257 | Currency | 2–6 |
| 258 | Percentage | 2, 4, 5 |
| 259 | Scientific | 2, 4, 5 |
| 260 | Text | Type alone can suffice |
| 261 | Date and time | 14 holds a calendar pattern |
| 262 | Fraction | 11 controls the denominator |
| 263 | Checkbox | Pair with interaction 8 |
| 267 | Star rating | Pair with interaction 6 |
| 268 | Duration | 7, 15, 16, 40 |
| 269 | Numeral system | 8–10, a separate base and digit count |
| 270 | Custom number | 41 selects a registered definition |
| 271 | Custom text | 41 selects a registered definition |
| 272 | Custom date and time | 41 selects a registered definition |

A checkbox uses Boolean storage and a control key in bit 10 pointing
to list type 12. A star rating can use numeric storage with that same
control slot and a range of 0 through 5 by 1. Resolve the control and
the format separately. A display type alone cannot supply the range.

A duration stores elapsed seconds. For example, `5025.0` seconds
is 1 hour, 23 minutes and 45 seconds. A format may show just hours and
minutes. Preserve the full value when changing display units. Unit
codes are powers of two, with largest and smallest stored separately.

| Unit | Weeks | Days | Hours | Minutes | Seconds | Milliseconds |
| --- | --- | --- | --- | --- | --- | --- |
| Code | 1 | 2 | 4 | 8 | 16 | 32 |

### Boolean values and checkboxes

The value kind, format family and display type are three separate
numbers. In `literal-if.numbers` both B2 and E3 have kind 6, family 6
and a binary64 value of 1. The two bits between the value and format
words distinguish their roles.

| Cell | v5 mask | Explicit bits | Additional word | Format key and payload |
| --- | --- | --- | --- | --- |
| B2 | `00041402` | `0020` | Bit 10 selects the checkbox control. | Key 3, `08 87 02` (type 263). |
| E3 | `00041202` | `0000` | Bit 9 selects an IF formula. | Key 4, `08 01` (type 1). |

In both cases bit 18 points to the Boolean format in the same list.
The formula result has no control. A literal Boolean can also use type 1,
as at B3 in `cell-value-native.numbers`, with neither bit 9 nor bit 10
set. Keep the distinction when presenting interactive cells.

```sh
python3 -m tools.iwork cells test-data/iwork/numbers/literal-if.numbers --cell B2 --resolve
python3 -m tools.iwork cells test-data/iwork/numbers/literal-if.numbers --cell E3 --resolve
```

### Automatic formats on calculated values

An implicit setting can still have a format record. In
`volatile-functions.numbers` M2 and R2 have date patterns, while C26
has a duration entry. All three have a zero explicit marker. In
`literal-if.numbers` C2 has a formula key, a string key for its saved
result and a type 260 format. The formula and its display text have
separate owners. Follow both keys even when the displayed result is empty.

### Number and Text keys in one cell

In a version 5 cell, read the active family in slot 12 separately
from the explicit settings at bytes 6–7. Two cells can point to the
same kinds of entries in opposite roles. Both examples below store
Number key 2 (type 256) and Text key 1 (type 260).

| Native example | Mask | Marker | Contents starting at byte 12 |
| --- | --- | --- | --- |
| `value-after-text.numbers` A1 | `0x00023001` | `0x0080` | Decimal 42.5 at +12, family 1 at +28, Number 2 at +32, Text 1 at +36 |
| `text-formula-with-number.numbers` H6 | `0x00023208` | `0x0001` | String 20 at +12, formula 11 at +16, family 5 at +20, Number 2 at +24, Text 1 at +28 |

In A1 a number has replaced the string in a Text-formatted cell.
The decimal is active and the Text key is still live. B1 shares the
Number key with A1, so key 2 has two references and key 1 has one.
In H6 the IF formula returns `zero` in a Number-formatted range.
The string is active and the Number key is still live. The formula
and the string belong to different lists. Each format key contributes
one reference even when the matching family is inactive.

The inspector marks the keys `primary` and `secondary` using the
selector. These labels describe the slots. Use `--resolve` to check
the target entries. Neither cell has bit 10 set. A decimal with a
[text menu](cells.md#numeric-value-with-a-text-menu) has an additional
control key and a different mask.

```sh
python3 -m tools.iwork cells test-data/iwork/numbers/value-after-text.numbers --cell A1 --resolve
python3 -m tools.iwork cells test-data/iwork/numbers/text-formula-with-number.numbers --cell H6 --resolve
```

### Replacing a string with a decimal

In `wide-text.numbers`, IW2 and HD3 are each 24 bytes long, with
mask `0x00021008`. Both have a four-byte string key at +12, family 5
at +16 and Text key 1 at +20. Only HD3 has the explicit Text bit.
Writing a decimal through Numbers changes the active family to 1.

| Cell and new value | Marker | Mask after assignment | Size | Format keys after the decimal and family |
| --- | --- | --- | --- | --- |
| IW2 = 257.125 | `0x0000` | `0x00003001` | 36 bytes | Number 2 at +32 |
| HD3 = 212.125 | `0x0080` | `0x00023001` | 40 bytes | Number 2 at +32, Text 1 at +36 |

In each case the string list loses one reference and the Number
entry gains one. Only IW2 releases a Text reference. An assignment
to a cell that already uses Number key 2, such as IV2, leaves the
format counts unchanged. In a row with wide offsets, increase each
later occupied offset by three words for the IW2 change or four
words for the HD3 change. Leave missing offsets at `0xffff`.

The payload of `ListEntry#6` for key 1 is `08 84 02` (type 260).
For key 2 it is `08 80 02 10 fd 01 20 00 28 00` (type 256, automatic
precision, negative style 0, grouping off). The keys are local to
this table. Match the payload before reusing an existing key.

```sh
python3 -m tools.iwork cells test-data/iwork/numbers/wide-text.numbers --cell IW2 --resolve
python3 -m tools.iwork cells test-data/iwork/numbers/wide-text.numbers --cell HD3 --resolve
```

### Format fields

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.FormatStructArchive#1` | `format_type` | Native | Display family, for example 257 for currency and 268 for a duration. |
| `TSK.FormatStructArchive#2` | `decimal_places` | Native | Decimal places. 253 means automatic precision. USD currency entries can specify 2. |
| `TSK.FormatStructArchive#3` | `currency_code` | Native | Currency code, for example USD. Resolve a symbol separately in the document locale. |
| `TSK.FormatStructArchive#4` | `negative_style` | Native | Negative number display mode. Zero occurs on ordinary decimal entries. |
| `TSK.FormatStructArchive#5` | `show_thousands_separator` | Native | Grouping separator switch. The separator character comes from the locale. |
| `TSK.FormatStructArchive#6` | `use_accounting_style` | Native | Accounting alignment option for money. Also stored in custom pattern definitions. |
| `TSK.FormatStructArchive#7` | `duration_style` | Native | Duration presentation. Codes 0, 1 and 2 select colon-separated, abbreviated and full names. |
| `TSK.FormatStructArchive#8` | `base` | Layout | Radix for a numeral-system display. |
| `TSK.FormatStructArchive#9` | `base_places` | Layout | Minimum digits or places in that radix. |
| `TSK.FormatStructArchive#10` | `base_use_minus_sign` | Layout | Whether a negative base representation uses a minus sign. |
| `TSK.FormatStructArchive#11` | `fraction_accuracy` | Native | Denominator accuracy. 4294967293 selects up to three denominator digits. Also appears as a default in custom formats. |
| `TSK.FormatStructArchive#12` | `suppress_date_format` | Layout | Suppression of the date component in a combined calendar presentation. |
| `TSK.FormatStructArchive#13` | `suppress_time_format` | Layout | Suppression of the time component. |
| `TSK.FormatStructArchive#14` | `date_time_format` | Native | Date and time pattern. An example is `M/d/yy h:mm a` with a narrow no-break space. |
| `TSK.FormatStructArchive#15` | `duration_unit_largest` | Native | Largest duration unit, such as 4 for hours. |
| `TSK.FormatStructArchive#16` | `duration_unit_smallest` | Native | Smallest duration unit, such as 8 for minutes or 16 for seconds. |
| `TSK.FormatStructArchive#17` | `custom_id` | Layout | Older numeric custom format identity. The modern registry uses the UUID in field 41. |
| `TSK.FormatStructArchive#18` | `custom_format_string` | Native | Pattern in a custom definition. Can contain the private-use text token U+E421. |
| `TSK.FormatStructArchive#19` | `scale_factor` | Native | Scale multiplier stored with a custom pattern. Ordinary examples use 1. |
| `TSK.FormatStructArchive#20` | `requires_fraction_replacement` | Native | Whether the format requires fraction token substitution. |
| `TSK.FormatStructArchive#21` | `control_minimum` | Layout | Lower bound in the format's control settings. Check the separate cell specification for modern controls. |
| `TSK.FormatStructArchive#22` | `control_maximum` | Layout | Upper bound of this control representation. |
| `TSK.FormatStructArchive#23` | `control_increment` | Layout | Increment between adjacent control values. |
| `TSK.FormatStructArchive#24` | `control_format_type` | Layout | Display type used within the control. |
| `TSK.FormatStructArchive#25` | `slider_orientation` | Layout | Slider orientation code. |
| `TSK.FormatStructArchive#26` | `slider_position` | Layout | Slider placement code. |
| `TSK.FormatStructArchive#27` | `decimal_width` | Native | Width cache for the fractional part of a custom number. |
| `TSK.FormatStructArchive#28` | `min_integer_width` | Native | Minimum integer width cache. |
| `TSK.FormatStructArchive#29` | `num_nonspace_integer_digits` | Native | Count of non-space integer digit positions. |
| `TSK.FormatStructArchive#30` | `num_nonspace_decimal_digits` | Native | Count of non-space decimal digit positions. |
| `TSK.FormatStructArchive#31` | `index_from_right_last_integer` | Native | Cached position in the custom pattern. A supplementary character before the text token increments it by two. |
| `TSK.FormatStructArchive#32` | `interstitial_strings` | Layout | Literal strings interleaved with pattern fields. |
| `TSK.FormatStructArchive#33` | `inters_str_insertion_indexes` | Layout | Insertion positions of those strings as a set of ranges. |
| `TSK.FormatStructArchive#34` | `num_hash_decimal_digits` | Native | Count of optional decimal digit markers. |
| `TSK.FormatStructArchive#35` | `total_num_decimal_digits` | Native | Total decimal digit positions in the pattern. |
| `TSK.FormatStructArchive#36` | `is_complex` | Native | Whether the custom pattern is flagged as complex. |
| `TSK.FormatStructArchive#37` | `contains_integer_token` | Native | Integer-token flag. A true value also occurs on a custom calendar pattern. |
| `TSK.FormatStructArchive#38` | `multiple_choice_list_initial_value` | Layout | Initial value of a multiple-choice control. |
| `TSK.FormatStructArchive#39` | `multiple_choice_list_id` | Layout | Identifier for its choices. Modern popup cells also have a referenced popup model. |
| `TSK.FormatStructArchive#40` | `use_automatic_duration_units` | Native | Automatic duration-unit selection. Explicit fields 15 and 16 may still be present. |
| `TSK.FormatStructArchive#41` | `custom_uid` | Native | UUID linking a table's custom format slot to the document registry. |
| `TSK.FormatStructArchive#42` | `custom_format` | Layout | Embedded custom definition when serialized inline. |
| `TSK.FormatStructArchive#43` | `uses_plus_sign` | Layout | Explicit positive sign preference. |
| `TSK.FormatStructArchive#44` | `bool_true_string` | Layout | Presentation string for a true value. |
| `TSK.FormatStructArchive#45` | `bool_false_string` | Layout | Presentation string for a false value. |
| `TSK.FormatStructArchive#10000` | `prefix` | Layout | Prefix extension for formatted chart text. |
| `TSK.FormatStructArchive#10001` | `suffix` | Layout | Suffix extension for formatted chart text. |

## Custom format registry

Modern Numbers documents reach type `222` through
`TN.DocumentArchive#8 → TSA.DocumentArchive#12`. A direct
`TN.DocumentArchive#9` route is also declared. Match both UUID words
against the registry's field 1 and select field 2 at the **same
position**. Check that the two lists have equal lengths and that
the match is unique. A local format key cannot index this registry.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.CustomFormatListArchive#1` | `uuids` | Native | Ordered UUIDs. Match both lower and upper words to FormatStructArchive field 41. |
| `TSK.CustomFormatListArchive#2` | `custom_formats` | Native | Parallel format definitions. Retain their pairing across inserts and removals. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.CustomFormatArchive#1` | `name` | Native | Format name as presented in the document, for example Native Label. |
| `TSK.CustomFormatArchive#2` | `format_type_pre_bnc` | Native | Compatibility type discriminator. Modern custom number, text and date entries also set field 5. |
| `TSK.CustomFormatArchive#3` | `default_format` | Native | Default pattern and cached formatting parameters. |
| `TSK.CustomFormatArchive#4` | `conditions` | Layout | Additional conditional forms of this pattern, each with its own formatting parameters. |
| `TSK.CustomFormatArchive#5` | `format_type` | Native | Current custom type. Compare it with the referring format's type before substitution. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.CustomFormatArchive.Condition#1` | `condition_type` | Layout | Predicate discriminator for choosing the alternate pattern. |
| `TSK.CustomFormatArchive.Condition#2` | `condition_value` | Layout | Older threshold value. Preserve it independently of the double in field 4. |
| `TSK.CustomFormatArchive.Condition#3` | `condition_format` | Layout | Format to apply when this condition matches. |
| `TSK.CustomFormatArchive.Condition#4` | `condition_value_dbl` | Layout | Numeric comparison value in double precision. |

### Worked text example

In `test-data/iwork/numbers/custom-text-native.numbers`, B2 is
a version 5 text record. Its three slots occupy 12 bytes beyond
the 12-byte header. All offsets below are relative to the record.

| Offset | Value | Meaning |
| --- | --- | --- |
| 1 | 3 | Stored text |
| 6 | `0x0080` | Explicit text display |
| 8 | `0x00021008` | Present bits 3, 12 and 17 |
| 12 | 1 | Key in the string list, giving `Orchid` |
| 16 | 5 | Format family for text |
| 20 | 2 | Key in the format list, giving type 271 and a UUID |

The registered pattern is `Native [\uE421]`, with a single U+E421
character between the brackets. Substitute the cell's text at this
token to produce `Native [Orchid]`. The private-use token belongs
to the pattern alone. The cached field 31 is 9 in this example.
In `custom-text-native-unicode.numbers` the same pattern starts
with an extra emoji. The field becomes 11, a difference of two
UTF-16 code units.

A custom number such as `#,###` and a custom date such as
`MMM d, y` can **both** have field 37 set. Use the display family
to select the pattern language.

## Saved locale data

`TSK.DocumentArchive#17` contains a snapshot of formatting conventions.
Fields 4 and 9 of that document archive describe the current and creation
locales. The examples below are from a Gregorian calendar with Latin
digits and US dollars. Another locale can use different punctuation,
nonbreaking spaces, different symbols for currency and non-currency
values, or distinct month names when used outside a sentence. Keep
the exact Unicode strings. A cell's format can supply a more specific
pattern than the document's defaults.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.FormattingSymbolsArchive#1` | `version` | Native | Version string for the saved symbols, for example 5026.50. |
| `TSK.FormattingSymbolsArchive#2` | `calendar` | Native | Calendar identifier, for example gregorian. |
| `TSK.FormattingSymbolsArchive#3` | `numbering_system` | Native | Numeral system identifier, for example latn. |
| `TSK.FormattingSymbolsArchive#4` | `months` | Native | Month names in a date, starting with January in the Gregorian example. |
| `TSK.FormattingSymbolsArchive#5` | `standalone_months` | Native | Standalone month names. |
| `TSK.FormattingSymbolsArchive#6` | `short_months` | Native | Abbreviated months for dates, for example Jan. |
| `TSK.FormattingSymbolsArchive#7` | `standalone_short_months` | Native | Abbreviated months in isolation. |
| `TSK.FormattingSymbolsArchive#8` | `weekdays` | Native | Weekday names in date context. The example starts with Sunday. |
| `TSK.FormattingSymbolsArchive#9` | `standalone_weekdays` | Native | Standalone weekday names. |
| `TSK.FormattingSymbolsArchive#10` | `short_weekdays` | Native | Abbreviated weekday names in dates, such as Sun. |
| `TSK.FormattingSymbolsArchive#11` | `standalone_short_weekdays` | Native | Standalone abbreviated weekdays. |
| `TSK.FormattingSymbolsArchive#12` | `am_symbol` | Native | Morning period symbol, such as AM. |
| `TSK.FormattingSymbolsArchive#13` | `pm_symbol` | Native | Afternoon period symbol, such as PM. |
| `TSK.FormattingSymbolsArchive#14` | `tiny_months` | Native | Narrow month labels for dates. Single letters can be ambiguous. |
| `TSK.FormattingSymbolsArchive#15` | `standalone_tiny_months` | Native | Standalone narrow month labels. |
| `TSK.FormattingSymbolsArchive#16` | `tiny_weekdays` | Native | Narrow weekday labels for dates. |
| `TSK.FormattingSymbolsArchive#17` | `standalone_tiny_weekdays` | Native | Standalone narrow weekday labels. |
| `TSK.FormattingSymbolsArchive#18` | `quarters` | Native | Quarter names in context, for example 1st quarter. |
| `TSK.FormattingSymbolsArchive#19` | `standalone_quarters` | Native | Standalone quarter names. |
| `TSK.FormattingSymbolsArchive#20` | `short_quarters` | Native | Abbreviated quarter names, for example Q1. |
| `TSK.FormattingSymbolsArchive#21` | `standalone_short_quarters` | Native | Standalone abbreviated quarter names. |
| `TSK.FormattingSymbolsArchive#22` | `eras` | Native | Abbreviated era names, for example BC. |
| `TSK.FormattingSymbolsArchive#23` | `long_eras` | Native | Long era names, for example Before Christ. |
| `TSK.FormattingSymbolsArchive#24` | `short_date_pattern` | Native | Short date pattern, such as `M/d/yy`. |
| `TSK.FormattingSymbolsArchive#25` | `medium_date_pattern` | Native | Medium date pattern, such as `MMM d, y`. |
| `TSK.FormattingSymbolsArchive#26` | `long_date_pattern` | Native | Long date pattern, such as `MMMM d, y`. |
| `TSK.FormattingSymbolsArchive#27` | `full_date_pattern` | Native | Full date pattern, such as `EEEE, MMMM d, y`. |
| `TSK.FormattingSymbolsArchive#28` | `short_time_pattern` | Native | Short time pattern, such as `h:mm a`. |
| `TSK.FormattingSymbolsArchive#29` | `medium_time_pattern` | Native | Medium time pattern, such as `h:mm:ss a`. |
| `TSK.FormattingSymbolsArchive#30` | `long_time_pattern` | Native | Long time pattern including a zone, such as `h:mm:ss a z`. |
| `TSK.FormattingSymbolsArchive#31` | `full_time_pattern` | Native | Full time pattern with a long zone name, such as `h:mm:ss a zzzz`. |
| `TSK.FormattingSymbolsArchive#32` | `decimal_separator` | Native | Decimal separator for ordinary numbers. |
| `TSK.FormattingSymbolsArchive#33` | `grouping_separator` | Native | Digit grouping separator for ordinary numbers. |
| `TSK.FormattingSymbolsArchive#34` | `currency_decimal_separator` | Native | Decimal separator for currency. |
| `TSK.FormattingSymbolsArchive#35` | `currency_grouping_separator` | Native | Digit grouping separator for currency. |
| `TSK.FormattingSymbolsArchive#36` | `plus_sign` | Native | Positive sign string. |
| `TSK.FormattingSymbolsArchive#37` | `minus_sign` | Native | Negative sign string. |
| `TSK.FormattingSymbolsArchive#38` | `exponential_symbol` | Native | Exponent marker, such as E. |
| `TSK.FormattingSymbolsArchive#39` | `percent_symbol` | Native | Percentage symbol. |
| `TSK.FormattingSymbolsArchive#40` | `per_mille_symbol` | Native | Per-mille symbol. |
| `TSK.FormattingSymbolsArchive#41` | `infinity_symbol` | Native | Infinity string, including the sign in `+∞`. |
| `TSK.FormattingSymbolsArchive#42` | `nan_symbol` | Native | Non-number string, such as NaN. |
| `TSK.FormattingSymbolsArchive#43` | `decimal_pattern` | Native | Default decimal pattern, for example `#,##0.###`. |
| `TSK.FormattingSymbolsArchive#44` | `scientific_pattern` | Native | Default scientific pattern, for example `#E0`. |
| `TSK.FormattingSymbolsArchive#45` | `percent_pattern` | Native | Default percentage pattern, for example `#,##0%`. |
| `TSK.FormattingSymbolsArchive#46` | `currency_pattern` | Native | Default currency pattern. The currency placeholder in `¤#,##0.00` is distinct from its resolved symbol. |
| `TSK.FormattingSymbolsArchive#47` | `currency_code` | Native | Default currency code. An individual format can select another code. |
| `TSK.FormattingSymbolsArchive#48` | `currency_symbols` | Native | Code-to-symbol entries in this locale. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.FormattingSymbolsArchive.CurrencySymbol#1` | `code` | Native | Currency code, for example CNY. |
| `TSK.FormattingSymbolsArchive.CurrencySymbol#2` | `symbol` | Native | Localized display string, for example CN¥. |
