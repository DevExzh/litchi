# Text storage, runs and styles

A type 2001 text storage contains a sequence of UTF-8 strings and several
independent tables. Concatenate the strings in wire order. Each table
interprets positions along that single text. A shape, a note and a body
can all use the same storage type. Follow the owner to decide which
one to read.

## Decode an index

In a Pages document with `A🪴B\rC😀D\rE𐐷F\rG🧪H` the four paragraph
starts are 0, 5, 10 and 15. The string occupies 27 UTF-8 bytes, 15
Unicode scalar values and **19 UTF-16 code units**. The last measure
is the coordinate system of the tables. For example, the first three
visible characters take 1 + 2 + 1 units. The CR contributes another
unit. An offset of 2 would split the first surrogate pair.

The four start entries in tag 5 can be encoded as follows. The byte
ranges shown begin at the payload of the attribute table.

```text
0a 08 08 00 12 04 08 9e d7 69    start 0, style reference 1731486
0a 02 08 05                       start 5, no new reference
0a 02 08 0a                       start 10
0a 02 08 0f                       start 15
```

Each `0a` is the key for repeated field 1 with wire type 2. Each
`08` within the entry is field 1 with a varint value. The first entry
also has field 2 (`12`) wrapping a reference. Its identifier uses the
three varint bytes `9e d7 69`. A later boundary can omit the reference
while continuing the paragraph style.

The string `alpha astral🪴 e\u0301 emoji😀 中文\rbreak end` illustrates
another distinction. Here `\u0301` denotes one combining acute accent.
Pages exposes 35 characters to AppleScript, grouping the accent with
the preceding `e`. The archive uses 38 UTF-16 units. Both emoji occupy
two units each, and the letter and accent also occupy two. The CR is
at unit 28 and the second paragraph begins at 29. Normalizing the
accented letter to U+00E9 without updating the tables moves that
paragraph boundary into the word `break`.

A Pages body containing `aa\rbb\ncc\u2028dd\r\ree` has paragraph
boundaries at 0, 3, 6, 12 and 13. Both CR and LF introduce paragraphs
in this example. The line separator U+2028 stays inside one paragraph.
Adjacent CRs create an empty paragraph. Preserve the original separators
when editing and keep UTF-16 positions synchronized across **all**
affected tables. A letter replaced by an emoji may change the offsets
even if the visible character count stays constant.

### Separators and empty paragraphs

The following positions are for three or four characters in a single
storage. The native paragraph-style table and the application scripting
interface can disagree. For operations on the serialized runs, use the
stored text and the table's own UTF-16 positions.

| Stored text | Tag 5 starts in Pages and Keynote | Pages body paragraphs | Keynote text box paragraphs in scripting |
| --- | --- | --- | --- |
| `A\rB` | 0, 2 | 2 | 2 |
| `A\nB` | 0, 2 | 2 | 2 |
| `A\r\nB` | 0, 2, 3 | 3 | 2 |
| `A\u2028B` | 0 | 1 | 1 |
| `A\u2029B` | 0, 2 | 2 | 2 |
| `A\u000BB` (vertical tab) | 0, 2 | 2 | 1 |
| `A\u000CB` (form feed) | 0, 2 | 2 | 1 |
| `A\n` | 0, 2 | 2 | 2 |

In Keynote, `Title\r\nBody` on a title placeholder stores starts
0, 6, 7. A speaker note `Note\r\nN` stores 0, 5, 6. In either
application, `X😀\rY🪴\nZ🧪\u2029Q` gives starts 0, 4, 8 and 12.
Each listed separator occupies one UTF-16 unit. U+2029 takes **three**
bytes in UTF-8, so subtracting one byte from the next start to find
the end of a paragraph is unsafe.

In Pages 14.4 a body set through scripting retained the horizontal tab
but dropped U+0085 and U+001C through U+001F before saving. This
describes that input path only. An archive reader should preserve
the characters it actually encounters.

## Storage tables

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.StorageArchive#1` | `kind` | Native | Context. Body 0, header 1, footnote 2, text box 3 (default), note 4, cell 5, unclassified 6, table of contents 7, undefined 8. A footer can use kind 1. |
| `TSWP.StorageArchive#2` | `style_sheet` | Native | Stylesheet reference, type 401. |
| `TSWP.StorageArchive#3` | `text` | Native | Ordered UTF-8 fragments. Marker characters and separators belong to this string. |
| `TSWP.StorageArchive#4` | `has_itext` | Layout | Legacy iText indicator. |
| `TSWP.StorageArchive#5` | `table_para_style` | Native | Paragraph style boundaries, commonly targeting type 2022. |
| `TSWP.StorageArchive#6` | `table_para_data` | Native | Paragraph data runs including list nesting levels. |
| `TSWP.StorageArchive#7` | `table_list_style` | Native | List style runs, commonly targeting type 2023. |
| `TSWP.StorageArchive#8` | `table_char_style` | Native | Character style runs with references to type 2021. |
| `TSWP.StorageArchive#9` | `table_attachment` | Native | Attachments indexed at their inline markers, including type 2003 drawing attachments. |
| `TSWP.StorageArchive#10` | `in_document` | Native | Whether the storage belongs to the document. Retain an explicit false. |
| `TSWP.StorageArchive#11` | `table_smartfield` | Layout | Smart field locations. |
| `TSWP.StorageArchive#12` | `table_layout_style` | Native | Layout style changes along the storage, including column styles. |
| `TSWP.StorageArchive#14` | `table_para_starts` | Native | Paragraph numbering data, including restart values. This table can have a single entry for many paragraphs. |
| `TSWP.StorageArchive#15` | `table_bookmark` | Layout | Bookmark boundaries. |
| `TSWP.StorageArchive#16` | `table_footnote` | Native | Footnote references at the body's note markers. |
| `TSWP.StorageArchive#17` | `table_section` | Native | Section boundaries. In Pages the reference can follow a section break character. |
| `TSWP.StorageArchive#18` | `table_rubyfield` | Layout | Ruby annotation fields. |
| `TSWP.StorageArchive#19` | `table_language` | Native | Language runs carrying string values such as `en`. |
| `TSWP.StorageArchive#20` | `table_dictation` | Native | Dictation metadata runs. |
| `TSWP.StorageArchive#21` | `table_insertion` | Layout | Tracked insertion attributes. |
| `TSWP.StorageArchive#22` | `table_deletion` | Layout | Tracked deletion attributes. |
| `TSWP.StorageArchive#23` | `table_highlight` | Layout | Highlight boundaries. A referenced highlight can own a comment. |
| `TSWP.StorageArchive#24` | `table_para_bidi` | Native | Paragraph bidirectionality data. |
| `TSWP.StorageArchive#25` | `table_overlapping_highlight` | Layout | Overlapping highlight ranges, expressed independently. |
| `TSWP.StorageArchive#26` | `table_pencil_annotation` | Layout | Overlapping pencil annotation ranges. |
| `TSWP.StorageArchive#27` | `table_tatechuyoko` | Layout | Horizontal character groups in vertical text. |
| `TSWP.StorageArchive#28` | `table_drop_cap_style` | Native | Drop cap style changes, including explicit boundaries without a style. |

### Attribute representations

For a run table, find the greatest start no later than the queried
offset. A run normally ends at the next boundary or the text length.
Whether a missing value means continuation or clearing depends on the
table. An attachment table instead identifies a marker at a particular
position. Do not extend the attachment to the next marker.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ObjectAttributeTable#1` | `entries` | Native | Entries ordered by UTF-16 index. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ObjectAttributeTable.ObjectAttribute#1` | `character_index` | Native | Zero-based start or marker location. |
| `TSWP.ObjectAttributeTable.ObjectAttribute#2` | `object` | Native | Optional reference. The containing table determines its expected type and omission rules. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ParaDataAttributeTable#1` | `entries` | Native | Integer pairs associated with text boundaries. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ParaDataAttributeTable.ParaDataAttribute#1` | `character_index` | Native | Position in the concatenated storage text. |
| `TSWP.ParaDataAttributeTable.ParaDataAttribute#2` | `first` | Native | First value. The list-level table uses 0 for the top level. The numbering table uses 0 for continuation and positive numbers for restarts. |
| `TSWP.ParaDataAttributeTable.ParaDataAttribute#3` | `second` | Native | Second value for that table. Preserve it independently when changing the first. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.StringAttributeTable#1` | `entries` | Native | Boundaries of text attributes stored inline as strings. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.StringAttributeTable.StringAttribute#1` | `character_index` | Native | Starting UTF-16 offset. |
| `TSWP.StringAttributeTable.StringAttribute#2` | `object` | Native | Attribute string for this run. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.OverlappingFieldAttributeTable#1` | `entries` | Layout | Explicit ranges. Endpoints can cross other entries. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.OverlappingFieldAttributeTable.OverlappingFieldAttribute#1` | `range` | Layout | Start and length in storage units. |
| `TSWP.OverlappingFieldAttributeTable.OverlappingFieldAttribute#2` | `field` | Layout | Reference to the object for this range. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.Range#1` | `location` | Native | Starting position in the owning sequence's units. |
| `TSP.Range#2` | `length` | Native | Number of positions. Check addition for overflow before forming the exclusive end. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.IndexSet#1` | `ranges` | Native | Set represented as ranges of positions. |

### Generated content

The [Pages document](pages.md) describes the marker objects for
attachments and notes. Generated numbers have another layer.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.NumberAttachmentArchive#1` | `super` | Native | Textual attachment carrying the kind of generated text. |
| `TSWP.NumberAttachmentArchive#2` | `number_format` | Native | Numeric format selector. |
| `TSWP.NumberAttachmentArchive#3` | `string_value` | Layout | Explicit text for the number. |
| `TSWP.NumberAttachmentArchive#4` | `number_format_name` | Native | Named number format alongside the numeric selector. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.FlowInfoContainerArchive#1` | `flow_infos` | Layout | Text flow references. |
| `TSWP.FlowInfoContainerArchive#2` | `next_user_interface_identifier` | Native | Allocation counter for user interface IDs associated with the flows. |

## Stylesheets and inheritance

Start at the storage's stylesheet, then resolve the relevant paragraph
and character style references. Style names are for display. Object IDs
and identifier strings belong to separate lookup mechanisms. For a
property inherited through a chain, read the most specific applicable
override. Stop at an explicit null or a concrete value. Check for cycles
and missing parents. A repeated reference to the stylesheet itself does
not make it a style parent.

In a blank Pages word-processing document, the Body paragraph style
has font name `HelveticaNeue`, size 11, opaque black RGB text, standard
ligatures, alignment code 4 and a default tab interval of 36. Its
override count is 57. A Keynote hyperlink character style may supply
only a single underline. Replacing the whole paragraph style with
that character style would lose the font and paragraph properties.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSS.StyleArchive#1` | `name` | Native | Display name, for example Body. |
| `TSS.StyleArchive#2` | `style_identifier` | Native | Style identifier string used by the stylesheet lookup map. |
| `TSS.StyleArchive#3` | `parent` | Native | Parent style reference for inheritance. |
| `TSS.StyleArchive#4` | `is_variation` | Native | Indicates a variation of another style. The declaration defaults to false. |
| `TSS.StyleArchive#5` | `stylesheet` | Native | Back-reference to the containing stylesheet, type 401. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSS.StylesheetArchive#1` | `styles` | Native | Styles registered on this sheet, spanning several type families. |
| `TSS.StylesheetArchive#2` | `identifier_to_style_map` | Native | Lookup table of style identifiers and references. |
| `TSS.StylesheetArchive#3` | `parent` | Layout | Parent stylesheet, distinct from a parent of a particular style. |
| `TSS.StylesheetArchive#4` | `is_locked` | Native | Lock flag. The declared default is true. |
| `TSS.StylesheetArchive#5` | `parent_to_children_style_map` | Native | Parent-to-children index of style variations. |
| `TSS.StylesheetArchive#6` | `can_cull_styles` | Native | Whether unused styles may be culled. The declared default is false. |
| `TSS.StylesheetArchive#7` | `styles_for_10_0` | Native | Additional style registry for version 10.0. |
| `TSS.StylesheetArchive#8` | `styles_for_10_1` | Native | Additional style registry for version 10.1. |
| `TSS.StylesheetArchive#9` | `styles_for_10_2` | Layout | Additional style registry for version 10.2. |
| `TSS.StylesheetArchive#10` | `styles_for_11_0` | Layout | Additional style registry for version 11.0. |
| `TSS.StylesheetArchive#11` | `styles_for_11_1` | Layout | Additional style registry for version 11.1. |
| `TSS.StylesheetArchive#12` | `styles_for_11_2` | Layout | Additional style registry for version 11.2. |
| `TSS.StylesheetArchive#13` | `styles_for_12_0` | Layout | Additional style registry for version 12.0. |
| `TSS.StylesheetArchive#14` | `styles_for_12_1` | Native | Additional style registry for version 12.1. |
| `TSS.StylesheetArchive#15` | `styles_for_12_2` | Layout | Additional style registry for version 12.2. |
| `TSS.StylesheetArchive#16` | `styles_for_13_0` | Layout | Additional style registry for version 13.0. |
| `TSS.StylesheetArchive#17` | `styles_for_13_1` | Layout | Additional style registry for version 13.1. |
| `TSS.StylesheetArchive#18` | `styles_for_13_2` | Layout | Additional style registry for version 13.2. |
| `TSS.StylesheetArchive#19` | `styles_for_14_0` | Layout | Additional style registry for version 14.0. |
| `TSS.StylesheetArchive#20` | `styles_for_14_1` | Layout | Additional style registry for version 14.1. |
| `TSS.StylesheetArchive#21` | `styles_for_14_2` | Layout | Additional style registry for version 14.2. |
| `TSS.StylesheetArchive#22` | `styles_for_14_4` | Layout | Additional style registry for version 14.4. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSS.StylesheetArchive.VersionedStyles#1` | `styles` | Native | References in this version's style set. |
| `TSS.StylesheetArchive.VersionedStyles#2` | `identifier_to_style_map` | Native | Identifier map local to this version. |
| `TSS.StylesheetArchive.VersionedStyles#3` | `parent_to_children_style_map` | Layout | Child index local to this version. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSS.StylesheetArchive.IdentifiedStyleEntry#1` | `identifier` | Native | String key for this style. |
| `TSS.StylesheetArchive.IdentifiedStyleEntry#2` | `style` | Native | Style object to use for that key. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSS.StylesheetArchive.StyleChildrenEntry#1` | `parent` | Native | Parent style object. |
| `TSS.StylesheetArchive.StyleChildrenEntry#2` | `children` | Native | References to styles derived from that parent. |

### Text style wrappers

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.CharacterStyleArchive#1` | `super` | Native | Shared style metadata for a character style, type 2021. |
| `TSWP.CharacterStyleArchive#10` | `override_count` | Native | Count of overrides recorded on this style. |
| `TSWP.CharacterStyleArchive#11` | `char_properties` | Native | Character-level overrides applied over the surrounding style. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ParagraphStyleArchive#1` | `super` | Native | Shared style metadata for a paragraph style, type 2022. |
| `TSWP.ParagraphStyleArchive#10` | `override_count` | Native | Override count across text and paragraph properties. |
| `TSWP.ParagraphStyleArchive#11` | `char_properties` | Native | Default character appearance for this paragraph. |
| `TSWP.ParagraphStyleArchive#12` | `para_properties` | Native | Paragraph layout, pagination, list and outline properties. |

### Character properties

A null flag can specify a reset even when the companion field has no
bytes. For a boolean such as bold, explicitly false can override a true
parent. An absent boolean leaves the parent available. Do not use proto
defaults to populate all missing character properties before inheritance.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.CharacterStylePropertiesArchive#1` | `bold` | Native | Bold face switch. |
| `TSWP.CharacterStylePropertiesArchive#2` | `italic` | Native | Italic face switch. |
| `TSWP.CharacterStylePropertiesArchive#3` | `font_size` | Native | Type size in points. |
| `TSWP.CharacterStylePropertiesArchive#4` | `font_name_null` | Layout | Reset the font name. |
| `TSWP.CharacterStylePropertiesArchive#5` | `font_name` | Native | Typeface name, including names such as `HelveticaNeue`. |
| `TSWP.CharacterStylePropertiesArchive#6` | `font_color_null` | Layout | Reset the font color. |
| `TSWP.CharacterStylePropertiesArchive#7` | `font_color` | Native | Font color with model, components and alpha. |
| `TSWP.CharacterStylePropertiesArchive#8` | `language_null` | Native | Clear the language override. |
| `TSWP.CharacterStylePropertiesArchive#9` | `language` | Native | Text language on the style. A storage can also have a per-range language. |
| `TSWP.CharacterStylePropertiesArchive#10` | `superscript` | Native | Script placement. Normal 0, superscript 1, subscript 2. |
| `TSWP.CharacterStylePropertiesArchive#11` | `underline` | Native | Underline. None 0, single 1, double 2, wavy 3. |
| `TSWP.CharacterStylePropertiesArchive#12` | `strikethru` | Native | Strikethrough. None 0, single 1, double 2, triple 3. |
| `TSWP.CharacterStylePropertiesArchive#13` | `capitalization` | Native | Capitalization. Unchanged 0, all caps 1, small caps 2, titled 3. |
| `TSWP.CharacterStylePropertiesArchive#14` | `baseline_shift` | Native | Vertical shift of the character baseline. |
| `TSWP.CharacterStylePropertiesArchive#15` | `kerning` | Native | Kerning adjustment. |
| `TSWP.CharacterStylePropertiesArchive#16` | `ligatures` | Native | Ligatures. Required only 0, standard 1, all 2. |
| `TSWP.CharacterStylePropertiesArchive#17` | `outline_color_null` | Layout | Clear the outline color. |
| `TSWP.CharacterStylePropertiesArchive#18` | `outline_color` | Layout | Color for the older outline representation. |
| `TSWP.CharacterStylePropertiesArchive#19` | `outline` | Layout | Outline parameter. |
| `TSWP.CharacterStylePropertiesArchive#20` | `shadow_null` | Native | Clear an inherited shadow. |
| `TSWP.CharacterStylePropertiesArchive#21` | `shadow` | Native | Shadow for the glyphs. |
| `TSWP.CharacterStylePropertiesArchive#22` | `strikethru_color_null` | Native | Reset the strikethrough color. |
| `TSWP.CharacterStylePropertiesArchive#23` | `strikethru_color` | Layout | Explicit strikethrough color. |
| `TSWP.CharacterStylePropertiesArchive#24` | `strikethru_width` | Native | Width of the strikethrough. |
| `TSWP.CharacterStylePropertiesArchive#25` | `background_color_null` | Native | Clear the character background. |
| `TSWP.CharacterStylePropertiesArchive#26` | `background_color` | Layout | Color behind the characters. |
| `TSWP.CharacterStylePropertiesArchive#27` | `tracking` | Native | Tracking adjustment for spacing across the run. |
| `TSWP.CharacterStylePropertiesArchive#28` | `underline_color_null` | Native | Reset the underline color. |
| `TSWP.CharacterStylePropertiesArchive#29` | `underline_color` | Layout | Explicit underline color. |
| `TSWP.CharacterStylePropertiesArchive#30` | `underline_width` | Native | Width of the underline. |
| `TSWP.CharacterStylePropertiesArchive#31` | `word_strikethru` | Native | Apply strikethrough by word. |
| `TSWP.CharacterStylePropertiesArchive#32` | `word_underline` | Native | Apply underlining by word. |
| `TSWP.CharacterStylePropertiesArchive#33` | `font_features_null` | Native | Clear selected font features. |
| `TSWP.CharacterStylePropertiesArchive#34` | `font_features` | Layout | Font feature type and selector pairs. |
| `TSWP.CharacterStylePropertiesArchive#35` | `writing_direction` | Native | Writing direction. Natural −1, left to right 0, right to left 1. |
| `TSWP.CharacterStylePropertiesArchive#36` | `emphasis_marks_null` | Native | Reset emphasis marks. |
| `TSWP.CharacterStylePropertiesArchive#37` | `emphasis_marks` | Layout | Emphasis mark setting. |
| `TSWP.CharacterStylePropertiesArchive#38` | `compatibility_font_name_null` | Native | Reset the compatibility font name. |
| `TSWP.CharacterStylePropertiesArchive#39` | `compatibility_font_name` | Layout | Font name for compatible rendering. |
| `TSWP.CharacterStylePropertiesArchive#40` | `is_named_point_size` | Native | Indicates a named point size. |
| `TSWP.CharacterStylePropertiesArchive#41` | `capitalization_uses_linguistics` | Native | Use linguistic rules for capitalization. |
| `TSWP.CharacterStylePropertiesArchive#42` | `tate_chu_yoko` | Layout | Horizontal typesetting within vertical text. |
| `TSWP.CharacterStylePropertiesArchive#43` | `tsd_stroke_null` | Native | Clear a drawing stroke applied to the text. |
| `TSWP.CharacterStylePropertiesArchive#44` | `tsd_stroke` | Layout | Stroke for text outlines. |
| `TSWP.CharacterStylePropertiesArchive#45` | `tsd_fill_null` | Layout | Clear a drawing fill applied to the text. |
| `TSWP.CharacterStylePropertiesArchive#46` | `tsd_fill` | Native | Drawing fill for text. It can carry more than a single foreground color. |
| `TSWP.CharacterStylePropertiesArchive#47` | `tsd_fill_should_fill_text_container` | Native | Whether the fill covers the text container. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.FontFeatureArchive#1` | `feature_type` | Layout | Family of alternate font features. |
| `TSWP.FontFeatureArchive#2` | `feature_selector` | Layout | Selected feature within that family. |

### Paragraph properties

The alignment enum retains generic numeric names. Litchi reads codes
0, 1, 2, 3, 4 as natural, right, center, justified and left, respectively.
A left-to-right example alone cannot distinguish natural from explicit
left alignment. Tab stops have their own numbering.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ParagraphStylePropertiesArchive#1` | `alignment` | Native | Alignment selector. A left-to-right Pages Body style can store 4. |
| `TSWP.ParagraphStylePropertiesArchive#2` | `decimal_tab_null` | Layout | Reset the decimal tab separator. |
| `TSWP.ParagraphStylePropertiesArchive#3` | `decimal_tab` | Native | Character used to align decimal tabs. |
| `TSWP.ParagraphStylePropertiesArchive#4` | `default_tab_stops` | Native | Default interval between tab stops. |
| `TSWP.ParagraphStylePropertiesArchive#5` | `fill_null` | Native | Clear the paragraph background. |
| `TSWP.ParagraphStylePropertiesArchive#6` | `fill` | Native | Background color behind the paragraph. |
| `TSWP.ParagraphStylePropertiesArchive#7` | `first_line_indent` | Native | Indent of the first line. |
| `TSWP.ParagraphStylePropertiesArchive#8` | `hyphenate` | Native | Permit hyphenation. |
| `TSWP.ParagraphStylePropertiesArchive#9` | `keep_lines_together` | Native | Keep the paragraph's lines together. |
| `TSWP.ParagraphStylePropertiesArchive#10` | `keep_with_next` | Native | Keep this paragraph with the following one. |
| `TSWP.ParagraphStylePropertiesArchive#11` | `left_indent` | Native | Left indent of the paragraph. |
| `TSWP.ParagraphStylePropertiesArchive#12` | `line_spacing_null` | Layout | Reset the line spacing rule. |
| `TSWP.ParagraphStylePropertiesArchive#13` | `line_spacing` | Native | Line spacing mode and amount. |
| `TSWP.ParagraphStylePropertiesArchive#14` | `page_break_before` | Native | Request a page break before the paragraph. |
| `TSWP.ParagraphStylePropertiesArchive#15` | `deprecated_borders` | Native | Legacy border selector. Keep alongside newer border positions. |
| `TSWP.ParagraphStylePropertiesArchive#16` | `historical_rule_offset_null` | Layout | Clear the older rule offset. |
| `TSWP.ParagraphStylePropertiesArchive#17` | `historical_rule_offset` | Native | Historical rule offset vector. |
| `TSWP.ParagraphStylePropertiesArchive#18` | `rule_width` | Native | Width parameter for the paragraph rule. |
| `TSWP.ParagraphStylePropertiesArchive#19` | `right_indent` | Native | Right indent. |
| `TSWP.ParagraphStylePropertiesArchive#20` | `space_after` | Native | Space after the paragraph. |
| `TSWP.ParagraphStylePropertiesArchive#21` | `space_before` | Native | Space before the paragraph. |
| `TSWP.ParagraphStylePropertiesArchive#24` | `tabs_null` | Layout | Reset custom tab stops. |
| `TSWP.ParagraphStylePropertiesArchive#25` | `tabs` | Native | Explicit tab stop collection. |
| `TSWP.ParagraphStylePropertiesArchive#26` | `widow_control` | Native | Control isolated lines across page breaks. |
| `TSWP.ParagraphStylePropertiesArchive#27` | `outline_level` | Native | Outline nesting level. |
| `TSWP.ParagraphStylePropertiesArchive#28` | `outline_style` | Native | Outline style selector. The enum retains numeric placeholders. |
| `TSWP.ParagraphStylePropertiesArchive#29` | `following_style_id_null` | Layout | Reset the following style identifier. |
| `TSWP.ParagraphStylePropertiesArchive#30` | `following_style_id` | Layout | Older string identifier for the following paragraph style. |
| `TSWP.ParagraphStylePropertiesArchive#31` | `stroke_null` | Native | Reset the paragraph border stroke. |
| `TSWP.ParagraphStylePropertiesArchive#32` | `stroke` | Native | Stroke for rules and borders. |
| `TSWP.ParagraphStylePropertiesArchive#33` | `show_in_toc` | Layout | Legacy table-of-contents inclusion switch. |
| `TSWP.ParagraphStylePropertiesArchive#34` | `toc_style_id_null` | Layout | Reset the table-of-contents style identifier. |
| `TSWP.ParagraphStylePropertiesArchive#35` | `toc_style_id` | Layout | Identifier for the table-of-contents style. |
| `TSWP.ParagraphStylePropertiesArchive#38` | `writing_direction` | Layout | Paragraph direction override. |
| `TSWP.ParagraphStylePropertiesArchive#39` | `list_style_null` | Native | Reset the list style. |
| `TSWP.ParagraphStylePropertiesArchive#40` | `list_style` | Native | Default list style reference, type 2023. |
| `TSWP.ParagraphStylePropertiesArchive#41` | `following_style_null` | Native | Reset the style of the next paragraph. |
| `TSWP.ParagraphStylePropertiesArchive#42` | `following_style` | Native | Following paragraph style reference, type 2022. |
| `TSWP.ParagraphStylePropertiesArchive#43` | `show_in_bookmarks_list` | Native | Include in the bookmarks list. |
| `TSWP.ParagraphStylePropertiesArchive#44` | `show_in_toc_navigator` | Native | Include in the table-of-contents navigator. |
| `TSWP.ParagraphStylePropertiesArchive#45` | `border_positions` | Native | Selection of edges carrying a border. |
| `TSWP.ParagraphStylePropertiesArchive#46` | `rounded_corners` | Native | Rounded border corners. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.LineSpacingArchive#1` | `mode` | Layout | Relative 0, minimum 1, exact 2, maximum 3, extra space between lines 4. |
| `TSWP.LineSpacingArchive#2` | `amount` | Native | Spacing value, interpreted according to the mode. |
| `TSWP.LineSpacingArchive#3` | `baselineRule` | Layout | Baseline rule for spacing. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.TabsArchive#1` | `tabs` | Native | Individual stops retained in order. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.TabArchive#1` | `position` | Native | Tab position relative to the paragraph's coordinate system. |
| `TSWP.TabArchive#2` | `alignment` | Native | Left 0, center 1, right 2, decimal 3. |
| `TSWP.TabArchive#3` | `leader` | Native | Leader used to span the tab interval. |

## Lists

Storage tags 6, 7 and 14 carry the nesting data, list style and
numbering data separately. To read a numbered paragraph, look up its
style and active level first, then the number representation at that
level. A positive restart value applies at its designated paragraph.
A continuation does not force a restart at 1. Preserve level arrays
individually. For example, an image list need not carry the same
number of string bullets as levels.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ListStyleArchive#1` | `super` | Native | Shared metadata of a type 2023 style. |
| `TSWP.ListStyleArchive#10` | `override_count` | Native | Number of saved overrides. |
| `TSWP.ListStyleArchive#11` | `label_types` | Native | Marker kinds by level. None 0, picture 1, string 2, number 3. |
| `TSWP.ListStyleArchive#12` | `text_indents` | Native | Text indents by level. |
| `TSWP.ListStyleArchive#13` | `indents` | Native | Marker indents by level. |
| `TSWP.ListStyleArchive#14` | `geometries` | Native | Marker scale and baseline settings by level. |
| `TSWP.ListStyleArchive#15` | `number_types` | Native | Number formats. The first three use decimal digits followed by a period, enclosed in parentheses, or followed by a right parenthesis. |
| `TSWP.ListStyleArchive#16` | `strings` | Native | String bullet values, which may have more than one character. |
| `TSWP.ListStyleArchive#17` | `images` | Native | Picture bullet definitions. |
| `TSWP.ListStyleArchive#18` | `shadow_null` | Layout | Clear the marker shadow. |
| `TSWP.ListStyleArchive#19` | `shadow` | Layout | Shadow for markers. |
| `TSWP.ListStyleArchive#20` | `font_color_null` | Native | Clear an explicit marker color. |
| `TSWP.ListStyleArchive#21` | `font_color` | Layout | Marker font color. |
| `TSWP.ListStyleArchive#22` | `font_name_null` | Native | Clear the marker typeface. |
| `TSWP.ListStyleArchive#23` | `font_name` | Layout | Marker typeface. |
| `TSWP.ListStyleArchive#24` | `writing_direction` | Layout | Direction of the marker text. |
| `TSWP.ListStyleArchive#25` | `tiered_numbers` | Native | Whether numbering includes higher levels. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ListStyleArchive.LabelGeometry#1` | `scale` | Native | Size factor for the marker, default 1. |
| `TSWP.ListStyleArchive.LabelGeometry#2` | `baseline_offset` | Native | Vertical adjustment relative to the text baseline, default zero. |
| `TSWP.ListStyleArchive.LabelGeometry#3` | `scale_with_text` | Native | Whether marker size follows text size, default true. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ListStyleArchive.LabelImage#1` | `database_image` | Layout | Legacy image object reference. |
| `TSWP.ListStyleArchive.LabelImage#2` | `image_null` | Native | Reset the image for this level. |
| `TSWP.ListStyleArchive.LabelImage#3` | `image` | Native | Picture data ID in the package inventory. |

## Text frames and columns

Shape style 2025 includes both a `TSD.ShapeStyleArchive` for [drawing
properties](drawing.md) and a separate set of properties for text inside
the shape. Both layers use tags 10 and 11. The containing message
determines which set is being read.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ShapeStyleArchive#1` | `super` | Native | Shape appearance with the shared style ancestor inside it. |
| `TSWP.ShapeStyleArchive#10` | `override_count` | Native | Text frame override count. |
| `TSWP.ShapeStyleArchive#11` | `shape_properties` | Native | Text frame layout properties. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ShapeStylePropertiesArchive#1` | `shrink_to_fit` | Native | Shrink text to fit the frame. |
| `TSWP.ShapeStylePropertiesArchive#2` | `vertical_alignment` | Native | Vertical alignment. Top 0, middle 1, bottom 2, justify 3. |
| `TSWP.ShapeStylePropertiesArchive#3` | `columns_null` | Layout | Reset column settings. |
| `TSWP.ShapeStylePropertiesArchive#4` | `columns` | Native | Columns within the frame. |
| `TSWP.ShapeStylePropertiesArchive#5` | `padding_null` | Layout | Reset insets around the text. |
| `TSWP.ShapeStylePropertiesArchive#6` | `padding` | Native | Text padding along all four sides. |
| `TSWP.ShapeStylePropertiesArchive#7` | `default_text_preset_index` | Native | Index of the default text preset. |
| `TSWP.ShapeStylePropertiesArchive#8` | `vertical_text` | Layout | Older vertical text indicator. |
| `TSWP.ShapeStylePropertiesArchive#9` | `paragraph_style_null` | Layout | Clear the default paragraph style. |
| `TSWP.ShapeStylePropertiesArchive#10` | `paragraph_style` | Native | Reference to the default paragraph style, type 2022. |
| `TSWP.ShapeStylePropertiesArchive#11` | `vertical_text_40` | Native | Vertical text setting in the newer representation. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ColumnStyleArchive#1` | `super` | Native | Shared metadata for a type 2024 column style. |
| `TSWP.ColumnStyleArchive#10` | `override_count` | Native | Number of overrides. |
| `TSWP.ColumnStyleArchive#11` | `column_properties` | Native | Multi-column layout and inset properties. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ColumnStylePropertiesArchive#1` | `continuous` | Native | Whether the layout runs continuously. |
| `TSWP.ColumnStylePropertiesArchive#2` | `shrink_to_fit` | Native | Shrink text to fit its available area. |
| `TSWP.ColumnStylePropertiesArchive#3` | `vertical_text` | Native | Vertical text switch. |
| `TSWP.ColumnStylePropertiesArchive#4` | `min_horizontal_inset` | Native | Minimum horizontal inset. |
| `TSWP.ColumnStylePropertiesArchive#5` | `vertical_alignment` | Native | Vertical alignment within the column. Top 0, middle 1, bottom 2, justify 3. |
| `TSWP.ColumnStylePropertiesArchive#6` | `columns_null` | Layout | Reset the columns. |
| `TSWP.ColumnStylePropertiesArchive#7` | `columns` | Native | Column count and spacing or individual widths. |
| `TSWP.ColumnStylePropertiesArchive#8` | `margins_null` | Layout | Reset margins. |
| `TSWP.ColumnStylePropertiesArchive#9` | `margins` | Native | Margins surrounding the layout. |
| `TSWP.ColumnStylePropertiesArchive#10` | `padding_null` | Layout | Reset padding. |
| `TSWP.ColumnStylePropertiesArchive#11` | `padding` | Native | Inner padding. |
| `TSWP.ColumnStylePropertiesArchive#12` | `writing_direction` | Native | Text direction values for this style. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ColumnsArchive#1` | `equal_columns` | Native | Uniform columns with one shared gap. |
| `TSWP.ColumnsArchive#2` | `non_equal_columns` | Layout | Individually sized columns. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ColumnsArchive.EqualColumnsArchive#1` | `count` | Native | Number of columns. |
| `TSWP.ColumnsArchive.EqualColumnsArchive#2` | `gap` | Native | Gap between successive columns. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ColumnsArchive.NonEqualColumnsArchive#1` | `first` | Layout | First column width. |
| `TSWP.ColumnsArchive.NonEqualColumnsArchive#2` | `following` | Layout | Remaining columns paired with their preceding gap. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ColumnsArchive.NonEqualColumnsArchive.GapWidthArchive#1` | `gap` | Layout | Gap before this column. |
| `TSWP.ColumnsArchive.NonEqualColumnsArchive.GapWidthArchive#2` | `width` | Layout | Width of this column. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.PaddingArchive#1` | `left` | Native | Left inset. |
| `TSWP.PaddingArchive#2` | `top` | Native | Top inset. |
| `TSWP.PaddingArchive#3` | `right` | Native | Right inset. |
| `TSWP.PaddingArchive#4` | `bottom` | Native | Bottom inset. |

## Drop caps

Type 10024 resolves through the stylesheet like other text styles.
Its embedded style metadata can point back to the sheet even if the
outer message's object reference list omits that edge. Inside the
shape fill, an image can introduce a data reference. An object copier
needs to visit both kinds of reference.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.DropCapStyleArchive#1` | `super` | Native | Shared style metadata with stylesheet reference. |
| `TSWP.DropCapStyleArchive#10` | `override_count` | Native | Override count. |
| `TSWP.DropCapStyleArchive#11` | `char_properties` | Native | Character properties for the enlarged initial. |
| `TSWP.DropCapStyleArchive#12` | `drop_cap_properties` | Native | Size, surrounding shape and wrap settings. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.DropCapStylePropertiesArchive#1` | `drop_cap` | Native | Configuration of the enlarged initial. |
| `TSWP.DropCapStylePropertiesArchive#3` | `drop_cap_shape_stroke` | Native | Stroke around the optional shape. |
| `TSWP.DropCapStylePropertiesArchive#4` | `drop_cap_shape_fill_null` | Layout | Reset the shape fill. |
| `TSWP.DropCapStylePropertiesArchive#5` | `drop_cap_shape_fill` | Native | Interior paint of the shape. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.DropCapArchive#1` | `type` | Native | Initial type. Text 0, shape 1, image 2. |
| `TSWP.DropCapArchive#2` | `number_of_lines` | Native | Total lines spanned, default 3. |
| `TSWP.DropCapArchive#3` | `number_of_raised_lines` | Native | Lines raised above the start of the paragraph, default zero. |
| `TSWP.DropCapArchive#4` | `deprecated_outdent` | Layout | Older single-precision outdent. |
| `TSWP.DropCapArchive#5` | `deprecated_padding` | Layout | Older single-precision padding. |
| `TSWP.DropCapArchive#6` | `wrap_type` | Native | Wrap around the rectangle 0, follow the contour 1, or no wrap 2. |
| `TSWP.DropCapArchive#7` | `shape_enabled` | Native | Whether to draw the enclosing shape. |
| `TSWP.DropCapArchive#8` | `deprecated_corner_radius` | Layout | Older single-precision corner radius. |
| `TSWP.DropCapArchive#9` | `deprecated_character_scale` | Layout | Older single-precision character scale. |
| `TSWP.DropCapArchive#10` | `number_of_characters` | Native | Count of leading characters, default one. |
| `TSWP.DropCapArchive#11` | `outdent` | Native | Horizontal outdent as a double. |
| `TSWP.DropCapArchive#12` | `padding` | Native | Padding around the initial as a double. |
| `TSWP.DropCapArchive#13` | `corner_radius` | Native | Radius of rounded corners as a double. |
| `TSWP.DropCapArchive#14` | `character_scale` | Native | Scale of the characters as a double, default 1. |

## Table of contents

The source paragraph style and the style used in the generated list
are separate references. A heading can occur in the document without
being selected for this particular contents list.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.TOCSettingsArchive#1` | `toc_name` | Native | Name of the contents list. |
| `TSWP.TOCSettingsArchive#2` | `toc_scope` | Native | Scope of the source paragraphs. |
| `TSWP.TOCSettingsArchive#3` | `entries` | Native | Inclusion settings by source paragraph style. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.TOCSettingsArchive.TOCEntryData#1` | `paragraph_style` | Native | Style of the source paragraph, type 2022. |
| `TSWP.TOCSettingsArchive.TOCEntryData#2` | `toc_entry_style` | Native | Presentation style of the generated entry, type 2026. |
| `TSWP.TOCSettingsArchive.TOCEntryData#3` | `show_in_toc` | Native | Include paragraphs of this style in the list. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.TOCEntryStyleArchive#1` | `super` | Native | Paragraph appearance for an entry. |
| `TSWP.TOCEntryStyleArchive#2` | `toc_properties` | Native | Settings specific to the entry's page number. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.TOCEntryStylePropertiesArchive#1` | `page_number_style_null` | Native | Clear the page-number style. |
| `TSWP.TOCEntryStylePropertiesArchive#2` | `page_number_style` | Layout | Explicit page-number style reference. |
| `TSWP.TOCEntryStylePropertiesArchive#3` | `show_page_number` | Native | Whether the entry shows a page number. |
