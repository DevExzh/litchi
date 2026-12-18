# Pages

Open object 1 of `Index/Document.iwa` as `TP.DocumentArchive` (type
10000). Resolve the stylesheet, settings and body independently. Scanning
for the first text storage is unreliable. A blank word-processing file can
contain a body and eighteen empty header and footer storages.

## Word processing or page layout

Read the settings object through tag 7 of the document. Its tag 1
controls whether the document has a flowing text body. An absent switch
defaults to enabled. An explicit false means a page-layout document can
keep an inactive body storage and even a section boundary at character
zero. Counting those physical objects would present a paragraph and
section that Pages does not show. Writing text there can change the file
without putting a single character on the page.

| Template | Body enabled | Visible sections | Page size in points | Orientation | Page templates |
| --- | --- | --- | --- | --- | --- |
| Blank | Yes | 1 | 612 × 792 | 0 | Absent |
| Blank Landscape | Yes | 1 | 792 × 612 | 1 | Absent |
| Blank Layout | No | 0 | 612 × 792 | 0 | One reference at tag 48 |

Each configuration has a single page. All three can carry the same body
reference, a body with its in-document bit set, an empty floating-drawable
container, and three section templates. Changing the facing-pages switch
on a blank document affects settings tag 34 independently of orientation,
page dimensions and body mode. For page layout, follow page groups and
templates for visible content. Preserve dormant body objects on save.

## Document and page coordinates

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.DocumentArchive#2` | `stylesheet` | Native | Document stylesheet (401). Resolve named styles here. |
| `TP.DocumentArchive#3` | `floating_drawables` | Native | Page-grouped floating drawables (10010). An empty container can still have an ID. |
| `TP.DocumentArchive#4` | `body_storage` | Native | Main body storage (2001). Follow its section and attachment tables. |
| `TP.DocumentArchive#5` | `section` | Layout | A section reference on the document. The body can also have a section table. |
| `TP.DocumentArchive#6` | `theme` | Native | Pages theme (10001), separate from the document stylesheet. |
| `TP.DocumentArchive#7` | `settings` | Native | Document settings (10012), including page mode and note placement. |
| `TP.DocumentArchive#11` | `deprecated_layout_state` | Layout | Older saved layout state. Preserve independently of the page dimensions. |
| `TP.DocumentArchive#12` | `deprecated_view_state` | Layout | Older view state. Treat page content and presentation state separately. |
| `TP.DocumentArchive#13` | `citation_records` | Layout | Catalog of citation records for references in the content. |
| `TP.DocumentArchive#14` | `toc_styles` | Layout | Table of contents style definitions. |
| `TP.DocumentArchive#15` | `super` | Native | Embedded common document record, including the parent archive structures. |
| `TP.DocumentArchive#16` | `change_sessions` | Layout | Change-tracking sessions associated with the document. |
| `TP.DocumentArchive#17` | `most_recent_change_session` | Layout | Points to the most recent change session. |
| `TP.DocumentArchive#20` | `drawables_zorder` | Native | Stacking order (10015). The body itself can appear in this list. |
| `TP.DocumentArchive#21` | `uses_single_header_footer` | Layout | Selects a shared header and footer arrangement. |
| `TP.DocumentArchive#30` | `page_width` | Native | Page width in points before applying the page scale. |
| `TP.DocumentArchive#31` | `page_height` | Native | Page height in points before applying the page scale. |
| `TP.DocumentArchive#32` | `left_margin` | Native | Inset of the body from the left page edge, in points. |
| `TP.DocumentArchive#33` | `right_margin` | Native | Inset of the body from the right page edge, in points. |
| `TP.DocumentArchive#34` | `top_margin` | Native | Inset of the body from the top of the page, in points. |
| `TP.DocumentArchive#35` | `bottom_margin` | Native | Inset of the body from the bottom of the page, in points. |
| `TP.DocumentArchive#36` | `header_margin` | Native | Header margin in points, distinct from the body's top margin. |
| `TP.DocumentArchive#37` | `footer_margin` | Native | Footer margin in points, distinct from the body's bottom margin. |
| `TP.DocumentArchive#38` | `page_scale` | Native | Page scale multiplier. A stored 1 represents unscaled dimensions. |
| `TP.DocumentArchive#39` | `lays_out_body_vertically` | Native | Sets the writing flow of the body to vertical when true. |
| `TP.DocumentArchive#40` | `change_tracking_enabled` | Native | Document-level change tracking switch. Markup display has separate settings. |
| `TP.DocumentArchive#41` | `tables_custom_format_list` | Layout | List of custom table formats available in this document. |
| `TP.DocumentArchive#42` | `orientation` | Native | Page orientation code. Portrait Letter stores 0 and landscape Letter stores 1. |
| `TP.DocumentArchive#43` | `printer_id` | Native | Saved printer identifier. It can be a single space. |
| `TP.DocumentArchive#44` | `paper_id` | Native | Paper identifier such as na-letter. The numeric dimensions are stored separately. |
| `TP.DocumentArchive#45` | `equation_environment` | Layout | Data reference to the environment used for equations. |
| `TP.DocumentArchive#46` | `show_in_bookmarks_list_paragraph_styles_property_initialized` | Native | Whether the paragraph-style bookmark-list property has been initialized. A blank document can already store true. |
| `TP.DocumentArchive#47` | `flow_info_container` | Native | Container for text flow information (2411). |
| `TP.DocumentArchive#48` | `page_templates` | Native | Reusable page templates (10017). Present on the blank page-layout document. |
| `TP.DocumentArchive#49` | `should_use_anchored_drawable_wrap_slop` | Native | Enables the extra wrapping allowance around anchored drawables. |
| `TP.DocumentArchive#50` | `merge_data` | Layout | Mail merge configuration and field mappings. |

Widths, heights, margins and scale use little-endian 32-bit floats.
For a portrait Letter page with width 612, height 792, and margins of
72 on each side, the body rectangle is 468 by 648 points at (72, 72).
Header and footer margins of 36 and 43.2 describe separate placements.
A stored 43.2 decodes to about 43.20000076. Recomputing margins from the
paper identifier can change the page.

## Settings

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.SettingsArchive#1` | `body` | Native | Enables the document body. Check it before treating a page as flowing prose. |
| `TP.SettingsArchive#2` | `headers` | Native | Enables page headers. |
| `TP.SettingsArchive#3` | `footers` | Native | Enables page footers. |
| `TP.SettingsArchive#4` | `preview` | Native | Controls preview generation. |
| `TP.SettingsArchive#5` | `copy_movies` | Native | Copy-movies preference for media placed in the document. |
| `TP.SettingsArchive#6` | `copy_assets` | Native | Copy-assets preference for placed resources. |
| `TP.SettingsArchive#7` | `placeholder_authoring` | Native | Enables placeholder authoring. |
| `TP.SettingsArchive#8` | `links_enabled` | Native | Enables links in the document. |
| `TP.SettingsArchive#9` | `hyphenation` | Native | Document-level automatic hyphenation. |
| `TP.SettingsArchive#10` | `use_ligatures` | Native | Enables ligatures at document scope. |
| `TP.SettingsArchive#11` | `toc_links_enabled` | Native | Enables links in the table of contents. |
| `TP.SettingsArchive#12` | `show_ct_markup` | Native | Shows markup for tracked changes. |
| `TP.SettingsArchive#13` | `show_ct_deletions` | Native | Shows tracked deletions. |
| `TP.SettingsArchive#14` | `ct_bubbles_visibility` | Native | Display mode for change-tracking bubbles. |
| `TP.SettingsArchive#15` | `change_bars_visible` | Native | Shows change bars. |
| `TP.SettingsArchive#16` | `format_changes_visible` | Native | Shows formatting changes. |
| `TP.SettingsArchive#17` | `annotations_visible` | Native | Shows annotations. |
| `TP.SettingsArchive#18` | `document_is_rtl` | Native | Document-wide right-to-left direction. |
| `TP.SettingsArchive#20` | `decimal_tab` | Native | Decimal alignment character used by decimal tabs. |
| `TP.SettingsArchive#21` | `language` | Native | Document language, for example en. |
| `TP.SettingsArchive#22` | `hyphenation_language` | Native | Hyphenation language. A present empty string occurs on new documents. |
| `TP.SettingsArchive#23` | `creation_locale` | Native | Creation locale, for example en_US. |
| `TP.SettingsArchive#24` | `last_locale` | Layout | Most recently recorded locale. |
| `TP.SettingsArchive#25` | `orig_template` | Native | Original template name, such as Blank. |
| `TP.SettingsArchive#26` | `creation_date` | Native | Creation timestamp string. Preserve the stored text and offset. |
| `TP.SettingsArchive#27` | `bibliography_format` | Layout | Bibliography formatting preference. |
| `TP.SettingsArchive#30` | `footnote_kind` | Native | Placement of notes. 0 selects footnotes, 1 document endnotes and 2 section endnotes. |
| `TP.SettingsArchive#31` | `footnote_format` | Native | Note marker scheme. 0 uses numbers, 1 Roman numerals and 2 symbols. Additional schemes are in FootnoteFormat. |
| `TP.SettingsArchive#32` | `footnote_numbering` | Native | Numbering sequence. 0 continues throughout, 1 restarts per page and 2 restarts per section. |
| `TP.SettingsArchive#33` | `footnote_gap` | Native | Gap between notes. A new word-processing document can store 10. |
| `TP.SettingsArchive#34` | `facing_pages` | Native | Selects facing pages. Section templates still control alternating headers. |
| `TP.SettingsArchive#40` | `section_authoring` | Native | Enables section authoring. |

## Sections and page furniture

For flowing text, walk the body storage's `table_section` at tag 17
in character order. A section starts **after** the U+0004 delimiter that
ends the preceding one. In a body with a delimiter at UTF-16 offset 44,
the next section entry is at 45. The two table entries can be encoded as

```text
0a 08 08 00 12 04 08 bf df 69
0a 08 08 2d 12 04 08 af e0 69
```

Here `0a 08` introduces an eight-byte entry. `08 2d` assigns character
index 45. `12 04` introduces a four-byte reference. Its tag 1 holds the
object identifier. The object at that ID is a section (10011). Its order
comes from the character index. See [Text and styles](text.md) for the
UTF-16 counting rule.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.SectionArchive#17` | `inherit_previous_header_footer` | Native | Inherits the previous section's header and footer when enabled. |
| `TP.SectionArchive#18` | `section_template_first_page_different` | Native | Enables a distinct first-page template for this section. |
| `TP.SectionArchive#19` | `section_template_even_odd_pages_different` | Native | Enables separate even and odd page templates. |
| `TP.SectionArchive#20` | `section_start_kind` | Native | Section start policy code. Preserve the code when moving the section. |
| `TP.SectionArchive#21` | `section_page_number_kind` | Native | Page numbering policy. Interpret the start value together with this code. |
| `TP.SectionArchive#22` | `section_page_number_start` | Native | Starting page number when the policy uses a supplied number. |
| `TP.SectionArchive#23` | `first_section_template_page` | Native | Template for a distinct first page (10143). |
| `TP.SectionArchive#24` | `even_section_template_page` | Native | Template for even pages (10143). |
| `TP.SectionArchive#25` | `odd_section_template_page` | Native | Template for odd pages (10143). |
| `TP.SectionArchive#26` | `name` | Native | Optional section name. It can read Blank even in the Blank Landscape template. |
| `TP.SectionArchive#28` | `section_template_first_page_hides_header_footer` | Native | Suppresses the first page's header and footer independently of template selection. |
| `TP.SectionArchive#29` | `user_defined_guide_storage` | Native | Page-to-guide map (10016) for this section. |
| `TP.SectionArchive#30` | `background_fill` | Layout | Section background fill in the shared drawing representation. |
| `TP.SectionArchive#31` | `section_hyperlink_uuid` | Native | Section link identity. A blank landscape template can supply a two-part UUID before the user adds any links. |

Tags 1 through 16 on the section describe an older arrangement. Keep
them separate from the document margins and template references. First,
even and odd templates can all be present when the switches for distinct
pages are false. Template presence alone does not determine visibility.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.SectionTemplateArchive#1` | `headers` | Native | Ordered header text storages. A three-slot arrangement has three references. |
| `TP.SectionTemplateArchive#2` | `footers` | Native | Ordered footer text storages. These can have the same storage kind as headers. |
| `TP.SectionTemplateArchive#3` | `section_template_drawables` | Layout | Drawables belonging to this section template. |
| `TP.SectionTemplateArchive#4` | `page_template_uuidpath` | Native | UUID path associating the template with a page template. |

A footer can carry the same `TSWP.StorageArchive.kind` of 1 as a header.
The enclosing reference determines its role.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.UserDefinedGuideMapArchive#1` | `user_defined_guide_storages` | Native | Per-page entries that point to guide collections. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.UserDefinedGuideMapArchive.UserDefinedGuide#1` | `page_index` | Native | Page index within the map. |
| `TP.UserDefinedGuideMapArchive.UserDefinedGuide#2` | `guide_storage` | Native | Guide storage reference (3047). An empty collection is valid. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.PageTemplateArchive#1` | `name` | Native | Display name of this reusable page template. |
| `TP.PageTemplateArchive#2` | `section_template_drawables` | Layout | Drawables contributed by the template. |
| `TP.PageTemplateArchive#3` | `placeholder_drawables` | Layout | Tagged placeholders with their stacking positions. |
| `TP.PageTemplateArchive#4` | `headers_footers_match_previous_page` | Native | Uses the previous page's headers and footers. |
| `TP.PageTemplateArchive#5` | `hide_headers_footers` | Native | Hides header and footer content for this template. |
| `TP.PageTemplateArchive#6` | `background_fill` | Layout | Template background in shared drawing fill format. |
| `TP.PageTemplateArchive#7` | `guide_storage` | Native | Template guides (3047), separate from the guide map of the stored section. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.PageTemplateArchive.TagDrawablePair#1` | `tag` | Layout | Tag used to associate a placeholder with its content. |
| `TP.PageTemplateArchive.TagDrawablePair#2` | `drawable` | Layout | Reference to the placeholder drawable. |
| `TP.PageTemplateArchive.TagDrawablePair#3` | `z_index` | Layout | Position in the template's stacking order. |

## Attached and floating objects

A U+FFFC placeholder consumes one UTF-16 unit. Find the attachment at the
same position in `TSWP.StorageArchive#9`. In `Plan 🎯\uFFFCNorth` the anchor
is at 7. The space precedes a two-unit emoji. The reference can lead
through a drawable attachment (2003) to a text box (2011) with its own
text storage or to a table (6000) with a [table model](tables.md).
A table's physical IWA member can be the calculation engine while its
drawing parent is the body.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.DrawableAttachmentArchive#1` | `drawable` | Native | Drawable at the inline marker. Resolve the target type before reading its content. |
| `TSWP.DrawableAttachmentArchive#2` | `h_offset_type` | Native | Horizontal offset mode. Zero occurs with a zero horizontal offset. |
| `TSWP.DrawableAttachmentArchive#3` | `h_offset` | Native | Horizontal adjustment as a float. |
| `TSWP.DrawableAttachmentArchive#4` | `v_offset_type` | Native | Vertical offset mode. Interpret separately from the horizontal mode. |
| `TSWP.DrawableAttachmentArchive#5` | `v_offset` | Native | Vertical adjustment as a float. |

For a floating object, start at `TP.DocumentArchive#3` instead. Resolve
each reference before applying the stacking order. Avoid counting an
object again because it appears in two indexes.

In `test-data/iwork/pages/floating-text.pages`, the root references
a type 10010 list at object 1732260. Page zero contains three type
2011 shapes in field 4. Only the first two contribute text.

| Object | Role | Owned text storage | Text in field 3 |
| --- | --- | --- | --- |
| 1732644 | Text box | 1732647 | `TEXT_BOX_rot30` |
| 1732663 | Shape | 1732666 | `SHAPE_rot30` |
| 1732679 | Straight line | 1732682 | Empty |

The z-order record also lists all three drawings after the inactive
body. The body is still present with a section and its in-document bit
set. `TP.SettingsArchive#1` is false. In a word-processing document
the same page list can coexist with an active text story. Page drawings
take no UTF-16 position in that story.

```sh
src=test-data/iwork/pages/floating-text.pages
python3 -m tools.iwork links "$src" --type 10010
python3 -m tools.iwork inspect "$src" --object 1732647 --find text
```

In `test-data/iwork/pages/floating-table.pages` the second drawing
on page zero is a table. The page group lives in `Index/Document.iwa`,
the table and its model in a calculation-engine member, the cells in a
tile and the strings in a data list. Object IDs span component boundaries.

| Starting point | Embedded path | Target |
| --- | --- | --- |
| Page group | `4[1] → 1 → 1` | 1732687, type 6000, table drawable |
| Table drawable | `2 → 1` | 1732690, type 6001, table model |
| Table model | `4 → 4 → 1` | 1732664, type 6005, string list |

The four v5 cells have flags `0x00021008`. The word at offset 12
in each cell selects a string by key. In row order the keys are
1, 2, 3 and 4. B1 and B2 retain their complete strings `TINY_B1`
and `TINY_B2` even though the second column extends beyond the right
edge of this page. Read the [cell layout](cells.md) and
[table lists](tables.md) to recover the values.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.FloatingDrawablesArchive#1` | `page_groups` | Native | Drawables grouped by their owning page. |
| `TP.FloatingDrawablesArchive#2` | `drawable_tag_pairs` | Layout | Pairs associating drawable references with tags. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.FloatingDrawablesArchive.PageGroup#1` | `page_index` | Native | Zero-based page index for these entries. |
| `TP.FloatingDrawablesArchive.PageGroup#2` | `background_drawables` | Layout | Background entries for this page. |
| `TP.FloatingDrawablesArchive.PageGroup#3` | `foreground_drawables` | Layout | Foreground entries for this page. |
| `TP.FloatingDrawablesArchive.PageGroup#4` | `drawables` | Native | Entries held in the combined page list. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.FloatingDrawablesArchive.DrawableEntry#1` | `drawable` | Native | Reference to the underlying drawing object. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.DrawablesZOrderArchive#1` | `drawables` | Native | Ordered references for stacking. A blank document can contain only the body. |

## Notes and generated text

For a note, look for U+000E in the body and the matching index in
`TSWP.StorageArchive#16`. Follow the reference to a note attachment
(2008), then its contained storage (2001, kind 2). Two consecutive
references can occupy adjacent body positions. Each has its own storage.

In `footnote-text.iwa`, the body storage 1732536 has a marker at
UTF-16 offset 58. The corresponding entry points to object 1733501.
The attachment's field 2 points to storage 1732659. Read the three
objects together to distinguish the anchor text from the note itself.

```sh
python3 -m tools.iwork inspect test-data/iwork/pages/footnote-text.iwa --app pages --find table_footnote
python3 -m tools.iwork inspect test-data/iwork/pages/footnote-text.iwa --app pages --object 1733501
python3 -m tools.iwork inspect test-data/iwork/pages/footnote-text.iwa --app pages --object 1732659 --find 'text#3'
```

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.FootnoteReferenceAttachmentArchive#1` | `super` | Native | Shared textual attachment attributes. This embedded message can be present with zero bytes even though the following storage link is populated. |
| `TSWP.FootnoteReferenceAttachmentArchive#2` | `contained_storage` | Native | Reference to the note's own text storage. |
| `TSWP.FootnoteReferenceAttachmentArchive#3` | `custom_mark_string` | Layout | Custom marker text when the generated numbering is overridden. |

The note text can start with U+FFFC followed by a space. The note
storage's attachment table at tag 9 associates position zero with the
generated mark (2004). Leave the marker, space and attachment aligned
when replacing the note's visible prose.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.TextualAttachmentArchive#1` | `string_equivalent` | Native | Text equivalent of the generated item. An explicit empty string can accompany a generated note mark. |
| `TSWP.TextualAttachmentArchive#2` | `kind` | Native | Generated item kind. 0 is page number, 1 page count and 2 the mark inside a note. |

Footnotes, document endnotes and section endnotes share this graph.
Read `TP.SettingsArchive#30` to distinguish them. Marker format and
numbering resets have separate switches. Converting a body placeholder
to a literal digit loses the reference to the note.

## Mail merge

A Pages document can refer to a separate Numbers document. Its table
UUID is a stable identifier in that external document. Do not interpret
it as an IWA object ID or automatically open a saved URL or bookmark.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.MailMergeSettingsArchive#1` | `substitute_closest` | Layout | Allows substitution of a close match for a merge field. |
| `TP.MailMergeSettingsArchive#2` | `data_has_header_row` | Layout | Indicates whether the source data includes a header row. |
| `TP.MailMergeSettingsArchive#3` | `current_data_source` | Layout | Selects Contacts (0) or Numbers (1) as the current source. |
| `TP.MailMergeSettingsArchive#4` | `contacts_group_identifier` | Layout | Identifier of the selected Contacts group. |
| `TP.MailMergeSettingsArchive#5` | `numbers_document_url` | Layout | Stored URL of a Numbers document. |
| `TP.MailMergeSettingsArchive#6` | `numbers_table_uuid` | Layout | UUID of its source table. |
| `TP.MailMergeSettingsArchive#7` | `numbers_bookmark_data` | Layout | Opaque bookmark data for the Numbers file. |
| `TP.MailMergeSettingsArchive#8` | `numbers_data_source` | Layout | Description of the selected Numbers data source. |
| `TP.MailMergeSettingsArchive#9` | `merging_numbers_data_source` | Layout | Numbers source associated with an in-progress merge. |
| `TP.MailMergeSettingsArchive#10` | `contacts_fields_map` | Layout | Matching keys and merge field definitions for Contacts. |
| `TP.MailMergeSettingsArchive#11` | `numbers_fields_map` | Layout | Matching keys and merge field definitions for Numbers. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.MailMergeSettingsArchive.NumbersDataSourceArchive#1` | `bookmark_data` | Layout | Serialized bookmark for locating the source document. |
| `TP.MailMergeSettingsArchive.NumbersDataSourceArchive#2` | `table_uuid` | Layout | UUID selecting the table inside that document. |
| `TP.MailMergeSettingsArchive.NumbersDataSourceArchive#3` | `merge_field_types` | Layout | Merge field types exposed by the source. |
| `TP.MailMergeSettingsArchive.NumbersDataSourceArchive#4` | `document_uuid` | Layout | UUID identifying the source document. |

## Saved pagination

The Pages document embeds `TSA.DocumentArchive` at tag 15. Its tag 5
references type 210 (`TSK.ViewStateArchive`). Follow that object's
tag 1 to the Pages view-state root, type 10147. This root has separate
links for layout and editor state. The layout link is optional.
The presence of a layout object elsewhere in the package is insufficient
to establish that the document still uses it.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.ViewStateRootArchive#1` | `layout_state` | Native | Link to type 10131, a saved layout. It can be absent after a change to the document. |
| `TP.ViewStateRootArchive#2` | `view_state` | Native | Link to type 10133, the editor state. It can remain when the layout link is gone. |

A layout is derived from text and formatting. For an edit that changes
line wrapping, a previously correct page range may be stale even when
the number of characters is unchanged. If the layout cannot be recomputed,
invalidate the layout link and its corresponding header references.
Keep the UI link, and remove obsolete package previews. A detached
layout record can survive for compatibility. Read the body through
document tag 4, independently of any cached ranges.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.LayoutStateArchive#1` | `section_index` | Native | Section position of the layout pass. A completed one-section document can store 1. |
| `TP.LayoutStateArchive#2` | `section_page_index` | Native | Page position within that section. The completed example stores 0. |
| `TP.LayoutStateArchive#3` | `document_page_index` | Native | Page position in the document. It can equal the page count after layout. |
| `TP.LayoutStateArchive#4` | `last_page_count` | Native | Last computed page count, including pages created by a form feed. |
| `TP.LayoutStateArchive#5` | `section_hints` | Native | Saved section layouts in order. |
| `TP.LayoutStateArchive#6` | `body_length` | Native | Length of the laid-out body in UTF-16 code units. |
| `TP.LayoutStateArchive#7` | `missing_fonts` | Layout | Missing-font information associated with layout. |
| `TP.LayoutStateArchive#8` | `os_version` | Native | Operating-system version code stored with the layout. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.SectionHintArchive#1` | `page_hints` | Native | Page descriptions in section order. |
| `TP.SectionHintArchive#2` | `start_page_index` | Native | Starting page index in the document. The first section starts at 0. |

### Page boundaries

A portrait page of 612 × 792 points with 72-point margins leaves a
468 × 648 text area. A landscape page reverses the two dimensions.
The following ranges are (start, length) in UTF-16 units. Line counts
are laid-out fragments from target tag 7. They can differ from the
number of paragraphs in the storage.

| Body text | Pages | Target ranges | Lines per target | Ends at an explicit break |
| --- | --- | --- | --- | --- |
| `A\r\nB` | 1 | (0, 4) | 3 | No |
| `A\u2028B` | 1 | (0, 3) | 2 | No |
| `A\u2029B` | 1 | (0, 3) | 2 | No |
| `A\fB` | 2 | (0, 2), (2, 1) | 1, 1 | Yes, then no |
| `A🪴B\rC😀D\rE𐐷F\rG🧪H` | 1 | (0, 19) | 4 | No |

In the form-feed example the first target has `end_of_layout = false`
and `terminated_by_break = true`. The second reverses both flags.
The break belongs to the first range. The last example has 15 Unicode
scalars, of which four occupy two UTF-16 units each.

#### Natural page breaks

Consider a four-page body with one column, no explicit breaks and
no attachments. The first 104 paragraphs take 37 UTF-16 units each,
including their terminating CR. A marked paragraph follows at offset
3848. Inserting 14 paragraphs of 38 units each moves its start to
4380. The body length changes from 3910 to 4442, while the page count
stays at four. The following intervals are half-open, from target tag 3.

| Page | Original interval | After insertion | Line fragments before and after |
| --- | --- | --- | --- |
| 1 | `[0, 1295)` | `[0, 1295)` | 35 and 35 |
| 2 | `[1295, 2590)` | `[1295, 2590)` | 35 and 35 |
| 3 | `[2590, 3887)` | `[2590, 3886)` | 35 and 35 |
| 4 | `[3887, 3910)` | `[3886, 4442)` | 1 and 15 |

The marked paragraph is on page 3 in the first layout and page 4
in the second. The intervals agree with the printed pages. Each target
has origin (0, 0) relative to the 468 × 648 body frame. In these two
layouts the anchored range equals the text range, all targets have
`terminated_by_break = false` and only the last has `end_of_layout = true`.
The page hints have no child list. The page column and row pairs
(0, 0), (1, 0), (0, 1), (1, 1) describe the saved page arrangement.
They say nothing about the number of text columns in a frame.

#### Inactive targets

A Page Layout template can have a page of kind 6 with target origin
(positive infinity, positive infinity), size (0, 0), zero columns and
zero lines. This is a saved placeholder for a body without flowing
text. Do not convert its non-finite origin to a canvas coordinate.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.PageHintArchive#1` | `page_kind` | Native | Page kind. Text is 1 and page layout is 6. Other codes include filler 2, orphan 3, endnote 4 and dirty 5. |
| `TP.PageHintArchive#2` | `target_hints` | Native | Targets describing laid-out text frames on this page. |
| `TP.PageHintArchive#3` | `footnote_auto_number_range` | Native | Range for automatic footnote numbering. |
| `TP.PageHintArchive#4` | `footnote_layout_range` | Native | Range used in footnote layout. Keep separate from the numbering range. |
| `TP.PageHintArchive#6` | `first_child_hint` | Layout | Earlier first-child reference. |
| `TP.PageHintArchive#7` | `last_child_hint` | Layout | Earlier last-child reference. |
| `TP.PageHintArchive#8` | `anchored_attachments_map` | Native | Anchored positions indexed by paths of persistent drawable identities. |
| `TP.PageHintArchive#10` | `version_number` | Native | Layout hint version. A Pages 14.4 text page can carry 53. |
| `TP.PageHintArchive#11` | `platform_id` | Native | Platform code. The same Mac page carries 3. |
| `TP.PageHintArchive#12` | `child_hints` | Native | Ordered child layout hints, including empty placeholders of type 10166 and table hints of type 6198. |
| `TP.PageHintArchive#13` | `partitioned_attachment_uuids` | Native | Persistent IDs of attachments partitioned by the layout engine. |
| `TP.PageHintArchive#14` | `text_flows` | Layout | Links to additional text flows. |
| `TP.PageHintArchive#15` | `flow_hints` | Layout | Layout hints for additional flows. |
| `TP.PageHintArchive#17` | `page_side` | Layout | Page side. Unknown is 0, left 1 and right 2. |
| `TP.PageHintArchive#18` | `page_column` | Native | Page column in the saved layout. The two-page form-feed example uses 0 then 1. |
| `TP.PageHintArchive#19` | `page_row` | Native | Page row in the saved layout. Both pages in that example use 0. |
| `TP.PageHintArchive#20` | `topic_number_hints` | Native | Topic-numbering hints, sometimes an empty embedded message. |
| `TP.PageHintArchive#21` | `flow_topic_number_hints` | Layout | Topic-numbering hints for additional flows. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.TargetHintArchive#1` | `frame_origin` | Layout | Earlier frame origin with single-precision components. |
| `TP.TargetHintArchive#2` | `frame_size` | Layout | Earlier frame size with single-precision components. |
| `TP.TargetHintArchive#3` | `range` | Native | Text covered by this target as a UTF-16 start and length. |
| `TP.TargetHintArchive#4` | `next_widow_pulls_down_from_char_index` | Native | Character position affecting widow handling. It can equal the exclusive end of the target. |
| `TP.TargetHintArchive#5` | `anchored_range` | Native | Range used for positioning anchored content. |
| `TP.TargetHintArchive#6` | `column_count` | Native | Number of text columns. Zero occurs for an inactive body. |
| `TP.TargetHintArchive#7` | `line_fragment_count` | Native | Number of laid-out line fragments. A soft line break increases this count. |
| `TP.TargetHintArchive#8` | `double_origin` | Native | Double-precision frame origin relative to the layout area. |
| `TP.TargetHintArchive#9` | `double_size` | Native | Double-precision frame size in points. |
| `TP.TargetHintArchive#10` | `end_of_layout` | Native | Whether continuous layout ends at this target. |
| `TP.TargetHintArchive#11` | `last_line_is_empty_and_has_list_label` | Native | Whether the final line is empty but shows a list label. |
| `TP.TargetHintArchive#12` | `text_is_vertical` | Native | Vertical text orientation. |
| `TP.TargetHintArchive#13` | `terminated_by_break` | Native | Whether an explicit break terminated this target. |

### Children and anchors

A mixed text and table example has two pages. The first page's child list
is `[10166, 6198]` by type. The second is `[6198, 10166]`. The empty
`TP.NullChildHintArchive` entries occupy positions in the list. A 6198
entry is a [table fragment](tables.md#fitting-and-pagination) with
a cell range and a maximum size. It has a different payload from the
inline page hint containing the child list.

The first page also stores a two-UUID path and the double-precision
point (125.47265625, 96). Keep the path together. An identity on its
own may belong to one of several nested drawing containers.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.AnchorPosArchive#1` | `attachment` | Layout | Earlier direct attachment reference. |
| `TP.AnchorPosArchive#2` | `position` | Layout | Earlier single-precision position. |
| `TP.AnchorPosArchive#3` | `drawable_uuid_path` | Native | Ordered identities leading to the anchored drawable. |
| `TP.AnchorPosArchive#4` | `double_position` | Native | Double-precision anchor position. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.DoublePoint#1` | `x` | Native | Horizontal point coordinate in the owning layout space. |
| `TP.DoublePoint#2` | `y` | Native | Vertical point coordinate in the owning layout space. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.DoubleSize#1` | `width` | Native | Width in points. |
| `TP.DoubleSize#2` | `height` | Native | Height in points. |

## Editor state

A saved view can use a scale of 1.25 with scale mode 0 and page-view
state 0 for both a facing-pages document and a single-sided document.
Use the document settings to determine the page arrangement for print.
The view fields below describe the editor session.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.UIStateArchive#1` | `OBSOLETE_view_scale` | Layout | Earlier scale field. |
| `TP.UIStateArchive#2` | `visible_rect_origin` | Native | Origin of the visible portion of the canvas. |
| `TP.UIStateArchive#3` | `OBSOLETE_landscape` | Layout | Earlier landscape view flag. |
| `TP.UIStateArchive#4` | `selection` | Layout | Earlier direct selection reference. |
| `TP.UIStateArchive#5` | `selection_model` | Layout | Earlier selection model reference. |
| `TP.UIStateArchive#6` | `section_template_drawables_selectable` | Native | Whether section template drawables are selectable. |
| `TP.UIStateArchive#7` | `visible_rect_size` | Native | Size of the visible canvas rectangle. |
| `TP.UIStateArchive#8` | `chart_ui_state` | Native | Chart editing state. |
| `TP.UIStateArchive#9` | `ruler_visible` | Native | Visibility of the ruler. |
| `TP.UIStateArchive#10` | `layout_borders_visible` | Native | Visibility of layout borders in the editor. |
| `TP.UIStateArchive#11` | `word_count_hud_visible` | Native | Visibility of the floating word-count display. |
| `TP.UIStateArchive#12` | `shows_comments` | Native | Whether comments are shown in the view. |
| `TP.UIStateArchive#13` | `shows_page_navigator` | Native | Visibility of the page navigator. |
| `TP.UIStateArchive#14` | `view_scale_mode` | Native | Scale mode. User-defined is 0 and fit width is 1. |
| `TP.UIStateArchive#15` | `view_scale` | Native | Scale factor. A value of 1.25 means 125 percent. |
| `TP.UIStateArchive#16` | `window_frame_origin` | Native | Origin of the editor window frame. |
| `TP.UIStateArchive#17` | `window_frame_size` | Native | Size of the editor window frame. |
| `TP.UIStateArchive#18` | `selected_inspector_switch_segment_identifier` | Native | Identifier of the selected inspector segment. |
| `TP.UIStateArchive#19` | `inspector_hidden` | Native | Whether the inspector is hidden. |
| `TP.UIStateArchive#20` | `word_count_hud_type` | Native | Metric selected for the word-count display. |
| `TP.UIStateArchive#21` | `word_count_hud_x_position` | Native | Horizontal placement of the word-count display. |
| `TP.UIStateArchive#22` | `word_count_hud_y_position` | Native | Vertical placement of the word-count display. |
| `TP.UIStateArchive#23` | `show_user_defined_guides` | Native | Whether user guides are shown. |
| `TP.UIStateArchive#24` | `should_show_comment_sidebar` | Native | Visibility of the comment sidebar. |
| `TP.UIStateArchive#25` | `compatibility_selection_path` | Native | Compatibility selection path. Its entries can differ from the current path at tag 47. |
| `TP.UIStateArchive#26` | `shows_ctmarkup` | Native | Show change-tracking markup in the view. |
| `TP.UIStateArchive#27` | `shows_ctdeletions` | Native | Show tracked deletions in the view. |
| `TP.UIStateArchive#28` | `change_tracking_paused` | Native | Whether change tracking is paused. |
| `TP.UIStateArchive#29` | `compatibility_2_selection_path` | Layout | Additional compatibility selection path. |
| `TP.UIStateArchive#30` | `filtered_author_name` | Layout | Name used to filter annotations by author. |
| `TP.UIStateArchive#31` | `view_scale_mode_ios` | Native | Mobile scale mode. Zero denotes undefined. |
| `TP.UIStateArchive#32` | `filtered_author` | Layout | Reference to a selected author filter. |
| `TP.UIStateArchive#33` | `page_view_state` | Native | Page view. One page is 0 and two pages is 1. |
| `TP.UIStateArchive#34` | `pencil_annotations_hidden` | Native | Whether pencil annotations are hidden. |
| `TP.UIStateArchive#35` | `freehand_drawing_toolkit_state` | Native | Link to freehand drawing tool settings, type 3091. |
| `TP.UIStateArchive#36` | `presentation_auto_scroll_speed` | Layout | Auto-scroll speed for presentation. |
| `TP.UIStateArchive#37` | `selection_path_transformer` | Layout | Transformer for selection paths. |
| `TP.UIStateArchive#38` | `shows_toc_navigator` | Native | Visibility of the table of contents navigator. |
| `TP.UIStateArchive#39` | `show_user_defined_page_template_guides` | Native | Visibility of user-defined page-template guides. |
| `TP.UIStateArchive#40` | `editing_disabled` | Native | Whether editing in this view is disabled. |
| `TP.UIStateArchive#41` | `pencil_annotation_ui_state` | Native | Link to annotation tool settings, type 258. |
| `TP.UIStateArchive#42` | `shows_flow_mode` | Native | Whether the flow view is shown. |
| `TP.UIStateArchive#43` | `mail_merge_settings` | Layout | Saved mail merge options. |
| `TP.UIStateArchive#44` | `shows_activity_stream` | Native | Visibility of the activity stream. |
| `TP.UIStateArchive#45` | `toc_or_page_nav_width` | Native | Width of the page or table of contents navigator. |
| `TP.UIStateArchive#46` | `activity_or_annotation_width` | Native | Width of the activity or annotation area. |
| `TP.UIStateArchive#47` | `selection_path` | Native | Current selection path, ordered from outer context to the selected element. |
| `TP.UIStateArchive#48` | `flow_mode_font_scale` | Layout | Font scale in flow view. |

### Canvas selections

Follow the current selection path when it exists. For example, the
Blank template can retain a compatibility selection with a range
(4294967295, 0) alongside a current one with range (0, 0). The first
uses `0xffffffff` for an unset position. The second has a caret at
the start of the body. Applying the first as an array index would
exceed the length of that body. The Blank Layout example has the
compatibility path alone.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.CanvasSelectionArchive#1` | `deprecated_type` | Native | Earlier selection type, often zero even when the current type is logical. |
| `TP.CanvasSelectionArchive#2` | `visual_definition_range` | Native | Visual range, with an unset position possible. |
| `TP.CanvasSelectionArchive#3` | `style_insertion_behavior` | Native | Behavior at a style boundary. Zero preserves the boundary, 1 grows left and 2 grows right. |
| `TP.CanvasSelectionArchive#4` | `caret_affinity` | Native | Caret affinity. Start is 0 and end is 1. |
| `TP.CanvasSelectionArchive#5` | `infos` | Layout | Directly selected objects. |
| `TP.CanvasSelectionArchive#6` | `excluded_infos` | Layout | Exclusions from the selection. |
| `TP.CanvasSelectionArchive#7` | `additional_infos` | Native | Additional selected objects, which can include images, charts or text boxes. |
| `TP.CanvasSelectionArchive#8` | `deprecated_container` | Layout | Earlier reference to the selection container. |
| `TP.CanvasSelectionArchive#9` | `leading_edge` | Native | Whether the active edge is the leading one. |
| `TP.CanvasSelectionArchive#10` | `leading_char_index` | Native | Character index at the leading edge, or the unset value. |
| `TP.CanvasSelectionArchive#11` | `type` | Native | Current selection type. Visual is 7 and logical is 8. |
| `TP.CanvasSelectionArchive#12` | `ranges` | Native | Selection spans, each stored as a location and length. |
