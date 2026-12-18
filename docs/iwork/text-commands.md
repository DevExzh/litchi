# Text fields, editing and undo

[Text storage](text.md) describes a string, its run tables and embedded
objects. A field can supply a replacement, a link or a value that
changes with the document. Preserve both the field and its association
with the text even when a cached display string exists.

A `TSWP.TextCommandArchive` links the storage at tag 2. Its embedded
undo transaction at tag 3 can carry multiple entries. Restore range
location and length occupy tags 4 and 5. Redo has a separate pair at
tags 6 and 7. Avoid computing new offsets from UTF-8 byte counts.

## Generated text and links

### `TSWP.ApplyPlaceholderTextCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ApplyPlaceholderTextCommandArchive#1` | `super` | Layout | Base command metadata. |
| `TSWP.ApplyPlaceholderTextCommandArchive#2` | `storage` | Layout | Reference to the text storage being edited. |
| `TSWP.ApplyPlaceholderTextCommandArchive#3` | `selection_range_location` | Layout | Start of the selected text range in storage text. |
| `TSWP.ApplyPlaceholderTextCommandArchive#4` | `selection_range_length` | Layout | Length of the selected text range in storage text. |
| `TSWP.ApplyPlaceholderTextCommandArchive#5` | `undo_transaction` | Layout | Text undo details for the replacement. |
| `TSWP.ApplyPlaceholderTextCommandArchive#6` | `script_tag` | Layout | Placeholder script tag applied to the selection. |

### `TSWP.ApplyRubyTextCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ApplyRubyTextCommandArchive#1` | `super` | Layout | Base command metadata. |
| `TSWP.ApplyRubyTextCommandArchive#2` | `storage` | Layout | Reference to the text storage being edited. |
| `TSWP.ApplyRubyTextCommandArchive#3` | `selection_range_location` | Layout | Start of the selected text range in storage text. |
| `TSWP.ApplyRubyTextCommandArchive#4` | `selection_range_length` | Layout | Length of the selected text range in storage text. |
| `TSWP.ApplyRubyTextCommandArchive#5` | `ruby_text` | Layout | Ruby annotation text applied to the selection. |
| `TSWP.ApplyRubyTextCommandArchive#6` | `undo_transaction` | Layout | Text undo details for the annotation. |

### `TSWP.BibliographySmartFieldArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.BibliographySmartFieldArchive#1` | `old_super` | Layout | Legacy placeholder-field wrapper retained for compatibility. |
| `TSWP.BibliographySmartFieldArchive#2` | `citation_records` | Layout | References to citation records used by the bibliography field. |
| `TSWP.BibliographySmartFieldArchive#3` | `super` | Layout | Common smart-field metadata. |
| `TSWP.BibliographySmartFieldArchive#4` | `localizable` | Layout | Whether the bibliography field can be localized. |

### `TSWP.BookmarkFieldArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.BookmarkFieldArchive#1` | `super` | Layout | Common smart-field metadata. |
| `TSWP.BookmarkFieldArchive#2` | `name` | Layout | Bookmark name. |
| `TSWP.BookmarkFieldArchive#3` | `ranged` | Layout | Whether the bookmark spans a range (integer boolean). |
| `TSWP.BookmarkFieldArchive#4` | `hidden` | Layout | Whether the bookmark is hidden (integer boolean). |

### `TSWP.CitationRecordArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.CitationRecordArchive#1` | `endnote_xml` | Layout | EndNote XML citation payload. |
| `TSWP.CitationRecordArchive#2` | `hide_author_names` | Layout | Whether author names are suppressed in the rendered citation. |
| `TSWP.CitationRecordArchive#3` | `hide_year` | Layout | Whether the year is suppressed in the rendered citation. |
| `TSWP.CitationRecordArchive#4` | `page_range` | Layout | Citation page or page-range text. |
| `TSWP.CitationRecordArchive#5` | `prefix` | Layout | Text placed before the rendered citation. |
| `TSWP.CitationRecordArchive#6` | `suffix` | Layout | Text placed after the rendered citation. |
| `TSWP.CitationRecordArchive#7` | `authors_string` | Layout | Rendered or user-supplied author string. |
| `TSWP.CitationRecordArchive#8` | `title` | Layout | Citation title. |
| `TSWP.CitationRecordArchive#9` | `year` | Layout | Citation year text. |
| `TSWP.CitationRecordArchive#10` | `type` | Layout | Citation source type. |

### `TSWP.CitationSmartFieldArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.CitationSmartFieldArchive#1` | `old_super` | Layout | Legacy placeholder-field wrapper retained for compatibility. |
| `TSWP.CitationSmartFieldArchive#2` | `citation_records` | Layout | References to citation records used by the field. |
| `TSWP.CitationSmartFieldArchive#3` | `super` | Layout | Common smart-field metadata. |
| `TSWP.CitationSmartFieldArchive#4` | `localizable` | Layout | Whether the citation field can be localized. |

### `TSWP.DateTimeSmartFieldArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.DateTimeSmartFieldArchive#1` | `super` | Layout | Common smart-field metadata. |
| `TSWP.DateTimeSmartFieldArchive#2` | `format` | Layout | Date/time display format string. |
| `TSWP.DateTimeSmartFieldArchive#3` | `locale_identifier` | Layout | Locale used to format the date and time. |
| `TSWP.DateTimeSmartFieldArchive#4` | `date_style` | Layout | Date formatter style. |
| `TSWP.DateTimeSmartFieldArchive#5` | `time_style` | Layout | Time formatter style. |
| `TSWP.DateTimeSmartFieldArchive#6` | `update_plan` | Layout | When the field updates (never, automatically or once). |
| `TSWP.DateTimeSmartFieldArchive#7` | `needs_update` | Layout | Whether the cached date/time needs refreshing. |
| `TSWP.DateTimeSmartFieldArchive#8` | `date` | Layout | Date/time value displayed by the field. |

### `TSWP.FilenameSmartFieldArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.FilenameSmartFieldArchive#1` | `super` | Layout | Common placeholder-field metadata. |
| `TSWP.FilenameSmartFieldArchive#2` | `display_flags` | Layout | Bit flags controlling filename display. |

### `TSWP.HyperlinkFieldArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.HyperlinkFieldArchive#1` | `super` | Layout | Common smart-field metadata. |
| `TSWP.HyperlinkFieldArchive#2` | `url_ref` | Layout | URL reference string for the hyperlink. |

### `TSWP.MergeFieldTypeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.MergeFieldTypeArchive#2` | `contacts_property` | Layout | Contacts property name for the merge field. |
| `TSWP.MergeFieldTypeArchive#3` | `contacts_key` | Layout | Contacts record key for the merge field. |
| `TSWP.MergeFieldTypeArchive#4` | `contacts_label` | Layout | Contacts display label for the merge field. |
| `TSWP.MergeFieldTypeArchive#5` | `table_key` | Layout | Table field key for the merge field. |

### `TSWP.MergeSmartFieldArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.MergeSmartFieldArchive#1` | `super` | Layout | Common placeholder-field metadata. |
| `TSWP.MergeSmartFieldArchive#2` | `contacts_property` | Layout | Contacts property name supplying the merge value. |
| `TSWP.MergeSmartFieldArchive#3` | `contacts_key` | Layout | Contacts record key supplying the merge value. |
| `TSWP.MergeSmartFieldArchive#4` | `contacts_label` | Layout | Contacts display label for the merge field. |
| `TSWP.MergeSmartFieldArchive#5` | `category` | Layout | Merge direction/category (to or from). |
| `TSWP.MergeSmartFieldArchive#6` | `requires_following_whitespace` | Layout | Whether following whitespace is required after the field. |
| `TSWP.MergeSmartFieldArchive#7` | `whitespace` | Layout | Whitespace text associated with the merge field. |
| `TSWP.MergeSmartFieldArchive#8` | `guid` | Layout | Merge-field identifier. |
| `TSWP.MergeSmartFieldArchive#9` | `table_key` | Layout | Table field key supplying the merge value. |
| `TSWP.MergeSmartFieldArchive#10` | `field_type` | Layout | Description of the merge field source type. |
| `TSWP.MergeSmartFieldArchive#11` | `has_custom_text` | Layout | Whether custom replacement text is present. |

### `TSWP.ModifyRubyTextCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ModifyRubyTextCommandArchive#1` | `super` | Layout | Base command metadata. |
| `TSWP.ModifyRubyTextCommandArchive#2` | `ruby_field` | Layout | Reference to the ruby field being changed. |
| `TSWP.ModifyRubyTextCommandArchive#3` | `ruby_text` | Layout | New ruby annotation text. |
| `TSWP.ModifyRubyTextCommandArchive#4` | `base_text` | Layout | Base text associated with the ruby annotation. |
| `TSWP.ModifyRubyTextCommandArchive#5` | `undo_transaction` | Layout | Undo details for the change. |

### `TSWP.PlaceholderSmartFieldArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.PlaceholderSmartFieldArchive#1` | `super` | Layout | Common smart-field metadata. |
| `TSWP.PlaceholderSmartFieldArchive#2` | `localizable` | Layout | Whether the placeholder field can be localized. |
| `TSWP.PlaceholderSmartFieldArchive#3` | `script_tag` | Layout | Script tag identifying the placeholder behavior. |

### `TSWP.RubyFieldArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.RubyFieldArchive#1` | `super` | Layout | Common smart-field metadata. |
| `TSWP.RubyFieldArchive#2` | `ruby_text` | Layout | Ruby annotation text. |

### `TSWP.SectionPlaceholderArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.SectionPlaceholderArchive#1` | `parent_storage` | Layout | Reference to the parent text storage for the section placeholder. |

### `TSWP.SmartFieldArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.SmartFieldArchive#1` | `text_attribute_uuid_string` | Layout | String UUID identifying the smart-field text attribute. |

### `TSWP.TOCSmartFieldArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.TOCSmartFieldArchive#1` | `super` | Layout | Common placeholder-field metadata. |
| `TSWP.TOCSmartFieldArchive#2` | `toc_entries` | Layout | TOC entries represented by the smart field. |

### `TSWP.TOCSmartFieldArchive.TOCEntry`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.TOCSmartFieldArchive.TOCEntry#1` | `bookmark_name` | Layout | Bookmark identifying the TOC target. |
| `TSWP.TOCSmartFieldArchive.TOCEntry#2` | `target_style` | Layout | Reference to the target paragraph style. |
| `TSWP.TOCSmartFieldArchive.TOCEntry#3` | `range` | Layout | Text range associated with the TOC target. |

### `TSWP.TateChuYokoFieldArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.TateChuYokoFieldArchive#1` | `super` | Layout | Common smart-field metadata. |

### `TSWP.UnsupportedHyperlinkFieldArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.UnsupportedHyperlinkFieldArchive#1` | `super` | Layout | Common placeholder-field metadata. |
| `TSWP.UnsupportedHyperlinkFieldArchive#2` | `url_ref` | Layout | Current URL reference string. |
| `TSWP.UnsupportedHyperlinkFieldArchive#3` | `url_original_ref` | Layout | Original URL reference string before normalization or conversion. |

### `TSWP.UpdateDateTimeFieldCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.UpdateDateTimeFieldCommandArchive#1` | `super` | Layout | Base text-command metadata. |
| `TSWP.UpdateDateTimeFieldCommandArchive#2` | `date_time_field` | Layout | Reference to the date/time smart field. |
| `TSWP.UpdateDateTimeFieldCommandArchive#3` | `date` | Layout | Replacement date/time value. |
| `TSWP.UpdateDateTimeFieldCommandArchive#4` | `date_style` | Layout | Date formatter style for the update. |
| `TSWP.UpdateDateTimeFieldCommandArchive#5` | `time_style` | Layout | Time formatter style for the update. |

## Contents and text flow

### `TSWP.AddFlowInfoCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.AddFlowInfoCommandArchive#1` | `super` | Layout | Base command metadata. |
| `TSWP.AddFlowInfoCommandArchive#2` | `flow_info_to_add` | Layout | Reference to the flow-info object being added. |
| `TSWP.AddFlowInfoCommandArchive#3` | `flow_info_archive` | Layout | Reference to the archived flow information used to undo or reconstruct the addition. |
| `TSWP.AddFlowInfoCommandArchive#4` | `undo_user_interface_identifier_to_restore` | Layout | User-interface identifier to restore during undo. |
| `TSWP.AddFlowInfoCommandArchive#5` | `undo_next_user_interface_identifier_to_restore` | Layout | Next flow user-interface identifier counter to restore during undo. |
| `TSWP.AddFlowInfoCommandArchive#6` | `working_undo_object` | Layout | Reference to temporary undo state for this operation. |

### `TSWP.FlowInfoArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.FlowInfoArchive#1` | `text_storage` | Layout | Reference to the text storage for the flow. |
| `TSWP.FlowInfoArchive#2` | `textboxes` | Layout | Text-box references in flow order. |
| `TSWP.FlowInfoArchive#3` | `user_interface_identifier` | Layout | User-interface identifier assigned to the flow. |

### `TSWP.ModifyTOCSettingsBaseCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ModifyTOCSettingsBaseCommandArchive#1` | `super` | Layout | Base command metadata. |
| `TSWP.ModifyTOCSettingsBaseCommandArchive#2` | `old_toc_settings` | Layout | Reference to the previous table-of-contents settings. |
| `TSWP.ModifyTOCSettingsBaseCommandArchive#3` | `new_toc_settings` | Layout | Reference to the replacement table-of-contents settings. |

### `TSWP.ModifyTOCSettingsForTOCInfoCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ModifyTOCSettingsForTOCInfoCommandArchive#1` | `super` | Layout | Base TOC-settings command metadata. |
| `TSWP.ModifyTOCSettingsForTOCInfoCommandArchive#2` | `toc_info_uuid_path` | Layout | UUID path identifying the table-of-contents object. |

### `TSWP.ModifyTOCSettingsPresetForThemeCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ModifyTOCSettingsPresetForThemeCommandArchive#1` | `super` | Layout | Base TOC-settings command metadata. |
| `TSWP.ModifyTOCSettingsPresetForThemeCommandArchive#2` | `theme` | Layout | Reference to the theme containing the TOC preset. |
| `TSWP.ModifyTOCSettingsPresetForThemeCommandArchive#3` | `preset_index` | Layout | Index of the TOC settings preset. |

### `TSWP.RemoveFlowInfoCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.RemoveFlowInfoCommandArchive#1` | `super` | Layout | Base command metadata. |
| `TSWP.RemoveFlowInfoCommandArchive#2` | `flow_info_uuid_path` | Layout | UUID path identifying the flow information. |
| `TSWP.RemoveFlowInfoCommandArchive#3` | `undo_object` | Layout | Reference to flow state saved for undo. |
| `TSWP.RemoveFlowInfoCommandArchive#4` | `undo_user_interface_identifier_to_restore` | Layout | User-interface identifier to restore during undo. |
| `TSWP.RemoveFlowInfoCommandArchive#5` | `undo_next_user_interface_identifier_to_restore` | Layout | Next flow user-interface identifier counter to restore during undo. |

### `TSWP.TOCAttachmentArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.TOCAttachmentArchive#1` | `super` | Layout | Base drawable attachment metadata. |

### `TSWP.TOCEntryInstanceArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.TOCEntryInstanceArchive#1` | `paragraph_index` | Layout | Index of the source paragraph. |
| `TSWP.TOCEntryInstanceArchive#2` | `page_number` | Layout | Page number containing the generated entry. |
| `TSWP.TOCEntryInstanceArchive#3` | `number_format` | Layout | Numeric format selector for the entry number. |
| `TSWP.TOCEntryInstanceArchive#4` | `heading` | Layout | Heading text displayed in the entry. |
| `TSWP.TOCEntryInstanceArchive#5` | `indexed_style` | Layout | Reference to the paragraph style indexed for this entry. |
| `TSWP.TOCEntryInstanceArchive#6` | `indexed_list_style` | Layout | Reference to the list style indexed for this entry. |
| `TSWP.TOCEntryInstanceArchive#7` | `indexed_list_start` | Layout | List-numbering start value for this entry. |
| `TSWP.TOCEntryInstanceArchive#8` | `indexed_paragraph_level` | Layout | Paragraph nesting level for this entry. |
| `TSWP.TOCEntryInstanceArchive#9` | `number_format_name` | Layout | Name of the number format. |

### `TSWP.TOCInfoArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.TOCInfoArchive#1` | `super` | Layout | Base shape information for the table-of-contents object. |
| `TSWP.TOCInfoArchive#2` | `toc_settings` | Layout | Reference to the table-of-contents settings. |
| `TSWP.TOCInfoArchive#3` | `toc_entry_data` | Layout | References to generated TOC entry data. |
| `TSWP.TOCInfoArchive#4` | `page_number_ranges` | Layout | Text ranges occupied by generated page numbers. |
| `TSWP.TOCInfoArchive#5` | `sync_toc_settings_with_toc_navigator` | Layout | Whether settings stay synchronized with the TOC navigator. |

### `TSWP.TOCLayoutHintArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.TOCLayoutHintArchive#1` | `charRange` | Layout | Character range associated with the TOC layout hint. |

### `TSWP.TSWPTOCPageNumberAttachmentArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.TSWPTOCPageNumberAttachmentArchive#1` | `super` | Layout | Base textual-attachment metadata. |
| `TSWP.TSWPTOCPageNumberAttachmentArchive#2` | `page_number` | Layout | Rendered page-number text. |
| `TSWP.TSWPTOCPageNumberAttachmentArchive#3` | `bookmark_name` | Layout | Bookmark identifying the page-number target. |

### `TSWP.UpdateFlowInfoCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.UpdateFlowInfoCommandArchive#1` | `super` | Layout | Base command metadata. |
| `TSWP.UpdateFlowInfoCommandArchive#2` | `command_mode` | Layout | Flow update mode (rearrange, add, remove or compensate). |
| `TSWP.UpdateFlowInfoCommandArchive#3` | `flow_info_uuid_path` | Layout | UUID path identifying the flow information. |
| `TSWP.UpdateFlowInfoCommandArchive#4` | `text_box_id_path_to_add_or_remove` | Layout | UUID path of the text box to add or remove. |
| `TSWP.UpdateFlowInfoCommandArchive#5` | `text_box_id_paths_at_start` | Layout | Text-box UUID paths in their starting order. |
| `TSWP.UpdateFlowInfoCommandArchive#6` | `suggested_text_box_id_paths_at_end` | Layout | Suggested text-box UUID paths in the ending order. |
| `TSWP.UpdateFlowInfoCommandArchive#7` | `undo_text_boxes_to_restore` | Layout | Text-box objects saved for undo. |
| `TSWP.UpdateFlowInfoCommandArchive#8` | `undo_added_shape_info` | Layout | Shape information for an added text box, saved for undo. |
| `TSWP.UpdateFlowInfoCommandArchive#9` | `undo_removed_shape_info` | Layout | Shape information for a removed text box, saved for undo. |

## Tracked changes, comments and annotations

### `TSWP.ChangeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ChangeArchive#1` | `kind` | Layout | Change kind (insertion or deletion). |
| `TSWP.ChangeArchive#2` | `session` | Layout | Reference to the change session. |
| `TSWP.ChangeArchive#3` | `date` | Layout | Date and time of the tracked change. |
| `TSWP.ChangeArchive#4` | `text_attribute_uuid_string` | Layout | String UUID identifying the text attribute carrying the change. |

### `TSWP.ChangeSessionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ChangeSessionArchive#1` | `session_uid` | Layout | Identifier of the tracked-change session. |
| `TSWP.ChangeSessionArchive#2` | `author` | Layout | Reference to the session author. |
| `TSWP.ChangeSessionArchive#3` | `date` | Layout | Date and time associated with the session. |

### `TSWP.CollaboratorTextCursorSubselectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.CollaboratorTextCursorSubselectionArchive#1` | `text_selection` | Layout | Selection state for the collaborator text cursor. |

### `TSWP.CommentInfoArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.CommentInfoArchive#1` | `super` | Layout | Base shape information for the comment object. |
| `TSWP.CommentInfoArchive#2` | `comment_storage` | Layout | Reference to the comment text storage. |

### `TSWP.PencilAnnotationArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.PencilAnnotationArchive#1` | `pencil_annotation_storage` | Layout | Reference to the pencil-annotation storage. |
| `TSWP.PencilAnnotationArchive#2` | `text_attribute_uuid_string` | Layout | String UUID identifying the text attribute carrying the annotation. |

### `TSWP.PencilAnnotationSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.PencilAnnotationSelectionTransformerArchive#1` | `storage_uuid_path` | Layout | UUID path identifying the text storage. |
| `TSWP.PencilAnnotationSelectionTransformerArchive#2` | `text_pencil_annotation_uuid` | Layout | UUID string of the pencil annotation being transformed. |

### `TSWP.TextCommentReplyCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.TextCommentReplyCommandArchive#1` | `super` | Layout | Base command metadata. |
| `TSWP.TextCommentReplyCommandArchive#2` | `storage_uuid_path` | Layout | UUID path identifying the comment storage. |
| `TSWP.TextCommentReplyCommandArchive#3` | `annotation_uuid` | Layout | UUID string of the comment annotation. |
| `TSWP.TextCommentReplyCommandArchive#4` | `forward_comment` | Layout | Comment object produced by the forward operation. |
| `TSWP.TextCommentReplyCommandArchive#5` | `inverse_comment` | Layout | Comment object produced by the inverse operation. |
| `TSWP.TextCommentReplyCommandArchive#6` | `forward_variant` | Layout | Comment operation variant for the forward direction. |
| `TSWP.TextCommentReplyCommandArchive#7` | `inverse_variant` | Layout | Comment operation variant for the inverse direction. |

## Style changes

### `TSWP.CharacterStyleChangePropertyCommand_GArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.CharacterStyleChangePropertyCommand_GArchive#1` | `super` | Layout | Base storage-action command metadata. |
| `TSWP.CharacterStyleChangePropertyCommand_GArchive#2` | `range_list` | Layout | Text ranges receiving the character-style changes. |
| `TSWP.CharacterStyleChangePropertyCommand_GArchive#3` | `range_list_undefined` | Layout | Whether the range list is undefined. |
| `TSWP.CharacterStyleChangePropertyCommand_GArchive#4` | `change_list` | Layout | Character-style property changes to apply to the ranges. |
| `TSWP.CharacterStyleChangePropertyCommand_GArchive#5` | `change_list_undefined` | Layout | Whether the change list is undefined. |
| `TSWP.CharacterStyleChangePropertyCommand_GArchive#6` | `disable_character_style_promotion` | Layout | Whether automatic promotion to a character style is disabled. |

### `TSWP.ObjectPropertyArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ObjectPropertyArchive#1` | `name` | Layout | Property name. |
| `TSWP.ObjectPropertyArchive#2` | `type` | Layout | Property value type discriminator. |
| `TSWP.ObjectPropertyArchive#3` | `bool_value` | Layout | Boolean property value when type selects boolean. |
| `TSWP.ObjectPropertyArchive#4` | `float_value` | Layout | Floating-point property value when type selects float. |
| `TSWP.ObjectPropertyArchive#5` | `integer_value` | Layout | Integer property value when type selects integer. |
| `TSWP.ObjectPropertyArchive#6` | `string_value` | Layout | String property value when type selects string. |
| `TSWP.ObjectPropertyArchive#7` | `id_path_value` | Layout | UUID path property value when type selects an object path. |
| `TSWP.ObjectPropertyArchive#8` | `fill_value` | Layout | Fill property value when type selects a fill. |
| `TSWP.ObjectPropertyArchive#9` | `color_value` | Layout | Color property value when type selects a color. |
| `TSWP.ObjectPropertyArchive#10` | `shadow_value` | Layout | Shadow property value when type selects a shadow. |

### `TSWP.ParagraphStyleChangePropertyCommand_GArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ParagraphStyleChangePropertyCommand_GArchive#1` | `super` | Layout | Base storage-action command metadata. |
| `TSWP.ParagraphStyleChangePropertyCommand_GArchive#2` | `range_list` | Layout | Text ranges receiving the paragraph-style changes. |
| `TSWP.ParagraphStyleChangePropertyCommand_GArchive#3` | `range_list_undefined` | Layout | Whether the range list is undefined. |
| `TSWP.ParagraphStyleChangePropertyCommand_GArchive#4` | `change_list` | Layout | Paragraph-style property changes to apply to the ranges. |
| `TSWP.ParagraphStyleChangePropertyCommand_GArchive#5` | `change_list_undefined` | Layout | Whether the change list is undefined. |

### `TSWP.ReplaceAllUsesOfStyleCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ReplaceAllUsesOfStyleCommandArchive#1` | `super` | Layout | Base command metadata. |
| `TSWP.ReplaceAllUsesOfStyleCommandArchive#2` | `storage` | Layout | Reference to the text storage whose style uses are replaced. |
| `TSWP.ReplaceAllUsesOfStyleCommandArchive#3` | `undo_transaction` | Layout | Undo details for replacing the style uses. |

### `TSWP.SetColumnStyleCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.SetColumnStyleCommandArchive#1` | `super` | Layout | Base command metadata. |
| `TSWP.SetColumnStyleCommandArchive#2` | `storage` | Layout | Reference to the text storage receiving the column style. |
| `TSWP.SetColumnStyleCommandArchive#3` | `undo_transaction` | Layout | Undo details for the style change. |

### `TSWP.ShapeApplyPresetCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ShapeApplyPresetCommandArchive#1` | `super` | Layout | Base shape-preset command metadata. |
| `TSWP.ShapeApplyPresetCommandArchive#2` | `undo_style` | Layout | Reference to the previous style saved for undo. |

### `TSWP.ShapeStyleSetValueCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ShapeStyleSetValueCommandArchive#1` | `super` | Layout | Base shape-style value command metadata. |
| `TSWP.ShapeStyleSetValueCommandArchive#4` | `change` | Layout | Shape-style property changes carried by this command. |

### `TSWP.StyleBaseCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.StyleBaseCommandArchive#1` | `super` | Layout | Base command metadata. |
| `TSWP.StyleBaseCommandArchive#2` | `theme` | Layout | Reference to the containing theme. |
| `TSWP.StyleBaseCommandArchive#3` | `style` | Layout | Reference to the style being acted on. |

### `TSWP.StyleCreateCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.StyleCreateCommandArchive#1` | `super` | Layout | Base style command metadata. |
| `TSWP.StyleCreateCommandArchive#2` | `preset_index` | Layout | Index of the preset used to create the style. |

### `TSWP.StyleDeleteCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.StyleDeleteCommandArchive#1` | `super` | Layout | Base style command metadata. |
| `TSWP.StyleDeleteCommandArchive#2` | `old_preset_index` | Layout | Previous preset index saved for undo. |

### `TSWP.StyleRenameCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.StyleRenameCommandArchive#1` | `super` | Layout | Base style command metadata. |
| `TSWP.StyleRenameCommandArchive#2` | `updated_name` | Layout | New style name. |
| `TSWP.StyleRenameCommandArchive#3` | `old_name` | Layout | Previous style name saved for undo. |

### `TSWP.StyleReorderCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.StyleReorderCommandArchive#1` | `super` | Layout | Base style command metadata. |
| `TSWP.StyleReorderCommandArchive#2` | `old_preset_index` | Layout | Previous preset index. |
| `TSWP.StyleReorderCommandArchive#3` | `new_preset_index` | Layout | Replacement preset index. |

### `TSWP.StyleUpdateCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.StyleUpdateCommandArchive#1` | `super` | Layout | Base style command metadata. |
| `TSWP.StyleUpdateCommandArchive#2` | `original_style` | Layout | Reference to the style before the update. |
| `TSWP.StyleUpdateCommandArchive#3` | `updated_style` | Layout | Reference to the style after the update. |

### `TSWP.StyleUpdatePropertyMapCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.StyleUpdatePropertyMapCommandArchive#1` | `super` | Layout | Inherited style-property-map update command metadata. |

### `TSWP.TextApplyThemeCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.TextApplyThemeCommandArchive#1` | `super` | Layout | Base theme-child command metadata. |
| `TSWP.TextApplyThemeCommandArchive#2` | `storage` | Layout | Reference to the text storage receiving the theme. |
| `TSWP.TextApplyThemeCommandArchive#6` | `undo_transaction` | Layout | Undo details for applying the theme. |

### `TSWP.TextPresetDisplayItemArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.TextPresetDisplayItemArchive#1` | `preset` | Layout | Reference to the displayed text preset. |
| `TSWP.TextPresetDisplayItemArchive#2` | `display_name` | Layout | Localized display name for the preset. |

### `TSWP.TextStylePresetArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.TextStylePresetArchive#1` | `preset_identifier` | Layout | Stable identifier of the text-style preset. |
| `TSWP.TextStylePresetArchive#2` | `paragraph_style` | Layout | Reference to the preset paragraph style. |
| `TSWP.TextStylePresetArchive#3` | `list_style` | Layout | Reference to the preset list style. |

### `TSWPSOS.StyleDiffArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWPSOS.StyleDiffArchive#1` | `style` | Layout | Reference to the style receiving the diff. |
| `TSWPSOS.StyleDiffArchive#2` | `character_change_set` | Layout | Character-style property changes in the diff. |
| `TSWPSOS.StyleDiffArchive#3` | `paragraph_change_set` | Layout | Paragraph-style property changes in the diff. |
| `TSWPSOS.StyleDiffArchive#4` | `shape_change_set` | Layout | Shape-style property changes in the diff. |

## Undo entries and storage actions

Start with `TSWP.UndoTransaction#1` for individual entries and
tag 2 for grouped actions. The entry's `kind` selects a payload
such as a string operation, an attribute change or a character index
adjustment. A generic entry at `TSWP.UndoTransaction.UnionTransaction#5`
has three required unsigned integers. Their individual roles are
unresolved. Preserve the individual values and the ordering of entries.
The single integer in `TSWP.DummyCommandArchive` is also opaque.

### `TSWP.StorageActionCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.StorageActionCommandArchive#1` | `super` | Layout | Base command metadata. |
| `TSWP.StorageActionCommandArchive#2` | `storage` | Layout | UUID path identifying the text storage being edited. |
| `TSWP.StorageActionCommandArchive#3` | `undo_transaction` | Layout | Undo details for the storage action. |
| `TSWP.StorageActionCommandArchive#4` | `text_command_flags` | Layout | Bit flags controlling text-command behavior. |
| `TSWP.StorageActionCommandArchive#5` | `kind` | Layout | Storage action kind selector. |
| `TSWP.StorageActionCommandArchive#6` | `custom_format_keys` | Layout | UUIDs of custom formats used by the command. |
| `TSWP.StorageActionCommandArchive#7` | `is_forward_inverse_command` | Layout | Whether this command is the forward or inverse form. |
| `TSWP.StorageActionCommandArchive#8` | `coalesceable` | Layout | Whether this command may coalesce with another command. |
| `TSWP.StorageActionCommandArchive#9` | `coalescing_text` | Layout | Whether text changes participate in coalescing. |
| `TSWP.StorageActionCommandArchive#10` | `should_migrate_styles` | Layout | Whether styles should be migrated as part of the action. |
| `TSWP.StorageActionCommandArchive#11` | `changed_data_reference_record` | Layout | Data-reference changes associated with the command. |
| `TSWP.StorageActionCommandArchive#12` | `coalescing_property` | Layout | Property key used when coalescing commands. |
| `TSWP.StorageActionCommandArchive#13` | `wp_kind` | Layout | Text-storage context kind. |

### `TSWP.UndoTransaction`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.UndoTransaction#1` | `entries` | Layout | Legacy union transactions for text and attribute undo. |
| `TSWP.UndoTransaction#2` | `group_entries` | Layout | Grouped storage actions for undo and redo. |
| `TSWP.UndoTransaction#3` | `flags` | Layout | Undo-transaction flags. |
| `TSWP.UndoTransaction#4` | `version` | Layout | Undo-transaction format version. |

### `TSWP.UndoTransaction.AttributeIndexTransaction`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.UndoTransaction.AttributeIndexTransaction#1` | `attribute_index` | Layout | Attribute-table index affected by the transaction. |
| `TSWP.UndoTransaction.AttributeIndexTransaction#2` | `char_index` | Layout | Character index at which the attribute changes. |
| `TSWP.UndoTransaction.AttributeIndexTransaction#3` | `object` | Layout | Reference value stored in the attribute entry. |
| `TSWP.UndoTransaction.AttributeIndexTransaction#4` | `string` | Layout | String value stored in the attribute entry. |

### `TSWP.UndoTransaction.CTDateTransaction`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.UndoTransaction.CTDateTransaction#1` | `attribute_index` | Layout | Date-attribute table index affected by the transaction. |
| `TSWP.UndoTransaction.CTDateTransaction#2` | `date` | Layout | Date value stored in the attribute entry. |

### `TSWP.UndoTransaction.CharDeltaTransaction`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.UndoTransaction.CharDeltaTransaction#1` | `char_index` | Layout | Character index whose attribute position changes. |
| `TSWP.UndoTransaction.CharDeltaTransaction#2` | `attribute_index` | Layout | Attribute-table index involved in the change. |
| `TSWP.UndoTransaction.CharDeltaTransaction#3` | `char_delta` | Layout | Signed change in the character index. |

### `TSWP.UndoTransaction.CharIndexTransaction`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.UndoTransaction.CharIndexTransaction#1` | `char_index` | Layout | Starting character index affected by the transaction. |
| `TSWP.UndoTransaction.CharIndexTransaction#2` | `count` | Layout | Number of character positions affected. |
| `TSWP.UndoTransaction.CharIndexTransaction#3` | `object` | Layout | Object reference associated with the character positions. |

### `TSWP.UndoTransaction.InsertAttributeTransaction`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.UndoTransaction.InsertAttributeTransaction#1` | `attribute_index` | Layout | Attribute-table insertion index. |
| `TSWP.UndoTransaction.InsertAttributeTransaction#2` | `attribute_count` | Layout | Number of attribute entries inserted. |
| `TSWP.UndoTransaction.InsertAttributeTransaction#3` | `object` | Layout | Object reference stored in the inserted attribute entries. |
| `TSWP.UndoTransaction.InsertAttributeTransaction#4` | `string` | Layout | String stored in the inserted attribute entries. |

### `TSWP.UndoTransaction.InsertNilTransaction`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.UndoTransaction.InsertNilTransaction#1` | `attribute_index` | Layout | Attribute-table insertion index. |
| `TSWP.UndoTransaction.InsertNilTransaction#2` | `attribute_count` | Layout | Number of nil attribute entries inserted. |

### `TSWP.UndoTransaction.ObjectDOLCTransaction`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.UndoTransaction.ObjectDOLCTransaction#1` | `flags` | Layout | DOLC operation flags. Individual bits are not identified in the declarations. |
| `TSWP.UndoTransaction.ObjectDOLCTransaction#2` | `object` | Layout | Object reference affected by the DOLC transaction. |

### `TSWP.UndoTransaction.ParagraphDataTransaction`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.UndoTransaction.ParagraphDataTransaction#1` | `attribute_index` | Layout | Paragraph-data table index affected by the transaction. |
| `TSWP.UndoTransaction.ParagraphDataTransaction#2` | `first` | Layout | First paragraph-data value. |
| `TSWP.UndoTransaction.ParagraphDataTransaction#3` | `second` | Layout | Second paragraph-data value. |
| `TSWP.UndoTransaction.ParagraphDataTransaction#4` | `char_index` | Layout | Character index at which paragraph data changes. |

### `TSWP.UndoTransaction.ReplaceCharIndexTransaction`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.UndoTransaction.ReplaceCharIndexTransaction#1` | `attribute_index` | Layout | Replacement attribute-table index. |
| `TSWP.UndoTransaction.ReplaceCharIndexTransaction#2` | `char_index` | Layout | Character index receiving the replacement. |

### `TSWP.UndoTransaction.StorageAction`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.UndoTransaction.StorageAction#1` | `kind` | Layout | Storage-action kind (text or attribute). |
| `TSWP.UndoTransaction.StorageAction#2` | `flags` | Layout | Storage-action flags. Individual bits are not identified in the declarations. |
| `TSWP.UndoTransaction.StorageAction#3` | `table` | Layout | Attribute-table selector for the action. Exact numbering is not declared. |
| `TSWP.UndoTransaction.StorageAction#4` | `range` | Layout | Text range affected by the action. |
| `TSWP.UndoTransaction.StorageAction#5` | `string` | Layout | String payload for the action. |
| `TSWP.UndoTransaction.StorageAction#6` | `object` | Layout | Object reference affected by the action. |
| `TSWP.UndoTransaction.StorageAction#7` | `date` | Layout | Date payload for the action. |
| `TSWP.UndoTransaction.StorageAction#8` | `paragraph_level` | Layout | Paragraph nesting level affected by the action. |
| `TSWP.UndoTransaction.StorageAction#9` | `paragraph_flags` | Layout | Paragraph-data flags. Individual bits are not identified in the declarations. |
| `TSWP.UndoTransaction.StorageAction#10` | `paragraph_value` | Layout | Paragraph-data value carried by the action. |
| `TSWP.UndoTransaction.StorageAction#11` | `placement_index` | Layout | Object placement index. |
| `TSWP.UndoTransaction.StorageAction#12` | `placement_uuid_path` | Layout | UUID path identifying the placement container. |
| `TSWP.UndoTransaction.StorageAction#13` | `undo_object` | Layout | Object reference saved for undo. |

### `TSWP.UndoTransaction.StorageActionGroup`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.UndoTransaction.StorageActionGroup#1` | `kind` | Layout | Action-group kind (text or attribute). |
| `TSWP.UndoTransaction.StorageActionGroup#3` | `forward_actions` | Layout | Actions performed by the forward command. |
| `TSWP.UndoTransaction.StorageActionGroup#4` | `inverse_forward_actions` | Layout | Forward actions recorded for the inverse command. |
| `TSWP.UndoTransaction.StorageActionGroup#6` | `inverse_detail_actions` | Layout | Detail actions used to reconstruct the inverse. |

### `TSWP.UndoTransaction.TextTransaction`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.UndoTransaction.TextTransaction#1` | `insert_location` | Layout | Character index where text was inserted. |
| `TSWP.UndoTransaction.TextTransaction#2` | `insert_length` | Layout | Length of inserted text. |
| `TSWP.UndoTransaction.TextTransaction#3` | `string_to_delete` | Layout | Text removed when applying the inverse transaction. |

### `TSWP.UndoTransaction.UnionTransaction`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.UndoTransaction.UnionTransaction#1` | `kind` | Layout | Undo operation kind selecting one transaction payload. |
| `TSWP.UndoTransaction.UnionTransaction#2` | `table` | Layout | Attribute-table selector for the transaction. Exact numbering is not declared. |
| `TSWP.UndoTransaction.UnionTransaction#5` | `generic` | Layout | Generic transaction payload for the selected undo kind. |
| `TSWP.UndoTransaction.UnionTransaction#6` | `text` | Layout | Text insertion/deletion payload. |
| `TSWP.UndoTransaction.UnionTransaction#7` | `char_index` | Layout | Character-index adjustment payload. |
| `TSWP.UndoTransaction.UnionTransaction#8` | `replace_char_index` | Layout | Character-index replacement payload. |
| `TSWP.UndoTransaction.UnionTransaction#9` | `attribute_index` | Layout | Attribute-entry replacement payload. |
| `TSWP.UndoTransaction.UnionTransaction#10` | `insert_nil` | Layout | Nil-attribute insertion payload. |
| `TSWP.UndoTransaction.UnionTransaction#11` | `insert_attribute` | Layout | Attribute-entry insertion payload. |
| `TSWP.UndoTransaction.UnionTransaction#12` | `char_delta` | Layout | Signed character-index delta payload. |
| `TSWP.UndoTransaction.UnionTransaction#13` | `paragraph_data` | Layout | Paragraph-data replacement payload. |
| `TSWP.UndoTransaction.UnionTransaction#14` | `object_dolc` | Layout | DOLC object-operation payload. |
| `TSWP.UndoTransaction.UnionTransaction#15` | `ct_date` | Layout | Date-attribute payload. |

### `TSWP.UndoTransactionWrapperArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.UndoTransactionWrapperArchive#1` | `undo_transaction` | Layout | Wrapped text-storage undo transaction. |

## Text, objects and table attachments

### `TSWP.AnchorAttachmentCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.AnchorAttachmentCommandArchive#1` | `super` | Layout | Base storage-action command metadata. |
| `TSWP.AnchorAttachmentCommandArchive#2` | `attachment` | Layout | Reference to the attached object. |
| `TSWP.AnchorAttachmentCommandArchive#3` | `h_offset_type` | Layout | Horizontal offset mode selector. |
| `TSWP.AnchorAttachmentCommandArchive#4` | `h_offset` | Layout | Horizontal attachment offset. |
| `TSWP.AnchorAttachmentCommandArchive#5` | `v_offset_type` | Layout | Vertical offset mode selector. |
| `TSWP.AnchorAttachmentCommandArchive#6` | `v_offset` | Layout | Vertical attachment offset. |
| `TSWP.AnchorAttachmentCommandArchive#7` | `is_html_wrap` | Layout | Whether HTML-style wrapping is enabled. |
| `TSWP.AnchorAttachmentCommandArchive#8` | `undo_h_offset_type` | Layout | Previous horizontal offset mode for undo. |
| `TSWP.AnchorAttachmentCommandArchive#9` | `undo_h_offset` | Layout | Previous horizontal offset for undo. |
| `TSWP.AnchorAttachmentCommandArchive#10` | `undo_v_offset_type` | Layout | Previous vertical offset mode for undo. |
| `TSWP.AnchorAttachmentCommandArchive#11` | `undo_v_offset` | Layout | Previous vertical offset for undo. |
| `TSWP.AnchorAttachmentCommandArchive#12` | `undo_is_html_wrap` | Layout | Previous wrapping state for undo. |

### `TSWP.ContainedObjectsCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ContainedObjectsCommandArchive#1` | `super` | Layout | Base command metadata. |
| `TSWP.ContainedObjectsCommandArchive#2` | `target` | Layout | Reference to the container being modified. |
| `TSWP.ContainedObjectsCommandArchive#3` | `objects` | Layout | References to objects being inserted, removed or reordered. |
| `TSWP.ContainedObjectsCommandArchive#4` | `undo_object_for_commit` | Layout | Reference to state saved when committing the operation for undo. |
| `TSWP.ContainedObjectsCommandArchive#5` | `undo_object_for_make_inverse` | Layout | Reference to state saved while constructing the inverse operation. |
| `TSWP.ContainedObjectsCommandArchive#6` | `add_behavior_args` | Layout | Arguments describing how objects are added. |
| `TSWP.ContainedObjectsCommandArchive#7` | `remove_behavior_args` | Layout | Arguments describing how objects are removed. |
| `TSWP.ContainedObjectsCommandArchive#8` | `rearrange_behavior_args` | Layout | Arguments describing how objects are reordered. |
| `TSWP.ContainedObjectsCommandArchive#9` | `container_name` | Layout | Name of the affected container. |

### `TSWP.ContainedObjectsCommandArchive.AddBehaviorArgs`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ContainedObjectsCommandArchive.AddBehaviorArgs#1` | `args_list` | Layout | Add-object operations, including target indices. |

### `TSWP.ContainedObjectsCommandArchive.RearrangeBehaviorArgs`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ContainedObjectsCommandArchive.RearrangeBehaviorArgs#1` | `args_list` | Layout | Reorder operations with source and destination indices. |

### `TSWP.ContainedObjectsCommandArchive.RemoveBehaviorArgs`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ContainedObjectsCommandArchive.RemoveBehaviorArgs#1` | `args_list` | Layout | Remove-object operations, including target indices. |

### `TSWP.EquationInfoGeometryCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.EquationInfoGeometryCommandArchive#1` | `super` | Layout | Inherited media-geometry command metadata. |

### `TSWP.InsertColumnsCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.InsertColumnsCommandArchive#1` | `super` | Layout | Base command metadata. |
| `TSWP.InsertColumnsCommandArchive#2` | `storage` | Layout | Reference to the table text storage. |
| `TSWP.InsertColumnsCommandArchive#3` | `column_index` | Layout | Index at which columns are inserted. |
| `TSWP.InsertColumnsCommandArchive#4` | `column_count` | Layout | Number of columns inserted. |
| `TSWP.InsertColumnsCommandArchive#5` | `undo_transaction` | Layout | Undo details for the insertion. |

### `TSWP.InsertRowsCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.InsertRowsCommandArchive#1` | `super` | Layout | Base command metadata. |
| `TSWP.InsertRowsCommandArchive#2` | `storage` | Layout | Reference to the table text storage. |
| `TSWP.InsertRowsCommandArchive#3` | `row_index` | Layout | Index at which rows are inserted. |
| `TSWP.InsertRowsCommandArchive#4` | `row_count` | Layout | Number of rows inserted. |
| `TSWP.InsertRowsCommandArchive#5` | `undo_transaction` | Layout | Undo details for the insertion. |

### `TSWP.MergeCellsCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.MergeCellsCommandArchive#1` | `super` | Layout | Base command metadata. |
| `TSWP.MergeCellsCommandArchive#2` | `storage` | Layout | Reference to the table text storage. |
| `TSWP.MergeCellsCommandArchive#3` | `row` | Layout | Top row of the merged rectangle. |
| `TSWP.MergeCellsCommandArchive#4` | `column` | Layout | Left column of the merged rectangle. |
| `TSWP.MergeCellsCommandArchive#5` | `row_count` | Layout | Number of rows in the merged rectangle. |
| `TSWP.MergeCellsCommandArchive#6` | `column_count` | Layout | Number of columns in the merged rectangle. |
| `TSWP.MergeCellsCommandArchive#7` | `undo_transaction` | Layout | Undo details for the merge. |

### `TSWP.MoveColumnsCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.MoveColumnsCommandArchive#1` | `super` | Layout | Base command metadata. |
| `TSWP.MoveColumnsCommandArchive#2` | `storage` | Layout | Reference to the table text storage. |
| `TSWP.MoveColumnsCommandArchive#3` | `src_index` | Layout | First source column index. |
| `TSWP.MoveColumnsCommandArchive#4` | `dst_index` | Layout | Destination column index. |
| `TSWP.MoveColumnsCommandArchive#5` | `count` | Layout | Number of columns moved. |
| `TSWP.MoveColumnsCommandArchive#6` | `undo_transaction` | Layout | Undo details for the move. |

### `TSWP.MoveRowsCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.MoveRowsCommandArchive#1` | `super` | Layout | Base command metadata. |
| `TSWP.MoveRowsCommandArchive#2` | `storage` | Layout | Reference to the table text storage. |
| `TSWP.MoveRowsCommandArchive#3` | `src_index` | Layout | First source row index. |
| `TSWP.MoveRowsCommandArchive#4` | `dst_index` | Layout | Destination row index. |
| `TSWP.MoveRowsCommandArchive#5` | `count` | Layout | Number of rows moved. |
| `TSWP.MoveRowsCommandArchive#6` | `undo_transaction` | Layout | Undo details for the move. |

### `TSWP.RemoveColumnsCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.RemoveColumnsCommandArchive#1` | `super` | Layout | Base command metadata. |
| `TSWP.RemoveColumnsCommandArchive#2` | `storage` | Layout | Reference to the table text storage. |
| `TSWP.RemoveColumnsCommandArchive#3` | `column_index` | Layout | Index of the first column removed. |
| `TSWP.RemoveColumnsCommandArchive#4` | `column_count` | Layout | Number of columns removed. |
| `TSWP.RemoveColumnsCommandArchive#5` | `undo_transaction` | Layout | Undo details for the removal. |

### `TSWP.RemoveRowsCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.RemoveRowsCommandArchive#1` | `super` | Layout | Base command metadata. |
| `TSWP.RemoveRowsCommandArchive#2` | `storage` | Layout | Reference to the table text storage. |
| `TSWP.RemoveRowsCommandArchive#3` | `row_index` | Layout | Index of the first row removed. |
| `TSWP.RemoveRowsCommandArchive#4` | `row_count` | Layout | Number of rows removed. |
| `TSWP.RemoveRowsCommandArchive#5` | `undo_transaction` | Layout | Undo details for the removal. |

### `TSWP.SelectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.SelectionArchive#1` | `deprecated_type` | Layout | Deprecated selection-kind field. Use type when present. |
| `TSWP.SelectionArchive#2` | `visual_definition_range` | Layout | Primary visual selection range (location and length). |
| `TSWP.SelectionArchive#3` | `styleInsertionBehavior` | Layout | Style inheritance behavior at insertion (no growth, grow left or grow right). |
| `TSWP.SelectionArchive#4` | `caretAffinity` | Layout | Caret affinity at a boundary (start or end). |
| `TSWP.SelectionArchive#5` | `smart_field_range` | Layout | Deprecated range occupied by a smart field. |
| `TSWP.SelectionArchive#6` | `leading_edge` | Layout | Whether the caret is at the leading edge of the selection. |
| `TSWP.SelectionArchive#7` | `leading_char_index` | Layout | Character index at the leading edge. |
| `TSWP.SelectionArchive#8` | `type` | Layout | Current selection kind. |
| `TSWP.SelectionArchive#9` | `ranges` | Layout | Additional ranges for a possibly discontiguous selection. |

### `TSWP.SelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.SelectionTransformerArchive#1` | `storage_uuid_path` | Layout | UUID path identifying the text storage. |
| `TSWP.SelectionTransformerArchive#2` | `selection` | Layout | Reference to the selection being transformed. |
| `TSWP.SelectionTransformerArchive#3` | `transformed_to_noop` | Layout | Whether the transformation became a no-op. |

### `TSWP.SetObjectPropertiesCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.SetObjectPropertiesCommandArchive#1` | `super` | Layout | Base command metadata. |
| `TSWP.SetObjectPropertiesCommandArchive#2` | `object_uuid_path` | Layout | UUID path identifying the object whose properties change. |
| `TSWP.SetObjectPropertiesCommandArchive#3` | `properties` | Layout | New object properties to apply. |
| `TSWP.SetObjectPropertiesCommandArchive#4` | `action_string` | Layout | Localized action description for the command. |
| `TSWP.SetObjectPropertiesCommandArchive#5` | `old_properties` | Layout | Previous object properties saved for undo. |

### `TSWP.ShapeContentDescription`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ShapeContentDescription#1` | `super` | Layout | Base drawable content description. |
| `TSWP.ShapeContentDescription#2` | `text_range_location` | Layout | Start of the text range represented by the shape. |
| `TSWP.ShapeContentDescription#3` | `text_range_length` | Layout | Length of the text range represented by the shape. |

### `TSWP.ShapeSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.ShapeSelectionTransformerArchive#1` | `super` | Layout | Inherited shape-selection transformation state. |
| `TSWP.ShapeSelectionTransformerArchive#2` | `storage_uuid_path` | Layout | UUID path identifying the shape text storage. |

### `TSWP.TextCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.TextCommandArchive#1` | `super` | Layout | Base command metadata. |
| `TSWP.TextCommandArchive#2` | `storage` | Layout | Reference to the text storage being edited. |
| `TSWP.TextCommandArchive#3` | `undo_transaction` | Layout | Text undo details. |
| `TSWP.TextCommandArchive#4` | `restore_range_location` | Layout | Start of the range restored by undo. |
| `TSWP.TextCommandArchive#5` | `restore_range_length` | Layout | Length of the range restored by undo. |
| `TSWP.TextCommandArchive#6` | `redo_restore_range_location` | Layout | Start of the range restored by redo. |
| `TSWP.TextCommandArchive#7` | `redo_restore_range_length` | Layout | Length of the range restored by redo. |
| `TSWP.TextCommandArchive#9` | `text_command_flags` | Layout | Bit flags controlling text-command behavior. |
| `TSWP.TextCommandArchive#10` | `kind` | Layout | Text command kind selector. |
