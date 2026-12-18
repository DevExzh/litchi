# Pages sections and editing operations

[Page content](pages.md) and editing operations answer different
questions. A section can own a header or contain a page template.
A command can also retain a prior template or text storage for undo.
Read the active section to determine what appears in the document.

To interpret a margin change, resolve the section in
`TP.ChangeSectionMarginsCommandArchive#2`. Pair the edge at tag 3
with the new value at tag 4. Header and footer are independent edge
choices. Other edges are outside the scope of this operation.

## Sections, templates and pasteboard objects

### `TP.ChangePageTemplateForSectionCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.ChangePageTemplateForSectionCommandArchive#1` | `super` | Layout | Common command metadata inherited by the section page-template change. |
| `TP.ChangePageTemplateForSectionCommandArchive#2` | `section_id_path` | Layout | UUID path identifying the section whose page template changes. |
| `TP.ChangePageTemplateForSectionCommandArchive#3` | `page_template` | Layout | Reference to the new page template assigned to the section. |
| `TP.ChangePageTemplateForSectionCommandArchive#4` | `old_page_template` | Layout | Reference to the section's previous page template, retained for reversal. |
| `TP.ChangePageTemplateForSectionCommandArchive#5` | `is_undo_redo` | Layout | Marks whether this template assignment is being replayed as undo or redo state. |
| `TP.ChangePageTemplateForSectionCommandArchive#6` | `target_prototype` | Layout | Optional prototype/reference used as the target while applying or reversing the template change. |

### `TP.ChangeSectionMarginsCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.ChangeSectionMarginsCommandArchive#1` | `super` | Layout | Common command metadata inherited by the section-margin change. |
| `TP.ChangeSectionMarginsCommandArchive#2` | `section` | Layout | Reference to the section whose margin is changed. |
| `TP.ChangeSectionMarginsCommandArchive#3` | `margin` | Layout | Selects the margin edge (left, right, top, bottom, header, or footer). |
| `TP.ChangeSectionMarginsCommandArchive#4` | `margin_value` | Layout | New margin value for the selected edge, stored as a floating-point layout distance. |

### `TP.DrawableTagPairsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.DrawableTagPairsArchive#1` | `drawable_tag_pairs` | Layout | Repeated associations between a placeholder/tag string and its drawable reference. |

### `TP.DrawableTagPairsArchive.DrawableTagPair`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.DrawableTagPairsArchive.DrawableTagPair#1` | `tag` | Layout | Placeholder or template tag used to associate a drawable with its semantic slot. |
| `TP.DrawableTagPairsArchive.DrawableTagPair#2` | `drawable` | Layout | Reference to the drawable associated with the tag. |

### `TP.InsertSectionBreakCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.InsertSectionBreakCommandArchive#1` | `super` | Layout | Inherited storage-action command metadata for inserting a section-break character and section entry. |

### `TP.InsertSectionTemplateDrawablesCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.InsertSectionTemplateDrawablesCommandArchive#1` | `super` | Layout | Common command metadata inherited by insertion into a section template. |
| `TP.InsertSectionTemplateDrawablesCommandArchive#2` | `OBSOLETE_section` | Layout | Deprecated reference to the section formerly used as the insertion target. |
| `TP.InsertSectionTemplateDrawablesCommandArchive#3` | `section_template_drawables` | Layout | References to section-template drawables inserted into the template. |
| `TP.InsertSectionTemplateDrawablesCommandArchive#4` | `drawable_index` | Layout | Insertion index within the section-template drawable collection. |
| `TP.InsertSectionTemplateDrawablesCommandArchive#5` | `section_template_drawable_provider` | Layout | Reference to the provider/container that owns the section-template drawables. |
| `TP.InsertSectionTemplateDrawablesCommandArchive#6` | `custom_format_keys` | Layout | UUIDs of custom formats copied or associated with the inserted template drawables. |

### `TP.MoveSectionTemplateDrawableZOrderCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.MoveSectionTemplateDrawableZOrderCommandArchive#1` | `super` | Layout | Common command metadata inherited by the section-template stacking-order change. |
| `TP.MoveSectionTemplateDrawableZOrderCommandArchive#2` | `OBSOLETE_section` | Layout | Deprecated reference to the section formerly used as the target. |
| `TP.MoveSectionTemplateDrawableZOrderCommandArchive#3` | `section_template_drawables` | Layout | References to the section-template drawables being reordered. |
| `TP.MoveSectionTemplateDrawableZOrderCommandArchive#4` | `indexes` | Layout | New stacking/order indexes aligned with section_template_drawables. |
| `TP.MoveSectionTemplateDrawableZOrderCommandArchive#5` | `section_template_drawable_provider` | Layout | Reference to the provider/container that owns the reordered drawables. |

### `TP.PasteSectionTemplateDrawablesCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.PasteSectionTemplateDrawablesCommandArchive#1` | `super` | Layout | Common command metadata inherited by the section-template paste. |
| `TP.PasteSectionTemplateDrawablesCommandArchive#2` | `section` | Layout | Reference to the section receiving the pasted template drawables. |
| `TP.PasteSectionTemplateDrawablesCommandArchive#3` | `section_template_drawables` | Layout | References to the template drawables pasted into the section. |
| `TP.PasteSectionTemplateDrawablesCommandArchive#4` | `drawable_index` | Layout | Insertion index within the destination template-drawable collection. |

### `TP.PlaceholderArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.PlaceholderArchive#1` | `super` | Layout | Inherited shape-information payload for a drawable that acts as a replaceable placeholder. |

### `TP.PrototypeForUndoChangePageTemplateForSection`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.PrototypeForUndoChangePageTemplateForSection#1` | `id_path_for_template_in_document` | Layout | UUID path locating the section template in the document for undo/redo. |
| `TP.PrototypeForUndoChangePageTemplateForSection#2` | `internal_page_template` | Layout | Reference to the internal page-template prototype saved for undo. |

### `TP.RemoveSectionTemplateDrawablesCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.RemoveSectionTemplateDrawablesCommandArchive#1` | `super` | Layout | Common command metadata inherited by removal from a section template. |
| `TP.RemoveSectionTemplateDrawablesCommandArchive#2` | `OBSOLETE_section` | Layout | Deprecated reference to the section formerly used as the target. |
| `TP.RemoveSectionTemplateDrawablesCommandArchive#3` | `section_template_drawables` | Layout | Removed drawable references paired with their original indexes. |
| `TP.RemoveSectionTemplateDrawablesCommandArchive#4` | `section_template_drawable_provider` | Layout | Reference to the provider/container that owns the removed drawables. |

### `TP.RemoveSectionTemplateDrawablesCommandArchive.SectionTemplateDrawable`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.RemoveSectionTemplateDrawablesCommandArchive.SectionTemplateDrawable#1` | `drawable` | Layout | Reference to a section-template drawable being removed. |
| `TP.RemoveSectionTemplateDrawablesCommandArchive.SectionTemplateDrawable#2` | `drawable_index` | Layout | Original index of the removed drawable in the template collection. |

### `TP.ReplaceHeaderFooterStorageCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.ReplaceHeaderFooterStorageCommandArchive#1` | `super` | Layout | Common command metadata inherited by the header/footer storage replacement. |
| `TP.ReplaceHeaderFooterStorageCommandArchive#2` | `header_footer_storage_id_path` | Layout | UUID path identifying the header or footer storage being replaced. |
| `TP.ReplaceHeaderFooterStorageCommandArchive#3` | `replacement_header_footer_storage` | Layout | Reference to the new header or footer storage. |
| `TP.ReplaceHeaderFooterStorageCommandArchive#4` | `replacement_header_footer_storage_undo_object` | Layout | Reference to the replacement's undo snapshot/object. |
| `TP.ReplaceHeaderFooterStorageCommandArchive#5` | `old_header_footer_storage` | Layout | Reference to the previous header or footer storage, retained for undo. |

### `TP.SectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.SectionArchive#1` | `OBSOLETE_shows_header` | Layout | Deprecated section-level switch that enabled header display in the older section format. |
| `TP.SectionArchive#2` | `OBSOLETE_shows_footer` | Layout | Deprecated section-level switch that enabled footer display in the older section format. |
| `TP.SectionArchive#3` | `OBSOLETE_headers` | Layout | Deprecated references to the older section header storages. |
| `TP.SectionArchive#4` | `OBSOLETE_footers` | Layout | Deprecated references to the older section footer storages. |
| `TP.SectionArchive#5` | `OBSOLETE_left_margin` | Layout | Deprecated section-level left margin in layout distance units. |
| `TP.SectionArchive#6` | `OBSOLETE_right_margin` | Layout | Deprecated section-level right margin in layout distance units. |
| `TP.SectionArchive#7` | `OBSOLETE_top_margin` | Layout | Deprecated section-level top margin in layout distance units. |
| `TP.SectionArchive#8` | `OBSOLETE_bottom_margin` | Layout | Deprecated section-level bottom margin in layout distance units. |
| `TP.SectionArchive#9` | `OBSOLETE_header_padding` | Layout | Deprecated spacing value between the body and the header. |
| `TP.SectionArchive#10` | `OBSOLETE_footer_padding` | Layout | Deprecated spacing value between the body and the footer. |
| `TP.SectionArchive#11` | `OBSOLETE_paper_width` | Layout | Deprecated section-level paper width. |
| `TP.SectionArchive#12` | `OBSOLETE_paper_height` | Layout | Deprecated section-level paper height. |
| `TP.SectionArchive#13` | `OBSOLETE_landscape_mode` | Layout | Deprecated section-level landscape/orientation switch. |
| `TP.SectionArchive#14` | `OBSOLETE_section_template_drawables` | Layout | Deprecated references to section-template drawables in the older arrangement. |
| `TP.SectionArchive#15` | `OBSOLETE_header_margin` | Layout | Deprecated section-level header margin. |
| `TP.SectionArchive#16` | `OBSOLETE_footer_margin` | Layout | Deprecated section-level footer margin. |

### `TP.SectionGuideCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.SectionGuideCommandArchive#1` | `super` | Layout | Inherited guide-command metadata for changing a section guide. |
| `TP.SectionGuideCommandArchive#2` | `section_id_path` | Layout | UUID path identifying the section whose guide is changed. |
| `TP.SectionGuideCommandArchive#3` | `page_index` | Layout | Page index within the section whose guide is changed. |

### `TP.SectionPasteboardObjectArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.SectionPasteboardObjectArchive#1` | `text_storage` | Layout | Reference to the copied section's text storage. |
| `TP.SectionPasteboardObjectArchive#2` | `page_count` | Layout | Number of pages represented by the pasted section object. |
| `TP.SectionPasteboardObjectArchive#3` | `page_drawables` | Layout | Per-page drawable/tag associations carried by the pasteboard object. |
| `TP.SectionPasteboardObjectArchive#4` | `ordered_drawables` | Layout | Drawable references in the order required to rebuild the pasted section. |

### `TP.SectionPasteboardObjectArchive.PageDrawables`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.SectionPasteboardObjectArchive.PageDrawables#1` | `page_index` | Layout | Page index to which these pasted drawable/tag pairs belong. |
| `TP.SectionPasteboardObjectArchive.PageDrawables#2` | `drawable_tag_pairs` | Layout | Tagged drawable associations for that page of the pasted section. |

### `TP.SectionSelectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.SectionSelectionArchive#1` | `sections` | Layout | References to the sections included in the selection. |

### `TP.SectionSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.SectionSelectionTransformerArchive#1` | `original_selection` | Layout | Reference to the selection before transformation. |
| `TP.SectionSelectionTransformerArchive#2` | `storage_uuid_path` | Layout | UUID path identifying the storage whose section selection is transformed. |
| `TP.SectionSelectionTransformerArchive#3` | `section_uuid_paths` | Layout | UUID paths for the sections carried through the transformed selection. |

### `TP.SectionsAppNativeObjectArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.SectionsAppNativeObjectArchive#1` | `section_pasteboard_objects` | Layout | References to native pasteboard objects containing copied section content. |
| `TP.SectionsAppNativeObjectArchive#2` | `page_templates` | Layout | Keyed page-template references used by the copied section set. |
| `TP.SectionsAppNativeObjectArchive#3` | `flows` | Layout | References to additional text-flow storages belonging to the section set. |

### `TP.SectionsAppNativeObjectArchive.PageTemplatesEntry`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.SectionsAppNativeObjectArchive.PageTemplatesEntry#1` | `key` | Layout | UUID identifying the page-template entry. |
| `TP.SectionsAppNativeObjectArchive.PageTemplatesEntry#2` | `value` | Layout | Reference to the page-template object selected by the UUID key. |

### `TPSOS.ReapplyPageTemplateCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TPSOS.ReapplyPageTemplateCommandArchive#1` | `super` | Layout | Inherited server-side command payload for reapplying a page/master template. |

## Anchoring and page changes

Check which operation contains a position. In a move to an attached
position, field 5 of `TP.MoveDrawablesAttachedCommandArchive` holds
character indexes and offset pairs. In `TP.MoveDrawablesFloatingCommandArchive`
field 5 holds page indexes. In both, tag 4 holds the drawable paths.
An old page index or attachment records the prior association.

### `TP.CanvasSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.CanvasSelectionTransformerArchive#1` | `super` | Layout | Inherited text-selection transformer state, including the selected storage path and selection reference. |
| `TP.CanvasSelectionTransformerArchive#2` | `infos_collection_helper` | Layout | Transformer helper for the primary collection of selected canvas/text objects. |
| `TP.CanvasSelectionTransformerArchive#3` | `excluded_infos_collection_helper` | Layout | Transformer helper for objects excluded from the primary selection. |
| `TP.CanvasSelectionTransformerArchive#4` | `additional_infos_collection_helper` | Layout | Transformer helper for additional selected objects such as related drawables. |
| `TP.CanvasSelectionTransformerArchive#5` | `header_or_footnote_storage_uuid_path` | Layout | UUID path of the header or footnote storage whose selection is being transformed. |

### `TP.InsertDrawablesCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.InsertDrawablesCommandArchive#1` | `super` | Layout | Common command metadata inherited by the drawable insertion. |
| `TP.InsertDrawablesCommandArchive#2` | `for_paste` | Layout | Deprecated boolean indicating the older paste insertion mode. |
| `TP.InsertDrawablesCommandArchive#3` | `args_list` | Layout | Per-drawable add operations carrying UUID paths and insertion indexes. |
| `TP.InsertDrawablesCommandArchive#4` | `page_index_list` | Layout | Destination page indexes aligned with the inserted drawable list. |
| `TP.InsertDrawablesCommandArchive#5` | `drawable_info_list` | Layout | References to the drawable-info objects inserted by the command. |
| `TP.InsertDrawablesCommandArchive#6` | `custom_format_keys` | Layout | UUIDs of custom formats copied or associated with the inserted drawables. |
| `TP.InsertDrawablesCommandArchive#7` | `drawable_undo_object` | Layout | Reference to the saved drawable object used to undo the insertion. |
| `TP.InsertDrawablesCommandArchive#8` | `saved_next_untitled_resolver_index` | Layout | Saved next index for generating unique untitled drawable names. |
| `TP.InsertDrawablesCommandArchive#9` | `placeholder_tags_list` | Layout | Placeholder tags aligned with inserted drawables, when insertion fills tagged slots. |
| `TP.InsertDrawablesCommandArchive#10` | `insertion_type` | Layout | Insertion source (an inserted prototype, a paste, or a clone). |

### `TP.MoveAnchoredDrawableInlineCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.MoveAnchoredDrawableInlineCommandArchive#1` | `super` | Layout | Inherited storage-action command metadata for converting an anchored drawable to inline placement. |
| `TP.MoveAnchoredDrawableInlineCommandArchive#2` | `id_placement_operation_args` | Layout | UUID-path and from/to index data describing the drawable's placement change. |
| `TP.MoveAnchoredDrawableInlineCommandArchive#3` | `replacement_range_location` | Layout | Start of the text range replaced while converting the anchored drawable to an inline marker. |
| `TP.MoveAnchoredDrawableInlineCommandArchive#4` | `replacement_range_length` | Layout | Length of the text range replaced during the anchored-to-inline conversion. |
| `TP.MoveAnchoredDrawableInlineCommandArchive#5` | `drawable_info_id_path` | Layout | UUID path identifying the drawable-info object being moved. |
| `TP.MoveAnchoredDrawableInlineCommandArchive#6` | `exterior_text_wrap` | Layout | Text-wrap settings after the placement conversion. |
| `TP.MoveAnchoredDrawableInlineCommandArchive#7` | `original_exterior_text_wrap` | Layout | Text-wrap settings before the placement conversion, retained for undo. |

### `TP.MoveDrawableZOrderCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.MoveDrawableZOrderCommandArchive#1` | `super` | Layout | Common command metadata inherited by the drawable stacking-order change. |
| `TP.MoveDrawableZOrderCommandArchive#2` | `args_list` | Layout | From/to index operations that rearrange drawable order. |
| `TP.MoveDrawableZOrderCommandArchive#3` | `action_string_index` | Layout | Index selecting the localized action string for the reorder operation. |

### `TP.MoveDrawablesAttachedCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.MoveDrawablesAttachedCommandArchive#1` | `super` | Layout | Inherited storage-action command metadata for moving drawables attached to text. |
| `TP.MoveDrawablesAttachedCommandArchive#2` | `args_list` | Layout | Per-drawable placement operations with source and destination indexes. |
| `TP.MoveDrawablesAttachedCommandArchive#3` | `range_list` | Layout | Text ranges associated with the attached drawable positions. |
| `TP.MoveDrawablesAttachedCommandArchive#4` | `drawable_info_id_path_list` | Layout | UUID paths identifying each attached drawable-info object. |
| `TP.MoveDrawablesAttachedCommandArchive#5` | `position_list` | Layout | Per-drawable character indexes and horizontal/vertical attachment offsets. |
| `TP.MoveDrawablesAttachedCommandArchive#6` | `exterior_text_wrap_list` | Layout | New exterior text-wrap settings for the moved attached drawables. |
| `TP.MoveDrawablesAttachedCommandArchive#7` | `original_page_index_list` | Layout | Page indexes from before the attached-drawable move, retained for undo. |
| `TP.MoveDrawablesAttachedCommandArchive#8` | `original_exterior_text_wrap_list` | Layout | Original exterior text-wrap settings, retained for undo. |
| `TP.MoveDrawablesAttachedCommandArchive#9` | `original_attachment_list` | Layout | Original attachment references, retained for undo or restoration. |

### `TP.MoveDrawablesAttachedCommandArchive.GSSPCharIndexAndPosition`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.MoveDrawablesAttachedCommandArchive.GSSPCharIndexAndPosition#1` | `char_index` | Layout | UTF-16 character position at which the attached drawable is anchored. |
| `TP.MoveDrawablesAttachedCommandArchive.GSSPCharIndexAndPosition#2` | `h_offset_type` | Layout | Horizontal attachment-offset mode. Interpret the accompanying h_offset using this code. |
| `TP.MoveDrawablesAttachedCommandArchive.GSSPCharIndexAndPosition#3` | `h_offset` | Layout | Horizontal attachment offset in the mode selected by h_offset_type. |
| `TP.MoveDrawablesAttachedCommandArchive.GSSPCharIndexAndPosition#4` | `v_offset_type` | Layout | Vertical attachment-offset mode. Interpret the accompanying v_offset using this code. |
| `TP.MoveDrawablesAttachedCommandArchive.GSSPCharIndexAndPosition#5` | `v_offset` | Layout | Vertical attachment offset in the mode selected by v_offset_type. |

### `TP.MoveDrawablesFloatingCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.MoveDrawablesFloatingCommandArchive#1` | `super` | Layout | Inherited storage-action command metadata for moving floating drawables. |
| `TP.MoveDrawablesFloatingCommandArchive#2` | `args_list` | Layout | Per-drawable placement operations with source and destination indexes. |
| `TP.MoveDrawablesFloatingCommandArchive#3` | `range_list` | Layout | Text ranges associated with the drawable move, when the source is text-attached. |
| `TP.MoveDrawablesFloatingCommandArchive#4` | `drawable_info_id_path_list` | Layout | UUID paths identifying each moved drawable-info object. |
| `TP.MoveDrawablesFloatingCommandArchive#5` | `page_index_list` | Layout | Destination page indexes for the moved floating drawables. |
| `TP.MoveDrawablesFloatingCommandArchive#6` | `exterior_text_wrap_list` | Layout | New exterior text-wrap settings for the floating drawables. |
| `TP.MoveDrawablesFloatingCommandArchive#7` | `original_attachment_list` | Layout | Original attachment references retained for undo or restoration. |
| `TP.MoveDrawablesFloatingCommandArchive#8` | `original_exterior_text_wrap_list` | Layout | Original exterior text-wrap settings retained for undo. |

### `TP.MoveDrawablesPageIndexCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.MoveDrawablesPageIndexCommandArchive#1` | `super` | Layout | Common command metadata inherited by the page-index move. |
| `TP.MoveDrawablesPageIndexCommandArchive#2` | `page_index` | Layout | Deprecated single destination page index used by the older encoding. |
| `TP.MoveDrawablesPageIndexCommandArchive#3` | `drawables` | Layout | Deprecated drawable/reference and z-order entries used by the older encoding. |
| `TP.MoveDrawablesPageIndexCommandArchive#4` | `maintain_z_order` | Layout | Deprecated flag requesting preservation of stacking order during the older move. |
| `TP.MoveDrawablesPageIndexCommandArchive#5` | `drawable_info_id_path_list` | Layout | UUID paths identifying the drawables whose page indexes change. |
| `TP.MoveDrawablesPageIndexCommandArchive#6` | `page_index_list` | Layout | New page indexes aligned with drawable_info_id_path_list. |
| `TP.MoveDrawablesPageIndexCommandArchive#7` | `original_page_index_list` | Layout | Previous page indexes aligned with the moved drawables, retained for undo. |
| `TP.MoveDrawablesPageIndexCommandArchive#8` | `tags_list` | Layout | Current placeholder/template tags aligned with the moved drawables. |
| `TP.MoveDrawablesPageIndexCommandArchive#9` | `original_tags_list` | Layout | Previous placeholder/template tags retained for undo. |
| `TP.MoveDrawablesPageIndexCommandArchive#10` | `preserve_tags` | Layout | Whether placeholder/template tags should survive the page move. |

### `TP.MoveDrawablesPageIndexCommandArchive.Drawable`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.MoveDrawablesPageIndexCommandArchive.Drawable#1` | `drawable` | Layout | Reference to a drawable in the deprecated page-index encoding. |
| `TP.MoveDrawablesPageIndexCommandArchive.Drawable#2` | `z_order` | Layout | Stacking-order position of that drawable in the deprecated encoding. |

### `TP.MoveInlineDrawableAnchoredCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.MoveInlineDrawableAnchoredCommandArchive#1` | `super` | Layout | Inherited storage-action command metadata for converting an inline drawable to anchored placement. |
| `TP.MoveInlineDrawableAnchoredCommandArchive#2` | `id_placement_operation_args` | Layout | UUID-path and from/to index data describing the drawable's placement change. |
| `TP.MoveInlineDrawableAnchoredCommandArchive#3` | `replacement_range_location` | Layout | Start of the text range replaced while converting the inline marker to anchored placement. |
| `TP.MoveInlineDrawableAnchoredCommandArchive#4` | `replacement_range_length` | Layout | Length of the text range replaced during the inline-to-anchored conversion. |
| `TP.MoveInlineDrawableAnchoredCommandArchive#5` | `drawable_info_id_path` | Layout | UUID path identifying the drawable-info object being moved. |
| `TP.MoveInlineDrawableAnchoredCommandArchive#6` | `exterior_text_wrap` | Layout | Text-wrap settings after the placement conversion. |
| `TP.MoveInlineDrawableAnchoredCommandArchive#7` | `original_exterior_text_wrap` | Layout | Text-wrap settings before the placement conversion, retained for undo. |

### `TP.RemoveDrawablesCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.RemoveDrawablesCommandArchive#1` | `super` | Layout | Common command metadata inherited by the drawable removal. |
| `TP.RemoveDrawablesCommandArchive#2` | `args_list` | Layout | Per-drawable remove operations with UUID paths and source indexes. |
| `TP.RemoveDrawablesCommandArchive#3` | `drawable_info_list` | Layout | References to the drawable-info objects removed by the command. |
| `TP.RemoveDrawablesCommandArchive#4` | `page_index_list` | Layout | Page indexes from which the drawables were removed. |
| `TP.RemoveDrawablesCommandArchive#5` | `tags_list` | Layout | Placeholder/template tags associated with the removed drawables. |

### `TP.TextboxHintArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.TextboxHintArchive#1` | `range` | Layout | Text-storage range occupied by the text box represented by this layout hint. |
| `TP.TextboxHintArchive#2` | `size` | Layout | Stored size of the text box in layout coordinates. |

### `TPSOS.InducedVerifyDrawableZOrdersWithServerCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TPSOS.InducedVerifyDrawableZOrdersWithServerCommandArchive#1` | `super` | Layout | Inherited server-side command payload for verifying drawable z-order lists. |

## Footnotes and endnotes

Kind selects placement. Numbering governs restarts and format determines
the marker. These can change independently. A reference to a text
transaction can retain the earlier note state.

### `TP.AllFootnoteSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.AllFootnoteSelectionTransformerArchive#1` | `all_footnote_selection` | Layout | Reference to the selection object representing all footnotes during a selection transformation. |

### `TP.ChangeFootnoteFormatCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.ChangeFootnoteFormatCommandArchive#1` | `super` | Layout | Common command metadata inherited by the footnote-marker format change. |
| `TP.ChangeFootnoteFormatCommandArchive#2` | `format` | Layout | New footnote marker scheme (numeric, Roman, symbolic, Japanese numeric, Japanese ideographic, or Arabic numeric). |

### `TP.ChangeFootnoteKindCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.ChangeFootnoteKindCommandArchive#1` | `super` | Layout | Common command metadata inherited by the footnote-placement change. |
| `TP.ChangeFootnoteKindCommandArchive#2` | `kind` | Layout | New note placement (footnotes, document endnotes, or section endnotes). |
| `TP.ChangeFootnoteKindCommandArchive#3` | `undo_transaction` | Layout | Undo bookkeeping for converting the note placement and its associated storages. |

### `TP.ChangeFootnoteNumberingCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.ChangeFootnoteNumberingCommandArchive#1` | `super` | Layout | Common command metadata inherited by the footnote-numbering change. |
| `TP.ChangeFootnoteNumberingCommandArchive#2` | `numbering` | Layout | New numbering sequence (continuous, restart on each page, or restart in each section). |

### `TP.ChangeFootnoteSpacingCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.ChangeFootnoteSpacingCommandArchive#1` | `super` | Layout | Common command metadata inherited by the footnote-spacing change. |
| `TP.ChangeFootnoteSpacingCommandArchive#2` | `footnote_spacing` | Layout | New spacing value used between the footnote area and the document text/separator. |

### `TP.InsertFootnoteCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.InsertFootnoteCommandArchive#1` | `super` | Layout | Inherited storage-action command metadata for inserting a footnote marker and storage. |

## Text flow, numbering and other document settings

### `TP.DocumentSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.DocumentSelectionTransformerArchive#1` | `document_selection` | Layout | Reference to the document-level selection being transformed. |
| `TP.DocumentSelectionTransformerArchive#2` | `storage_uuid_path` | Layout | UUID path locating the storage that owns the document selection. |

### `TP.MailMergeSettingsArchive.ContactsFieldsMapEntry`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.MailMergeSettingsArchive.ContactsFieldsMapEntry#1` | `key` | Layout | Contacts merge-field name used as the lookup key. |
| `TP.MailMergeSettingsArchive.ContactsFieldsMapEntry#2` | `value` | Layout | Merge-field type and matching metadata for that Contacts key. |

### `TP.MailMergeSettingsArchive.NumbersFieldsMapEntry`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.MailMergeSettingsArchive.NumbersFieldsMapEntry#1` | `key` | Layout | Numbers merge-field name used as the lookup key. |
| `TP.MailMergeSettingsArchive.NumbersFieldsMapEntry#2` | `value` | Layout | Merge-field type and matching metadata for that Numbers key. |

### `TP.PauseChangeTrackingCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.PauseChangeTrackingCommandArchive#1` | `super` | Layout | Common command metadata inherited by the change-tracking pause operation. |
| `TP.PauseChangeTrackingCommandArchive#2` | `paused` | Layout | Deprecated switch recording whether change tracking was paused. |

### `TP.ToggleBodyLayoutDirectionCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.ToggleBodyLayoutDirectionCommandArchive#1` | `super` | Layout | Common command metadata inherited by the body-direction toggle. |
| `TP.ToggleBodyLayoutDirectionCommandArchive#2` | `new_direction_is_vertical` | Layout | Selects vertical body text when true and horizontal body text when false. |

### `TP.TopicNumberHintEntryArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.TopicNumberHintEntryArchive#1` | `list_style` | Layout | Reference to the list style whose topic-number state is described. |
| `TP.TopicNumberHintEntryArchive#2` | `topic_numbers` | Layout | Per-level topic/outline-numbering state for that list style. |

### `TP.TopicNumberHintLevelDataArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.TopicNumberHintLevelDataArchive#1` | `number` | Layout | Current number assigned at this outline level. |
| `TP.TopicNumberHintLevelDataArchive#2` | `label_type` | Layout | Code selecting the label presentation for this outline level. |
| `TP.TopicNumberHintLevelDataArchive#3` | `number_type` | Layout | Code selecting the numbering scheme for this outline level. |
| `TP.TopicNumberHintLevelDataArchive#4` | `is_tiered` | Layout | Whether this level participates in tiered/multilevel numbering. |

### `TP.TopicNumberHintsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.TopicNumberHintsArchive#2` | `topic_numbers_map` | Layout | Repeated list-style-to-level-numbering entries used by saved page layout. |

### `TP.TrackChangesCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TP.TrackChangesCommandArchive#1` | `super` | Layout | Common command metadata inherited by the track-changes operation. |
| `TP.TrackChangesCommandArchive#2` | `track_changes` | Layout | New document-level enabled state for change tracking. |
| `TP.TrackChangesCommandArchive#3` | `change_session_history` | Layout | Change-session references that form the active tracking history. |
| `TP.TrackChangesCommandArchive#4` | `paused` | Layout | Deprecated paused-state field retained by older command encodings. |
| `TP.TrackChangesCommandArchive#5` | `most_recent_change_session` | Layout | Reference to the newest active change-tracking session. |
| `TP.TrackChangesCommandArchive#6` | `old_track_changes` | Layout | Previous enabled state, retained for undo or redo. |
| `TP.TrackChangesCommandArchive#7` | `old_change_session_history` | Layout | Previous change-session history, retained for undo or redo. |
| `TP.TrackChangesCommandArchive#8` | `old_most_recent_change_session` | Layout | Previous newest session reference, retained for undo or redo. |

### `TPSOS.InducedVerifyDocumentWithServerCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TPSOS.InducedVerifyDocumentWithServerCommandArchive#1` | `super` | Layout | Common command metadata inherited by the server-side document verification. |
| `TPSOS.InducedVerifyDocumentWithServerCommandArchive#2` | `drawables_z_order_list` | Layout | UUIDs in the drawable stacking order supplied for server verification. |
| `TPSOS.InducedVerifyDocumentWithServerCommandArchive#3` | `drawables_z_order_list_undefined` | Layout | Distinguishes an undefined z-order list from a supplied empty list. |
