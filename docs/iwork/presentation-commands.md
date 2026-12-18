# Keynote editing operations and saved views

Resolve the slide node in the [show tree](keynote.md) before applying
slide-specific settings. An insertion can change existing nodes as well
as add slides. In `KN.CommandShowInsertSlideArchive` the inserted nodes
start at tag 2. The existing nodes whose depth changes use separate IDs
at tag 4. Keep the new depths at tag 5 apart from the old depths at tag 6.
Template nodes also have their own list at tag 11.

## Slide order, sections and links

### `KN.CommandShowChangeSlideSizeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandShowChangeSlideSizeArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandShowChangeSlideSizeArchive#2` | `size` | Layout | New show canvas size in points. |

### `KN.CommandShowChangeThemeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandShowChangeThemeArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandShowChangeThemeArchive#2` | `show` | Layout | Show object receiving the new theme. |
| `KN.CommandShowChangeThemeArchive#3` | `theme` | Layout | New theme object reference. |
| `KN.CommandShowChangeThemeArchive#4` | `old_theme` | Layout | Previous theme object reference for undo. |
| `KN.CommandShowChangeThemeArchive#5` | `template_identifier` | Layout | New template identifier string associated with the theme. |
| `KN.CommandShowChangeThemeArchive#6` | `old_template_identifier` | Layout | Previous template identifier string for undo. |
| `KN.CommandShowChangeThemeArchive#7` | `identifier_to_style_map` | Layout | New map of stylesheet identifiers to identified style entries. |
| `KN.CommandShowChangeThemeArchive#8` | `old_identifier_to_style_map` | Layout | Previous stylesheet-identifier-to-style map for undo. |

### `KN.CommandShowChangeThemeArchive.IdentifierToStyleMap`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandShowChangeThemeArchive.IdentifierToStyleMap#1` | `styles` | Layout | Identified style entries keyed by their stylesheet identifiers. |

### `KN.CommandShowInsertSlideArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandShowInsertSlideArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandShowInsertSlideArchive#2` | `slide_nodes_being_inserted` | Layout | Slide-node objects inserted into the show tree. |
| `KN.CommandShowInsertSlideArchive#3` | `inserted_args_list` | Layout | Add operations specifying insertion indexes for the inserted slide-node paths. |
| `KN.CommandShowInsertSlideArchive#4` | `ids_of_slide_nodes_with_depth_changes` | Layout | UUIDs of existing or inserted slide nodes whose navigator depth changed. |
| `KN.CommandShowInsertSlideArchive#5` | `depths_of_slide_nodes_with_depth_changes` | Layout | New depths corresponding by position to the UUIDs in field 4. |
| `KN.CommandShowInsertSlideArchive#6` | `old_depths_of_slide_nodes_with_depth_changes` | Layout | Previous depths corresponding by position to the UUIDs in field 4. |
| `KN.CommandShowInsertSlideArchive#7` | `slide_nodes_for_depth_fix_up` | Layout | Slide-node objects whose depth must be repaired after insertion. |
| `KN.CommandShowInsertSlideArchive#8` | `depths_of_slide_nodes_for_depth_fix_up` | Layout | New depths corresponding by position to field 7. |
| `KN.CommandShowInsertSlideArchive#9` | `old_depths_of_slide_nodes_for_depth_fix_up` | Layout | Previous depths corresponding by position to field 7. |
| `KN.CommandShowInsertSlideArchive#10` | `kind` | Layout | Insert mode (ordinary insertion, paste insertion, or duplicate insertion). |
| `KN.CommandShowInsertSlideArchive#11` | `template_slide_nodes_being_inserted` | Layout | Template slide-node objects inserted with the live slide nodes. |
| `KN.CommandShowInsertSlideArchive#12` | `custom_format_keys` | Layout | UUID keys for custom formats carried by the inserted slides. |
| `KN.CommandShowInsertSlideArchive#13` | `collapsed_state_of_slide_nodes_being_inserted` | Layout | Collapsed navigator state corresponding by position to inserted slide nodes. |
| `KN.CommandShowInsertSlideArchive#14` | `working_slide_nodes_being_inserted` | Layout | Working-set slide-node references held while insertion is prepared. |
| `KN.CommandShowInsertSlideArchive#15` | `undo_archive` | Layout | Auxiliary object reference used to undo the slide insertion. |

### `KN.CommandShowMarkOutOfSyncRecordingArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandShowMarkOutOfSyncRecordingArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandShowMarkOutOfSyncRecordingArchive#2` | `show` | Layout | Show object whose recording synchronization state changes. |
| `KN.CommandShowMarkOutOfSyncRecordingArchive#3` | `old_recording` | Layout | Previous recording object reference for the show. |
| `KN.CommandShowMarkOutOfSyncRecordingArchive#4` | `old_is_recording_out_of_sync` | Layout | Previous recording-out-of-sync flag. |
| `KN.CommandShowMarkOutOfSyncRecordingArchive#5` | `new_is_recording_out_of_sync` | Layout | New recording-out-of-sync flag. |
| `KN.CommandShowMarkOutOfSyncRecordingArchive#6` | `old_modification_date` | Layout | Previous recording modification date. |
| `KN.CommandShowMarkOutOfSyncRecordingArchive#7` | `new_modification_date` | Layout | New recording modification date. |

### `KN.CommandShowMarkOutOfSyncRecordingIfNeededArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandShowMarkOutOfSyncRecordingIfNeededArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandShowMarkOutOfSyncRecordingIfNeededArchive#2` | `out_of_sync_token` | Layout | Token used to decide whether the show needs its recording marked out of sync. |

### `KN.CommandShowMoveSlideArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandShowMoveSlideArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandShowMoveSlideArchive#2` | `slide_nodes_being_moved_linearly` | Layout | Slide-node objects moved as one linear group in the show tree. |
| `KN.CommandShowMoveSlideArchive#3` | `rearranged_args_list` | Layout | From-index/to-index operations for moving slide-node paths. |
| `KN.CommandShowMoveSlideArchive#4` | `ids_of_slide_nodes_with_depth_changes` | Layout | UUIDs of slide nodes whose navigator depth changed during the move. |
| `KN.CommandShowMoveSlideArchive#5` | `depths_of_slide_nodes_with_depth_changes` | Layout | New depths corresponding by position to field 4. |
| `KN.CommandShowMoveSlideArchive#6` | `old_depths_of_slide_nodes_with_depth_changes` | Layout | Previous depths corresponding by position to field 4. |
| `KN.CommandShowMoveSlideArchive#7` | `slide_nodes_for_depth_fix_up` | Layout | Slide-node objects requiring a second depth repair pass. |
| `KN.CommandShowMoveSlideArchive#8` | `depths_of_slide_nodes_for_depth_fix_up` | Layout | New depths corresponding by position to field 7. |
| `KN.CommandShowMoveSlideArchive#9` | `old_depths_of_slide_nodes_for_depth_fix_up` | Layout | Previous depths corresponding by position to field 7. |

### `KN.CommandShowRemoveRecordingArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandShowRemoveRecordingArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandShowRemoveRecordingArchive#2` | `show` | Layout | Show object losing its recording. |
| `KN.CommandShowRemoveRecordingArchive#3` | `old_recording` | Layout | Recording object reference removed from the show. |

### `KN.CommandShowRemoveSlideArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandShowRemoveSlideArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandShowRemoveSlideArchive#2` | `slide_nodes_being_removed` | Layout | Slide-node objects removed from the show tree. |
| `KN.CommandShowRemoveSlideArchive#3` | `removed_args_list` | Layout | Remove operations specifying the original indexes of removed slide-node paths. |
| `KN.CommandShowRemoveSlideArchive#4` | `ids_of_slide_nodes_with_depth_changes` | Layout | UUIDs of remaining slide nodes whose navigator depth changed after removal. |
| `KN.CommandShowRemoveSlideArchive#5` | `depths_of_slide_nodes_with_depth_changes` | Layout | New depths corresponding by position to field 4. |
| `KN.CommandShowRemoveSlideArchive#6` | `old_depths_of_slide_nodes_with_depth_changes` | Layout | Previous depths corresponding by position to field 4. |
| `KN.CommandShowRemoveSlideArchive#7` | `slide_nodes_for_depth_fix_up` | Layout | Slide-node objects requiring depth repair after removal. |
| `KN.CommandShowRemoveSlideArchive#8` | `depths_of_slide_nodes_for_depth_fix_up` | Layout | New depths corresponding by position to field 7. |
| `KN.CommandShowRemoveSlideArchive#9` | `old_depths_of_slide_nodes_for_depth_fix_up` | Layout | Previous depths corresponding by position to field 7. |
| `KN.CommandShowRemoveSlideArchive#11` | `collapsed_state_of_slide_nodes_being_removed` | Layout | Collapsed navigator states corresponding by position to removed slide nodes. |

### `KN.CommandShowReplaceRecordingArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandShowReplaceRecordingArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandShowReplaceRecordingArchive#2` | `show` | Layout | Show object whose recording is replaced. |
| `KN.CommandShowReplaceRecordingArchive#3` | `replacement_recording` | Layout | New recording object reference. |
| `KN.CommandShowReplaceRecordingArchive#5` | `old_recording` | Layout | Previous recording object reference retained for undo. |

### `KN.CommandShowSetSlideNumberVisibilityArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandShowSetSlideNumberVisibilityArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandShowSetSlideNumberVisibilityArchive#3` | `slide_numbers_visible` | Layout | New show-wide slide-number visibility. |
| `KN.CommandShowSetSlideNumberVisibilityArchive#4` | `ids_of_slide_nodes_to_skip` | Layout | Slide-node UUIDs excluded from the visibility propagation. |
| `KN.CommandShowSetSlideNumberVisibilityArchive#5` | `ids_of_slide_nodes_already_correct` | Layout | Slide-node UUIDs already having the requested visibility and therefore not changed. |
| `KN.CommandShowSetSlideNumberVisibilityArchive#6` | `is_undo` | Layout | Whether this command is the undo direction of the visibility operation. |

### `KN.CommandShowSetSoundtrack`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandShowSetSoundtrack#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandShowSetSoundtrack#2` | `show` | Layout | Show object whose soundtrack reference changes. |
| `KN.CommandShowSetSoundtrack#3` | `soundtrack` | Layout | New soundtrack object reference. |
| `KN.CommandShowSetSoundtrack#4` | `old_soundtrack` | Layout | Previous soundtrack object reference for undo. |

### `KN.CommandShowSetValueArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandShowSetValueArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandShowSetValueArchive#2` | `show` | Layout | Show object whose scalar property changes. |
| `KN.CommandShowSetValueArchive#3` | `property` | Layout | Name of the show property changed. |
| `KN.CommandShowSetValueArchive#4` | `old_value` | Layout | Typed previous value of the show property. |
| `KN.CommandShowSetValueArchive#5` | `new_value` | Layout | Typed replacement value of the show property. |

### `KN.CommandShowSetValueArchive.PropertyValue`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandShowSetValueArchive.PropertyValue#1` | `bool_value` | Layout | Boolean alternative for a show-property value. |
| `KN.CommandShowSetValueArchive.PropertyValue#2` | `double_value` | Layout | Double alternative for a show-property value. |
| `KN.CommandShowSetValueArchive.PropertyValue#3` | `show_mode_value` | Layout | Show playback-mode alternative. Values are normal, autoplay, or hyperlinks-only. |
| `KN.CommandShowSetValueArchive.PropertyValue#4` | `size_value` | Layout | Size alternative for a show-property value. |

### `KN.CommandSlideNodeSetPropertyArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandSlideNodeSetPropertyArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandSlideNodeSetPropertyArchive#2` | `slide_node_id_path` | Layout | UUID path locating the slide node whose structural property is changed. |
| `KN.CommandSlideNodeSetPropertyArchive#3` | `property` | Layout | Name of the structural slide-node property being changed. |
| `KN.CommandSlideNodeSetPropertyArchive#4` | `old_value` | Layout | Previous Boolean value of the structural property. |
| `KN.CommandSlideNodeSetPropertyArchive#5` | `value` | Layout | New Boolean value of the structural property. |

### `KN.CommandSlideNodeSetViewStatePropertyArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandSlideNodeSetViewStatePropertyArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandSlideNodeSetViewStatePropertyArchive#2` | `slide_node_id_path` | Layout | UUID path locating the slide node whose view-state property is changed. |
| `KN.CommandSlideNodeSetViewStatePropertyArchive#3` | `property` | Layout | Name of the view-state property being changed. |
| `KN.CommandSlideNodeSetViewStatePropertyArchive#4` | `old_value` | Layout | Previous Boolean value of the view-state property. |
| `KN.CommandSlideNodeSetViewStatePropertyArchive#5` | `value` | Layout | New Boolean value of the view-state property. |

### `KN.MixedIdOperationArgs`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.MixedIdOperationArgs#1` | `args_list_types` | Layout | Ordered discriminator list selecting whether each operation entry is add, remove, show-placeholder, or hide-placeholder. |
| `KN.MixedIdOperationArgs#2` | `add_args_list` | Layout | Add operations, with an ID path and insertion index per entry. |
| `KN.MixedIdOperationArgs#3` | `show_placeholder_args_list` | Layout | Show-placeholder operations, with an ID path and placement indexes. |
| `KN.MixedIdOperationArgs#4` | `remove_args_list` | Layout | Remove operations, with an ID path and removal index per entry. |
| `KN.MixedIdOperationArgs#5` | `hide_placeholder_args_list` | Layout | Hide-placeholder operations, with an ID path and placement indexes. |

### `KN.SlideNodeArchive.SlideSpecificHyperlinkMapEntry`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.SlideNodeArchive.SlideSpecificHyperlinkMapEntry#1` | `slideNodeIDString` | Layout | String identity of the target slide node for a slide-specific hyperlink. |
| `KN.SlideNodeArchive.SlideSpecificHyperlinkMapEntry#2` | `infoOrStorageIDString` | Layout | Info or storage string identities associated with links to that target slide node. |

### `KN.SlideNumberAttachmentArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.SlideNumberAttachmentArchive#1` | `super` | Layout | Textual attachment base for the slide number. |

### `KN.UndoObjectArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.UndoObjectArchive#1` | `super` | Layout | Objects, stylesheet and key counts saved for undo. |

### `KNSOS.InducedVerifyDocumentWithServerCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KNSOS.InducedVerifyDocumentWithServerCommandArchive#1` | `super` | Layout | Embedded command envelope for server verification. |
| `KNSOS.InducedVerifyDocumentWithServerCommandArchive#2` | `slide_node_id_list` | Layout | Slide-node UUIDs whose document-side state is supplied for server verification. |
| `KNSOS.InducedVerifyDocumentWithServerCommandArchive#3` | `slide_node_id_list_undefined` | Layout | Mask stating that the slide-node UUID list is intentionally undefined. Preserve it separately from an empty list. |
| `KNSOS.InducedVerifyDocumentWithServerCommandArchive#4` | `template_slide_node_id_list` | Layout | Template slide-node UUIDs whose document-side state is supplied for server verification. |
| `KNSOS.InducedVerifyDocumentWithServerCommandArchive#5` | `template_slide_node_id_list_undefined` | Layout | Mask stating that the template-slide UUID list is intentionally undefined. Preserve it separately from an empty list. |

### `KNSOS.InducedVerifyDrawableZOrdersWithServerCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KNSOS.InducedVerifyDrawableZOrdersWithServerCommandArchive#1` | `super` | Layout | Embedded TSASOS verification command carrying server drawable z-order lists and its undefined mask. |

## Templates and placeholders

### `KN.ClassicStylesheetRecordArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.ClassicStylesheetRecordArchive#1` | `identifier_to_style_map` | Layout | Identified style entries used by the classic stylesheet record. |
| `KN.ClassicStylesheetRecordArchive#2` | `deprecated_theme` | Layout | Legacy theme object reference retained for old-format compatibility. |

### `KN.ClassicThemeRecordArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.ClassicThemeRecordArchive#1` | `uuid` | Layout | UUID string identifying the classic theme record. |
| `KN.ClassicThemeRecordArchive#2` | `stylesheetRecord` | Layout | Classic stylesheet record object reference. |
| `KN.ClassicThemeRecordArchive#3` | `templates` | Layout | Template slide object references belonging to the classic theme. |

### `KN.CommandChangeTemplateSlideArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandChangeTemplateSlideArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandChangeTemplateSlideArchive#2` | `slide_id_path` | Layout | UUID path locating the live slide whose template is changed. |
| `KN.CommandChangeTemplateSlideArchive#3` | `template_slide_node` | Layout | New template slide-node object reference. |
| `KN.CommandChangeTemplateSlideArchive#4` | `old_template_slide_node` | Layout | Previous template slide-node reference for undo. |
| `KN.CommandChangeTemplateSlideArchive#5` | `is_undo_redo` | Layout | Whether the command is executing as an undo or redo operation. |
| `KN.CommandChangeTemplateSlideArchive#6` | `target_prototype` | Layout | Prototype object reference used as the target of the template change. |

### `KN.CommandInsertTemplateArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandInsertTemplateArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandInsertTemplateArchive#7` | `undo_template_change_commands` | Layout | Template-change command references needed to undo the insertion. |
| `KN.CommandInsertTemplateArchive#8` | `set_inserted_slide_as_default_template_slide` | Layout | Whether the inserted template slide becomes the theme default. |
| `KN.CommandInsertTemplateArchive#9` | `undo_replacement_template_slide_node` | Layout | Previous replacement template node used when undoing a default-template replacement. |

### `KN.CommandMoveTemplatesArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandMoveTemplatesArchive#1` | `super` | Layout | Container and child ordering for moving templates. |
| `KN.CommandMoveTemplatesArchive#3` | `template_slides` | Layout | Template slide objects being reordered. |
| `KN.CommandMoveTemplatesArchive#4` | `previous_indexes_keys` | Layout | Template slide references used as keys for the previous-index map. |
| `KN.CommandMoveTemplatesArchive#5` | `previous_indexes_values` | Layout | Previous indexes corresponding by position to field 4. |
| `KN.CommandMoveTemplatesArchive#6` | `final_template_arrangement` | Layout | Template slide references in their final order. |

### `KN.CommandPrimitiveInsertTemplateArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandPrimitiveInsertTemplateArchive#1` | `super` | Layout | Container, inserted templates and insertion arguments. |
| `KN.CommandPrimitiveInsertTemplateArchive#2` | `was_inserted_with_drop` | Layout | Whether the template was inserted by a drag-and-drop action. |
| `KN.CommandPrimitiveInsertTemplateArchive#3` | `custom_format_keys` | Layout | UUID keys for custom formats carried by the inserted template. |
| `KN.CommandPrimitiveInsertTemplateArchive#4` | `previous_classic_theme_records` | Layout | Classic theme records present before insertion. |

### `KN.CommandPrimitiveRemoveTemplateArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandPrimitiveRemoveTemplateArchive#1` | `super` | Layout | Container, removed templates and removal arguments. |
| `KN.CommandPrimitiveRemoveTemplateArchive#3` | `previous_classic_theme_records` | Layout | Classic theme records present before the primitive removal. |

### `KN.CommandRemoveTemplateArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandRemoveTemplateArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandRemoveTemplateArchive#5` | `replacement_template_slide_node` | Layout | Template node replacing the removed template, when one exists. |
| `KN.CommandRemoveTemplateArchive#6` | `template_change_commands` | Layout | Template-change command references performed with the removal. |
| `KN.CommandRemoveTemplateArchive#7` | `default_template_slide_node_was_replaced` | Layout | Whether removal replaced the theme's default template node. |

### `KN.CommandSlidePrimitiveSetTemplateArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandSlidePrimitiveSetTemplateArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandSlidePrimitiveSetTemplateArchive#2` | `slide_id_path` | Layout | UUID path locating the slide whose template UUID changes. |
| `KN.CommandSlidePrimitiveSetTemplateArchive#3` | `template_id` | Layout | UUID of the selected template. |
| `KN.CommandSlidePrimitiveSetTemplateArchive#4` | `old_template_slide_node` | Layout | Previous template slide-node reference for undo. |

### `KN.CommandSlidePropagateSetPlaceholderForTagArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandSlidePropagateSetPlaceholderForTagArchive#1` | `super` | Layout | Slide ID, placeholder objects and tags before and after the change. |
| `KN.CommandSlidePropagateSetPlaceholderForTagArchive#2` | `placeholder_id` | Layout | UUID of the propagated placeholder receiving the tag. |
| `KN.CommandSlidePropagateSetPlaceholderForTagArchive#3` | `original_id` | Layout | UUID of the original placeholder from which the propagated placeholder derives. |

### `KN.CommandSlideResetTemplateBackgroundObjectsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandSlideResetTemplateBackgroundObjectsArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandSlideResetTemplateBackgroundObjectsArchive#2` | `slide_id_path` | Layout | Optional UUID path locating the slide whose inherited template background objects are reset. |

### `KN.CommandSlideSetPlaceholdersForTagsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandSlideSetPlaceholdersForTagsArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandSlideSetPlaceholdersForTagsArchive#2` | `slide_id` | Layout | UUID of the slide whose placeholder tags are changed. |
| `KN.CommandSlideSetPlaceholdersForTagsArchive#3` | `infos` | Layout | Drawable or placeholder object references receiving the new tags. |
| `KN.CommandSlideSetPlaceholdersForTagsArchive#4` | `tags` | Layout | New placeholder tags corresponding by position to infos. |
| `KN.CommandSlideSetPlaceholdersForTagsArchive#5` | `old_tags` | Layout | Previous placeholder tags corresponding by position to old_infos for undo. |
| `KN.CommandSlideSetPlaceholdersForTagsArchive#6` | `old_infos` | Layout | Previous drawable or placeholder references corresponding by position to old_tags for undo. |

### `KN.CommandSlideUpdateTemplateDrawables`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandSlideUpdateTemplateDrawables#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandSlideUpdateTemplateDrawables#2` | `slide_id` | Layout | UUID of the slide whose template-owned drawable arrangement is updated. |
| `KN.CommandSlideUpdateTemplateDrawables#3` | `id_placement_operation_args` | Layout | From-index/to-index operations placing template drawable IDs. |
| `KN.CommandSlideUpdateTemplateDrawables#4` | `old_child_infos_for_undo` | Layout | Previous child object references used to undo the placement changes. |

### `KN.CommandTemplateSetBodyStylesArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandTemplateSetBodyStylesArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandTemplateSetBodyStylesArchive#2` | `template_id` | Layout | UUID of the template whose body styles change. |
| `KN.CommandTemplateSetBodyStylesArchive#3` | `new_paragraph_styles` | Layout | New paragraph-style references for body levels. |
| `KN.CommandTemplateSetBodyStylesArchive#4` | `new_list_styles` | Layout | New list-style references for body levels. |
| `KN.CommandTemplateSetBodyStylesArchive#5` | `old_paragraph_styles` | Layout | Previous paragraph-style references for undo. |
| `KN.CommandTemplateSetBodyStylesArchive#6` | `old_list_styles` | Layout | Previous list-style references for undo. |

### `KN.CommandTemplateSetThumbnailTextArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandTemplateSetThumbnailTextArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandTemplateSetThumbnailTextArchive#2` | `template_id` | Layout | UUID of the template whose thumbnail text changes. |
| `KN.CommandTemplateSetThumbnailTextArchive#3` | `is_body` | Layout | Selects the body placeholder when true and the title when false. |
| `KN.CommandTemplateSetThumbnailTextArchive#4` | `new_text` | Layout | New cached thumbnail text. |
| `KN.CommandTemplateSetThumbnailTextArchive#5` | `old_text` | Layout | Previous cached thumbnail text for undo. |

### `KN.CommandTemplateSlideSetPlaceholderForTagArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandTemplateSlideSetPlaceholderForTagArchive#1` | `super` | Layout | Slide ID, placeholder objects and tags before and after the change. |
| `KN.CommandTemplateSlideSetPlaceholderForTagArchive#2` | `placeholder_id` | Layout | UUID of the template placeholder whose tag is changed. |
| `KN.CommandTemplateSlideSetPlaceholderForTagArchive#3` | `tag` | Layout | New tag for the template placeholder. Omission represents an absent optional tag. |

### `KN.PrototypeForUndoTemplateChangeArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.PrototypeForUndoTemplateChangeArchive#1` | `slide_style` | Layout | Slide-style object reference saved before a template change. |
| `KN.PrototypeForUndoTemplateChangeArchive#2` | `template_slide_id` | Layout | UUID of the template slide involved in the undo snapshot. |
| `KN.PrototypeForUndoTemplateChangeArchive#3` | `drawable_info_id_list` | Layout | Drawable-info UUIDs saved for the template-change undo snapshot. |
| `KN.PrototypeForUndoTemplateChangeArchive#4` | `placeholders` | Layout | Placeholder object references saved for undo. |
| `KN.PrototypeForUndoTemplateChangeArchive#5` | `placeholder_tags_list` | Layout | Placeholder tags corresponding by position to the saved placeholders. |

### `KNSOS.CommandSlideReapplyTemplateSlideArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KNSOS.CommandSlideReapplyTemplateSlideArchive#1` | `super` | Layout | Embedded TSASOS master-reapply command carrying items to visit, its undefined mask, and the undo flag. |

## Builds, steps and transition properties

Each build attribute tuple pairs a property with a typed value.
Use `KN.BuildAttributeValueArchive#7` to choose a slot. For a
transition change, `KN.CommandTransitionSetValueArchive#2` gives
the slide node path, tags 3 and 4 carry the old and new settings and
tag 5 names the property. The [slide transition](keynote.md#transitions)
itself nests those settings under a different tag.

### `KN.BuildAttributeTupleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.BuildAttributeTupleArchive#1` | `property` | Layout | Name of the build property represented by this tuple. |
| `KN.BuildAttributeTupleArchive#2` | `value` | Layout | Typed value of the named build property. |
| `KN.BuildAttributeTupleArchive#3` | `build_id` | Layout | UUID identifying the build to which the property applies. |
| `KN.BuildAttributeTupleArchive#4` | `build_chunk_identifier` | Layout | Build/chunk identity identifying the step to which the property applies. |

### `KN.BuildAttributeValueArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.BuildAttributeValueArchive#1` | `integer_value` | Layout | Integer-valued build attribute payload, used when `type` is `k_integer`. |
| `KN.BuildAttributeValueArchive#2` | `double_value` | Layout | Double-valued build attribute payload, used when `type` is `k_double`. |
| `KN.BuildAttributeValueArchive#3` | `bool_value` | Layout | Boolean build attribute payload, used when `type` is `k_bool`. |
| `KN.BuildAttributeValueArchive#4` | `string_value` | Layout | String-valued build attribute payload, used when `type` is `k_string`. |
| `KN.BuildAttributeValueArchive#5` | `path_source_value` | Layout | Path data for a build attribute, used when `type` is `k_path_source`. |
| `KN.BuildAttributeValueArchive#6` | `color_value` | Layout | Color payload for a build attribute, used when `type` is `k_color`. |
| `KN.BuildAttributeValueArchive#7` | `type` | Layout | Selects the active value slot. A reader needs the discriminator even when several slots are present. |

### `KN.CommandBuildChunkSetValueArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandBuildChunkSetValueArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandBuildChunkSetValueArchive#2` | `tuples_to_update` | Layout | Tuple references changed by the chunk-level property update. |
| `KN.CommandBuildChunkSetValueArchive#3` | `old_tuples_to_update` | Layout | Previous tuple references for undo. |

### `KN.CommandBuildSetValueArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandBuildSetValueArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandBuildSetValueArchive#2` | `tuple` | Layout | Main build-attribute tuple whose property is being changed. |
| `KN.CommandBuildSetValueArchive#3` | `chunks_to_add` | Layout | Chunk object references added by the property change. |
| `KN.CommandBuildSetValueArchive#4` | `identifiers_for_chunks_to_insert_after` | Layout | Chunk identities anchoring added chunks. |
| `KN.CommandBuildSetValueArchive#5` | `identifiers_for_chunks_to_remove` | Layout | Chunk identities removed by the property change. |
| `KN.CommandBuildSetValueArchive#6` | `tuples_to_update` | Layout | Build-attribute tuples rewritten by the command and its subcommands. |
| `KN.CommandBuildSetValueArchive#7` | `old_tuple_for_main_property` | Layout | Previous main tuple for undo. |
| `KN.CommandBuildSetValueArchive#8` | `old_tuples_to_update_for_sub_commands` | Layout | Previous tuple references changed by subordinate chunk commands. |
| `KN.CommandBuildSetValueArchive#9` | `identifiers_for_added_chunks` | Layout | Identities assigned to chunks added by the command. |
| `KN.CommandBuildSetValueArchive#10` | `generated_identifiers` | Layout | Identities generated while adding chunks. |
| `KN.CommandBuildSetValueArchive#11` | `removed_chunks` | Layout | Chunk object references removed by the command. |
| `KN.CommandBuildSetValueArchive#12` | `identifiers_for_chunks_prior_to_removed_chunks` | Layout | Identities immediately preceding removed chunks, preserving their insertion anchors. |
| `KN.CommandBuildSetValueArchive#13` | `old_chunk_ID_seed` | Layout | Previous seed used to allocate local chunk identifiers. |
| `KN.CommandBuildSetValueArchive#14` | `old_chunk_identifiers` | Layout | Previous chunk identities retained for undo. |
| `KN.CommandBuildSetValueArchive#15` | `chunks_removed_during_undo` | Layout | Chunk references removed while undoing the command. |

### `KN.CommandBuildUpdateChunkCountArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandBuildUpdateChunkCountArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandBuildUpdateChunkCountArchive#2` | `slide_id` | Layout | UUID of the slide whose build chunk count changes. |
| `KN.CommandBuildUpdateChunkCountArchive#3` | `drawable_ids` | Layout | Drawable UUIDs whose build chunk counts drive the update. |
| `KN.CommandBuildUpdateChunkCountArchive#4` | `expected_delivery_style_tuples` | Layout | Expected delivery-style tuples used while deriving the new chunk set. |
| `KN.CommandBuildUpdateChunkCountArchive#5` | `chunks_to_add` | Layout | Chunk references added to satisfy the new count. |
| `KN.CommandBuildUpdateChunkCountArchive#6` | `identifiers_for_chunks_to_insert_after` | Layout | Chunk identities anchoring added chunks. |
| `KN.CommandBuildUpdateChunkCountArchive#7` | `identifiers_for_chunks_to_remove` | Layout | Chunk identities removed to reach the new count. |
| `KN.CommandBuildUpdateChunkCountArchive#8` | `tuples_to_update` | Layout | Tuple references updated by the count change. |
| `KN.CommandBuildUpdateChunkCountArchive#9` | `needs_async_process_changes_selection_update` | Layout | Whether an asynchronous processing path must refresh selection after the change. |
| `KN.CommandBuildUpdateChunkCountArchive#10` | `old_tuples_to_update` | Layout | Previous tuple references for undo. |
| `KN.CommandBuildUpdateChunkCountArchive#11` | `identifiers_for_added_chunks` | Layout | Identities assigned to chunks added by the count change. |
| `KN.CommandBuildUpdateChunkCountArchive#12` | `generated_identifiers` | Layout | Identities generated during chunk creation. |
| `KN.CommandBuildUpdateChunkCountArchive#13` | `removed_chunks` | Layout | Chunk references removed by the count change. |
| `KN.CommandBuildUpdateChunkCountArchive#14` | `identifiers_for_chunks_prior_to_removed_chunks` | Layout | Identities preceding removed chunks, preserving their old insertion anchors. |
| `KN.CommandBuildUpdateChunkCountArchive#15` | `old_delivery_style_tuples` | Layout | Previous delivery-style tuples for undo. |
| `KN.CommandBuildUpdateChunkCountArchive#16` | `old_chunk_ID_seeds` | Layout | Previous local chunk-ID seeds, corresponding to affected build state. |
| `KN.CommandBuildUpdateChunkCountArchive#17` | `old_chunk_identifiers` | Layout | Previous chunk identities for undo. |
| `KN.CommandBuildUpdateChunkCountArchive#18` | `working_builds` | Layout | Working-set build references held while the count update is processed. |
| `KN.CommandBuildUpdateChunkCountArchive#19` | `chunks_removed_during_undo` | Layout | Chunk references removed while undoing the count update. |
| `KN.CommandBuildUpdateChunkCountArchive#20` | `chunks_added_during_undo` | Layout | Chunk references added while undoing the count update. |

### `KN.CommandBuildUpdateChunkReferentsArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandBuildUpdateChunkReferentsArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandBuildUpdateChunkReferentsArchive#2` | `build_id` | Layout | UUID of the build whose chunk referents are updated. |
| `KN.CommandBuildUpdateChunkReferentsArchive#3` | `tuples_to_update` | Layout | New tuple references for the build's chunk referents. |
| `KN.CommandBuildUpdateChunkReferentsArchive#4` | `old_tuples_to_update` | Layout | Previous tuple references for undo. |

### `KN.CommandSetThemeCustomEffectTimingCurveArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandSetThemeCustomEffectTimingCurveArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandSetThemeCustomEffectTimingCurveArchive#2` | `name` | Layout | Name of the theme timing curve being set. |
| `KN.CommandSetThemeCustomEffectTimingCurveArchive#3` | `path_source` | Layout | New path source defining the timing curve. |
| `KN.CommandSetThemeCustomEffectTimingCurveArchive#4` | `old_path_source` | Layout | Previous path source for the timing curve. |

### `KN.CommandSlideInsertBuildArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandSlideInsertBuildArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandSlideInsertBuildArchive#2` | `insert_build_description` | Layout | Reference to the description of the build and chunks being inserted. |
| `KN.CommandSlideInsertBuildArchive#3` | `identifier_for_chunk_to_insert_after` | Layout | Chunk identity anchoring the new build's first chunk. |
| `KN.CommandSlideInsertBuildArchive#4` | `should_create_chunks` | Layout | True to create build chunks on insertion. |
| `KN.CommandSlideInsertBuildArchive#5` | `old_tuples_to_update` | Layout | Previous build-attribute tuples that will be changed by insertion. |
| `KN.CommandSlideInsertBuildArchive#6` | `was_initialized_over_the_wire` | Layout | Whether this command was initialized from a serialized wire representation. |
| `KN.CommandSlideInsertBuildArchive#7` | `has_been_committed` | Layout | Whether the insertion command has reached its committed state. |

### `KN.CommandSlideInsertBuildChunkArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandSlideInsertBuildChunkArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandSlideInsertBuildChunkArchive#2` | `slide_id` | Layout | UUID of the slide receiving the chunk. |
| `KN.CommandSlideInsertBuildChunkArchive#3` | `chunk_to_insert` | Layout | Build-chunk object reference being inserted. |
| `KN.CommandSlideInsertBuildChunkArchive#4` | `identifier_for_chunk_to_insert_after` | Layout | Chunk identity anchoring the inserted chunk. |
| `KN.CommandSlideInsertBuildChunkArchive#5` | `tuples_to_update` | Layout | Build-attribute tuple references updated by the insertion. |
| `KN.CommandSlideInsertBuildChunkArchive#6` | `old_tuples_to_update` | Layout | Previous tuple references for undo. |
| `KN.CommandSlideInsertBuildChunkArchive#7` | `needs_selection_update` | Layout | Whether the build-selection UI must be refreshed after insertion. |
| `KN.CommandSlideInsertBuildChunkArchive#8` | `should_assign_chunk_identifier` | Layout | Whether the inserted chunk receives a new local chunk identifier. |

### `KN.CommandSlideMoveBuildChunksArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandSlideMoveBuildChunksArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandSlideMoveBuildChunksArchive#2` | `identifiers_for_chunks_to_move` | Layout | Build/chunk identities selected for movement. |
| `KN.CommandSlideMoveBuildChunksArchive#3` | `identifiers_for_chunks_to_move_after` | Layout | Build/chunk identity after which the selected chunks are placed. |
| `KN.CommandSlideMoveBuildChunksArchive#4` | `identifiers_for_chunks_to_move_after_for_undo` | Layout | Previous placement anchors used to undo the movement. |
| `KN.CommandSlideMoveBuildChunksArchive#5` | `tuples_to_update` | Layout | Build-attribute tuple references updated by the reorder. |
| `KN.CommandSlideMoveBuildChunksArchive#6` | `old_tuples_to_update` | Layout | Previous tuple references for undo. |
| `KN.CommandSlideMoveBuildChunksArchive#7` | `identifiers_for_chunks_to_move_including_clustered_inactive_chunks` | Layout | Selected identities including inactive chunks clustered with an active chunk. |

### `KN.CommandSlideRemoveBuildArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandSlideRemoveBuildArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandSlideRemoveBuildArchive#2` | `remove_build_description` | Layout | Reference to the description of the build and chunks being removed. |
| `KN.CommandSlideRemoveBuildArchive#3` | `build` | Layout | Build object reference being removed. |
| `KN.CommandSlideRemoveBuildArchive#4` | `chunks_to_insert` | Layout | Replacement or preserved chunks inserted while removing the build. |
| `KN.CommandSlideRemoveBuildArchive#5` | `identifiers_for_chunks_to_insert_after` | Layout | Chunk identities anchoring chunks inserted during removal. |
| `KN.CommandSlideRemoveBuildArchive#6` | `old_tuples_to_update` | Layout | Previous build-attribute tuples changed by the removal. |
| `KN.CommandSlideRemoveBuildArchive#7` | `fallback_chunk_identifiers` | Layout | Fallback anchors for chunks inserted during removal. |

### `KN.CommandSlideRemoveBuildChunkArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandSlideRemoveBuildChunkArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandSlideRemoveBuildChunkArchive#2` | `slide_id` | Layout | UUID of the slide losing the chunk. |
| `KN.CommandSlideRemoveBuildChunkArchive#3` | `removed_chunk` | Layout | Removed build-chunk object reference. |
| `KN.CommandSlideRemoveBuildChunkArchive#4` | `identifier_for_chunk_to_remove` | Layout | Build/chunk identity of the removed chunk. |
| `KN.CommandSlideRemoveBuildChunkArchive#5` | `identifier_for_chunk_to_insert_after` | Layout | Chunk identity anchoring any replacement insertion. |
| `KN.CommandSlideRemoveBuildChunkArchive#6` | `tuples_to_update` | Layout | Build-attribute tuple references updated by removal. |
| `KN.CommandSlideRemoveBuildChunkArchive#7` | `old_tuples_to_update` | Layout | Previous tuple references for undo. |
| `KN.CommandSlideRemoveBuildChunkArchive#8` | `needs_selection_update` | Layout | Whether the build-selection UI must be refreshed after removal. |

### `KN.CommandTransitionSetValueArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandTransitionSetValueArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandTransitionSetValueArchive#2` | `slide_node_id_path` | Layout | UUID path locating the slide node whose transition changes. |
| `KN.CommandTransitionSetValueArchive#3` | `old_attributes` | Layout | Previous transition attributes for undo. |
| `KN.CommandTransitionSetValueArchive#4` | `attributes` | Layout | New transition attributes. |
| `KN.CommandTransitionSetValueArchive#5` | `property` | Layout | Name of the transition property being changed. Exact accepted strings are not declared here. |

### `KN.InsertBuildDescriptionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.InsertBuildDescriptionArchive#1` | `slide_id` | Layout | UUID of the slide receiving the build. |
| `KN.InsertBuildDescriptionArchive#2` | `build_to_insert` | Layout | Reference to the build object being inserted. |
| `KN.InsertBuildDescriptionArchive#3` | `chunks_to_insert` | Layout | References to build chunks inserted with the build. |
| `KN.InsertBuildDescriptionArchive#4` | `should_assign_chunk_identifiers` | Layout | Whether the insertion must allocate chunk identifiers for the inserted chunks. |
| `KN.InsertBuildDescriptionArchive#5` | `identifers_for_chunks_to_insert_after` | Layout | Chunk identities giving the insertion anchor for each inserted chunk. |
| `KN.InsertBuildDescriptionArchive#6` | `tuples_to_update` | Layout | Build-attribute tuple references that must be updated as insertion changes identities or ordering. |
| `KN.InsertBuildDescriptionArchive#7` | `fallback_chunk_identifiers` | Layout | Fallback insertion anchors when the preferred chunk identity is unavailable. |
| `KN.InsertBuildDescriptionArchive#8` | `is_for_paste` | Layout | Whether this insertion came from a paste operation. |

### `KN.RemoveBuildDescriptionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.RemoveBuildDescriptionArchive#1` | `slide_id` | Layout | UUID of the slide from which a build is removed. |
| `KN.RemoveBuildDescriptionArchive#2` | `build_id` | Layout | UUID of the build being removed. |
| `KN.RemoveBuildDescriptionArchive#3` | `should_remove_chunks` | Layout | Whether chunks belonging to the removed build are also removed. |
| `KN.RemoveBuildDescriptionArchive#4` | `should_remove_chunk_identifiers` | Layout | Whether the removed chunks' local identifiers are also removed. |
| `KN.RemoveBuildDescriptionArchive#5` | `tuples_to_update` | Layout | Build-attribute tuple references that must be updated after removal. |

### `KN.ThemeCustomTimingCurveArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.ThemeCustomTimingCurveArchive#1` | `name` | Layout | Theme-defined timing-curve name. |
| `KN.ThemeCustomTimingCurveArchive#2` | `curve` | Layout | Path source defining the named timing curve. |

## Slide objects, audio and live video

### `KN.ChartInfoGeometryCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.ChartInfoGeometryCommandArchive#1` | `super` | Layout | Embedded generic info-geometry command, including new/old geometry and placeholder-geometry flags. |
| `KN.ChartInfoGeometryCommandArchive#2` | `previous_legend_offset` | Layout | Legend offset before this chart geometry command. |
| `KN.ChartInfoGeometryCommandArchive#3` | `previous_legend_size` | Layout | Legend size before this chart geometry command. |
| `KN.ChartInfoGeometryCommandArchive#4` | `adjusted_legend_offset` | Layout | Legend offset after the chart geometry adjustment. |
| `KN.ChartInfoGeometryCommandArchive#5` | `adjusted_legend_size` | Layout | Legend size after the chart geometry adjustment. |

### `KN.CommandLiveVideoInfoApplyPreset`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandLiveVideoInfoApplyPreset#1` | `super` | Layout | Preset style and rollback style for the live video. |

### `KN.CommandLiveVideoInfoSetSource`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandLiveVideoInfoSetSource#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandLiveVideoInfoSetSource#2` | `live_video_info_id_path` | Layout | UUID path locating the live-video info record. |
| `KN.CommandLiveVideoInfoSetSource#3` | `source_id` | Layout | New live-video source UUID. |
| `KN.CommandLiveVideoInfoSetSource#4` | `local_collaboration_command_usage_token` | Layout | Local collaboration token associated with the source assignment. |
| `KN.CommandLiveVideoInfoSetSource#5` | `working_source_old_collaboration_command_usage_state` | Layout | Working copy of the source's previous collaboration-usage state. |
| `KN.CommandLiveVideoInfoSetSource#6` | `old_source` | Layout | Previous live-video source object reference. |
| `KN.CommandLiveVideoInfoSetSource#7` | `old_source_id` | Layout | Previous live-video source UUID. |

### `KN.CommandLiveVideoInfoSetValue`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandLiveVideoInfoSetValue#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandLiveVideoInfoSetValue#2` | `live_video_info_id_path` | Layout | UUID path locating the live-video info record. |
| `KN.CommandLiveVideoInfoSetValue#3` | `property` | Layout | Enum selecting which live-video info property is being changed. |
| `KN.CommandLiveVideoInfoSetValue#4` | `value` | Layout | New typed live-video property value. |
| `KN.CommandLiveVideoInfoSetValue#5` | `old_value` | Layout | Previous typed live-video property value for undo. |

### `KN.CommandLiveVideoInfoSetValue.PropertyValue`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandLiveVideoInfoSetValue.PropertyValue#1` | `scale` | Layout | Scale value for the live-video source. |
| `KN.CommandLiveVideoInfoSetValue.PropertyValue#2` | `normalized_offset` | Layout | Normalized source offset value. |
| `KN.CommandLiveVideoInfoSetValue.PropertyValue#3` | `mask_kind` | Layout | Mask-shape selector value. |
| `KN.CommandLiveVideoInfoSetValue.PropertyValue#4` | `mask_corner_radius` | Layout | Corner radius for the selected mask. |
| `KN.CommandLiveVideoInfoSetValue.PropertyValue#5` | `is_placeholder` | Layout | Whether the live-video object is a placeholder. |
| `KN.CommandLiveVideoInfoSetValue.PropertyValue#6` | `background_kind` | Layout | Background-mode selector value. |
| `KN.CommandLiveVideoInfoSetValue.PropertyValue#7` | `background_fill` | Layout | Background fill for the live-video object. |

### `KN.CommandLiveVideoSourceSetValue`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandLiveVideoSourceSetValue#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandLiveVideoSourceSetValue#2` | `live_video_source_id` | Layout | UUID of the live-video source whose property changes. |
| `KN.CommandLiveVideoSourceSetValue#3` | `property` | Layout | Enum selecting which live-video source property is being changed. |
| `KN.CommandLiveVideoSourceSetValue#4` | `value` | Layout | New typed live-video source property value. |
| `KN.CommandLiveVideoSourceSetValue#5` | `old_value` | Layout | Previous typed live-video source property value for undo. |

### `KN.CommandLiveVideoSourceSetValue.PropertyValue`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandLiveVideoSourceSetValue.PropertyValue#1` | `name` | Layout | New display name for the capture source. |
| `KN.CommandLiveVideoSourceSetValue.PropertyValue#2` | `capture_device_description` | Layout | New capture-device description. |
| `KN.CommandLiveVideoSourceSetValue.PropertyValue#3` | `poster_image_data` | Layout | New poster-image data reference for the source. |
| `KN.CommandLiveVideoSourceSetValue.PropertyValue#4` | `symbol_abbreviation_text` | Layout | New abbreviated symbol text. |
| `KN.CommandLiveVideoSourceSetValue.PropertyValue#5` | `symbol_image_identifier` | Layout | New symbol image identifier. |
| `KN.CommandLiveVideoSourceSetValue.PropertyValue#6` | `symbol_tint_color_identifier` | Layout | New symbol tint-color identifier. |

### `KN.CommandLiveVideoStyleSetValue`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandLiveVideoStyleSetValue#1` | `super` | Layout | Base command and prior style for a live video style edit. |
| `KN.CommandLiveVideoStyleSetValue#2` | `change` | Layout | Media-style change set applied to the live-video style. |

### `KN.CommandMotionBackgroundStyleSetValueArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandMotionBackgroundStyleSetValueArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandMotionBackgroundStyleSetValueArchive#2` | `old_style` | Layout | Previous motion-background style object reference. |
| `KN.CommandMotionBackgroundStyleSetValueArchive#3` | `change` | Layout | Property change set applied to the motion-background style. |
| `KN.CommandMotionBackgroundStyleSetValueArchive#4` | `slide_id_path` | Layout | UUID path locating the slide whose motion-background style changes. |
| `KN.CommandMotionBackgroundStyleSetValueArchive#5` | `old_slide_style` | Layout | Previous slide-style object reference associated with the background. |
| `KN.CommandMotionBackgroundStyleSetValueArchive#6` | `undo_property_change` | Layout | Inverse property change set used when undoing the style update. |

### `KN.CommandMotionBackgroundStyleUpdatePosterFrameDataArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandMotionBackgroundStyleUpdatePosterFrameDataArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandMotionBackgroundStyleUpdatePosterFrameDataArchive#2` | `motion_background_style` | Layout | Motion-background style object whose poster frame changes. |
| `KN.CommandMotionBackgroundStyleUpdatePosterFrameDataArchive#3` | `poster_image_data` | Layout | New poster-frame data reference. |
| `KN.CommandMotionBackgroundStyleUpdatePosterFrameDataArchive#4` | `old_poster_image_data` | Layout | Previous poster-frame data reference for undo. |

### `KN.CommandSlideInsertDrawablesArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandSlideInsertDrawablesArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandSlideInsertDrawablesArchive#2` | `slide_id` | Layout | UUID of the destination slide. |
| `KN.CommandSlideInsertDrawablesArchive#3` | `drawables` | Layout | Drawable object references inserted on the slide. |
| `KN.CommandSlideInsertDrawablesArchive#4` | `args_list` | Layout | Mixed add/show-placeholder/remove/hide-placeholder operations describing placement of inserted drawables. |
| `KN.CommandSlideInsertDrawablesArchive#5` | `update_geometry_to_match_object_placeholder` | Layout | Whether inserted objects using the object-placeholder geometry should have their geometry updated to match it. |
| `KN.CommandSlideInsertDrawablesArchive#6` | `ids_of_drawables_using_object_placeholder_geometry` | Layout | UUIDs of inserted drawables currently using object-placeholder geometry. |
| `KN.CommandSlideInsertDrawablesArchive#7` | `sage_placeholder_tags_list` | Layout | Placeholder tags associated with the inserted drawables. |
| `KN.CommandSlideInsertDrawablesArchive#8` | `undo_archive` | Layout | Reference to auxiliary undo data for the insertion. |
| `KN.CommandSlideInsertDrawablesArchive#9` | `is_pasting` | Layout | Whether the drawable insertion is part of a paste. |
| `KN.CommandSlideInsertDrawablesArchive#10` | `insert_build_descriptions` | Layout | Build insertion descriptions created alongside the drawables. |
| `KN.CommandSlideInsertDrawablesArchive#11` | `remove_build_descriptions` | Layout | Build removal descriptions needed to undo or reconcile the insertion. |
| `KN.CommandSlideInsertDrawablesArchive#12` | `remove_slide_specific_hyperlinks` | Layout | Whether links targeting slide-specific objects are removed during insertion. |
| `KN.CommandSlideInsertDrawablesArchive#13` | `custom_format_keys` | Layout | UUID keys for custom formats carried by the inserted content. |
| `KN.CommandSlideInsertDrawablesArchive#16` | `saved_next_untitled_resolver_index` | Layout | Saved counter used to restore generated untitled names during undo. |
| `KN.CommandSlideInsertDrawablesArchive#17` | `geometry_of_object_placeholder_for_comparison_to_restore_link` | Layout | Object-placeholder geometry snapshot used to decide whether a restored link should be reinstated. |
| `KN.CommandSlideInsertDrawablesArchive#18` | `working_drawables` | Layout | Working-set drawable references held while the insertion command is prepared. |
| `KN.CommandSlideInsertDrawablesArchive#19` | `working_insert_build_descriptions` | Layout | Working-set build insertion descriptions held while the command is prepared. |
| `KN.CommandSlideInsertDrawablesArchive#20` | `instructional_text_list` | Layout | Instructional or sample text associated with the inserted placeholder objects. |

### `KN.CommandSlideMoveDrawableZOrderArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandSlideMoveDrawableZOrderArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandSlideMoveDrawableZOrderArchive#4` | `old_ordered_infos` | Layout | Previous drawable order before the z-order rearrangement. |
| `KN.CommandSlideMoveDrawableZOrderArchive#6` | `args_list` | Layout | From-index/to-index rearrangements for the slide's drawable order. |
| `KN.CommandSlideMoveDrawableZOrderArchive#7` | `slide_id` | Layout | UUID of the slide whose drawable order changes. |
| `KN.CommandSlideMoveDrawableZOrderArchive#8` | `old_ordered_infos_on_slide_for_undo` | Layout | Previous on-slide drawable order retained for undo. |

### `KN.CommandSlideRemoveDrawableArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandSlideRemoveDrawableArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandSlideRemoveDrawableArchive#2` | `slide_id` | Layout | UUID of the slide from which drawables are removed. |
| `KN.CommandSlideRemoveDrawableArchive#3` | `sortedDrawables` | Layout | Drawable object references in the slide's sorted removal order. |
| `KN.CommandSlideRemoveDrawableArchive#4` | `args_list` | Layout | Mixed remove/add/show-placeholder/hide-placeholder operations needed to perform and undo the removal. |
| `KN.CommandSlideRemoveDrawableArchive#5` | `placeholderTags` | Layout | Placeholder tags belonging to the removed drawables. |
| `KN.CommandSlideRemoveDrawableArchive#6` | `insert_build_descriptions` | Layout | Build insertion descriptions needed when the removal is undone. |
| `KN.CommandSlideRemoveDrawableArchive#7` | `remove_build_descriptions` | Layout | Build removal descriptions produced by removing the drawables. |
| `KN.CommandSlideRemoveDrawableArchive#8` | `drawables_using_object_placeholder_geometry` | Layout | Drawable references that used the slide's object-placeholder geometry. |
| `KN.CommandSlideRemoveDrawableArchive#9` | `inverse_insert_hyperlink_commands` | Layout | Inverse hyperlink commands needed to restore slide-specific links on undo. |
| `KN.CommandSlideRemoveDrawableArchive#10` | `drawable_indexes_for_undo` | Layout | Original drawable indexes used to restore removed drawables in their prior positions. |
| `KN.CommandSlideRemoveDrawableArchive#11` | `instructional_text_list` | Layout | Instructional or sample text associated with removed placeholder objects. |

### `KN.CommandSlideSetBackgroundFillArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandSlideSetBackgroundFillArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandSlideSetBackgroundFillArchive#2` | `slide_id_path` | Layout | UUID path locating the slide whose background fill changes. |
| `KN.CommandSlideSetBackgroundFillArchive#3` | `old_fill` | Layout | Previous background fill, absent when no prior fill was stored. |
| `KN.CommandSlideSetBackgroundFillArchive#4` | `new_fill` | Layout | Replacement background fill. |

### `KN.CommandSlideSetStyleArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandSlideSetStyleArchive#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandSlideSetStyleArchive#2` | `slide_id_path` | Layout | UUID path locating the slide whose slide style changes. |
| `KN.CommandSlideSetStyleArchive#3` | `slide_style` | Layout | New slide-style object reference. |
| `KN.CommandSlideSetStyleArchive#4` | `old_slide_style` | Layout | Previous slide-style object reference for undo. |

### `KN.CommandSoundtrackSetValue`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandSoundtrackSetValue#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandSoundtrackSetValue#2` | `soundtrack_id` | Layout | UUID of the soundtrack whose property changes. |
| `KN.CommandSoundtrackSetValue#3` | `property` | Layout | Name of the soundtrack property changed. |
| `KN.CommandSoundtrackSetValue#4` | `old_value` | Layout | Typed previous soundtrack-property value. |
| `KN.CommandSoundtrackSetValue#5` | `new_value` | Layout | Typed replacement soundtrack-property value. |

### `KN.CommandSoundtrackSetValue.PropertyValue`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandSoundtrackSetValue.PropertyValue#1` | `double_value` | Layout | Double alternative for a soundtrack property, such as volume. |
| `KN.CommandSoundtrackSetValue.PropertyValue#2` | `mode_value` | Layout | Soundtrack playback-mode alternative (play once, loop, or do not play). |
| `KN.CommandSoundtrackSetValue.PropertyValue#3` | `media_reference_values` | Layout | Ordered media data references used as soundtrack tracks. |

### `KN.CommandThemeAddLiveVideoSource`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandThemeAddLiveVideoSource#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandThemeAddLiveVideoSource#2` | `live_video_source` | Layout | Live-video source object reference added to the theme collection. |
| `KN.CommandThemeAddLiveVideoSource#3` | `is_implicit` | Layout | Whether the source was added implicitly by another operation. |

### `KN.CommandThemeRemoveLiveVideoSource`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CommandThemeRemoveLiveVideoSource#1` | `super` | Layout | Common command state, including transform, grouping and origin flags. |
| `KN.CommandThemeRemoveLiveVideoSource#2` | `live_video_source_id` | Layout | UUID of the live-video source removed from the theme collection. |
| `KN.CommandThemeRemoveLiveVideoSource#3` | `is_implicit` | Layout | Whether the source was removed implicitly by another operation. |
| `KN.CommandThemeRemoveLiveVideoSource#4` | `removed_live_video_source` | Layout | Removed live-video source object reference retained for undo. |

## Selection and view state

### `KN.CanvasSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.CanvasSelectionTransformerArchive#1` | `transformer_helper` | Layout | Shared selection-transformer payload containing the selected info paths. |
| `KN.CanvasSelectionTransformerArchive#2` | `build_chunk_ids` | Layout | Build chunk identities included in the canvas selection. |
| `KN.CanvasSelectionTransformerArchive#3` | `action_build_ids` | Layout | UUIDs of action builds included in the selection. |
| `KN.CanvasSelectionTransformerArchive#4` | `originally_selected_drawable_uuids` | Layout | UUIDs of drawables selected before the transformer changed the selection. |

### `KN.DocumentSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.DocumentSelectionTransformerArchive#1` | `document_selection` | Layout | Document-selection object wrapped by this transformer. |

### `KN.NoteCanvasSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.NoteCanvasSelectionTransformerArchive#1` | `transformer_helper` | Layout | Shared selection helper for presenter-note canvas selection. |

### `KN.OutlineSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.OutlineSelectionTransformerArchive#1` | `transformer_helper` | Layout | Selection helper describing the slide collection in the outline. |
| `KN.OutlineSelectionTransformerArchive#2` | `can_have_range_in_selected_paragraph` | Layout | Whether the outline selection can carry a character range inside a paragraph. |
| `KN.OutlineSelectionTransformerArchive#3` | `selection_range_addresses` | Layout | Selected paragraph ranges carried by the outline transformer. |

### `KN.PresenterNotesSelectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.PresenterNotesSelectionArchive#1` | `slide_node` | Layout | Slide-node object whose presenter notes are selected. |

### `KN.SlideCollectionSelectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.SlideCollectionSelectionArchive#3` | `selected_paragraph_indexes_for_slide_nodes` | Layout | Per-slide-node outline selections, pairing a slide-node object with selected paragraph indexes. |
| `KN.SlideCollectionSelectionArchive#4` | `range_in_selected_paragraph` | Layout | Character range within the currently selected paragraph. |

### `KN.SlideCollectionSelectionArchive.OutlineSelection`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.SlideCollectionSelectionArchive.OutlineSelection#1` | `slide_node` | Layout | Slide-node object to which the paragraph selection applies. |
| `KN.SlideCollectionSelectionArchive.OutlineSelection#2` | `selected_paragraph_indexes` | Layout | Paragraph indexes selected on that slide node. |

### `KN.SlideCollectionSelectionTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.SlideCollectionSelectionTransformerArchive#1` | `transformer_helper` | Layout | Selection helper describing slide-node paths and the primary selection. |

### `KN.SlideCollectionSelectionTransformerHelperArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.SlideCollectionSelectionTransformerHelperArchive#1` | `slide_nodes` | Layout | UUID paths of slide nodes in the transformed selection. |
| `KN.SlideCollectionSelectionTransformerHelperArchive#2` | `slide_node_to_edit` | Layout | UUID path of the slide node designated for editing. |
| `KN.SlideCollectionSelectionTransformerHelperArchive#3` | `slide_collection_is_theme` | Layout | Whether the selected slide collection is the theme gallery. |
| `KN.SlideCollectionSelectionTransformerHelperArchive#4` | `previous_primary_selected_index` | Layout | Previous primary-selection index for undo or restoration. |

### `KN.UIStateArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.UIStateArchive#1` | `slideNodeToEdit` | Layout | Deprecated slide-node object designated for editing. |
| `KN.UIStateArchive#2` | `deprecated_template_slide_node_to_apply` | Layout | Deprecated template slide-node object selected for application. |
| `KN.UIStateArchive#3` | `deprecated_slideThumbnailSize` | Layout | Deprecated thumbnail dimensions associated with the selected slide. |
| `KN.UIStateArchive#6` | `selectedSlideNodes` | Layout | Deprecated selected slide-node object references. |
| `KN.UIStateArchive#7` | `iPhoneCanvasViewScale` | Layout | Deprecated iPhone canvas zoom scale. |
| `KN.UIStateArchive#8` | `iPhoneCanvasOffset` | Layout | Deprecated iPhone canvas offset. |
| `KN.UIStateArchive#9` | `iPhone568CanvasViewScale` | Layout | Deprecated iPhone 5.5-inch canvas zoom scale. |
| `KN.UIStateArchive#10` | `iPhone568CanvasOffset` | Layout | Deprecated iPhone 5.5-inch canvas offset. |
| `KN.UIStateArchive#19` | `collapsed_slide_nodes` | Layout | Slide-node objects collapsed in the navigator. |
| `KN.UIStateArchive#28` | `outline_collapsed_slide_nodes` | Layout | Slide-node objects collapsed in outline view. |
| `KN.UIStateArchive#30` | `outline_has_body_slide_nodes` | Layout | Slide-node objects known to have body content in outline view. |
| `KN.UIStateArchive#33` | `element_list_expanded_groups` | Layout | Group object references expanded in the element list. |
| `KN.UIStateArchive#38` | `selection_path_transformer` | Layout | Selection-path transformer object reference. |

### `KN.UIStateCommandGroupArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `KN.UIStateCommandGroupArchive#1` | `super` | Layout | Command list, action label and coalescing options for a UI update. |
| `KN.UIStateCommandGroupArchive#2` | `uiState` | Layout | UI-state object being updated by the grouped command. |
| `KN.UIStateCommandGroupArchive#3` | `property` | Layout | Name of the UI-state property changed by the group. |
| `KN.UIStateCommandGroupArchive#4` | `slideNodesToEdit` | Layout | Slide-node objects whose edit target is changed by this group. |
| `KN.UIStateCommandGroupArchive#5` | `template_slide_nodes_to_apply` | Layout | Template slide nodes applied while updating the UI state. |
| `KN.UIStateCommandGroupArchive#6` | `thumbnailSizes` | Layout | Thumbnail dimensions associated with the slide-node updates. |
| `KN.UIStateCommandGroupArchive#7` | `selectedSlideNodes` | Layout | Slide-node objects selected after the grouped UI-state operation. |
| `KN.UIStateCommandGroupArchive#8` | `restoreSelectedSlideNodes` | Layout | Slide-node objects to restore when undoing or restoring the grouped selection. |
