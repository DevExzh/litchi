# Shared editing and history

Follow `TSK.LocalCommandHistory#2` to the history array. Each history
item separates the command from its behavior. The undo count describes
that history. A local history can also carry a compatibility flag at
tag 10 whose trigger is unknown. Keep it intact.

Many operations embed `TSK.CommandArchive` in a field called `super`.
A reader can walk this chain until it reaches the undo state and the
origin flags. Decode every step using its own declared type. A
reference reached along the way selects another package object. Its
identifier does not identify the operation type.

For shared sessions, see [queues and revision boundaries](package-records.md).
For the saved document and style collections, see [shared structures](shared.md).

## History, command groups and selections

### `TSK.ChangeDocumentPackageTypeCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.ChangeDocumentPackageTypeCommandArchive#1` | `super` | Layout | Embedded common command metadata for this package-type change. |
| `TSK.ChangeDocumentPackageTypeCommandArchive#2` | `new_package_type` | Layout | Package representation after the change (default, directory, or single file). |
| `TSK.ChangeDocumentPackageTypeCommandArchive#3` | `old_package_type` | Layout | Package representation before the change (default, directory, or single file). |

### `TSK.CommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.CommandArchive#1` | `undoRedoState` | Layout | Deprecated reference to the command's undo/redo state. |
| `TSK.CommandArchive#2` | `undoCollection` | Layout | Reference to the command's undo collection. |
| `TSK.CommandArchive#3` | `shadowed_by_transform` | Layout | Whether the command was shadowed while operations were transformed. |
| `TSK.CommandArchive#4` | `shadowed_by_commit` | Layout | Whether the command was shadowed by a later commit. |
| `TSK.CommandArchive#5` | `remote` | Layout | Whether the command originated remotely. |
| `TSK.CommandArchive#6` | `should_hold_until_group_commit` | Layout | Whether the command must be held until its group commits. |
| `TSK.CommandArchive#7` | `server_originated` | Layout | Whether the command was originated by the server. |

### `TSK.CommandBehaviorArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.CommandBehaviorArchive#1` | `selection_behavior` | Layout | Reference to the command's selection behavior. |
| `TSK.CommandBehaviorArchive#2` | `activity_behavior` | Layout | Reference to the command's activity behavior. |

### `TSK.CommandBehaviorSelectionPathStorageArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.CommandBehaviorSelectionPathStorageArchive#1` | `archived_selection` | Layout | Selection-path snapshot associated with the command behavior. |
| `TSK.CommandBehaviorSelectionPathStorageArchive#2` | `archived_old_selection` | Layout | Selection-path snapshot before the command. |
| `TSK.CommandBehaviorSelectionPathStorageArchive#3` | `archived_new_selection` | Layout | Selection-path snapshot after the command. |
| `TSK.CommandBehaviorSelectionPathStorageArchive#4` | `forward_selection_path_transformer` | Layout | Reference to the transformer used in the forward direction. |
| `TSK.CommandBehaviorSelectionPathStorageArchive#5` | `reverse_selection_path_transformer` | Layout | Reference to the transformer used in the reverse direction. |

### `TSK.CommandContainerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.CommandContainerArchive#1` | `commands` | Layout | Command references held by this container, in stored order. |

### `TSK.CommandGroupArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.CommandGroupArchive#1` | `super` | Layout | Embedded common command metadata for this command group. |
| `TSK.CommandGroupArchive#2` | `commands` | Layout | Command references in the group's execution order. |
| `TSK.CommandGroupArchive#3` | `process_results` | Layout | Index set identifying group commands with recorded process results. |
| `TSK.CommandGroupArchive#4` | `action_string` | Layout | User-facing action description for the group. |
| `TSK.CommandGroupArchive#5` | `can_coalesce_group` | Layout | Whether this group may be coalesced with another command group. |

### `TSK.CommandSelectionBehaviorArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.CommandSelectionBehaviorArchive#1` | `selection_path_storage` | Layout | Reference to stored selection paths for the command. |
| `TSK.CommandSelectionBehaviorArchive#2` | `selection_flags` | Layout | Bitmask describing the command's selection behavior. |
| `TSK.CommandSelectionBehaviorArchive#3` | `additional_forward_selection_flags` | Layout | Additional selection flags applied in the forward direction. |
| `TSK.CommandSelectionBehaviorArchive#4` | `additional_reverse_selection_flags` | Layout | Additional selection flags applied in the reverse direction. |
| `TSK.CommandSelectionBehaviorArchive#5` | `additional_selection_behaviors` | Layout | Additional selection-behavior references applied with the command. |

### `TSK.DocumentSelectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.DocumentSelectionArchive#1` | `document_root` | Layout | Reference to the document-root object represented by this selection. |

### `TSK.FinalCommandPairArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.FinalCommandPairArchive#1` | `super` | Layout | Embedded common command metadata for this final-command pair. |
| `TSK.FinalCommandPairArchive#2` | `command` | Layout | Reference to the command being finalized. |
| `TSK.FinalCommandPairArchive#3` | `command_process_result` | Layout | Boolean result recorded while processing the command. |
| `TSK.FinalCommandPairArchive#4` | `final_command` | Layout | Reference to the command produced as the final form. |
| `TSK.FinalCommandPairArchive#5` | `final_command_process_result` | Layout | Boolean result recorded while processing the final command. |

### `TSK.GroupCommitCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.GroupCommitCommandArchive#1` | `super` | Layout | Embedded common command metadata for this group-commit command. |
| `TSK.GroupCommitCommandArchive#2` | `can_coalesce_group` | Layout | Whether the committed group may be coalesced with another group. |

### `TSK.InducedCommandCollectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.InducedCommandCollectionArchive#1` | `super` | Layout | Embedded common command metadata for this induced-command collection. |
| `TSK.InducedCommandCollectionArchive#2` | `inducing_command` | Layout | Reference to the command that caused the induced collection. |
| `TSK.InducedCommandCollectionArchive#3` | `induced_commands` | Layout | References to commands induced by that command. |
| `TSK.InducedCommandCollectionArchive#4` | `indexes_of_processed_induced_commands` | Layout | Index set of induced commands that have been processed. |

### `TSK.InducedCommandCollectionCommitCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.InducedCommandCollectionCommitCommandArchive#1` | `super` | Layout | Embedded common command metadata for committing an induced-command collection. |

### `TSK.LocalCommandHistory`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.LocalCommandHistory#1` | `undo_count` | Layout | Number of commands currently available to undo. |
| `TSK.LocalCommandHistory#2` | `items_array` | Layout | Reference to the array of local history items. |

### `TSK.LocalCommandHistoryArray`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.LocalCommandHistoryArray#1` | `large_array` | Layout | Embedded large-array storage backing the local command history. |

### `TSK.LocalCommandHistoryArraySegment`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.LocalCommandHistoryArraySegment#1` | `large_object_array_segment` | Layout | Embedded large-object-array segment storing part of local history. |

### `TSK.LocalCommandHistoryItem`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.LocalCommandHistoryItem#1` | `command` | Layout | Reference to a command in local history. |
| `TSK.LocalCommandHistoryItem#2` | `behavior` | Layout | Reference to the selection/activity behavior saved with the command. |

### `TSK.NullCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.NullCommandArchive#1` | `super` | Layout | Embedded common command metadata for a no-op command. |

### `TSK.OutgoingCommandQueueItem`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.OutgoingCommandQueueItem#1` | `command` | Layout | Reference to the command queued for transmission or upload. |
| `TSK.OutgoingCommandQueueItem#2` | `serialized_json_without_data_base64_encoded_string` | Layout | Base64 text containing serialized command JSON with binary data omitted. |
| `TSK.OutgoingCommandQueueItem#3` | `uuid_to_data_map_entries` | Layout | UUID-to-data entries accompanying the serialized command. |
| `TSK.OutgoingCommandQueueItem#4` | `serialized_json_without_data_base64_encoded_data` | Layout | Data reference holding the base64-encoded command JSON when stored out of line. |
| `TSK.OutgoingCommandQueueItem#5` | `large_data_list` | Layout | Data references for large uploads associated with the queued command. |
| `TSK.OutgoingCommandQueueItem#6` | `did_rollback_reapply` | Layout | Whether this queue item resulted from rollback and reapply processing. |
| `TSK.OutgoingCommandQueueItem#7` | `contains_large_pending_upload_data` | Layout | Whether the queue item contains large data still pending upload. |

### `TSK.OutgoingCommandQueueItemUUIDToDataMapEntry`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.OutgoingCommandQueueItemUUIDToDataMapEntry#1` | `uuid` | Layout | UUID whose binary data is supplied in the map entry. |
| `TSK.OutgoingCommandQueueItemUUIDToDataMapEntry#2` | `data` | Layout | Data reference for that UUID's binary data. |

### `TSK.ProgressiveCommandGroupArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.ProgressiveCommandGroupArchive#1` | `super` | Layout | Embedded `TSK.CommandGroupArchive` metadata for this progressive group. |

### `TSK.PropagatedCommandCollectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.PropagatedCommandCollectionArchive#1` | `super` | Layout | Embedded common command metadata for this propagated-command collection. |
| `TSK.PropagatedCommandCollectionArchive#2` | `propagatable_command` | Layout | Reference to the command eligible for propagation. |
| `TSK.PropagatedCommandCollectionArchive#3` | `propagatable_command_process_result` | Layout | Boolean result recorded while processing the propagatable command. |
| `TSK.PropagatedCommandCollectionArchive#4` | `propagating_command` | Layout | Reference to the command performing the propagation. |
| `TSK.PropagatedCommandCollectionArchive#5` | `propagating_command_process_result` | Layout | Boolean result recorded while processing the propagating command. |

### `TSK.SelectionPathTransformerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.SelectionPathTransformerArchive#1` | `selection_transformers` | Layout | Ordered references to selection-path transformers. |

### `TSK.UpgradeDocPostProcessingCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.UpgradeDocPostProcessingCommandArchive#1` | `super` | Layout | Embedded common command metadata for document post-processing. |

## Positions, operations and transformation

Use the kind in `TSK.Operation#1` before interpreting positions.
The source and destination indexes at tags 9 and 10 have a declared
default of −1. Zero is a distinct index. Tag 2 can mark a no-op while
the rest of the message still describes a target.

### `TSK.Operation`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.Operation#1` | `type` | Layout | Operation on the addressed list or range (add, remove, placement, rearrange, update ID, update range or replace range). |
| `TSK.Operation#2` | `noop` | Layout | Whether this operation is explicitly a no-op. |
| `TSK.Operation#3` | `address_identifier` | Layout | Address or object identifiers targeted by the operation. |
| `TSK.Operation#4` | `insert_length` | Layout | Number of positions or entries inserted by the operation. The declared default is 1. |
| `TSK.Operation#5` | `preserve_lower_priority_location` | Layout | Whether a lower-priority location should be retained during transformation. |
| `TSK.Operation#6` | `range_list` | Layout | Packed range bounds or offsets targeted by the operation. |
| `TSK.Operation#7` | `transform_behavior` | Layout | Numeric transform-behavior mode used when applying the operation. The code meanings are unresolved. |
| `TSK.Operation#8` | `property_id` | Layout | Property identifier whose indexed value is affected. |
| `TSK.Operation#9` | `from_index` | Layout | Source index for a placement or rearrangement. The declared default is -1. |
| `TSK.Operation#10` | `to_index` | Layout | Destination index for a placement or rearrangement. The declared default is -1. |
| `TSK.Operation#11` | `dominating` | Layout | Whether this operation dominates overlapping lower-priority operations. |
| `TSK.Operation#12` | `object_count` | Layout | Number of objects covered by the operation. The declared default is -1. |
| `TSK.Operation#13` | `object_counter_space` | Layout | Counter-space identifier used when addressing or counting objects. Exact domain is unresolved. |

### `TSK.OperationStorageCommandOperationsEntry`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.OperationStorageCommandOperationsEntry#1` | `command_identifier_same_as_revision_identifier` | Layout | Whether command identifiers are the same as the enclosing revision identifier. |
| `TSK.OperationStorageCommandOperationsEntry#2` | `command_identifier` | Layout | Command revision identifiers covered by this entry. |
| `TSK.OperationStorageCommandOperationsEntry#3` | `operations` | Layout | Operations associated with the listed command identifiers. |
| `TSK.OperationStorageCommandOperationsEntry#4` | `server_originated` | Layout | Whether these operations originated on the server. |
| `TSK.OperationStorageCommandOperationsEntry#5` | `coalesced_command_entry_count` | Layout | Number of command entries coalesced into this entry. |

### `TSK.OperationStorageEntry`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.OperationStorageEntry#1` | `document_revision_identifier` | Layout | Identifier components of the document revision. |
| `TSK.OperationStorageEntry#2` | `document_revision_sequence_delta` | Layout | Change in document revision sequence from the preceding storage entry. |
| `TSK.OperationStorageEntry#3` | `command_operation_entries` | Layout | Command identifiers and operations recorded for this revision. |
| `TSK.OperationStorageEntry#4` | `first_entry_creation_time` | Layout | Creation timestamp of the first command entry in this storage entry. |
| `TSK.OperationStorageEntry#5` | `creation_time_diff_bucket` | Layout | Bucketed creation-time difference used for later entries. |
| `TSK.OperationStorageEntry#6` | `file_format_version` | Layout | File-format version components associated with this operation-storage entry. |

### `TSK.OperationTransformer`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.OperationTransformer#1` | `higher_priority` | Layout | Whether these operations have higher priority than the operations being transformed. |
| `TSK.OperationTransformer#2` | `operations` | Layout | Operations applied by this transformer. |

### `TSK.RangeAddress`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.RangeAddress#1` | `address_identifier` | Layout | Address identifiers covered by this range description. |
| `TSK.RangeAddress#2` | `range_list` | Layout | Encoded range bounds or offsets associated with the address identifiers. |

## Document state, data and collaboration

### `TSA.AddCustomFormatCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.AddCustomFormatCommandArchive#1` | `super` | Layout | Embedded common command metadata for this custom-format addition. |
| `TSA.AddCustomFormatCommandArchive#2` | `custom_format` | Layout | Custom format definition being added. |
| `TSA.AddCustomFormatCommandArchive#3` | `custom_format_key` | Layout | UUID assigned to the custom format. |

### `TSA.ChangeDocumentLocaleCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.ChangeDocumentLocaleCommandArchive#1` | `super` | Layout | Embedded common command metadata for this locale change. |
| `TSA.ChangeDocumentLocaleCommandArchive#2` | `old_locale_id` | Layout | Document locale identifier before the change. |
| `TSA.ChangeDocumentLocaleCommandArchive#3` | `new_locale_id` | Layout | Document locale identifier after the change. |
| `TSA.ChangeDocumentLocaleCommandArchive#4` | `old_formatting_symbols` | Layout | Formatting-symbol snapshot before the locale change. |
| `TSA.ChangeDocumentLocaleCommandArchive#5` | `new_formatting_symbols` | Layout | Formatting-symbol snapshot after the locale change. |

### `TSA.InducedVerifyObjectsWithServerCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.InducedVerifyObjectsWithServerCommandArchive#1` | `super` | Layout | Embedded common command metadata for this server-verification operation. |
| `TSA.InducedVerifyObjectsWithServerCommandArchive#2` | `object_id_list` | Layout | Object UUIDs whose server state is being verified. |
| `TSA.InducedVerifyObjectsWithServerCommandArchive#3` | `object_id_list_undefined` | Layout | Whether the object UUID list was undefined. |
| `TSA.InducedVerifyObjectsWithServerCommandArchive#4` | `server_object_s_o_s_string_list` | Layout | Server-object-state strings paired with the object UUID list. |
| `TSA.InducedVerifyObjectsWithServerCommandArchive#5` | `server_object_s_o_s_string_list_undefined` | Layout | Whether the server object-state string list was undefined. |
| `TSA.InducedVerifyObjectsWithServerCommandArchive#6` | `pending_recalc` | Layout | Whether recalculation is pending during object verification. |
| `TSA.InducedVerifyObjectsWithServerCommandArchive#7` | `remote_data_sync_key` | Layout | Remote-data synchronization key carried with the verification. |

### `TSA.InducedVerifyTransformHistoryWithServerCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.InducedVerifyTransformHistoryWithServerCommandArchive#1` | `super` | Layout | Embedded common command metadata for this transform-history verification. |
| `TSA.InducedVerifyTransformHistoryWithServerCommandArchive#2` | `server_operation_storage_entries` | Layout | Operation-storage entries supplied by the server for history transformation. |
| `TSA.InducedVerifyTransformHistoryWithServerCommandArchive#3` | `server_operation_storage_entries_undefined` | Layout | Whether the server operation-storage list was undefined. |

### `TSA.NeedsMediaCompatibilityUpgradeCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.NeedsMediaCompatibilityUpgradeCommandArchive#1` | `super` | Layout | Embedded common command metadata for this media-compatibility operation. |
| `TSA.NeedsMediaCompatibilityUpgradeCommandArchive#2` | `needs_media_compatibility_upgrade` | Layout | Current media-compatibility upgrade requirement. |
| `TSA.NeedsMediaCompatibilityUpgradeCommandArchive#3` | `old_needs_media_compatibility_upgrade` | Layout | Media-compatibility upgrade requirement before the change. |
| `TSA.NeedsMediaCompatibilityUpgradeCommandArchive#4` | `collaborative_media_compatibility_upgrade_did_fail` | Layout | Current result flag for the collaborative media-compatibility upgrade. |
| `TSA.NeedsMediaCompatibilityUpgradeCommandArchive#5` | `old_collaborative_media_compatibility_upgrade_did_fail` | Layout | Prior result flag for the collaborative media-compatibility upgrade. |
| `TSA.NeedsMediaCompatibilityUpgradeCommandArchive#6` | `can_use_hevc` | Layout | Current permission flag for using HEVC in the document. |
| `TSA.NeedsMediaCompatibilityUpgradeCommandArchive#7` | `old_can_use_hevc` | Layout | HEVC-use permission before the change. |

### `TSA.RemoteDataChangeCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.RemoteDataChangeCommandArchive#1` | `super` | Layout | Embedded common command metadata for this remote-data change. |
| `TSA.RemoteDataChangeCommandArchive#2` | `value_map` | Layout | Map of remote-data values applied by the command. |
| `TSA.RemoteDataChangeCommandArchive#3` | `quotes` | Layout | Stock-quote records included with the remote-data update. |
| `TSA.RemoteDataChangeCommandArchive#4` | `remote_data_sync_key` | Layout | Remote-data synchronization key carried with the update. |

### `TSA.ReplaceCustomFormatCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.ReplaceCustomFormatCommandArchive#1` | `super` | Layout | Embedded common command metadata for this custom-format replacement. |
| `TSA.ReplaceCustomFormatCommandArchive#2` | `custom_format` | Layout | Custom format record involved in the replacement. |
| `TSA.ReplaceCustomFormatCommandArchive#3` | `custom_format_key` | Layout | UUID identifying the custom format being replaced. |
| `TSA.ReplaceCustomFormatCommandArchive#4` | `replacement_format` | Layout | `TSK.FormatStructArchive` value used as the replacement format. |

### `TSA.ShortcutCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.ShortcutCommandArchive#1` | `super` | Layout | Embedded common command metadata for this shortcut operation. |
| `TSA.ShortcutCommandArchive#2` | `old_style` | Layout | Style reference before the shortcut change. |
| `TSA.ShortcutCommandArchive#3` | `new_style` | Layout | Style reference after the shortcut change. |
| `TSA.ShortcutCommandArchive#4` | `old_shortcut` | Layout | Shortcut string before the change. |
| `TSA.ShortcutCommandArchive#5` | `new_shortcut` | Layout | Shortcut string after the change. |

### `TSA.ShortcutControllerArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.ShortcutControllerArchive#1` | `entries` | Layout | Shortcut mapping entries, each pairing a keyboard shortcut with a style reference. |

### `TSA.ShortcutControllerArchive.ShortcutMapEntry`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.ShortcutControllerArchive.ShortcutMapEntry#1` | `shortcut` | Layout | Keyboard shortcut string for this mapping entry. |
| `TSA.ShortcutControllerArchive.ShortcutMapEntry#2` | `style` | Layout | Style reference selected when this shortcut is used. |

### `TSA.UpdateCustomFormatCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.UpdateCustomFormatCommandArchive#1` | `super` | Layout | Embedded common command metadata for this custom-format update. |
| `TSA.UpdateCustomFormatCommandArchive#2` | `custom_format` | Layout | Updated custom format definition. |
| `TSA.UpdateCustomFormatCommandArchive#3` | `old_custom_format` | Layout | Custom format definition before the update. |
| `TSA.UpdateCustomFormatCommandArchive#4` | `custom_format_key` | Layout | UUID identifying the custom format being updated. |

### `TSASOS.CommandReapplyMasterArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSASOS.CommandReapplyMasterArchive#1` | `super` | Layout | Embedded common command metadata for reapplying a master change. |
| `TSASOS.CommandReapplyMasterArchive#2` | `items_to_visit` | Layout | Object UUIDs to visit while reapplying the master change. |
| `TSASOS.CommandReapplyMasterArchive#3` | `items_to_visit_undefined` | Layout | Whether the visit list was undefined. |
| `TSASOS.CommandReapplyMasterArchive#4` | `is_undo` | Layout | Whether this reapplication is part of undo processing. |

### `TSASOS.DrawableZOrderListArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSASOS.DrawableZOrderListArchive#1` | `container_id` | Layout | UUID of the container whose drawable order is listed. |
| `TSASOS.DrawableZOrderListArchive#2` | `drawable_id_list` | Layout | Drawable UUIDs in the container's stored stacking order. |
| `TSASOS.DrawableZOrderListArchive#3` | `drawable_id_list_undefined` | Layout | Whether the drawable UUID list was undefined. |

### `TSASOS.InducedVerifyActivityStreamWithServerCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSASOS.InducedVerifyActivityStreamWithServerCommandArchive#1` | `super` | Layout | Embedded common command metadata for this activity-stream verification. |
| `TSASOS.InducedVerifyActivityStreamWithServerCommandArchive#2` | `server_activities` | Layout | References to activity records supplied by the server. |
| `TSASOS.InducedVerifyActivityStreamWithServerCommandArchive#3` | `server_activities_undefined` | Layout | Whether the server activity list was undefined. |
| `TSASOS.InducedVerifyActivityStreamWithServerCommandArchive#4` | `timestamp_of_last_activity_when_last_activity_coalescing` | Layout | Timestamp of the last activity used when coalescing activities. |
| `TSASOS.InducedVerifyActivityStreamWithServerCommandArchive#5` | `next_activity_to_transform_index` | Layout | Index of the next activity to transform. |
| `TSASOS.InducedVerifyActivityStreamWithServerCommandArchive#6` | `author_identifiers_to_verify` | Layout | Author UUIDs whose identities are being verified. |
| `TSASOS.InducedVerifyActivityStreamWithServerCommandArchive#7` | `author_identifiers_to_verify_undefined` | Layout | Whether the author UUID list was undefined. |

### `TSASOS.InducedVerifyDrawableZOrdersWithServerCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSASOS.InducedVerifyDrawableZOrdersWithServerCommandArchive#1` | `super` | Layout | Embedded common command metadata for this drawable-order verification. |
| `TSASOS.InducedVerifyDrawableZOrdersWithServerCommandArchive#2` | `server_drawable_z_order_lists` | Layout | Server-supplied drawable stacking-order lists. |
| `TSASOS.InducedVerifyDrawableZOrdersWithServerCommandArchive#3` | `server_drawable_z_order_lists_undefined` | Layout | Whether the server drawable-order list was undefined. |

### `TSASOS.PropagateMasterChangeCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSASOS.PropagateMasterChangeCommandArchive#1` | `super` | Layout | Embedded common command metadata for this master-change propagation. |
| `TSASOS.PropagateMasterChangeCommandArchive#2` | `uuids_of_previously_visited_objects` | Layout | Object UUIDs already visited while propagating the master change. |
| `TSASOS.PropagateMasterChangeCommandArchive#3` | `uuids_of_previously_visited_objects_undefined` | Layout | Whether the previously visited UUID list was undefined. |

### `TSASOS.VerifyActivityStreamWithServerCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSASOS.VerifyActivityStreamWithServerCommandArchive#1` | `super` | Layout | Embedded common command metadata for activity-stream verification. |

### `TSASOS.VerifyDocumentWithServerCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSASOS.VerifyDocumentWithServerCommandArchive#1` | `super` | Layout | Embedded common command metadata for document verification. |

### `TSASOS.VerifyDrawableZOrdersWithServerCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSASOS.VerifyDrawableZOrdersWithServerCommandArchive#1` | `super` | Layout | Embedded common command metadata for drawable-order verification. |
| `TSASOS.VerifyDrawableZOrdersWithServerCommandArchive#2` | `drawable_id_list` | Layout | Drawable UUIDs whose stacking order is being verified. |
| `TSASOS.VerifyDrawableZOrdersWithServerCommandArchive#3` | `drawable_id_list_undefined` | Layout | Whether the drawable UUID list was undefined. |

### `TSASOS.VerifyObjectsWithServerCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSASOS.VerifyObjectsWithServerCommandArchive#1` | `super` | Layout | Embedded common command metadata for object verification. |
| `TSASOS.VerifyObjectsWithServerCommandArchive#2` | `object_id_list` | Layout | Object UUIDs whose server state is being verified. |
| `TSASOS.VerifyObjectsWithServerCommandArchive#3` | `object_id_list_undefined` | Layout | Whether the object UUID list was undefined. |

### `TSASOS.VerifyTransformHistoryWithServerCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSASOS.VerifyTransformHistoryWithServerCommandArchive#1` | `super` | Layout | Embedded common command metadata for transform-history verification. |
| `TSASOS.VerifyTransformHistoryWithServerCommandArchive#2` | `sequence_start` | Layout | Start sequence number of the transform-history interval to verify. |
| `TSASOS.VerifyTransformHistoryWithServerCommandArchive#3` | `sequence_end` | Layout | End sequence number of the transform-history interval to verify. |

### `TSK.DataReferenceRecord`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.DataReferenceRecord#1` | `added_container_uuid_to_referenced_data_pairs` | Layout | Container/data pairs whose references were added. |
| `TSK.DataReferenceRecord#2` | `removed_container_uuid_to_referenced_data_pairs` | Layout | Container/data pairs whose references were removed. |
| `TSK.DataReferenceRecord#3` | `unbounded_referenced_datas` | Layout | Data references not bounded to a particular container count. |

### `TSK.DataReferenceRecord.ContainerUUIDToReferencedDataPair`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.DataReferenceRecord.ContainerUUIDToReferencedDataPair#1` | `container_uuid` | Layout | UUID of the container holding the data reference. |
| `TSK.DataReferenceRecord.ContainerUUIDToReferencedDataPair#2` | `referenced_data` | Layout | Data reference counted for that container. |
| `TSK.DataReferenceRecord.ContainerUUIDToReferencedDataPair#3` | `reference_count` | Layout | Number of references from the container to the data. |

### `TSK.DeprecatedChangeAuthorArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.DeprecatedChangeAuthorArchive#1` | `name` | Layout | Legacy change-author display name. |
| `TSK.DeprecatedChangeAuthorArchive#2` | `change_color` | Layout | Legacy change-author color. |

### `TSK.DocumentSupportArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.DocumentSupportArchive#1` | `command_history` | Layout | Reference to the document's command-history storage. |
| `TSK.DocumentSupportArchive#2` | `command_selection_behavior_history` | Layout | Deprecated reference to historical selection behavior for commands. |
| `TSK.DocumentSupportArchive#3` | `view_state` | Layout | Deprecated reference to the document's editor view state. |
| `TSK.DocumentSupportArchive#4` | `undo_count` | Layout | Number of available undo operations. |
| `TSK.DocumentSupportArchive#5` | `redo_count` | Layout | Number of available redo operations. |
| `TSK.DocumentSupportArchive#6` | `undo_action_string` | Layout | Localized or user-facing description of the current undo action. |
| `TSK.DocumentSupportArchive#7` | `redo_action_string` | Layout | Localized or user-facing description of the current redo action. |
| `TSK.DocumentSupportArchive#8` | `web_state` | Layout | Reference to web-editor or collaboration web state. |
| `TSK.DocumentSupportArchive#9` | `is_in_collaboration_mode` | Layout | Whether the document is currently in collaboration mode. |
| `TSK.DocumentSupportArchive#10` | `collaboration_command_history` | Layout | Deprecated reference to collaboration command history. |
| `TSK.DocumentSupportArchive#11` | `collaboration_session_state` | Layout | Deprecated reference to collaboration session state. |
| `TSK.DocumentSupportArchive#12` | `action_string_localization` | Layout | Localization context for command action strings. |
| `TSK.DocumentSupportArchive#13` | `collaboration_state` | Layout | Reference to current collaboration state. |
| `TSK.DocumentSupportArchive#14` | `activity_notification_map` | Layout | Reference to activity-notification state keyed by activity or collaborator. |
| `TSK.DocumentSupportArchive#15` | `removed_author_auditor_pending_state` | Layout | Reference to pending state for removed-author auditing. |

### `TSK.NativeContentDescription`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.NativeContentDescription#1` | `app_name` | Layout | Name of the application that produced the native content. |
| `TSK.NativeContentDescription#2` | `app_version` | Layout | Application version that produced the native content. |
| `TSK.NativeContentDescription#3` | `document_id` | Layout | Identifier of the described document. |
| `TSK.NativeContentDescription#4` | `drawable_descriptions` | Layout | References to descriptions of the document's drawable objects. |

## Galleries, web video and 3D objects

### `TSA.CollaboratorGalleryItemCursor`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.CollaboratorGalleryItemCursor#1` | `displayed_item_id` | Layout | UUID of the gallery item currently displayed by the collaborator. |
| `TSA.CollaboratorGalleryItemCursor#2` | `item_ids` | Layout | UUIDs of the gallery items in the collaborator's cursor selection. |

### `TSA.GalleryInfo`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.GalleryInfo#1` | `items` | Layout | Ordered references to the gallery's items. |
| `TSA.GalleryInfo#2` | `caption_mode` | Layout | Whether captions are absent, per-image, or shared across all images. |
| `TSA.GalleryInfo#3` | `caption_storage` | Layout | Reference to storage for the gallery caption text. |

### `TSA.GalleryInfoInsertItemsCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.GalleryInfoInsertItemsCommandArchive#1` | `super` | Layout | Embedded container-insert command metadata. |
| `TSA.GalleryInfoInsertItemsCommandArchive#2` | `items` | Layout | References to gallery items inserted into the gallery. |

### `TSA.GalleryInfoRemoveItemsCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.GalleryInfoRemoveItemsCommandArchive#1` | `super` | Layout | Embedded container-remove command metadata for removing gallery items. |

### `TSA.GalleryInfoSetValueCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.GalleryInfoSetValueCommandArchive#1` | `super` | Layout | Embedded common command metadata for this gallery-information change. |
| `TSA.GalleryInfoSetValueCommandArchive#2` | `info_id_path` | Layout | UUID path locating the gallery information whose property changes. |
| `TSA.GalleryInfoSetValueCommandArchive#3` | `property` | Layout | Gallery-information property selected by the command. |
| `TSA.GalleryInfoSetValueCommandArchive#4` | `value` | Layout | Property value after the change. |
| `TSA.GalleryInfoSetValueCommandArchive#5` | `old_value` | Layout | Property value before the change. |

### `TSA.GalleryInfoSetValueCommandArchive.PropertyValue`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.GalleryInfoSetValueCommandArchive.PropertyValue#1` | `caption_mode` | Layout | Gallery caption-mode value carried by this property-value wrapper. |

### `TSA.GalleryItem`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.GalleryItem#1` | `offset` | Layout | Position offset of this item within its gallery. |
| `TSA.GalleryItem#2` | `scale` | Layout | Display scale applied to the gallery item. |
| `TSA.GalleryItem#3` | `image_data` | Layout | Data reference for the item's original full-size image. |
| `TSA.GalleryItem#4` | `thumbnail_image_data` | Layout | Data reference for the item's original thumbnail. |
| `TSA.GalleryItem#5` | `image_adjustments` | Layout | Image adjustment settings applied to the item. |
| `TSA.GalleryItem#6` | `adjusted_image_data` | Layout | Data reference for the adjusted full-size image. |
| `TSA.GalleryItem#7` | `thumbnail_adjusted_image_data` | Layout | Data reference for the adjusted thumbnail. |
| `TSA.GalleryItem#8` | `caption_storage` | Layout | Reference to storage for the item's caption text. |
| `TSA.GalleryItem#9` | `accessibility_description` | Layout | Accessibility description for the item. |

### `TSA.GalleryItemSelection`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.GalleryItemSelection#1` | `displayed_item` | Layout | Reference to the item currently displayed in the gallery. |
| `TSA.GalleryItemSelection#2` | `items` | Layout | References to the gallery items represented by the selection. |

### `TSA.GalleryItemSelectionTransformer`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.GalleryItemSelectionTransformer#1` | `transformer_helper` | Layout | Mapping helper for transforming gallery-item selection paths. |
| `TSA.GalleryItemSelectionTransformer#2` | `caption_storage_uuid_path` | Layout | UUID path locating caption storage during selection transformation. |

### `TSA.GalleryItemSelectionTransformerHelper`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.GalleryItemSelectionTransformerHelper#1` | `displayed_item_uuid_path` | Layout | UUID path locating the displayed gallery item. |
| `TSA.GalleryItemSelectionTransformerHelper#2` | `item_uuid_paths` | Layout | UUID paths locating the gallery items in selection order. |

### `TSA.GalleryItemSetGeometryCommand`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.GalleryItemSetGeometryCommand#1` | `super` | Layout | Embedded common command metadata for this gallery-item geometry change. |
| `TSA.GalleryItemSetGeometryCommand#2` | `item_id_path` | Layout | UUID path locating the gallery item whose geometry changes. |
| `TSA.GalleryItemSetGeometryCommand#3` | `offset` | Layout | Item offset after the change. |
| `TSA.GalleryItemSetGeometryCommand#4` | `scale` | Layout | Item display scale after the change. The declared default is 1. |
| `TSA.GalleryItemSetGeometryCommand#5` | `old_offset` | Layout | Item offset before the change. |
| `TSA.GalleryItemSetGeometryCommand#6` | `old_scale` | Layout | Item display scale before the change. |

### `TSA.GalleryItemSetValueCommand`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.GalleryItemSetValueCommand#1` | `super` | Layout | Embedded common command metadata for this gallery-item property change. |
| `TSA.GalleryItemSetValueCommand#2` | `item_id_path` | Layout | UUID path locating the gallery item whose property changes. |
| `TSA.GalleryItemSetValueCommand#3` | `property` | Layout | Gallery-item property selected by the command. |
| `TSA.GalleryItemSetValueCommand#4` | `value` | Layout | Property value after the change. |
| `TSA.GalleryItemSetValueCommand#5` | `old_value` | Layout | Property value before the change. |

### `TSA.GalleryItemSetValueCommand.PropertyValue`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.GalleryItemSetValueCommand.PropertyValue#1` | `image_data` | Layout | Data reference value for an item's image or thumbnail property. |
| `TSA.GalleryItemSetValueCommand.PropertyValue#2` | `accessibility_description` | Layout | Accessibility-description value carried by the property-value wrapper. |

### `TSA.GallerySelectionTransformer`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.GallerySelectionTransformer#1` | `super` | Layout | Embedded drawable-selection transformer metadata. |
| `TSA.GallerySelectionTransformer#2` | `gallery_uuid_path` | Layout | UUID path locating the gallery affected by the selection transform. |
| `TSA.GallerySelectionTransformer#3` | `caption_storage_uuid_path` | Layout | UUID path locating the gallery caption storage affected by the transform. |

### `TSA.Object3DInfo`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.Object3DInfo#1` | `object_data` | Layout | Data reference for the packaged 3D object. |
| `TSA.Object3DInfo#2` | `plays_animations` | Layout | Whether the 3D object plays its animations. |
| `TSA.Object3DInfo#3` | `pose3d` | Layout | 3D pose applied to the object. |
| `TSA.Object3DInfo#4` | `boundingRect` | Layout | Object bounds used for layout. |
| `TSA.Object3DInfo#5` | `thumbnail_image_data` | Layout | Data reference for the object's thumbnail. |
| `TSA.Object3DInfo#6` | `embedded_animations` | Layout | Whether animation data is embedded with the object. |
| `TSA.Object3DInfo#7` | `tracedPath` | Layout | Path traced or associated with the 3D object. |

### `TSA.Object3DInfoCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.Object3DInfoCommandArchive#1` | `super` | Layout | Embedded information-command metadata for this 3D-object change. |
| `TSA.Object3DInfoCommandArchive#2` | `info` | Layout | Reference to the 3D information object being changed. |
| `TSA.Object3DInfoCommandArchive#3` | `info_id_path` | Layout | UUID path locating the 3D information object. |
| `TSA.Object3DInfoCommandArchive#4` | `thumbnail_image_data` | Layout | Thumbnail data reference after the change. |
| `TSA.Object3DInfoCommandArchive#5` | `old_thumbnail_image_data` | Layout | Thumbnail data reference before the change. |
| `TSA.Object3DInfoCommandArchive#6` | `pose3d` | Layout | 3D pose after the change. |
| `TSA.Object3DInfoCommandArchive#7` | `old_pose3d` | Layout | 3D pose before the change. |
| `TSA.Object3DInfoCommandArchive#8` | `boundingRect` | Layout | Object bounds after the change. |
| `TSA.Object3DInfoCommandArchive#9` | `oldBoundingRect` | Layout | Object bounds before the change. |
| `TSA.Object3DInfoCommandArchive#10` | `tracedPath` | Layout | Traced path after the change. |
| `TSA.Object3DInfoCommandArchive#11` | `oldTracedPath` | Layout | Traced path before the change. |

### `TSA.Object3DInfoSetValueCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.Object3DInfoSetValueCommandArchive#1` | `super` | Layout | Embedded common command metadata for this 3D-information property change. |
| `TSA.Object3DInfoSetValueCommandArchive#2` | `object_3d_info_id_path` | Layout | UUID path locating the 3D information object. |
| `TSA.Object3DInfoSetValueCommandArchive#3` | `property` | Layout | 3D-information property selected by the command. |
| `TSA.Object3DInfoSetValueCommandArchive#4` | `value` | Layout | Property value after the change. |
| `TSA.Object3DInfoSetValueCommandArchive#5` | `old_value` | Layout | Property value before the change. |

### `TSA.Object3DInfoSetValueCommandArchive.PropertyValue`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.Object3DInfoSetValueCommandArchive.PropertyValue#4` | `plays_animations` | Layout | Boolean value for the plays-animations property. |
| `TSA.Object3DInfoSetValueCommandArchive.PropertyValue#10` | `opacity` | Layout | Opacity value for the 3D object. |

### `TSA.WebVideoInfo`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.WebVideoInfo#1` | `url` | Layout | Web address for the video. |
| `TSA.WebVideoInfo#2` | `poster_image_data` | Layout | Data reference for the video's poster image. |
| `TSA.WebVideoInfo#3` | `attribution` | Layout | Attribution metadata for the web video. |

## Themes and preset changes

### `TSA.PropagatePresetCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.PropagatePresetCommandArchive#1` | `super` | Layout | Embedded common command metadata for this preset-propagation operation. |
| `TSA.PropagatePresetCommandArchive#2` | `preset_change_command` | Layout | Reference to the preset-change command being propagated. |
| `TSA.PropagatePresetCommandArchive#3` | `always_preserve_appearance` | Layout | Whether propagation must preserve the existing appearance. |

### `TSA.StyleUpdatePropertyMapCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.StyleUpdatePropertyMapCommandArchive#1` | `super` | Layout | Embedded `TSWP.StyleUpdatePropertyMapCommandArchive` operation from the text-style family. |

### `TSA.TitlePlacementCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSA.TitlePlacementCommandArchive#1` | `super` | Layout | Embedded information-command metadata for this title-placement operation. |
| `TSA.TitlePlacementCommandArchive#2` | `placing_child_info_kind` | Layout | Caption-or-title role of the child being placed. |
| `TSA.TitlePlacementCommandArchive#3` | `placement` | Layout | Placement reference after the change. |
| `TSA.TitlePlacementCommandArchive#4` | `old_placement` | Layout | Placement reference before the change. |

### `TSS.ApplyThemeChildCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSS.ApplyThemeChildCommandArchive#1` | `super` | Layout | Embedded common command metadata for applying a child theme change. |
| `TSS.ApplyThemeChildCommandArchive#2` | `parent` | Layout | Reference to the parent object receiving the child theme change. |

### `TSS.ApplyThemeCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSS.ApplyThemeCommandArchive#1` | `super` | Layout | Embedded common command metadata for applying a theme. |
| `TSS.ApplyThemeCommandArchive#2` | `commands` | Layout | References to commands that apply the theme's changes. |
| `TSS.ApplyThemeCommandArchive#3` | `old_theme` | Layout | Theme reference before the operation. |
| `TSS.ApplyThemeCommandArchive#4` | `new_theme` | Layout | Theme reference after the operation. |

### `TSS.CommandPropertyEntryArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSS.CommandPropertyEntryArchive#1` | `property` | Layout | Numeric identifier of the property being changed. |
| `TSS.CommandPropertyEntryArchive#2` | `type` | Layout | Value-type discriminator for the property entry. |
| `TSS.CommandPropertyEntryArchive#3` | `integer_value` | Layout | Integer value when the property type selects an integer. |
| `TSS.CommandPropertyEntryArchive#4` | `float_value` | Layout | Single-precision value when the property type selects a float. |
| `TSS.CommandPropertyEntryArchive#5` | `double_value` | Layout | Double-precision value when the property type selects a double. |
| `TSS.CommandPropertyEntryArchive#6` | `string_value` | Layout | String value when the property type selects a string. |
| `TSS.CommandPropertyEntryArchive#7` | `tsp_reference` | Layout | Object reference value when the property type selects a TSP object. |
| `TSS.CommandPropertyEntryArchive#8` | `color` | Layout | Color value carried by the field-8 extension. |
| `TSS.CommandPropertyEntryArchive#100` | `padding` | Layout | Padding value carried by the property-specific extension. |
| `TSS.CommandPropertyEntryArchive#200` | `fill` | Layout | Fill value carried by the property-specific extension. |
| `TSS.CommandPropertyEntryArchive#201` | `stroke` | Layout | Stroke value carried by the property-specific extension. |
| `TSS.CommandPropertyEntryArchive#500` | `import_warning_set` | Layout | Import-warning set carried by the property-specific extension. |
| `TSS.CommandPropertyEntryArchive#501` | `format_and_value` | Layout | Cell format-and-value payload carried by the property-specific extension. |
| `TSS.CommandPropertyEntryArchive#503` | `cell_border` | Layout | Cell-border payload carried by the property-specific extension. |
| `TSS.CommandPropertyEntryArchive#504` | `comment_storage` | Layout | Comment-storage payload carried by the property-specific extension. |
| `TSS.CommandPropertyEntryArchive#505` | `cell_spec` | Layout | Cell-specification payload carried by the property-specific extension. |

### `TSS.CommandPropertyMapArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSS.CommandPropertyMapArchive#1` | `property_entries` | Layout | Property entries making up this command's property map. |

### `TSS.StyleUpdatePropertyMapCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSS.StyleUpdatePropertyMapCommandArchive#1` | `super` | Layout | Embedded common command metadata for this style property-map update. |
| `TSS.StyleUpdatePropertyMapCommandArchive#2` | `current_style` | Layout | Reference to the style currently being edited. |
| `TSS.StyleUpdatePropertyMapCommandArchive#3` | `style_with_old_property_map` | Layout | Style reference carrying the property map before the update. |
| `TSS.StyleUpdatePropertyMapCommandArchive#4` | `style_with_new_property_map` | Layout | Style reference carrying the property map after the update. |
| `TSS.StyleUpdatePropertyMapCommandArchive#6` | `notify_for_style_clients` | Layout | Whether style clients should be notified. The declared default is true. |
| `TSS.StyleUpdatePropertyMapCommandArchive#7` | `style_diff` | Layout | Reference to the property-map difference for this update. |

### `TSS.ThemeAddStylePresetCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSS.ThemeAddStylePresetCommandArchive#1` | `super` | Layout | Embedded common command metadata for adding a theme style preset. |
| `TSS.ThemeAddStylePresetCommandArchive#2` | `theme` | Layout | Reference to the theme receiving the preset. |
| `TSS.ThemeAddStylePresetCommandArchive#3` | `preset` | Layout | Reference to the style preset being added. |
| `TSS.ThemeAddStylePresetCommandArchive#4` | `preset_kind` | Layout | Style-preset family identifier. |
| `TSS.ThemeAddStylePresetCommandArchive#5` | `identifier` | Layout | Optional style identifier associated with the preset. |
| `TSS.ThemeAddStylePresetCommandArchive#6` | `add_preset_to_stylesheet` | Layout | Whether the preset is also added to the document stylesheet. |

### `TSS.ThemeMovePresetCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSS.ThemeMovePresetCommandArchive#1` | `super` | Layout | Embedded common command metadata for moving a theme preset. |
| `TSS.ThemeMovePresetCommandArchive#2` | `theme` | Layout | Reference to the theme whose preset order changes. |
| `TSS.ThemeMovePresetCommandArchive#3` | `preset_id` | Layout | UUID of the preset being moved. |
| `TSS.ThemeMovePresetCommandArchive#4` | `new_index` | Layout | Preset position after the move. |
| `TSS.ThemeMovePresetCommandArchive#5` | `old_index` | Layout | Preset position before the move. |

### `TSS.ThemeRemoveStylePresetCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSS.ThemeRemoveStylePresetCommandArchive#1` | `super` | Layout | Embedded common command metadata for removing a theme style preset. |
| `TSS.ThemeRemoveStylePresetCommandArchive#2` | `theme` | Layout | Reference to the theme losing the preset. |
| `TSS.ThemeRemoveStylePresetCommandArchive#3` | `preset` | Layout | Reference to the style preset being removed. |
| `TSS.ThemeRemoveStylePresetCommandArchive#4` | `preset_index` | Layout | Position of the removed preset in its preset collection. |
| `TSS.ThemeRemoveStylePresetCommandArchive#5` | `preset_kind` | Layout | Style-preset family identifier. |
| `TSS.ThemeRemoveStylePresetCommandArchive#6` | `identifier` | Layout | Optional style identifier associated with the removed preset. |
| `TSS.ThemeRemoveStylePresetCommandArchive#7` | `replacement_preset` | Layout | Optional preset reference used to replace the removed preset. |

### `TSS.ThemeReplaceColorPresetCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSS.ThemeReplaceColorPresetCommandArchive#1` | `super` | Layout | Embedded common command metadata for replacing a theme color preset. |
| `TSS.ThemeReplaceColorPresetCommandArchive#2` | `theme` | Layout | Reference to the theme whose color preset changes. |
| `TSS.ThemeReplaceColorPresetCommandArchive#3` | `color` | Layout | Color value after the replacement. |
| `TSS.ThemeReplaceColorPresetCommandArchive#4` | `old_color` | Layout | Color value before the replacement. |
| `TSS.ThemeReplaceColorPresetCommandArchive#5` | `index` | Layout | Position of the color preset in the theme's ordered list. |

### `TSS.ThemeReplacePresetCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSS.ThemeReplacePresetCommandArchive#1` | `super` | Layout | Embedded common command metadata for replacing a theme preset. |
| `TSS.ThemeReplacePresetCommandArchive#3` | `preset` | Layout | Reference to the replacement or current preset. |
| `TSS.ThemeReplacePresetCommandArchive#4` | `oldPreset` | Layout | Reference to the preset before replacement. |
| `TSS.ThemeReplacePresetCommandArchive#5` | `index` | Layout | Position of the preset in its theme preset collection. |

### `TSS.ThemeReplaceStylePresetAndDisconnectStylesCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSS.ThemeReplaceStylePresetAndDisconnectStylesCommandArchive#1` | `super` | Layout | Embedded common command metadata for replacing a style preset and disconnecting styles. |
| `TSS.ThemeReplaceStylePresetAndDisconnectStylesCommandArchive#2` | `preset` | Layout | Reference to the preset being replaced. |
| `TSS.ThemeReplaceStylePresetAndDisconnectStylesCommandArchive#3` | `replacement_preset` | Layout | Reference to the preset used in its place. |
