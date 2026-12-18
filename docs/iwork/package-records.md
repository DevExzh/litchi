# Collections, revisions and collaboration

Start with the [package and object directory](package.md) to resolve
a reference. An embedded array descriptor, an object reference and the
array segment itself can be in three different enclosing messages. A
segment can also have a package locator.

## Large arrays and sparse collections

For a `TSP.LargeStringArray`, read the descriptor at tag 1. Its logical
ranges and segment references are separate lists. Resolve the relevant
reference and inspect the repeated elements in
`TSP.LargeStringArraySegment#2`. Preserve each wrapper's position.

| Segment bytes | Interpretation of one occurrence of tag 2 |
| --- | --- |
| `12 00` | A wrapper with its optional string absent |
| `12 02 0a 00` | A wrapper with an explicitly empty string |
| `12 03 0a 01 41` | A wrapper with the one-byte string `A` |

Treat size estimates and segment limits as metadata. They do not give
the length of a particular encoded element.

### `TSP.LargeArray`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.LargeArray#1` | `ranges` | Layout | Logical element ranges covered by the array segments. |
| `TSP.LargeArray#2` | `segments` | Layout | References to objects containing the array segments. |
| `TSP.LargeArray#3` | `max_segment_element_count` | Layout | Maximum number of logical elements permitted in one segment. |
| `TSP.LargeArray#4` | `max_segment_size` | Layout | Maximum serialized size permitted for one segment. |
| `TSP.LargeArray#5` | `should_delay_archiving` | Layout | Whether archiving the array may be deferred. |
| `TSP.LargeArray#6` | `delayed_archiving_priority` | Layout | Priority used when deferred array archiving is scheduled. |
| `TSP.LargeArray#7` | `store_outside_object_archive` | Layout | Whether array segments are stored outside the ordinary object archive. |
| `TSP.LargeArray#8` | `estimated_byte_size` | Layout | Estimated serialized size of the array. |
| `TSP.LargeArray#9` | `max_segment_cost` | Layout | Maximum cost target used when choosing segment boundaries. |

### `TSP.LargeArraySegment`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.LargeArraySegment#1` | `should_delay_archiving` | Layout | Whether archiving this segment may be deferred. |
| `TSP.LargeArraySegment#2` | `delayed_archiving_priority` | Layout | Priority used when deferred segment archiving is scheduled. |
| `TSP.LargeArraySegment#3` | `package_locator` | Layout | Package locator for the segment when stored outside its parent object. |

### `TSP.LargeLazyObjectArray`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.LargeLazyObjectArray#1` | `large_array` | Layout | Large-array descriptor for lazily loaded object references. |

### `TSP.LargeLazyObjectArraySegment`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.LargeLazyObjectArraySegment#1` | `large_array_segment` | Layout | Common segment storage and scheduling metadata. |
| `TSP.LargeLazyObjectArraySegment#2` | `elements` | Layout | Object references loaded lazily from this segment. |

### `TSP.LargeNumberArray`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.LargeNumberArray#1` | `large_array` | Layout | Large-array descriptor for the numeric elements. |

### `TSP.LargeNumberArraySegment`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.LargeNumberArraySegment#1` | `large_array_segment` | Layout | Common segment storage and scheduling metadata. |
| `TSP.LargeNumberArraySegment#2` | `elements` | Layout | Numeric elements in this segment. |

### `TSP.LargeObjectArray`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.LargeObjectArray#1` | `large_array` | Layout | Large-array descriptor for object references. |

### `TSP.LargeObjectArraySegment`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.LargeObjectArraySegment#1` | `large_array_segment` | Layout | Common segment storage and scheduling metadata. |
| `TSP.LargeObjectArraySegment#2` | `elements` | Layout | Object references in this segment. |

### `TSP.LargeStringArray`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.LargeStringArray#1` | `large_array` | Layout | Large-array descriptor for the string elements. |

### `TSP.LargeStringArraySegment`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.LargeStringArraySegment#1` | `large_array_segment` | Layout | Common segment storage and scheduling metadata. |
| `TSP.LargeStringArraySegment#2` | `elements` | Layout | Optional string elements in this segment. An absent nested value represents a missing element. |

### `TSP.LargeStringArraySegment.OptionalElement`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.LargeStringArraySegment.OptionalElement#1` | `element` | Layout | String value for this optional segment element. |

### `TSP.LargeUUIDArray`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.LargeUUIDArray#1` | `large_array` | Layout | Large-array descriptor for UUID elements. |

### `TSP.LargeUUIDArraySegment`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.LargeUUIDArraySegment#1` | `large_array_segment` | Layout | Common segment storage and scheduling metadata. |
| `TSP.LargeUUIDArraySegment#2` | `elements` | Layout | UUID elements in this segment. |

### `TSP.ObjectCollection`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.ObjectCollection#1` | `objects` | Layout | Ordered object references in the collection. |

### `TSP.ReferenceDictionary`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.ReferenceDictionary#1` | `entries` | Layout | Key/value object-reference pairs in the dictionary. |

### `TSP.ReferenceDictionary.Entry`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.ReferenceDictionary.Entry#1` | `key` | Layout | Object reference used as the dictionary key. |
| `TSP.ReferenceDictionary.Entry#2` | `value` | Layout | Object reference stored for the dictionary key. |

### `TSP.SparseUUIDArray`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.SparseUUIDArray#1` | `count` | Layout | Logical array length, including positions without entries. |
| `TSP.SparseUUIDArray#2` | `entries` | Layout | Populated UUID positions in the sparse array. |

### `TSP.SparseUUIDArray.Entry`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.SparseUUIDArray.Entry#1` | `index` | Layout | Logical position of this UUID. |
| `TSP.SparseUUIDArray.Entry#2` | `uuid` | Layout | UUID stored at the sparse position. |

### `TSP.SparseUUIDPathArray`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.SparseUUIDPathArray#1` | `count` | Layout | Logical array length, including positions without paths. |
| `TSP.SparseUUIDPathArray#2` | `entries` | Layout | Populated UUID-path positions in the sparse array. |

### `TSP.SparseUUIDPathArray.Entry`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.SparseUUIDPathArray.Entry#1` | `index` | Layout | Logical position of this UUID path. |
| `TSP.SparseUUIDPathArray.Entry#2` | `uuid_path` | Layout | UUID path stored at the sparse position. |

### `TSP.UUIDMapArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.UUIDMapArchive#1` | `source` | Layout | Source UUIDs in the parallel mapping sequence. |
| `TSP.UUIDMapArchive#2` | `target` | Layout | Target UUIDs paired by position with the source sequence. |

### `TSP.UUIDMultiMapArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.UUIDMultiMapArchive#1` | `source` | Layout | Source UUIDs for the parallel multi-mapping sequences. |
| `TSP.UUIDMultiMapArchive#2` | `target` | Layout | Target UUIDs paired by position with the source sequence. |

### `TSP.UUIDSetArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.UUIDSetArchive#1` | `uids` | Layout | UUIDs in the set. |

## Object serialization and package metadata

`TSP.ObjectSerializationMetadata` has separate version and read-version
sequences. Its source document UUID, version UUID and component
descriptor have distinct roles. Follow the data directory for resources
and the object map for external object identities.

### `TSP.DatabaseData`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.DatabaseData#1` | `data` | Layout | Resource identifier for the database item. |

### `TSP.DatabaseDataArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.DatabaseDataArchive#1` | `data` | Layout | Object reference to the database item data. |
| `TSP.DatabaseDataArchive#2` | `app_relative_path` | Layout | Path of the item relative to the owning application context. |
| `TSP.DatabaseDataArchive#3` | `display_name` | Layout | Human-readable name displayed for the item. |
| `TSP.DatabaseDataArchive#4` | `length` | Layout | Byte length of the item when known. |
| `TSP.DatabaseDataArchive#5` | `hash` | Layout | Opaque content hash stored for the item. Its algorithm is unspecified. |
| `TSP.DatabaseDataArchive#6` | `sharable` | Layout | Whether the item is marked as shareable. |

### `TSP.DatabaseImageDataArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.DatabaseImageDataArchive#1` | `super` | Layout | Base database-data metadata inherited by the image record. |
| `TSP.DatabaseImageDataArchive#2` | `type` | Layout | Image payload kind, such as bitmap or PDF. |

### `TSP.EncryptionBlockInfo`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.EncryptionBlockInfo#1` | `encoded_length` | Layout | Stored length of one encoded/encrypted block. |
| `TSP.EncryptionBlockInfo#2` | `decoded_length` | Layout | Length of that block after decoding, when recorded. |

### `TSP.EncryptionInfo`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.EncryptionInfo#1` | `decoded_length` | Layout | Decoded byte length of the protected resource. |
| `TSP.EncryptionInfo#2` | `preferred_block_size` | Layout | Preferred size for protected resource blocks. |
| `TSP.EncryptionInfo#3` | `block_infos` | Layout | Per-block encoded and decoded length metadata. |

### `TSP.FieldOptions`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.FieldOptions#1` | `metadata_type` | Layout | Spotlight metadata category assigned to the declared protobuf field. |

### `TSP.ObjectSerializationDirectory`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.ObjectSerializationDirectory#1` | `entries` | Layout | Locator and byte-range entries for serialized objects. |

### `TSP.ObjectSerializationDirectory.Entry`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.ObjectSerializationDirectory.Entry#1` | `locator` | Layout | Locator naming the serialized object storage. |
| `TSP.ObjectSerializationDirectory.Entry#2` | `offset` | Layout | Byte offset of the serialized object in its storage. |
| `TSP.ObjectSerializationDirectory.Entry#3` | `size` | Layout | Serialized byte length of the object. |

### `TSP.ObjectSerializationMetadata`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.ObjectSerializationMetadata#1` | `version` | Layout | Version vector for the serialized object data. |
| `TSP.ObjectSerializationMetadata#2` | `source_document_uuid` | Layout | UUID of the document from which the data was serialized. |
| `TSP.ObjectSerializationMetadata#3` | `version_uuid` | Layout | UUID identifying the serialized version. |
| `TSP.ObjectSerializationMetadata#4` | `component` | Layout | Component metadata for the serialized object data. |
| `TSP.ObjectSerializationMetadata#5` | `datas` | Layout | Resource metadata included with the serialized object data. |
| `TSP.ObjectSerializationMetadata#6` | `external_object_uuid_map_entries` | Layout | UUID mappings for objects referenced outside this serialization. |
| `TSP.ObjectSerializationMetadata#7` | `data_metadata_map` | Layout | Object reference to the serialized resource-metadata map. |
| `TSP.ObjectSerializationMetadata#8` | `read_version` | Layout | Read-version vector required to consume the serialized data. |

### `TSP.PasteboardMetadata`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.PasteboardMetadata#1` | `version` | Layout | Version vector for the pasteboard payload. |
| `TSP.PasteboardMetadata#2` | `app_name` | Layout | Application name that produced the pasteboard payload. |
| `TSP.PasteboardMetadata#3` | `datas` | Layout | Resource metadata included in the pasteboard payload. |
| `TSP.PasteboardMetadata#5` | `source_document_uuid` | Layout | UUID of the source document for the pasteboard payload. |
| `TSP.PasteboardMetadata#6` | `data_metadata_map` | Layout | Object reference to the pasteboard resource-metadata map. |
| `TSP.PasteboardMetadata#7` | `read_version` | Layout | Read-version vector required for the pasteboard payload. |

### `TSP.PasteboardObject`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.PasteboardObject#1` | `stylesheet` | Layout | Stylesheet object referenced by the pasted content. |
| `TSP.PasteboardObject#2` | `drawables` | Layout | Drawable objects carried by the pasted content. |
| `TSP.PasteboardObject#3` | `styles` | Layout | Style objects carried by the pasted content. |
| `TSP.PasteboardObject#5` | `wp_storage` | Layout | Word-processing text storage for the pasted content. |
| `TSP.PasteboardObject#6` | `app_native_object` | Layout | Application-native object represented by the pasteboard record. |
| `TSP.PasteboardObject#7` | `is_text_primary` | Layout | Whether text is the primary content of the pasteboard object. |
| `TSP.PasteboardObject#8` | `is_smart` | Layout | Whether the pasteboard object is marked as smart content. |
| `TSP.PasteboardObject#9` | `guide_storage` | Layout | Guide storage associated with the pasted content. |
| `TSP.PasteboardObject#10` | `presets` | Layout | Preset objects included with the pasted content. |
| `TSP.PasteboardObject#11` | `top_level_objects` | Layout | Top-level objects included in the pasted content. |
| `TSP.PasteboardObject#12` | `native_content_description` | Layout | Native description object for the pasted content. |
| `TSP.PasteboardObject#13` | `text_ranges` | Layout | Text ranges carried with the pasted content. |

### `TSP.Pose3D`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.Pose3D#1` | `yaw` | Layout | Yaw component of the object orientation. |
| `TSP.Pose3D#2` | `pitch` | Layout | Pitch component of the object orientation. |
| `TSP.Pose3D#3` | `roll` | Layout | Roll component of the object orientation. |

### `TSP.Rect`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.Rect#1` | `origin` | Layout | Origin point of the rectangle. |
| `TSP.Rect#2` | `size` | Layout | Width and height of the rectangle. |

### `TSP.SupportMetadata`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.SupportMetadata#1` | `is_in_collaboration_mode` | Layout | Whether support metadata belongs to a collaborative document state. |
| `TSP.SupportMetadata#2` | `data_collaboration_properties` | Layout | Per-resource collaboration/upload state entries. |

### `TSP.SupportMetadata.DataCollaborationProperties`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.SupportMetadata.DataCollaborationProperties#1` | `digest` | Layout | Opaque digest identifying the resource version. |
| `TSP.SupportMetadata.DataCollaborationProperties#2` | `acknowledged_by_server` | Layout | Whether the server has acknowledged this resource version. |
| `TSP.SupportMetadata.DataCollaborationProperties#3` | `materialized_on_server` | Layout | Whether the resource version is materialized on the server. |
| `TSP.SupportMetadata.DataCollaborationProperties#4` | `upload_status` | Layout | Upload state for the resource version. |
| `TSP.SupportMetadata.DataCollaborationProperties#5` | `revision_sequence_for_materialized_on_server` | Layout | Document revision at which server materialization was recorded. |
| `TSP.SupportMetadata.DataCollaborationProperties#6` | `is_remote_data_ever` | Layout | Whether this resource has ever been remote-backed. |
| `TSP.SupportMetadata.DataCollaborationProperties#7` | `revision_sequence_for_acknowledged_by_server` | Layout | Document revision at which server acknowledgement was recorded. |

### `TSP.ViewStateMetadata`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.ViewStateMetadata#1` | `version` | Layout | Version vector for the saved view state. |
| `TSP.ViewStateMetadata#3` | `component` | Layout | Component metadata for the saved view state. |
| `TSP.ViewStateMetadata#4` | `version_uuid` | Layout | UUID identifying the saved view-state version. |
| `TSP.ViewStateMetadata#5` | `external_object_uuid_map_entries` | Layout | UUID mappings for objects referenced outside the saved view state. |
| `TSP.ViewStateMetadata#6` | `read_version` | Layout | Read-version vector required to consume the saved view state. |

## History, queues and revision boundaries

`TSCK.CollaborationCommandHistory` holds undo and redo lists
separately. A history item can link a coalescing group in addition to
the command itself. Its revision sequence belongs to the history item.

In `TSCK.OperationStorage`, read each sequence number with its
corresponding identifier. Tags 3 and 4 describe the last revision.
Tags 5 and 6 concern a required earlier revision preceding the stored
entries. Tags 7 and 8 concern one within them. Keep these boundaries
separate from the operation count at tag 2.

### `TSCK.CollaborationCommandHistory`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.CollaborationCommandHistory#1` | `local_identifier` | Layout | Stable identifier for this local command-history instance. |
| `TSCK.CollaborationCommandHistory#2` | `undo_items` | Layout | Undo-side item list and its transformer entries. |
| `TSCK.CollaborationCommandHistory#3` | `redo_items` | Layout | Redo-side item list and its transformer entries. |

### `TSCK.CollaborationCommandHistory.ItemList`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.CollaborationCommandHistory.ItemList#1` | `items_array` | Layout | Reference to the array of command-history items. |
| `TSCK.CollaborationCommandHistory.ItemList#2` | `transformer_entries` | Layout | Transformers associated with this history item list. |

### `TSCK.CollaborationCommandHistoryArray`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.CollaborationCommandHistoryArray#1` | `large_array` | Layout | Large-array descriptor for stored collaboration-history items. |

### `TSCK.CollaborationCommandHistoryArraySegment`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.CollaborationCommandHistoryArraySegment#1` | `large_object_array_segment` | Layout | Segment containing collaboration-history item references. |

### `TSCK.CollaborationCommandHistoryCoalescingGroup`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.CollaborationCommandHistoryCoalescingGroup#1` | `nodes` | Layout | History nodes combined into this coalescing group. |
| `TSCK.CollaborationCommandHistoryCoalescingGroup#2` | `did_coalesce_all_commands` | Layout | Whether all commands presented for this group were coalesced. |

### `TSCK.CollaborationCommandHistoryCoalescingGroupNode`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.CollaborationCommandHistoryCoalescingGroupNode#1` | `command` | Layout | Command represented by this coalescing-group node. |

### `TSCK.CollaborationCommandHistoryItem`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.CollaborationCommandHistoryItem#1` | `command` | Layout | Command object represented by this history item. |
| `TSCK.CollaborationCommandHistoryItem#2` | `action_string` | Layout | Display/action text associated with the history item. |
| `TSCK.CollaborationCommandHistoryItem#3` | `behavior` | Layout | Activity behavior metadata associated with the command. |
| `TSCK.CollaborationCommandHistoryItem#4` | `coalescing_group` | Layout | Group used to combine related history commands. |
| `TSCK.CollaborationCommandHistoryItem#5` | `revision_sequence` | Layout | Document revision associated with the history item. |

### `TSCK.CollaborationCommandHistoryOriginatingCommandAcknowledgementObserver`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.CollaborationCommandHistoryOriginatingCommandAcknowledgementObserver#1` | `coalescing_group` | Layout | Coalescing group whose originating command is being observed. |
| `TSCK.CollaborationCommandHistoryOriginatingCommandAcknowledgementObserver#2` | `node` | Layout | History node whose originating command acknowledgement is being observed. |

### `TSCK.CollaborationDocumentSessionState`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.CollaborationDocumentSessionState#1` | `collaborator_ids` | Layout | Identifiers of collaborators currently represented in the session. |
| `TSCK.CollaborationDocumentSessionState#3` | `rsvp_command_queue_items` | Layout | Commands waiting in the RSVP queue. |
| `TSCK.CollaborationDocumentSessionState#4` | `collaborator_cursor_transformer_entries` | Layout | Transformer entries for collaborator cursor updates. |
| `TSCK.CollaborationDocumentSessionState#5` | `acknowledged_commands_pending_resume_process_diffs` | Layout | Acknowledged commands awaiting resume-process diff handling. |
| `TSCK.CollaborationDocumentSessionState#6` | `unprocessed_commands_pending_resume_process_diffs` | Layout | Unprocessed commands awaiting resume-process diff handling. |
| `TSCK.CollaborationDocumentSessionState#7` | `command_acknowledgement_observer_entries` | Layout | Command identifiers paired with acknowledgement observers. |
| `TSCK.CollaborationDocumentSessionState#8` | `transformer_from_unprocessed_command_operations_entries` | Layout | Transformers derived from unprocessed command operations. |
| `TSCK.CollaborationDocumentSessionState#10` | `mailbox_request_document_revision_sequence` | Layout | Revision sequence requested from the collaboration mailbox. |
| `TSCK.CollaborationDocumentSessionState#11` | `mailbox_request_document_revision_identifier` | Layout | Revision UUID requested from the collaboration mailbox. |
| `TSCK.CollaborationDocumentSessionState#12` | `last_send_pending_command_queue_item_was_moved_from_rsvp_command_queue` | Layout | Whether the last send-pending item was moved out of the RSVP queue. |
| `TSCK.CollaborationDocumentSessionState#13` | `last_command_send_marker_sequence` | Layout | Sequence marker for the most recent command send. |
| `TSCK.CollaborationDocumentSessionState#14` | `last_command_send_marker_identifier` | Layout | UUID marker for the most recent command send. |
| `TSCK.CollaborationDocumentSessionState#15` | `skipped_acknowledged_commands_pending_resume_process_diffs` | Layout | Acknowledged commands skipped while waiting for resume-process diff handling. |
| `TSCK.CollaborationDocumentSessionState#16` | `last_too_old_command_identifier` | Layout | UUID of the most recent command rejected as too old. |
| `TSCK.CollaborationDocumentSessionState#17` | `unprocessed_operation_entries_pending_resume_process_diffs` | Layout | Operation entries awaiting resume-process diff handling. |
| `TSCK.CollaborationDocumentSessionState#18` | `send_pending_command_queue` | Layout | Object reference to commands waiting to be sent. |
| `TSCK.CollaborationDocumentSessionState#19` | `count_of_send_pending_command_queue_items_moved_from_rsvp_queue` | Layout | Count of send-pending items moved from the RSVP queue. |
| `TSCK.CollaborationDocumentSessionState#20` | `last_enqueued_document_load_command_identifier` | Layout | UUID of the most recently enqueued document-load command. |
| `TSCK.CollaborationDocumentSessionState#21` | `applied_command_document_revision_mappings_to_notify_pending_resume_process_diffs` | Layout | Applied-command revision mappings awaiting resume-process notifications. |
| `TSCK.CollaborationDocumentSessionState#22` | `count_of_command_queue_items_in_last_outgoing_command_group` | Layout | Number of items in the most recent outgoing command group. |

### `TSCK.CollaborationDocumentSessionState.AcknowledgementObserverEntry`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.CollaborationDocumentSessionState.AcknowledgementObserverEntry#1` | `command_identifier` | Layout | UUID of the command whose acknowledgements are observed. |
| `TSCK.CollaborationDocumentSessionState.AcknowledgementObserverEntry#2` | `acknowledgement_observers` | Layout | Observer objects waiting for acknowledgement of the command. |

### `TSCK.CreateLocalStorageSnapshotCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.CreateLocalStorageSnapshotCommandArchive#1` | `super` | Layout | Base command metadata for the local-storage snapshot command. |
| `TSCK.CreateLocalStorageSnapshotCommandArchive#2` | `snapshot_id` | Layout | Identifier assigned to the requested local-storage snapshot. |

### `TSCK.DocumentSupportCollaborationState`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.DocumentSupportCollaborationState#1` | `collaboration_command_history` | Layout | Object reference to collaboration undo/redo history. |
| `TSCK.DocumentSupportCollaborationState#2` | `collaboration_session_state` | Layout | Object reference to the live collaboration session state. |

### `TSCK.OperationStorage`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.OperationStorage#1` | `entries` | Layout | Object reference to the operation-entry array. |
| `TSCK.OperationStorage#2` | `operation_count` | Layout | Number of operation entries in storage. |
| `TSCK.OperationStorage#3` | `last_document_revision_sequence` | Layout | Last document revision sequence in the stored operations. |
| `TSCK.OperationStorage#4` | `last_document_revision_identifier` | Layout | Packed identifier words for the last document revision. |
| `TSCK.OperationStorage#5` | `last_unskippable_document_revision_before_entries_sequence` | Layout | Sequence of the last unskippable revision before these entries. |
| `TSCK.OperationStorage#6` | `last_unskippable_document_revision_before_entries_identifier` | Layout | Packed identifier words for that pre-entry unskippable revision. |
| `TSCK.OperationStorage#7` | `last_unskippable_document_revision_in_entries_sequence` | Layout | Sequence of the last unskippable revision among these entries. |
| `TSCK.OperationStorage#8` | `last_unskippable_document_revision_in_entries_identifier` | Layout | Packed identifier words for that in-entry unskippable revision. |
| `TSCK.OperationStorage#9` | `days_with_an_entry` | Layout | Set of calendar-day indexes on which storage contains an entry. |

### `TSCK.OperationStorageEntryArray`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.OperationStorageEntryArray#1` | `large_array` | Layout | Large-array descriptor for operation-storage entries. |

### `TSCK.OperationStorageEntryArraySegment`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.OperationStorageEntryArraySegment#1` | `large_array_segment` | Layout | Common segment storage metadata for operation entries. |
| `TSCK.OperationStorageEntryArraySegment#2` | `elements` | Layout | Operation entries stored in this segment. |
| `TSCK.OperationStorageEntryArraySegment#3` | `last_document_revision_sequence_before_segment` | Layout | Last document revision sequence before this segment. |
| `TSCK.OperationStorageEntryArraySegment#4` | `last_document_revision_sequence` | Layout | Last document revision sequence represented by this segment. |
| `TSCK.OperationStorageEntryArraySegment#5` | `segment_first_entry_creation_time` | Layout | Creation time of the first operation entry in this segment. |

### `TSCK.OutgoingCommandQueue`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.OutgoingCommandQueue#1` | `large_object_array` | Layout | Large-array descriptor for outgoing command objects. |

### `TSCK.OutgoingCommandQueueSegment`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.OutgoingCommandQueueSegment#1` | `large_object_array_segment` | Layout | Segment containing outgoing command references. |

### `TSCK.TransformerEntry`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.TransformerEntry#1` | `sequence` | Layout | Ordering sequence of this operation transformer entry. |
| `TSCK.TransformerEntry#2` | `creation_time` | Layout | Creation time recorded for this transformer entry. |
| `TSCK.TransformerEntry#3` | `transformer` | Layout | Operation transformer applied at this history position. |

## Activity, authors and cursors

### `TSCK.ActivityArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ActivityArchive#1` | `cursor_collection_persistence_wrappers` | Layout | Persisted collaborator cursor collections associated with the activity. |
| `TSCK.ActivityArchive#2` | `author_identifier` | Layout | UUID of the activity author. |
| `TSCK.ActivityArchive#3` | `nondirectional_action_type` | Layout | Action category not expressed as a direction. The declaration gives a signed integer without a code table. |
| `TSCK.ActivityArchive#4` | `direction` | Layout | Direction associated with the activity action. The declaration gives a signed integer without a code table. |
| `TSCK.ActivityArchive#5` | `should_send_notification` | Layout | Whether this activity should trigger a notification. |
| `TSCK.ActivityArchive#6` | `timestamp` | Layout | Time at which the activity occurred. |
| `TSCK.ActivityArchive#7` | `revision_sequence` | Layout | Document revision associated with the activity. |
| `TSCK.ActivityArchive#8` | `additional_navigation_info` | Layout | Optional navigation payload for locating the affected content. |
| `TSCK.ActivityArchive#9` | `did_prepare_serialized_string_on_server` | Layout | Whether the server prepared the activity serialized-string form. |
| `TSCK.ActivityArchive#10` | `oldest_revision_sequence_of_next_activities` | Layout | Oldest revision sequence among the following activities. |
| `TSCK.ActivityArchive#11` | `action_sub_type` | Layout | More specific activity category. The declaration gives a signed integer without a code table. |
| `TSCK.ActivityArchive#12` | `min_updatable_version` | Layout | Minimum document versions that can update this activity. |

### `TSCK.ActivityAuthorArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ActivityAuthorArchive#1` | `name` | Layout | Display name for the activity author. |
| `TSCK.ActivityAuthorArchive#2` | `color` | Layout | Color associated with the activity author. |
| `TSCK.ActivityAuthorArchive#3` | `public_ids` | Layout | Public identity strings associated with the activity author. |
| `TSCK.ActivityAuthorArchive#4` | `is_public_author` | Layout | Whether the author is marked as public. |
| `TSCK.ActivityAuthorArchive#5` | `share_participant_id` | Layout | Sharing-service participant identifier for the author. |

### `TSCK.ActivityAuthorCacheArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ActivityAuthorCacheArchive#1` | `share_participant_id_cache` | Layout | Cached author-to-sharing-participant mappings. |
| `TSCK.ActivityAuthorCacheArchive#3` | `fallback_public_id_cache` | Layout | Cached fallback public identity mappings. |
| `TSCK.ActivityAuthorCacheArchive#4` | `index_cache` | Layout | Cached author-to-index mappings. |
| `TSCK.ActivityAuthorCacheArchive#5` | `first_join_cache` | Layout | Cached author first-join dates. |
| `TSCK.ActivityAuthorCacheArchive#6` | `authors` | Layout | Author objects indexed by the cache. |
| `TSCK.ActivityAuthorCacheArchive#7` | `last_audit_date` | Layout | Time of the last author-cache audit. |
| `TSCK.ActivityAuthorCacheArchive#8` | `author_identifiers_to_remove` | Layout | Author UUIDs pending removal from the cache. |

### `TSCK.ActivityAuthorCacheArchive.FirstJoinCache`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ActivityAuthorCacheArchive.FirstJoinCache#1` | `identifier` | Layout | Author UUID used as the cache key. |
| `TSCK.ActivityAuthorCacheArchive.FirstJoinCache#2` | `first_join_date` | Layout | Cached date when the author first joined. |

### `TSCK.ActivityAuthorCacheArchive.IndexCache`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ActivityAuthorCacheArchive.IndexCache#1` | `identifier` | Layout | Author UUID used as the cache key. |
| `TSCK.ActivityAuthorCacheArchive.IndexCache#2` | `author_index` | Layout | Cached numeric index of the author. |

### `TSCK.ActivityAuthorCacheArchive.PublicIDCache`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ActivityAuthorCacheArchive.PublicIDCache#1` | `identifier` | Layout | Author UUID used as the cache key. |
| `TSCK.ActivityAuthorCacheArchive.PublicIDCache#2` | `public_identifier` | Layout | Cached fallback public identity string. |

### `TSCK.ActivityAuthorCacheArchive.ShareParticipantIDCache`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ActivityAuthorCacheArchive.ShareParticipantIDCache#1` | `identifier` | Layout | Author UUID used as the cache key. |
| `TSCK.ActivityAuthorCacheArchive.ShareParticipantIDCache#2` | `share_participant_id` | Layout | Cached sharing-service participant identifier. |

### `TSCK.ActivityCommitCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ActivityCommitCommandArchive#1` | `super` | Layout | Base command metadata inherited by this activity commit. |
| `TSCK.ActivityCommitCommandArchive#2` | `activity` | Layout | Activity object being committed. |
| `TSCK.ActivityCommitCommandArchive#3` | `author` | Layout | Author object associated with the committed activity. |
| `TSCK.ActivityCommitCommandArchive#4` | `was_activity_committed` | Layout | Whether the activity commit completed. |

### `TSCK.ActivityCursorCollectionArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ActivityCursorCollectionArchive#1` | `id_cursors` | Layout | Cursor records for identifier-path selections. |
| `TSCK.ActivityCursorCollectionArchive#2` | `text_cursor` | Layout | Current collaborator text cursor. |
| `TSCK.ActivityCursorCollectionArchive#3` | `table_cursor` | Layout | Current collaborator table cursor. |
| `TSCK.ActivityCursorCollectionArchive#4` | `cde_cursor` | Layout | Current collaborator chart/data-editor cursor. |
| `TSCK.ActivityCursorCollectionArchive#5` | `chart_title_cursor` | Layout | Current collaborator chart-title cursor. |
| `TSCK.ActivityCursorCollectionArchive#6` | `gallery_item_cursor` | Layout | Current collaborator gallery-item cursor. |

### `TSCK.ActivityCursorCollectionPersistenceWrapperArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ActivityCursorCollectionPersistenceWrapperArchive#1` | `activity_cursor_collection` | Layout | Persisted activity cursor collection. |

### `TSCK.ActivityNotificationItemArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ActivityNotificationItemArchive#1` | `type` | Layout | Notification-item category. The declaration gives a signed integer without a code table. |
| `TSCK.ActivityNotificationItemArchive#2` | `unique_identifier` | Layout | Stable UUID of the notification item. |
| `TSCK.ActivityNotificationItemArchive#3` | `activities` | Layout | Activities represented by the notification item. |
| `TSCK.ActivityNotificationItemArchive#4` | `first_timestamp` | Layout | Time of the first activity represented by the item. |

### `TSCK.ActivityNotificationParticipantCacheArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ActivityNotificationParticipantCacheArchive#1` | `notification_items` | Layout | Notification items associated with this participant cache. |
| `TSCK.ActivityNotificationParticipantCacheArchive#2` | `last_edit_notification_item_sent_date` | Layout | Time the last edit notification item was sent. |
| `TSCK.ActivityNotificationParticipantCacheArchive#3` | `sender_failed_to_enqueue_attempts` | Layout | Failed notification-enqueue attempt counts by UUID. |
| `TSCK.ActivityNotificationParticipantCacheArchive#4` | `private_id` | Layout | Private identifier for the participant notification cache. |
| `TSCK.ActivityNotificationParticipantCacheArchive#5` | `last_comment_notification_item_sent_date` | Layout | Time the last comment notification item was sent. |

### `TSCK.ActivityNotificationParticipantCacheArchive.UniqueIdentifierAndAttempts`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ActivityNotificationParticipantCacheArchive.UniqueIdentifierAndAttempts#1` | `unique_identifier` | Layout | UUID of the participant or item whose enqueue attempts are counted. |
| `TSCK.ActivityNotificationParticipantCacheArchive.UniqueIdentifierAndAttempts#2` | `attempts` | Layout | Number of failed enqueue attempts recorded for the UUID. |

### `TSCK.ActivityNotificationQueueArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ActivityNotificationQueueArchive#1` | `unprocessed_notification_items` | Layout | Notification items still waiting to be processed. |
| `TSCK.ActivityNotificationQueueArchive#3` | `pending_participant_caches` | Layout | Participant caches with notifications pending. |
| `TSCK.ActivityNotificationQueueArchive#5` | `sent_participant_caches` | Layout | Participant caches whose notifications were sent. |

### `TSCK.ActivityOnlyCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ActivityOnlyCommandArchive#1` | `super` | Layout | Base command metadata for an activity-only command. |

### `TSCK.ActivityStreamActivityArray`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ActivityStreamActivityArray#1` | `large_array` | Layout | Large-array descriptor for activity objects. |

### `TSCK.ActivityStreamActivityArraySegment`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ActivityStreamActivityArraySegment#1` | `large_array_segment` | Layout | Segment containing activity references. |

### `TSCK.ActivityStreamActivityCounterArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ActivityStreamActivityCounterArchive#1` | `action_type_counter` | Layout | Counts grouped by activity action category. |
| `TSCK.ActivityStreamActivityCounterArchive#2` | `cursor_type_counter` | Layout | Counts grouped by cursor category. |

### `TSCK.ActivityStreamActivityCounterArchive.ActionTypeCounter`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ActivityStreamActivityCounterArchive.ActionTypeCounter#1` | `action_type` | Layout | Activity action category being counted. |
| `TSCK.ActivityStreamActivityCounterArchive.ActionTypeCounter#2` | `count` | Layout | Number of activities in this action category. |

### `TSCK.ActivityStreamActivityCounterArchive.CursorTypeCounter`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ActivityStreamActivityCounterArchive.CursorTypeCounter#1` | `cursor_type` | Layout | Cursor category being counted. |
| `TSCK.ActivityStreamActivityCounterArchive.CursorTypeCounter#2` | `count` | Layout | Number of cursors in this cursor category. |

### `TSCK.ActivityStreamArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ActivityStreamArchive#1` | `acknowledged_activity_array` | Layout | Acknowledged activity objects. |
| `TSCK.ActivityStreamArchive#2` | `unacknowledged_local_activity_array` | Layout | Local activities not yet acknowledged. |
| `TSCK.ActivityStreamArchive#3` | `author_cache` | Layout | Cached activity-author records. |
| `TSCK.ActivityStreamArchive#5` | `unacknowledged_remote_activity_array` | Layout | Remote activities not yet acknowledged. |
| `TSCK.ActivityStreamArchive#6` | `did_upgrade_comments_to_activities` | Layout | Whether legacy comments were upgraded into activities. |
| `TSCK.ActivityStreamArchive#15` | `activity_stream_transformation_state` | Layout | State for transforming or coalescing activity history. |
| `TSCK.ActivityStreamArchive#16` | `activity_counter` | Layout | Counters summarizing activity and cursor types. |

### `TSCK.ActivityStreamRemovedAuthorAuditorPendingStateArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ActivityStreamRemovedAuthorAuditorPendingStateArchive#1` | `current_author_identifiers` | Layout | Author UUIDs currently present while removal auditing is pending. |
| `TSCK.ActivityStreamRemovedAuthorAuditorPendingStateArchive#3` | `dates_to_audit` | Layout | Scheduled author-removal audit dates and categories. |

### `TSCK.ActivityStreamRemovedAuthorAuditorPendingStateArchive.DateToAuditAndType`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ActivityStreamRemovedAuthorAuditorPendingStateArchive.DateToAuditAndType#1` | `date_to_audit` | Layout | Date on which an author-removal audit is due. |
| `TSCK.ActivityStreamRemovedAuthorAuditorPendingStateArchive.DateToAuditAndType#2` | `type` | Layout | Audit category for the scheduled date. The declaration gives a signed integer without a code table. |

### `TSCK.ActivityStreamTransformationStateArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ActivityStreamTransformationStateArchive#1` | `next_activity_to_transform_index` | Layout | Index of the next activity awaiting transformation. |
| `TSCK.ActivityStreamTransformationStateArchive#2` | `oldest_revision_sequence_after_transformed` | Layout | Oldest revision remaining after transformed activities. |
| `TSCK.ActivityStreamTransformationStateArchive#3` | `last_activity_coalesced_date` | Layout | Time of the most recently coalesced activity. |
| `TSCK.ActivityStreamTransformationStateArchive#4` | `action_type` | Layout | Current activity-stream transformation action category. |
| `TSCK.ActivityStreamTransformationStateArchive#5` | `transform_to_document_revision_sequence` | Layout | Document revision targeted by the transformation. |
| `TSCK.ActivityStreamTransformationStateArchive#6` | `transform_to_document_revision_identifier` | Layout | Packed identifier words for the target document revision. |
| `TSCK.ActivityStreamTransformationStateArchive#7` | `timestamp_of_last_activity_when_last_activity_coalescing` | Layout | Timestamp of the last activity considered during coalescing. |
| `TSCK.ActivityStreamTransformationStateArchive#8` | `preserving_revision_sequence_order` | Layout | Whether transformation preserves revision-sequence order. |

### `TSCK.CollaboratorCursorArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.CollaboratorCursorArchive#1` | `id_path` | Layout | UUID path identifying the collaborator cursor target. |
| `TSCK.CollaboratorCursorArchive#100` | `text_cursor_subselection` | Layout | Text-cursor selection detail carried by the cursor extension. |
| `TSCK.CollaboratorCursorArchive#200` | `table_cursor_subselection` | Layout | Table-cursor selection detail carried by the cursor extension. |
| `TSCK.CollaboratorCursorArchive#300` | `cde_cursor_subselection` | Layout | Chart/data-editor cursor selection detail carried by the cursor extension. |
| `TSCK.CollaboratorCursorArchive#301` | `chart_title_cursor_subselection` | Layout | Chart-title cursor selection detail carried by the cursor extension. |
| `TSCK.CollaboratorCursorArchive#400` | `gallery_item_cursor` | Layout | Gallery-item cursor detail carried by the cursor extension. |

### `TSCK.CommandActivityBehaviorArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.CommandActivityBehaviorArchive#1` | `selection_path_storages` | Layout | Selection-storage objects describing the affected content. |
| `TSCK.CommandActivityBehaviorArchive#2` | `action_type` | Layout | High-level collaboration action category. |
| `TSCK.CommandActivityBehaviorArchive#3` | `should_send_notification` | Layout | Whether the command activity should trigger a notification. |
| `TSCK.CommandActivityBehaviorArchive#4` | `additional_navigation_info` | Layout | Optional navigation payload for the activity target. |
| `TSCK.CommandActivityBehaviorArchive#5` | `action_sub_type` | Layout | Specific collaboration action subtype. |

### `TSCK.SetActivityAuthorShareParticipantIDCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.SetActivityAuthorShareParticipantIDCommandArchive#1` | `super` | Layout | Base command metadata inherited by this participant-ID change. |
| `TSCK.SetActivityAuthorShareParticipantIDCommandArchive#2` | `activity_author` | Layout | Activity-author object whose participant identifier changes. |
| `TSCK.SetActivityAuthorShareParticipantIDCommandArchive#3` | `share_participant_id` | Layout | New sharing-service participant identifier. |
| `TSCK.SetActivityAuthorShareParticipantIDCommandArchive#4` | `old_share_participant_id` | Layout | Previous sharing-service participant identifier. |

### `TSCK.SetAnnotationAuthorColorCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.SetAnnotationAuthorColorCommandArchive#1` | `super` | Layout | Base command metadata inherited by this author-color change. |
| `TSCK.SetAnnotationAuthorColorCommandArchive#2` | `annotation_author` | Layout | Annotation-author object whose color changes. |
| `TSCK.SetAnnotationAuthorColorCommandArchive#3` | `color` | Layout | New color assigned to the annotation author. |
| `TSCK.SetAnnotationAuthorColorCommandArchive#4` | `old_color` | Layout | Previous annotation-author color for reversal or transformation. |

### `TSCKSOS.RemoveAuthorIdentifiersCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCKSOS.RemoveAuthorIdentifiersCommandArchive#1` | `super` | Layout | Base command metadata for the author-removal request. |
| `TSCKSOS.RemoveAuthorIdentifiersCommandArchive#2` | `author_identifiers` | Layout | Author UUIDs requested for removal. |
| `TSCKSOS.RemoveAuthorIdentifiersCommandArchive#3` | `author_identifiers_undefined` | Layout | Whether the author-identifier list is explicitly undefined. |

### `TSCKSOS.ResetActivityStreamCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCKSOS.ResetActivityStreamCommandArchive#1` | `super` | Layout | Base command metadata for the activity-stream reset request. |

## Object placement, assets and other operations

The common argument at `TSCK.IdOperationArgs#1` is a UUID path.
Placement and rearrangement extend it with signed source and destination
indexes. See [shared commands](document-commands.md) for how commands
are grouped and associated with behavior.

### `TSCK.AddIdOperationArgs`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.AddIdOperationArgs#1` | `super` | Layout | Base identifier-operation target inherited by this insertion. |
| `TSCK.AddIdOperationArgs#2` | `index` | Layout | Destination index at which an identifier is inserted. |

### `TSCK.AssetUnmaterializedOnServerCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.AssetUnmaterializedOnServerCommandArchive#1` | `super` | Layout | Base command metadata for the server-materialization report. |
| `TSCK.AssetUnmaterializedOnServerCommandArchive#2` | `digest_list` | Layout | Opaque digests of assets not materialized on the server. |

### `TSCK.AssetUploadStatusCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.AssetUploadStatusCommandArchive#1` | `super` | Layout | Base command metadata for the asset-upload status update. |
| `TSCK.AssetUploadStatusCommandArchive#2` | `info_list` | Layout | Per-asset digest and upload-status updates. |

### `TSCK.AssetUploadStatusCommandArchive.AssetUploadStatusInfo`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.AssetUploadStatusCommandArchive.AssetUploadStatusInfo#1` | `digest` | Layout | Opaque digest identifying the asset. |
| `TSCK.AssetUploadStatusCommandArchive.AssetUploadStatusInfo#2` | `upload_status` | Layout | Current upload status for the asset. |

### `TSCK.BlockDiffsAtCurrentRevisionCommand`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.BlockDiffsAtCurrentRevisionCommand#1` | `super` | Layout | Base command metadata for the revision diff-blocking command. |

### `TSCK.CollaborationAppliedCommandDocumentRevisionMapping`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.CollaborationAppliedCommandDocumentRevisionMapping#1` | `command` | Layout | Command whose resulting document revision is mapped. |
| `TSCK.CollaborationAppliedCommandDocumentRevisionMapping#2` | `document_revision_identifier` | Layout | UUID of the document revision produced by the command. |
| `TSCK.CollaborationAppliedCommandDocumentRevisionMapping#3` | `document_revision_sequence` | Layout | Sequence number of the document revision produced by the command. |
| `TSCK.CollaborationAppliedCommandDocumentRevisionMapping#4` | `remaining_command_operations` | Layout | Operations still associated with the command after applying the mapping. |
| `TSCK.CollaborationAppliedCommandDocumentRevisionMapping#5` | `timestamp` | Layout | Time at which the command/revision mapping was recorded. |

### `TSCK.CommandAssetChunkArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.CommandAssetChunkArchive#1` | `super` | Layout | Base command metadata for the asset-chunk transfer. |
| `TSCK.CommandAssetChunkArchive#2` | `digest` | Layout | Opaque digest identifying the asset being transferred. |
| `TSCK.CommandAssetChunkArchive#3` | `asset_chunk` | Layout | Chunk payload of the transferred asset. |
| `TSCK.CommandAssetChunkArchive#4` | `asset_chunk_length` | Layout | Length of the asset chunk payload. |
| `TSCK.CommandAssetChunkArchive#5` | `resume_position` | Layout | Byte position from which transfer resumes. |
| `TSCK.CommandAssetChunkArchive#6` | `materialized_length` | Layout | Length of the asset materialized after applying the chunk. |

### `TSCK.ExecuteTestBetweenRollbackAndReapplyCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ExecuteTestBetweenRollbackAndReapplyCommandArchive#1` | `super` | Layout | Base command metadata for the rollback/reapply test command. |

### `TSCK.IdOperationArgs`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.IdOperationArgs#1` | `id_path` | Layout | UUID path identifying the item sequence being edited. |

### `TSCK.IdPlacementOperationArgs`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.IdPlacementOperationArgs#1` | `super` | Layout | Base identifier-operation target inherited by this placement. |
| `TSCK.IdPlacementOperationArgs#2` | `from_index` | Layout | Original index of the identifier being placed. |
| `TSCK.IdPlacementOperationArgs#3` | `to_index` | Layout | Destination index for the placed identifier. |

### `TSCK.RearrangeIdOperationArgs`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.RearrangeIdOperationArgs#1` | `super` | Layout | Base identifier-operation target inherited by this rearrangement. |
| `TSCK.RearrangeIdOperationArgs#2` | `from_index` | Layout | Original index of the identifier being moved. |
| `TSCK.RearrangeIdOperationArgs#3` | `to_index` | Layout | Destination index for the moved identifier. |

### `TSCK.RemoveIdOperationArgs`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.RemoveIdOperationArgs#1` | `super` | Layout | Base identifier-operation target inherited by this removal. |
| `TSCK.RemoveIdOperationArgs#2` | `index` | Layout | Index of the identifier to remove. |

### `TSCKSOS.FixCorruptedDataCommandArchive`

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCKSOS.FixCorruptedDataCommandArchive#1` | `super` | Layout | Base command metadata for the data-repair request. |
| `TSCKSOS.FixCorruptedDataCommandArchive#2` | `corrupted_digest_list` | Layout | Opaque digests identifying resources reported as corrupted. |
| `TSCKSOS.FixCorruptedDataCommandArchive#3` | `corrupted_digest_list_undefined` | Layout | Whether the corrupted-digest list is explicitly undefined. |
