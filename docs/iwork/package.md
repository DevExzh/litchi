# Packages and objects

The three apps share the same archive layer. A filename such as
`Index/Tables/Tile-42.iwa` locates a **component**. A component holds a
sequence of object archives. One object archive can describe several
messages. Each message body is a separate byte span.

## Outer container

| Path | Contents |
| --- | --- |
| `Index/Document.iwa` | Document root and other objects. Start with the archive whose object ID is 1. |
| `Index/Metadata.iwa` | Component and data directory, including `TSP.PackageMetadata`. |
| `Index/DocumentMetadata.iwa` | Collaboration and data history in `TSP.DocumentMetadata`. |
| `Index/DocumentStylesheet.iwa` | Shared styles and presets in native documents. |
| `Index/Tables/` | Per-table components such as tiles, lists and header buckets. The precise filenames vary. |
| `Index/ViewState.iwa` | Window and selection state when stored separately. |
| `Data/` | Materialized resources such as images and audio. |
| `Metadata/Properties.plist` | Package properties, document and version UUIDs and file format version. |
| `Metadata/DocumentIdentifier` | Document identifier paired with the properties file. |
| `Metadata/BuildVersionHistory.plist` | Build and template history. |

The ordinary single-file form is a ZIP. A directory package can have a
separate `Index.zip` beside `Metadata/` and the previews, or a loose
`Index/` directory. An older ZIP can itself wrap one `Index.zip`. Resolve
one index representation and reject ambiguous or recursive combinations.
Previews can be stale. Their pixels do not define the document model.

## IWA framing

All offsets below count bytes. A component is a concatenation of frames.

| Offset | Width | Value |
| --- | --- | --- |
| 0 | 1 | Frame marker `00` in the compressed form. |
| 1 | 3 | Unsigned little-endian compressed block length `N`. |
| 4 | `N` | Raw Snappy block, starting with the uncompressed length as an unsigned varint. |

Read exactly `N` bytes after the four-byte prefix. There is no intervening
checksum or Snappy stream identifier. Concatenate the decompressed blocks
before locating archives. A frame boundary can cut an archive. Bound the
advertised expansion before allocating.

The resulting stream repeats this structure until the member ends.

```text
unsigned varint H
H bytes of TSP.ArchiveInfo
for each ArchiveInfo.message_infos entry, in encoded order
    exactly MessageInfo.length bytes of message body
```

For example, the synthetic stream below contains one object with a
two-byte payload. The header length `08` counts the next eight bytes
through the length field. The body of type 15 is a `KN.NoteArchive`
with an empty embedded reference in this framing example.

```text
08  08 2a  12 04 08 0f 18 02  0a 00
    id=42  info  t=15  len=2  body
```

A populated note pointing to object 7 instead ends with
`18 04 0a 02 08 07`. The body length is now four while `H` stays eight.
An empty reference lacks its required identifier. Correct byte boundaries
alone do not make a semantically valid message.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.ArchiveInfo#1` | `identifier` | Native | Package-scoped object identity. A component can contain many distinct object IDs. |
| `TSP.ArchiveInfo#2` | `message_infos` | Native | Ordered message descriptors. Their lengths slice the bytes following the entire archive header. |
| `TSP.ArchiveInfo#3` | `should_merge` | Native | Merge indicator. A view-state archive with one base message and several differences can set this to true. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.MessageInfo#1` | `type` | Native | Numeric type in the app's archive registry. This selects a payload schema independently of the object ID. |
| `TSP.MessageInfo#2` | `version` | Native | Ordered message version vector, usually major, minor and patch. It can differ from the enclosing component version. |
| `TSP.MessageInfo#3` | `length` | Native | Body length in decompressed bytes. It excludes the enclosing header and other bodies. |
| `TSP.MessageInfo#4` | `field_infos` | Native | Rules and reference lists scoped to field paths. One entry can account for several references. |
| `TSP.MessageInfo#5` | `object_references` | Native | Packed object-ID edges declared by the message. Some embedded links, including stylesheet links, can be absent here. |
| `TSP.MessageInfo#6` | `data_references` | Native | Packed data IDs in the package resource namespace. |
| `TSP.MessageInfo#7` | `base_message_index` | Native | Zero-based index of the base message in this archive. Keep it with the diff descriptors. |
| `TSP.MessageInfo#8` | `diff_merge_version` | Native | Merge-version vector for a difference message. |
| `TSP.MessageInfo#9` | `diff_field_path` | Layout | Field path selecting the part of the base message affected by the difference. |
| `TSP.MessageInfo#10` | `fields_to_remove` | Native | Explicit removal paths. A field omitted from a difference need not have been removed. |
| `TSP.MessageInfo#11` | `diff_read_version` | Native | Read-version vector associated with the difference. |

### Type-zero payloads

In `test-data/iwork/numbers/basic.numbers`, object 905238 has four
message descriptors. The first has type 12026, `TN.UIStateArchive`.
The following three have type 0, version `[65535, 65535, 4294967295]`,
base message index 0 and removal path `[28]`. Each carries a fresh
value for repeated field 28, a sheet view-state dictionary. The three
payloads refer directly to the first message. They are not a chain
of three independent edits.

Decode each of these differences against the base schema **as a partial
message**. The required active sheet index can be absent. Remove the
specified field before reading the replacement occurrences, or the
repeated entries will appear to accumulate. Keep the read and merge
version vectors separate. The offline inspector displays these bodies
individually with their base type, without choosing a version to apply.
It leaves type zero untyped if the base is unavailable or a nested field
path could change the payload type.

## Protobuf layer

The field key is an unsigned base-128 varint. Its low three bits are the
wire type and its remaining bits are the field number. Each varint byte
contributes seven low-order bits first. Bit 7 indicates another byte.
Field zero is invalid. The following wire types cover the declarations
in this reference.

| Wire | Form | Examples |
| --- | --- | --- |
| 0 | Varint | Unsigned and two's-complement integers, zigzag `sint`, bool and enum |
| 1 | Eight bytes, little-endian | `double`, `fixed64`, `sfixed64` |
| 2 | Varint byte count followed by bytes | UTF-8 string, raw bytes, nested message, packed scalar sequence |
| 5 | Four bytes, little-endian | `float`, `fixed32`, `sfixed32` |

For a packed numeric array, read the byte extent, then decode back-to-back
elements using their scalar encodings without keys. Several packed chunks
or unpacked occurrences may contribute to the same repeated field. Keep
wire order, including duplicate occurrences and empty messages. Never
reinterpret an arbitrary length-delimited byte string as a submessage
solely because the bytes parse.

An embedded `super` is an ordinary nested message that carries the
base class's fields. Extensions occupy tags of the **receiving** message.
The declaring type may be in another schema file. The field index gives
the extension's fully qualified name alongside the receiving field number.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.FieldInfo#1` | `path` | Native | Path to the affected field. For a top-level table field the path can contain a single tag. |
| `TSP.FieldInfo#2` | `type` | Native | Reference or value class. Codes 1 and 3 mark an object reference and a message respectively. |
| `TSP.FieldInfo#3` | `unknown_field_rule` | Native | Handling of an unrecognized field. Code 0 preserves until modified. Respect stricter rules such as MustUnderstand. |
| `TSP.FieldInfo#4` | `object_references` | Native | Packed object IDs under this field path, including both filter sets in a hidden-state message. |
| `TSP.FieldInfo#5` | `data_references` | Layout | Data references attached to this field path. |
| `TSP.FieldInfo#6` | `known_field_rule` | Layout | Retention rule when the field is known but the stored value may be newer. |
| `TSP.FieldInfo#7` | `known_field_version` | Layout | Version vector paired with the known-field rule. |
| `TSP.FieldInfo#8` | `known_field_feature_identifier` | Layout | Feature identifier for the known-field version constraint. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.FieldPath#1` | `path` | Native | Sequence of numeric path components, packed in wire order. Read the path in its owning message. |

### A field with multiple references

In `test-data/iwork/numbers/basic.numbers`, table model 904538 has
a field-description entry at index 3. The path is `[70]`, the type is
3 (Message) and the rule is 0 (IgnoreAndPreserveUntilModified). The
two object IDs refer to nested fields of `hidden_states_owner`.

| Path from `TST.TableModelArchive` | Object | Meaning |
| --- | --- | --- |
| 70 → 2 → 2 → 8 | 904725 | Column filter set, type 6220 |
| 70 → 2 → 3 → 8 | 904701 | Row filter set, type 6220 |

The field description gives a common prefix. It does not give the
two full paths. Compare the archive header and typed payload links
to identify the two axes. Some lists have only an aggregate reference
list in `TSP.MessageInfo#5`.

```sh
python3 -m tools.iwork inspect test-data/iwork/numbers/basic.numbers --object 904538 --header --find 'field_infos#4[3]'
python3 -m tools.iwork links test-data/iwork/numbers/basic.numbers --object 904538 --find '.filter_set#8'
```

## Choose a root and follow references

| App | Document type | Distinguishing path |
| --- | --- | --- |
| Pages | 10000 | `TP.DocumentArchive#4` links the main text when present. |
| Numbers | 1 | `TN.DocumentArchive#1` gives sheet references. Type 2 is a sheet. |
| Keynote | 1 | `KN.DocumentArchive#2` links the show. Type 2 is the show. |

An unresolved type also has a place in the graph. In all three apps
an empty type 219 payload can occupy the first position in a saved
selection path. Later references identify more specific selections,
such as a sheet and its canvas in [Numbers](numbers.md#view-state-and-cell-selection).
This position is consistent with `TSK.DocumentSelectionArchive` when
its optional document link is absent. Many message types can serialize
to zero bytes. Preserve the type and its position without assigning an
unconfirmed schema name.

A detached component may lack this context. The same field number can
also have different meanings in the superclass and subclass. Dispatch
on the tuple of app, message type and full field path. Keep any unfamiliar
payload as opaque data.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.Reference#1` | `identifier` | Native | Resolve this ID against the object's archive header, possibly in another component. |
| `TSP.Reference#2` | `deprecated_type` | Layout | Older embedded type hint. The target's message descriptors give its persisted types. |
| `TSP.Reference#3` | `deprecated_is_external` | Layout | Older flag for an external reference. Component metadata can describe the cross-component edge. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.DataReference#1` | `identifier` | Native | Resolve this ID in the data directory under `TSP.PackageMetadata#4`. The same number can separately identify an object. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.SparseReferenceArray#1` | `count` | Native | Logical length including holes. A three-position series array can have only one reference. |
| `TSP.SparseReferenceArray#2` | `entries` | Native | Occupied positions. Each carries its own index. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.SparseReferenceArray.Entry#1` | `index` | Native | Zero-based position. Index 2 selects the third position, even in the first serialized entry. |
| `TSP.SparseReferenceArray.Entry#2` | `reference` | Native | Object occupying this position. A chart can link a series override here. |

In `test-data/iwork/keynote/pie-third-wedge-native.key`, chart
2652612 has three positions in `unity#10000.series_non_styles#19`.
The single entry has index 2 and references object 2652775, type
5029. Putting the entry at index 0 would apply the override to the
wrong wedge. Leave positions 0 and 1 empty.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.UUID#1` | `lower` | Native | Low 64 bits of the logical identifier, encoded as an unsigned varint. |
| `TSP.UUID#2` | `upper` | Native | High 64 bits of the logical identifier, encoded as an unsigned varint. |

UUID halves, archive object IDs, data IDs, table-local list keys and
storage-relative character offsets have distinct scopes. An equal integer
across two scopes establishes no relationship.

## Component directory

Type 11006 in `Index/Metadata.iwa` is `TSP.PackageMetadata`.
For an ordinary component, use its `locator` when set, otherwise
`preferred_locator`. For example, a logical `Tables/DataList` can have
a disambiguated locator such as `Tables/DataList-42-2`. Look up
`Index/Tables/DataList-42-2.iwa` in the package. Treat locators as
package names and never as instructions to read an external path.

Use the same name for sorting and searching. For example, in byte order
`Index/Tables/Tile-42.iwa` comes before `Index/Tables/Tile.iwa` because
`-` precedes `.`. In locator order, `Tables/Tile` comes first. A binary
search of sorted member names needs the full prefix and suffix.

Read both component lists. In
`test-data/iwork/pages/chart-grid-replaced-native.pages`, tag 3 has five
components. The document's tag 18 contains `08 81 01`, a reference to
component 129 with no object ID. Its target is **only in tag 11** of the
package metadata. The component has preferred locator `AnnotationAuthorStorage`
and read version `2,0,0`. The corresponding member
`Index/AnnotationAuthorStorage.iwa` contains object 129 of type 213.
The same kind of storage in `basic.pages` is in the ordinary component
list. An object ID need not equal the ID of its component.

```sh
python3 -m tools.iwork inspect test-data/iwork/pages/chart-grid-replaced-native.pages --type 11006 --find versioned
python3 -m tools.iwork list test-data/iwork/pages/chart-grid-replaced-native.pages --object 129
```

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.PackageMetadata#1` | `last_object_identifier` | Native | Object ID high-water mark. Deleting an object does not make its ID safe to reuse. |
| `TSP.PackageMetadata#2` | `revision` | Native | Revision object. Its identifier can also appear in the properties plist. |
| `TSP.PackageMetadata#3` | `components` | Native | Component directory with object and data edges across members. |
| `TSP.PackageMetadata#4` | `datas` | Native | Resource directory indexed by data ID. |
| `TSP.PackageMetadata#5` | `read_version` | Native | Package read-version vector. A Keynote show with a table can require a later read version than one without a table. |
| `TSP.PackageMetadata#6` | `write_version` | Native | Package write-version vector, independent of the read version. |
| `TSP.PackageMetadata#7` | `file_format_version` | Native | Format version. The sequence `14,4,1` corresponds to `14.4.1` in the plist. |
| `TSP.PackageMetadata#8` | `save_token` | Native | Package save token. Consecutive native saves can advance it independently of individual component tokens. |
| `TSP.PackageMetadata#9` | `preferred_package_type` | Native | Storage preference. A ZIP can omit it and inherit Default. A directory save can explicitly store Directory (1). Inspect the container itself for its current form. |
| `TSP.PackageMetadata#10` | `data_metadata_map` | Native | Object link to the data metadata map, type 11015. |
| `TSP.PackageMetadata#11` | `versioned_components` | Native | Version-qualified component records. A referenced component can occur exclusively in this list. |

The package version and feature requirements can change independently
of the overall file format. For example, a three-column Numbers table and
a 264-column table can have the same file format `14.4.1` and different
read and write vectors, `3,2,10` and `10,0,3` respectively. A writer
adding wide rows must also consider version metadata.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.DocumentRevision#1` | `sequence_64` | Layout | Wide sequence counter. Preserve its presence separately from the older field. |
| `TSP.DocumentRevision#2` | `identifier` | Native | Revision UUID string corresponding to `versionUUID` in the native properties plist. |
| `TSP.DocumentRevision#3` | `sequence_32` | Native | Older sequence counter. The default zero can be explicit even when a revision UUID is present. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.ComponentInfo#1` | `identifier` | Native | ID used to address the component in the package graph. |
| `TSP.ComponentInfo#2` | `preferred_locator` | Native | Logical locator, which can be shared by several components. |
| `TSP.ComponentInfo#3` | `locator` | Native | Physical locator when the logical locator needs disambiguation. |
| `TSP.ComponentInfo#4` | `document_read_version` | Native | Document read-version requirements associated with this component. |
| `TSP.ComponentInfo#5` | `document_write_version` | Native | Document write-version vector associated with this component. |
| `TSP.ComponentInfo#6` | `external_references` | Native | Cross-component edges, including weak links. |
| `TSP.ComponentInfo#7` | `data_references` | Native | Resource consumption grouped by data ID and referring object. |
| `TSP.ComponentInfo#10` | `is_stored_outside_object_archive` | Native | Marks storage outside the ordinary object archive. Component records can encode the default false explicitly. |
| `TSP.ComponentInfo#11` | `object_uuid_map_entries` | Native | Mapping from local object IDs to UUIDs, including stylesheet entries. |
| `TSP.ComponentInfo#12` | `save_token` | Native | Component save token. Unchanged components can retain an older token than their package. |
| `TSP.ComponentInfo#13` | `feature_infos` | Native | Named feature constraints with individual read and write versions. |
| `TSP.ComponentInfo#14` | `component_read_version` | Native | Component-specific read vector. The packed bytes `02 00 00` encode three entries including both trailing zeros. |
| `TSP.ComponentInfo#15` | `component_required_version` | Layout | Required component version. Retain separately from the document read version. |
| `TSP.ComponentInfo#16` | `compression_algorithm` | Layout | Component compression selector. An unfamiliar value needs its own framing rules. |
| `TSP.ComponentInfo#17` | `can_be_dropped` | Layout | Indicates that the component can be discarded under the format's compatibility rules. |
| `TSP.ComponentInfo#18` | `versioned_external_references` | Native | Versioned external edges. A document can refer here to a component listed in package tag 11. |
| `TSP.ComponentInfo#19` | `is_wasteful` | Layout | Storage-efficiency marker. Its effect on compaction is uncertain. |
| `TSP.ComponentInfo#20` | `ambiguous_object_identifiers` | Layout | IDs whose ownership is ambiguous. Avoid remapping by ID alone. |
| `TSP.ComponentInfo#21` | `required_package_identifier` | Native | Package requirement. `DocumentMetadata` (component 71) can carry 1 in all three apps. Its interpretation beyond this value is unresolved. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.ComponentExternalReference#1` | `component_identifier` | Native | ID of the other component, resolved through the component directory. |
| `TSP.ComponentExternalReference#2` | `object_identifier` | Native | Optional specific object in the destination component. |
| `TSP.ComponentExternalReference#3` | `is_weak` | Native | Weak edge indicator, used by UI-state links. Retain it independently of the target ID. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.ComponentDataReference#1` | `data_identifier` | Native | Resource ID in the package data directory. |
| `TSP.ComponentDataReference#2` | `object_reference_list` | Native | Per-object usage records for this resource within the component. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.ComponentDataReference.ObjectReference#1` | `object_identifier` | Native | Object in this component that consumes the resource. |
| `TSP.ComponentDataReference.ObjectReference#2` | `count` | Native | Occurrence count attributed to this object. Sharing and repeated uses are possible. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.ObjectUUIDMapEntry#1` | `identifier` | Native | Object ID in the local graph. |
| `TSP.ObjectUUIDMapEntry#2` | `uuid` | Native | UUID associated with the object. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.FeatureInfo#1` | `identifier` | Native | Feature name, scoped to the component. |
| `TSP.FeatureInfo#2` | `read_version` | Native | Read version for the named feature. For example, TSCEReduceCalcEngineMsgSize can carry the packed vector [3, 2, 10]. |
| `TSP.FeatureInfo#3` | `write_version` | Native | Write version for this feature. It can equal the read version. Keep the two vectors distinct. |

## Resource directory and history

A `TSP.DataReference` leads to a `TSP.DataInfo`. A materialized image
can have a human-readable preferred name, a different stored name and
a digest over the actual resource bytes. A built-in theme asset can
have no local resource member. The [media chapter](media.md) explains
how image, mask, poster and movie objects share these resources.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.DataInfo#1` | `identifier` | Native | Data ID, referenced through `TSP.DataReference#1` and component resource lists. |
| `TSP.DataInfo#2` | `digest` | Native | Content digest. Embedded native assets use the 20-byte SHA-1 of the uncompressed resource bytes. |
| `TSP.DataInfo#3` | `preferred_file_name` | Native | Preferred filename, which can differ from the actual member name. |
| `TSP.DataInfo#4` | `file_name` | Native | Stored filename relative to `Data/`. Treat a missing or empty name as a separate storage case. |
| `TSP.DataInfo#5` | `document_resource_locator` | Native | Resource locator used by built-in document resources such as theme images. |
| `TSP.DataInfo#6` | `source_bookmark_data` | Layout | Source bookmark bytes. Preserve them as opaque data. |
| `TSP.DataInfo#7` | `remote_url` | Layout | Remote resource URL. An offline decoder can report it without fetching it. |
| `TSP.DataInfo#8` | `can_download` | Layout | Download-availability flag. |
| `TSP.DataInfo#9` | `download_priority` | Layout | Priority for downloadable resources. |
| `TSP.DataInfo#10` | `attributes` | Native | Resource attributes with type-specific extensions. |
| `TSP.DataInfo#11` | `encryption_info` | Layout | Resource encryption information. |
| `TSP.DataInfo#12` | `last_mismatched_digest` | Layout | Stored digest associated with a mismatch. |
| `TSP.DataInfo#13` | `unmaterialized_ranges` | Layout | Ranges of resource bytes not yet materialized. |
| `TSP.DataInfo#14` | `remote_data_length` | Layout | Length of the remote resource. |
| `TSP.DataInfo#15` | `remote_data_has_package_storage` | Layout | Flag for package-backed remote storage. |
| `TSP.DataInfo#16` | `upload_status` | Layout | Upload state enumerated by `TSP.DataUploadStatus`. |
| `TSP.DataInfo#17` | `remote_data_mtime` | Layout | Remote modification time. The epoch is not established here. |
| `TSP.DataInfo#18` | `materialized_length` | Native | Materialized byte length. For an embedded resource this matches the uncompressed size of its ZIP member. |
| `TSP.DataInfo#99` | `pasteboard_external_file_path` | Layout | External pasteboard path. Treat it as metadata. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.DataAttributes#100` | `image_data_attributes` | Native | Image-specific extension carrying dimensions and color interpretation. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.DataMetadataMap#1` | `data_metadata_entries` | Native | Sparse set of data IDs with associated metadata. A data record can have no map entry. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.DataMetadataMap.DataMetadataMapEntry#1` | `data_identifier` | Native | Resource ID in the data directory. |
| `TSP.DataMetadataMap.DataMetadataMapEntry#2` | `data_metadata` | Native | Object reference to a type 11014 metadata payload. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.DataMetadata#1` | `fallback_color` | Native | Fallback color associated with the resource. |

Type 11011 in `Index/DocumentMetadata.iwa` stores additional document
history. It can carry digests and creation versions separately from the
current package resource table.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.DocumentMetadata#1` | `is_in_collaboration_mode` | Native | Collaboration mode flag. A false value can be explicitly present. |
| `TSP.DocumentMetadata#3` | `data_properties_v1` | Native | Versioned data history with per-resource properties. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.DataPropertiesV1#1` | `properties` | Native | Ordered history entries carrying resource digests. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.DataPropertiesEntryV1#1` | `digest` | Native | Resource digest in the history entry. |
| `TSP.DataPropertiesEntryV1#2` | `expects_matched_digest` | Native | Indicator that the digest is expected to match. |
| `TSP.DataPropertiesEntryV1#3` | `creation_time_interval_since_1970` | Native | Creation time as binary64 seconds from 1970-01-01. Values can include fractional seconds and use a different epoch from packed cell dates. |
| `TSP.DataPropertiesEntryV1#4` | `creation_version` | Native | Version vector associated with creation of the resource. |
| `TSP.DataPropertiesEntryV1#5` | `last_mismatched_digest` | Layout | Previous mismatched digest when retained. |

A change to a body can affect its protobuf length prefixes, its message
length, object and data edges, resource use counts and component directory.
Compressed sizes can change even for equally sized bodies. Rebuild framing
from the inside out. Keep untouched components intact and retain unknown
fields, field-level compatibility rules and version vectors.

## Identities across components

An object reference, a UUID and a resource ID have different lookup
rules. A persistent table identity can occur as either a pair of
64-bit integers or four 32-bit words. Decode the protobuf integers
before assembling the identity. For a four-word `TSP.CFUUIDArchive`
with all four words present, recover the `TSP.UUID` fields as follows.

```text
lower = uuid_w0 + (uuid_w1 << 32)
upper = uuid_w2 + (uuid_w3 << 32)
```

For example, in `chart-caption-native.numbers`, the calculation engine's
owner map uses words 3347362664, 2420866974, 2064053665 and 1783255681
in field order. They give `lower = 10397544484643844968` and
`upper = 7659024832365262241`. The same pair occurs in the header-name
manager's table entry. For this table, putting the lower half in
little-endian order followed by the upper half in little-endian order
gives the bytes of `68B384C7-9E7F-4B90-A1F5-067B81524A6A`, the
table ID in the model. Use unsigned integers with enough precision for
all 64 bits. A binary64 number cannot represent every possible value.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.CFUUIDArchive#1` | `uuid_bytes` | Layout | Optional byte-string representation. Do not fill absent word fields with zero to make a complete identity. |
| `TSP.CFUUIDArchive#2` | `uuid_w0` | Native | Low 32 bits of the lower half. |
| `TSP.CFUUIDArchive#3` | `uuid_w1` | Native | High 32 bits of the lower half. |
| `TSP.CFUUIDArchive#4` | `uuid_w2` | Native | Low 32 bits of the upper half. |
| `TSP.CFUUIDArchive#5` | `uuid_w3` | Native | High 32 bits of the upper half. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.UUIDPath#1` | `uuids` | Native | Sequence of identities leading to an object, for example an anchored attachment. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.UUIDCoordArchive#1` | `row_uid` | Native | Stable row identity of one cell. |
| `TSP.UUIDCoordArchive#2` | `column_uid` | Native | Stable column identity of the same cell. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.UUIDRectArchive#1` | `column_uids` | Native | Column identities of a rectangle. The axis order here is the reverse of the single-cell message. |
| `TSP.UUIDRectArchive#2` | `row_uids` | Native | Row identities of that rectangle. |

### Object containers

A type 11008 object can group references to other objects. For example,
in `chart-caption-native.numbers` object 61 has internal identifier 1
and refers to five objects of types 5027, 5023, 5025, 5027 and 5027.
Use the archive identifier to resolve a reference to this container.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.ObjectContainer#1` | `identifier` | Native | Identifier inside the container record. It can differ from the ID in the archive header. |
| `TSP.ObjectContainer#2` | `objects` | Native | Ordered object references. The targets can have different message types. |

## Options on declarations

The extension below belongs to the schema of a protobuf field descriptor.
In particular, a field whose value is text does not gain an extra tag
in the document to describe how it is indexed. The declaration can carry
a `TSP.FieldOptions` message whose `metadata_type` selects a Spotlight
category. The iWork declarations here define the option but do not assign
it to individual fields.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `google.protobuf.FieldOptions#51234` | `field_options` | Layout | Optional metadata classification attached to a field declaration. This number belongs to the protobuf descriptor schema. |
