use std::io;
use std::sync::{Arc, Barrier};

use litchi_iwa_archive::Limits;
use litchi_iwa_archive::package::Catalog;
use litchi_iwa_common::{decode_varint_from_bytes, encode_varint_into, wire::WireView};
use litchi_iwa_core::{Archive, ArchiveObject, RawMessage, SnappyStream};
use litchi_iwa_protos::Message as _;
use litchi_iwa_protos::{tp, tsa, tsp, tswp};
use litchi_pages::{
    Package, PackageError, Position, SectionSelector, TextPosition, TextSpan,
    section::text::Error as SectionTextError, section::text::LimitKind as SectionTextLimitKind,
};

const DOCUMENT_MEMBER: &str = "Index/Document.iwa";
const UNRELATED_MEMBER: &str = "Index/Unrelated.iwa";
const BODY_IDENTIFIER: u64 = 42;
const FIRST_SECTION_IDENTIFIER: u64 = 43;
const SECOND_SECTION_IDENTIFIER: u64 = 44;
const THIRD_SECTION_IDENTIFIER: u64 = 45;
const DRAWABLES_ZORDER_IDENTIFIER: u64 = 46;
const UNSELECTED_BODY_ALIAS_IDENTIFIER: u64 = 4_242;
const STORAGE_MESSAGE_TYPE: u32 = 2_001;
const UNRELATED_STORAGE_MESSAGE_TYPE: u32 = 2_002;
const SECTION_MESSAGE_TYPE: u32 = 10_011;
const PRIVATE_NATIVE_MARKER: &str = "private-pages-body-marker-2147483647";
const UNRELATED_STORAGE_MARKER: &[u8] = b"unrelated-type-2002-storage-sibling";

type TestResult<T> = Result<T, Box<dyn std::error::Error>>;

fn assert_send_sync<T: Send + Sync>(_: &T) {}
fn assert_type_send_sync<T: Send + Sync>() {}

fn exact_bytes(package: &Package) -> TestResult<Vec<u8>> {
    let mut bytes = Vec::new();
    package.write_to(&mut bytes)?;
    Ok(bytes)
}

fn fixture_path() -> std::path::PathBuf {
    std::path::PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork/pages/basic.pages")
}

fn reference(identifier: u64) -> tsp::Reference {
    tsp::Reference {
        identifier,
        ..tsp::Reference::default()
    }
}

fn object(identifier: u64, type_: u32, data: Vec<u8>) -> TestResult<ArchiveObject> {
    Ok(ArchiveObject::new(
        identifier,
        vec![RawMessage { type_, data }],
        Default::default(),
    )?)
}

fn component(objects: Vec<ArchiveObject>) -> TestResult<Vec<u8>> {
    Ok(SnappyStream::compress(
        &Archive { objects }.to_bytes(Default::default())?,
        Default::default(),
    )?)
}

fn component_with_unknown_header(
    objects: Vec<ArchiveObject>,
    target_identifier: u64,
) -> TestResult<Vec<u8>> {
    let bytes = Archive { objects }.to_bytes(Default::default())?;
    let parsed = Archive::parse(&bytes, Default::default())?;
    let object = parsed
        .object(target_identifier)
        .ok_or_else(|| io::Error::other("synthetic target object is missing"))?;
    let header_offset = usize::try_from(object.header_offset)?;
    let data_offset = usize::try_from(object.data_offset)?;
    let (header_length_u64, prefix_length) = decode_varint_from_bytes(
        bytes
            .get(header_offset..)
            .ok_or_else(|| io::Error::other("synthetic header offset is invalid"))?,
    )?;
    let header_length = usize::try_from(header_length_u64)?;
    let header_start = header_offset
        .checked_add(prefix_length)
        .ok_or_else(|| io::Error::other("synthetic header start overflow"))?;
    let header_end = header_start
        .checked_add(header_length)
        .ok_or_else(|| io::Error::other("synthetic header end overflow"))?;
    if header_end != data_offset {
        return Err(io::Error::other("synthetic object offsets disagree").into());
    }

    let mut header = bytes
        .get(header_start..header_end)
        .ok_or_else(|| io::Error::other("synthetic header range is invalid"))?
        .to_vec();
    litchi_iwa_common::wire::append_varint_field(&mut header, 99, 9_999)?;
    let mut with_unknown = Vec::with_capacity(bytes.len().saturating_add(8));
    with_unknown.extend_from_slice(&bytes[..header_offset]);
    encode_varint_into(&mut with_unknown, u64::try_from(header.len())?);
    with_unknown.extend_from_slice(&header);
    with_unknown.extend_from_slice(&bytes[data_offset..]);

    let reparsed = Archive::parse(&with_unknown, Default::default())?;
    assert_eq!(reparsed.to_bytes(Default::default())?, with_unknown);
    Ok(SnappyStream::compress(&with_unknown, Default::default())?)
}

fn section_message(name: &str, unknown: u64) -> TestResult<RawMessage> {
    let mut data = tp::SectionArchive {
        name: Some(name.to_owned()),
        ..tp::SectionArchive::default()
    }
    .encode_to_vec();
    litchi_iwa_common::wire::append_varint_field(&mut data, 99, unknown)?;
    Ok(RawMessage {
        type_: SECTION_MESSAGE_TYPE,
        data,
    })
}

fn synthetic_package() -> TestResult<Vec<u8>> {
    synthetic_package_with_text(["First😀\u{0004}Se", "cond東京\u{0004}Third"])
}

fn synthetic_package_with_text<const N: usize>(fragments: [&str; N]) -> TestResult<Vec<u8>> {
    let root = tp::DocumentArchive {
        super_: tsa::DocumentArchive::default(),
        body_storage: Some(reference(BODY_IDENTIFIER)),
        section: Some(reference(FIRST_SECTION_IDENTIFIER)),
        drawables_zorder: Some(reference(DRAWABLES_ZORDER_IDENTIFIER)),
        ..tp::DocumentArchive::default()
    };
    let text = fragments.into_iter().map(str::to_owned).collect::<Vec<_>>();
    let mut boundaries = vec![0_u32];
    let mut utf16_offset = 0usize;
    for character in text.iter().flat_map(|fragment| fragment.chars()) {
        utf16_offset = utf16_offset
            .checked_add(character.len_utf16())
            .ok_or_else(|| io::Error::other("synthetic UTF-16 length overflow"))?;
        if character == '\u{0004}' {
            boundaries.push(u32::try_from(utf16_offset)?);
        }
    }
    if boundaries.len() != 3 {
        return Err(io::Error::other("synthetic body requires exactly three sections").into());
    }
    let encoded_body = tswp::StorageArchive {
        text,
        table_section: Some(tswp::ObjectAttributeTable {
            entries: vec![
                tswp::object_attribute_table::ObjectAttribute {
                    character_index: 0,
                    object: Some(reference(FIRST_SECTION_IDENTIFIER)),
                },
                tswp::object_attribute_table::ObjectAttribute {
                    character_index: boundaries[1],
                    object: Some(reference(SECOND_SECTION_IDENTIFIER)),
                },
                tswp::object_attribute_table::ObjectAttribute {
                    character_index: boundaries[2],
                    object: Some(reference(THIRD_SECTION_IDENTIFIER)),
                },
            ],
        }),
        ..tswp::StorageArchive::default()
    }
    .encode_to_vec();
    // Interleave an unknown field between the two repeated text records so a
    // changed splice must preserve both the record ordering and raw unknown
    // bytes rather than normalize the complete message.
    let encoded_view = WireView::parse(&encoded_body, litchi_iwa_common::WireLimits::DEFAULT)?;
    let mut body_payload = Vec::with_capacity(encoded_body.len().saturating_add(8));
    let mut text_fields = 0usize;
    for field in encoded_view.fields() {
        body_payload.extend_from_slice(field.raw());
        if field.number() == 3 {
            text_fields += 1;
            if text_fields == 1 {
                litchi_iwa_common::wire::append_varint_field(&mut body_payload, 99, 123_456)?;
            }
        }
    }

    let body = ArchiveObject::new(
        BODY_IDENTIFIER,
        vec![
            RawMessage {
                type_: 777,
                data: b"before-body-message".to_vec(),
            },
            RawMessage {
                type_: STORAGE_MESSAGE_TYPE,
                data: body_payload,
            },
            RawMessage {
                type_: UNRELATED_STORAGE_MESSAGE_TYPE,
                data: UNRELATED_STORAGE_MARKER.to_vec(),
            },
            RawMessage {
                type_: 778,
                data: b"after-body-message".to_vec(),
            },
        ],
        Default::default(),
    )?;
    let first = ArchiveObject::new(
        FIRST_SECTION_IDENTIFIER,
        vec![section_message("First", 11)?],
        Default::default(),
    )?;
    let second = ArchiveObject::new(
        SECOND_SECTION_IDENTIFIER,
        vec![section_message("Middle", 22)?],
        Default::default(),
    )?;
    let third = ArchiveObject::new(
        THIRD_SECTION_IDENTIFIER,
        vec![section_message("Last", 33)?],
        Default::default(),
    )?;
    let mut zorder = object(
        DRAWABLES_ZORDER_IDENTIFIER,
        10_015,
        tp::DrawablesZOrderArchive {
            drawables: vec![reference(BODY_IDENTIFIER)],
        }
        .encode_to_vec(),
    )?;
    zorder.archive_info.message_infos[0].object_references = vec![BODY_IDENTIFIER];
    let document = component_with_unknown_header(
        vec![
            object(1, 10_000, root.encode_to_vec())?,
            body,
            first,
            second,
            third,
            zorder,
        ],
        BODY_IDENTIFIER,
    )?;
    let unrelated = component(vec![object(
        99,
        777,
        PRIVATE_NATIVE_MARKER.as_bytes().to_vec(),
    )?])?;
    Ok(litchi_iwa_archive::package::to_bytes(
        [
            ("Data/sentinel.bin", b"unrelated ZIP sentinel".as_slice()),
            (DOCUMENT_MEMBER, document.as_slice()),
            (UNRELATED_MEMBER, unrelated.as_slice()),
        ],
        Limits::default(),
    )?)
}

fn rootless_fallback_package(fragments: &[&str]) -> TestResult<Vec<u8>> {
    let root = tp::DocumentArchive::default();
    let storage = tswp::StorageArchive {
        text: fragments.iter().map(|text| (*text).to_owned()).collect(),
        ..tswp::StorageArchive::default()
    };
    let document = component(vec![
        object(1, 10_000, root.encode_to_vec())?,
        object(
            BODY_IDENTIFIER,
            STORAGE_MESSAGE_TYPE,
            storage.encode_to_vec(),
        )?,
    ])?;
    Ok(litchi_iwa_archive::package::to_bytes(
        [(DOCUMENT_MEMBER, document.as_slice())],
        Limits::default(),
    )?)
}

fn legacy_package_bytes(flat: &[u8]) -> TestResult<Vec<u8>> {
    let catalog = Catalog::from_bytes(flat, Default::default())?;
    let inner_entries = catalog
        .iter()
        .filter(|entry| {
            std::path::Path::new(entry.name())
                .extension()
                .is_some_and(|extension| extension.eq_ignore_ascii_case("iwa"))
        })
        .map(|entry| (entry.name(), entry.data()))
        .collect::<Vec<_>>();
    let inner = litchi_iwa_archive::package::to_bytes(inner_entries, Limits::default())?;
    Ok(litchi_iwa_archive::package::to_bytes(
        [
            ("legacy.pages/Index.zip", inner.as_slice()),
            (
                "legacy.pages/Data/sentinel.bin",
                b"legacy outer sentinel".as_slice(),
            ),
        ],
        Limits::default(),
    )?)
}

fn package_with_hidden_bookmark_reference() -> TestResult<Vec<u8>> {
    let bytes = synthetic_package()?;
    let stream = document_stream(&bytes)?;
    let mut archive = Archive::parse(&stream, Default::default())?;
    let body = archive
        .object_mut(BODY_IDENTIFIER)
        .ok_or_else(|| io::Error::other("missing synthetic body"))?;
    let message_index = body
        .messages
        .iter()
        .position(|message| message.type_ == STORAGE_MESSAGE_TYPE)
        .ok_or_else(|| io::Error::other("missing synthetic body message"))?;
    let mut storage =
        tswp::StorageArchive::decode_from_slice(body.messages[message_index].data.as_slice())?;
    storage.table_bookmark = Some(tswp::ObjectAttributeTable {
        entries: vec![
            tswp::object_attribute_table::ObjectAttribute {
                character_index: 0,
                object: None,
            },
            tswp::object_attribute_table::ObjectAttribute {
                character_index: 2,
                object: Some(reference(90)),
            },
        ],
    });
    body.replace_message(
        message_index,
        RawMessage {
            type_: STORAGE_MESSAGE_TYPE,
            data: storage.encode_to_vec(),
        },
        Default::default(),
    )?;
    let compressed =
        SnappyStream::compress(&archive.to_bytes(Default::default())?, Default::default())?;
    let catalog = Catalog::from_bytes(&bytes, Default::default())?;
    Ok(catalog.reassemble_to_bytes(
        &[litchi_iwa_archive::package::EntryEdit::new(
            DOCUMENT_MEMBER,
            &compressed,
        )],
        Limits::default(),
    )?)
}

fn package_with_duplicate_known_table() -> TestResult<Vec<u8>> {
    let bytes = synthetic_package()?;
    let stream = document_stream(&bytes)?;
    let mut archive = Archive::parse(&stream, Default::default())?;
    let body = archive
        .object_mut(BODY_IDENTIFIER)
        .ok_or_else(|| io::Error::other("missing synthetic body"))?;
    let message_index = body
        .messages
        .iter()
        .position(|message| message.type_ == STORAGE_MESSAGE_TYPE)
        .ok_or_else(|| io::Error::other("missing synthetic body message"))?;
    let mut payload = body.messages[message_index].data.clone();
    litchi_iwa_common::wire::append_length_delimited_field(
        &mut payload,
        11,
        &[],
        litchi_iwa_common::WireLimits::DEFAULT,
    )?;
    litchi_iwa_common::wire::append_length_delimited_field(
        &mut payload,
        11,
        &[],
        litchi_iwa_common::WireLimits::DEFAULT,
    )?;
    body.replace_message(
        message_index,
        RawMessage {
            type_: STORAGE_MESSAGE_TYPE,
            data: payload,
        },
        Default::default(),
    )?;
    let compressed =
        SnappyStream::compress(&archive.to_bytes(Default::default())?, Default::default())?;
    let catalog = Catalog::from_bytes(&bytes, Default::default())?;
    Ok(catalog.reassemble_to_bytes(
        &[litchi_iwa_archive::package::EntryEdit::new(
            DOCUMENT_MEMBER,
            &compressed,
        )],
        Limits::default(),
    )?)
}

fn package_with_wrong_known_table_wire() -> TestResult<Vec<u8>> {
    let bytes = synthetic_package()?;
    let stream = document_stream(&bytes)?;
    let mut archive = Archive::parse(&stream, Default::default())?;
    let body = archive
        .object_mut(BODY_IDENTIFIER)
        .ok_or_else(|| io::Error::other("missing synthetic body"))?;
    let message_index = body
        .messages
        .iter()
        .position(|message| message.type_ == STORAGE_MESSAGE_TYPE)
        .ok_or_else(|| io::Error::other("missing synthetic body message"))?;
    let mut payload = body.messages[message_index].data.clone();
    // TSWP.StorageArchive.table_section is field 17 and must be a
    // length-delimited message. A scalar with the same known field number
    // must be rejected before the lazy text projection can publish.
    litchi_iwa_common::wire::append_varint_field(&mut payload, 17, 1)?;
    body.replace_message(
        message_index,
        RawMessage {
            type_: STORAGE_MESSAGE_TYPE,
            data: payload,
        },
        Default::default(),
    )?;
    let compressed =
        SnappyStream::compress(&archive.to_bytes(Default::default())?, Default::default())?;
    let catalog = Catalog::from_bytes(&bytes, Default::default())?;
    Ok(catalog.reassemble_to_bytes(
        &[litchi_iwa_archive::package::EntryEdit::new(
            DOCUMENT_MEMBER,
            &compressed,
        )],
        Limits::default(),
    )?)
}

fn opaque_unknown_scalar() -> Vec<u8> {
    let mut bytes = Vec::new();
    // Unknown scalar value 1 encoded with three bytes instead of its
    // canonical one-byte representation.
    encode_varint_into(&mut bytes, 98_u64 << 3);
    bytes.extend_from_slice(&[0x81, 0x80, 0x00]);
    bytes
}

fn opaque_unknown_group() -> Vec<u8> {
    let mut bytes = Vec::new();
    // A balanced unknown group containing another overlong unknown scalar.
    encode_varint_into(&mut bytes, (97_u64 << 3) | 3);
    encode_varint_into(&mut bytes, 96_u64 << 3);
    bytes.extend_from_slice(&[0x81, 0x00]);
    encode_varint_into(&mut bytes, (97_u64 << 3) | 4);
    bytes
}

fn opaque_unknown_wire() -> Vec<u8> {
    [opaque_unknown_scalar(), opaque_unknown_group()].concat()
}

fn package_with_opaque_body_unknowns() -> TestResult<Vec<u8>> {
    let bytes = synthetic_package()?;
    let stream = document_stream(&bytes)?;
    let mut archive = Archive::parse(&stream, Default::default())?;
    let body = archive
        .object_mut(BODY_IDENTIFIER)
        .ok_or_else(|| io::Error::other("missing synthetic body"))?;
    let message_index = body
        .messages
        .iter()
        .position(|message| message.type_ == STORAGE_MESSAGE_TYPE)
        .ok_or_else(|| io::Error::other("missing synthetic body message"))?;
    let mut payload = body.messages[message_index].data.clone();
    payload.extend_from_slice(&opaque_unknown_wire());
    body.replace_message(
        message_index,
        RawMessage {
            type_: STORAGE_MESSAGE_TYPE,
            data: payload,
        },
        Default::default(),
    )?;
    let compressed =
        SnappyStream::compress(&archive.to_bytes(Default::default())?, Default::default())?;
    let catalog = Catalog::from_bytes(&bytes, Default::default())?;
    Ok(catalog.reassemble_to_bytes(
        &[litchi_iwa_archive::package::EntryEdit::new(
            DOCUMENT_MEMBER,
            &compressed,
        )],
        Limits::default(),
    )?)
}

fn package_with_unselected_body_alias() -> TestResult<Vec<u8>> {
    let bytes = synthetic_package()?;
    let stream = document_stream(&bytes)?;
    let source_archive = Archive::parse(&stream, Default::default())?;
    let mut unrelated_archive = Archive::parse(
        &{
            let catalog = Catalog::from_bytes(&bytes, Default::default())?;
            let entry = catalog
                .iter()
                .find(|entry| entry.name() == UNRELATED_MEMBER)
                .ok_or_else(|| io::Error::other("missing unrelated component"))?;
            SnappyStream::decompress(entry.data(), Default::default())?.into_bytes()
        },
        Default::default(),
    )?;
    let mut alias = source_archive
        .object(BODY_IDENTIFIER)
        .cloned()
        .ok_or_else(|| io::Error::other("missing source body for alias"))?;
    alias.archive_info.identifier = Some(UNSELECTED_BODY_ALIAS_IDENTIFIER);
    unrelated_archive.append_objects(vec![alias], Default::default())?;
    let compressed = SnappyStream::compress(
        &unrelated_archive.to_bytes(Default::default())?,
        Default::default(),
    )?;
    let catalog = Catalog::from_bytes(&bytes, Default::default())?;
    Ok(catalog.reassemble_to_bytes(
        &[litchi_iwa_archive::package::EntryEdit::new(
            UNRELATED_MEMBER,
            &compressed,
        )],
        Limits::default(),
    )?)
}

fn member_message_payload(
    package: &[u8],
    member: &str,
    identifier: u64,
    type_: u32,
) -> TestResult<Vec<u8>> {
    let catalog = Catalog::from_bytes(package, Default::default())?;
    let entry = catalog
        .iter()
        .find(|entry| entry.name() == member)
        .ok_or_else(|| io::Error::other("missing requested component"))?;
    let stream = SnappyStream::decompress(entry.data(), Default::default())?.into_bytes();
    let archive = Archive::parse(&stream, Default::default())?;
    let object = archive
        .object(identifier)
        .ok_or_else(|| io::Error::other("missing requested object"))?;
    let message = object
        .messages
        .iter()
        .find(|message| message.type_ == type_)
        .ok_or_else(|| io::Error::other("missing requested message"))?;
    Ok(message.data.clone())
}

fn document_stream(package: &[u8]) -> TestResult<Vec<u8>> {
    let catalog = Catalog::from_bytes(package, Default::default())?;
    let entry = catalog
        .iter()
        .find(|entry| entry.name() == DOCUMENT_MEMBER)
        .ok_or_else(|| io::Error::other("missing synthetic Pages document member"))?;
    Ok(SnappyStream::decompress(entry.data(), Default::default())?.into_bytes())
}

fn message_payload(package: &[u8], identifier: u64, type_: u32) -> TestResult<Vec<u8>> {
    let stream = document_stream(package)?;
    let archive = Archive::parse(&stream, Default::default())?;
    let object = archive
        .object(identifier)
        .ok_or_else(|| io::Error::other("missing synthetic Pages object"))?;
    let message = object
        .messages
        .iter()
        .find(|message| message.type_ == type_)
        .ok_or_else(|| io::Error::other("missing synthetic Pages message"))?;
    Ok(message.data.clone())
}

fn object_header(package: &[u8], identifier: u64) -> TestResult<Vec<u8>> {
    let stream = document_stream(package)?;
    let archive = Archive::parse(&stream, Default::default())?;
    let object = archive
        .object(identifier)
        .ok_or_else(|| io::Error::other("missing synthetic Pages object"))?;
    let header_offset = usize::try_from(object.header_offset)?;
    let data_offset = usize::try_from(object.data_offset)?;
    let (header_length, prefix_length) = decode_varint_from_bytes(&stream[header_offset..])?;
    let start = header_offset + prefix_length;
    let end = start + usize::try_from(header_length)?;
    assert_eq!(end, data_offset);
    Ok(stream[start..end].to_vec())
}

fn normalize_message_length(header: &[u8], target_index: usize) -> TestResult<Vec<u8>> {
    let view = WireView::parse(header, litchi_iwa_common::WireLimits::DEFAULT)?;
    let mut output = Vec::with_capacity(header.len());
    let mut message_index = 0usize;
    for field in view.fields() {
        if field.number() != 2 || field.wire_type() != 2 {
            output.extend_from_slice(field.raw());
            continue;
        }
        if message_index != target_index {
            output.extend_from_slice(field.raw());
            message_index += 1;
            continue;
        }
        output.extend_from_slice(field.key());
        output.extend_from_slice(b"<message-info>");
        let message = WireView::parse(field.payload(), litchi_iwa_common::WireLimits::DEFAULT)?;
        let effective_length = message
            .fields()
            .enumerate()
            .filter_map(|(index, nested)| {
                (nested.number() == 3 && nested.wire_type() == 0).then_some(index)
            })
            .last()
            .ok_or_else(|| io::Error::other("synthetic MessageInfo has no length"))?;
        for (index, nested) in message.fields().enumerate() {
            if index == effective_length {
                output.extend_from_slice(nested.key());
                output.extend_from_slice(b"<payload-length>");
            } else {
                output.extend_from_slice(nested.raw());
            }
        }
        output.extend_from_slice(b"</message-info>");
        message_index += 1;
    }
    Ok(output)
}

fn body_fields_except_text_and_sections(payload: &[u8]) -> TestResult<Vec<Vec<u8>>> {
    Ok(
        WireView::parse(payload, litchi_iwa_common::WireLimits::DEFAULT)?
            .fields()
            .filter(|field| !matches!(field.number(), 3 | 17))
            .map(|field| field.raw().to_vec())
            .collect(),
    )
}

fn text_field_raw(payload: &[u8]) -> TestResult<Vec<Vec<u8>>> {
    Ok(
        WireView::parse(payload, litchi_iwa_common::WireLimits::DEFAULT)?
            .fields()
            .filter(|field| field.number() == 3)
            .map(|field| field.raw().to_vec())
            .collect(),
    )
}

fn field_numbers(payload: &[u8]) -> TestResult<Vec<u32>> {
    Ok(
        WireView::parse(payload, litchi_iwa_common::WireLimits::DEFAULT)?
            .fields()
            .map(litchi_iwa_common::wire::WireFieldView::number)
            .collect(),
    )
}

fn section_snapshot(package: &Package) -> TestResult<Vec<(Option<String>, String)>> {
    package
        .sections()
        .iter()
        .enumerate()
        .map(|(index, section)| {
            Ok((
                section.name().map(str::to_owned),
                package
                    .section_text(SectionSelector::index(index))?
                    .to_owned(),
            ))
        })
        .collect()
}

fn assert_untouched_zip_members(before: &[u8], after: &[u8]) -> TestResult<()> {
    let before_catalog = Catalog::from_bytes(before, Default::default())?;
    let after_catalog = Catalog::from_bytes(after, Default::default())?;
    let before_entries = before_catalog.iter().collect::<Vec<_>>();
    let after_entries = after_catalog.iter().collect::<Vec<_>>();
    assert_eq!(before_entries.len(), after_entries.len());
    let mut changed = 0usize;
    for (before_entry, after_entry) in before_entries.into_iter().zip(after_entries) {
        assert_eq!(before_entry.name(), after_entry.name());
        assert_eq!(before_entry.raw_name(), after_entry.raw_name());
        if before_entry.data() == after_entry.data() {
            assert_eq!(before_entry.metadata(), after_entry.metadata());
            assert_eq!(
                before_entry.raw_record().local_record(),
                after_entry.raw_record().local_record()
            );
            let mut before_central = before_entry
                .raw_record()
                .central_directory_record()
                .to_vec();
            let mut after_central = after_entry.raw_record().central_directory_record().to_vec();
            before_central[42..46].fill(0);
            after_central[42..46].fill(0);
            assert_eq!(before_central, after_central);
        } else {
            changed += 1;
            assert_eq!(before_entry.name(), DOCUMENT_MEMBER);
        }
    }
    assert_eq!(changed, 1);
    Ok(())
}

#[test]
fn selector_first_astral_edit_shifts_only_following_boundaries() -> TestResult<()> {
    let bytes = synthetic_package()?;
    let package = Package::from_bytes(&bytes)?;
    assert_eq!(
        package.section_text(SectionSelector::name("First"))?,
        "First😀"
    );
    assert_eq!(
        package.section_text(SectionSelector::index(1))?,
        "Second東京"
    );
    assert_eq!(
        package.section_text(SectionSelector::name("Last"))?,
        "Third"
    );
    assert!(matches!(
        package.edit_body_text(),
        Err(SectionTextError::Refused(
            litchi_pages::section::text::Refusal::BodySectionCount { actual: 3 }
        ))
    ));

    let span = TextSpan::from_utf16_indexes(1, 1)?;
    let mut edit = package.edit_section_text(SectionSelector::name("Middle"))?;
    assert_eq!(edit.position(), Position::new(1));
    assert_eq!(edit.text(), "Second東京");
    edit.insert(TextPosition::from_utf16_code_units(1), "😀")?;
    assert_eq!(edit.span(), Some(span));
    let commit = edit.commit()?;
    assert!(commit.diagnostics().changed());
    assert_eq!(commit.diagnostics().touched_components(), 1);
    assert!(commit.diagnostics().full_reparse_performed());
    assert_eq!(commit.patch().span(), span);
    assert_eq!(commit.patch().before(), "Second東京");
    assert_eq!(commit.patch().after(), "S😀econd東京");
    assert_eq!(
        section_snapshot(commit.package())?,
        vec![
            (Some("First".to_owned()), "First😀".to_owned()),
            (Some("Middle".to_owned()), "S😀econd東京".to_owned()),
            (Some("Last".to_owned()), "Third".to_owned()),
        ]
    );

    let body = tswp::StorageArchive::decode_from_slice(
        message_payload(
            &exact_bytes(commit.package())?,
            BODY_IDENTIFIER,
            STORAGE_MESSAGE_TYPE,
        )?
        .as_slice(),
    )?;
    let indexes = body
        .table_section
        .ok_or_else(|| io::Error::other("missing section table"))?
        .entries
        .into_iter()
        .map(|entry| entry.character_index)
        .collect::<Vec<_>>();
    assert_eq!(indexes, [0, 8, 19]);
    Ok(())
}

#[test]
fn no_op_shares_exact_and_legacy_sources() -> TestResult<()> {
    let bytes = synthetic_package()?;
    let package = Package::from_bytes(&bytes)?;
    let mut edit = package.edit_section_text(SectionSelector::index(0))?;
    edit.set("First😀")?;
    let noop = edit.commit()?;
    assert!(noop.patch().is_noop());
    assert!(!noop.diagnostics().changed());
    assert_eq!(noop.diagnostics().touched_components(), 0);
    assert!(!noop.diagnostics().full_reparse_performed());
    assert_eq!(exact_bytes(noop.package())?, bytes);
    assert_eq!(
        exact_bytes(package.apply_section_text(noop.patch())?.package())?,
        bytes
    );

    let legacy = legacy_package_bytes(&bytes)?;
    let legacy_package = Package::from_bytes(&legacy)?;
    let mut legacy_noop_edit = legacy_package.edit_section_text(SectionSelector::index(2))?;
    legacy_noop_edit.set("Third")?;
    let legacy_noop_commit = legacy_noop_edit.commit()?;
    assert!(legacy_noop_commit.patch().is_noop());
    assert_eq!(exact_bytes(legacy_noop_commit.package())?, legacy);

    let mut changed = legacy_package.edit_section_text(SectionSelector::index(2))?;
    changed.set("Changed")?;
    assert!(matches!(
        changed.commit(),
        Err(SectionTextError::Refused(
            litchi_pages::section::text::Refusal::UnsupportedSource
        ))
    ));
    Ok(())
}

#[test]
fn single_section_body_convenience_resolves_without_native_identity() -> TestResult<()> {
    let package = Package::open(fixture_path())?;
    assert_eq!(package.sections().len(), 1);
    let original = package.section_text(SectionSelector::index(0))?;
    let mut edit = package.edit_body_text()?;
    assert_eq!(edit.position(), Position::new(0));
    assert_eq!(edit.text(), original);
    edit.set(original)?;
    let commit = edit.commit()?;
    assert!(commit.patch().is_noop());
    assert_eq!(exact_bytes(commit.package())?, exact_bytes(&package)?);
    Ok(())
}

#[test]
fn rootless_fallback_and_empty_body_semantics_remain_fail_closed() -> TestResult<()> {
    let bytes = rootless_fallback_package(&["Fallback", "", "body"])?;
    let package = Package::from_bytes(&bytes)?;
    assert_eq!(package.sections().len(), 1);
    assert_eq!(
        package.section_text(SectionSelector::index(0))?,
        "Fallback\n\nbody"
    );

    let original = package.section_text(SectionSelector::index(0))?.to_owned();
    let mut no_op = package.edit_body_text()?;
    no_op.set(&original)?;
    let no_op_commit = no_op.commit()?;
    assert!(no_op_commit.patch().is_noop());
    assert_eq!(exact_bytes(no_op_commit.package())?, bytes);

    let mut changed = package.edit_body_text()?;
    changed.set("replacement")?;
    assert!(matches!(
        changed.commit(),
        Err(SectionTextError::Refused(
            litchi_pages::section::text::Refusal::UnsupportedSource
        ))
    ));
    assert_eq!(exact_bytes(&package)?, bytes);

    let empty_bytes = rootless_fallback_package(&[""])?;
    let empty = Package::from_bytes(&empty_bytes)?;
    assert!(empty.sections().is_empty());
    assert_eq!(empty.text()?, "");
    assert!(matches!(
        empty.edit_body_text(),
        Err(SectionTextError::Refused(
            litchi_pages::section::text::Refusal::BodySectionCount { actual: 0 }
        ))
    ));
    assert!(matches!(
        empty.section_text(SectionSelector::index(0)),
        Err(SectionTextError::Refused(litchi_pages::section::text::Refusal::PositionNotFound { position }))
            if position == Position::new(0)
    ));
    Ok(())
}

#[test]
fn changed_text_preserves_unknown_data_headers_and_zip_and_is_reversible() -> TestResult<()> {
    let bytes = synthetic_package()?;
    let package = Package::from_bytes(&bytes)?;
    let source_snapshot = section_snapshot(&package)?;
    let source_body = message_payload(&bytes, BODY_IDENTIFIER, STORAGE_MESSAGE_TYPE)?;
    let source_unrelated_storage =
        message_payload(&bytes, BODY_IDENTIFIER, UNRELATED_STORAGE_MESSAGE_TYPE)?;
    let source_before_message = message_payload(&bytes, BODY_IDENTIFIER, 777)?;
    let source_after_message = message_payload(&bytes, BODY_IDENTIFIER, 778)?;
    let source_header = object_header(&bytes, BODY_IDENTIFIER)?;
    let source_first_section =
        message_payload(&bytes, FIRST_SECTION_IDENTIFIER, SECTION_MESSAGE_TYPE)?;
    let source_text_fields = text_field_raw(&source_body)?;

    let mut edit = package.edit_section_text(SectionSelector::index(1))?;
    edit.replace(TextSpan::from_utf16_indexes(0, 1)?, "astral😀replacement")?;
    let edit_debug = format!("{edit:?}");
    assert!(!edit_debug.contains("Second"));
    assert!(!edit_debug.contains("replacement"));
    assert!(!edit_debug.contains("Index/"));
    let commit = edit.commit()?;
    let target = exact_bytes(commit.package())?;
    let target_body = message_payload(&target, BODY_IDENTIFIER, STORAGE_MESSAGE_TYPE)?;
    let target_header = object_header(&target, BODY_IDENTIFIER)?;
    assert_eq!(
        body_fields_except_text_and_sections(&target_body)?,
        body_fields_except_text_and_sections(&source_body)?
    );
    assert_eq!(field_numbers(&target_body)?, field_numbers(&source_body)?);
    assert!(
        WireView::parse(&target_body, litchi_iwa_common::WireLimits::DEFAULT)?
            .fields()
            .any(|field| field.number() == 99)
    );
    assert_eq!(
        normalize_message_length(&target_header, 1)?,
        normalize_message_length(&source_header, 1)?
    );
    assert!(
        WireView::parse(&target_header, litchi_iwa_common::WireLimits::DEFAULT)?
            .fields()
            .any(|field| field.number() == 99)
    );
    assert_eq!(
        message_payload(&target, FIRST_SECTION_IDENTIFIER, SECTION_MESSAGE_TYPE)?,
        source_first_section
    );
    assert_eq!(
        message_payload(&target, BODY_IDENTIFIER, 777)?,
        source_before_message
    );
    assert_eq!(
        message_payload(&target, BODY_IDENTIFIER, 778)?,
        source_after_message
    );
    assert_eq!(
        message_payload(&target, BODY_IDENTIFIER, UNRELATED_STORAGE_MESSAGE_TYPE)?,
        source_unrelated_storage
    );
    let target_text_fields = text_field_raw(&target_body)?;
    assert_eq!(target_text_fields.len(), source_text_fields.len());
    assert_eq!(target_text_fields[1], source_text_fields[1]);
    assert_untouched_zip_members(&bytes, &target)?;

    let applied = package.apply_section_text(commit.patch())?;
    assert_eq!(exact_bytes(applied.package())?, target);
    let inverse = commit.patch().inverse();
    assert_eq!(inverse.before(), commit.patch().after());
    assert_eq!(inverse.after(), commit.patch().before());
    let restored = commit.package().apply_section_text(&inverse)?;
    assert_eq!(exact_bytes(restored.package())?, bytes);
    assert_eq!(section_snapshot(restored.package())?, source_snapshot);

    let equivalent_bytes = Catalog::from_bytes(&bytes, Default::default())?.reassemble_to_bytes(
        &[litchi_iwa_archive::package::EntryEdit::new(
            "Data/sentinel.bin",
            b"different unrelated ZIP sentinel",
        )],
        Limits::default(),
    )?;
    let equivalent = Package::from_bytes(&equivalent_bytes)?;
    assert_eq!(section_snapshot(&equivalent)?, source_snapshot);
    assert!(matches!(
        equivalent.apply_section_text(commit.patch()),
        Err(SectionTextError::PatchConflict)
    ));

    let unrelated = Package::from_bytes(&synthetic_package()?)?;
    let mut unrelated_edit = unrelated.edit_section_text(SectionSelector::index(0))?;
    unrelated_edit.insert(TextPosition::ZERO, "different")?;
    let unrelated_commit = unrelated_edit.commit()?;
    assert!(matches!(
        unrelated_commit
            .package()
            .apply_section_text(commit.patch()),
        Err(SectionTextError::PatchConflict)
    ));

    let debug = format!("{:?}", commit.patch());
    assert!(!debug.contains(PRIVATE_NATIVE_MARKER));
    assert!(!debug.contains("Index/"));
    assert!(!debug.contains("Second"));
    assert!(!debug.contains("replacement"));
    let commit_debug = format!("{commit:?}");
    assert!(!commit_debug.contains("Second"));
    assert!(!commit_debug.contains("replacement"));
    assert!(!commit_debug.contains("Index/"));
    assert_send_sync(&package);
    assert_send_sync(&commit);
    assert_send_sync(commit.patch());
    assert_send_sync(commit.diagnostics());
    assert_type_send_sync::<SectionTextError>();
    Ok(())
}

#[test]
fn changed_text_preserves_unselected_body_alias_and_member_locality() -> TestResult<()> {
    let bytes = package_with_unselected_body_alias()?;
    let package = Package::from_bytes(&bytes)?;
    let alias_before = member_message_payload(
        &bytes,
        UNRELATED_MEMBER,
        UNSELECTED_BODY_ALIAS_IDENTIFIER,
        STORAGE_MESSAGE_TYPE,
    )?;

    let mut edit = package.edit_section_text(SectionSelector::name("Middle"))?;
    edit.set("alias-safe")?;
    let commit = edit.commit()?;
    assert_eq!(commit.diagnostics().touched_components(), 1);
    let target = exact_bytes(commit.package())?;
    assert_eq!(
        member_message_payload(
            &target,
            UNRELATED_MEMBER,
            UNSELECTED_BODY_ALIAS_IDENTIFIER,
            STORAGE_MESSAGE_TYPE,
        )?,
        alias_before
    );
    assert_untouched_zip_members(&bytes, &target)?;

    let restored = commit
        .package()
        .apply_section_text(&commit.patch().inverse())?;
    assert_eq!(exact_bytes(restored.package())?, bytes);
    Ok(())
}

#[test]
fn changed_text_preserves_unknown_overlong_scalar_and_group_bytes() -> TestResult<()> {
    let bytes = package_with_opaque_body_unknowns()?;
    let package = Package::from_bytes(&bytes)?;
    let source_body = message_payload(&bytes, BODY_IDENTIFIER, STORAGE_MESSAGE_TYPE)?;
    let unknown = opaque_unknown_wire();
    assert!(source_body.ends_with(&unknown));

    let mut edit = package.edit_section_text(SectionSelector::index(1))?;
    edit.insert(TextPosition::ZERO, "opaque")?;
    let commit = edit.commit()?;
    let target = exact_bytes(commit.package())?;
    let target_body = message_payload(&target, BODY_IDENTIFIER, STORAGE_MESSAGE_TYPE)?;
    assert!(target_body.ends_with(&unknown));
    assert_eq!(
        target_body[target_body.len() - unknown.len()..],
        source_body[source_body.len() - unknown.len()..]
    );

    let restored = commit
        .package()
        .apply_section_text(&commit.patch().inverse())?;
    assert_eq!(exact_bytes(restored.package())?, bytes);
    Ok(())
}

#[test]
fn concurrent_section_text_commits_are_isolated_and_source_remains_immutable() -> TestResult<()> {
    let bytes = synthetic_package()?;
    let package = Arc::new(Package::from_bytes(&bytes)?);
    let original_bytes = exact_bytes(package.as_ref())?;
    let barrier = Arc::new(Barrier::new(3));

    let first_package = Arc::clone(&package);
    let first_barrier = Arc::clone(&barrier);
    let first = std::thread::spawn(move || {
        first_barrier.wait();
        let mut edit = first_package.edit_section_text(SectionSelector::index(0))?;
        edit.set("parallel first")?;
        edit.commit()
    });

    let last_package = Arc::clone(&package);
    let last_barrier = Arc::clone(&barrier);
    let last = std::thread::spawn(move || {
        last_barrier.wait();
        let mut edit = last_package.edit_section_text(SectionSelector::index(2))?;
        edit.set("parallel last")?;
        edit.commit()
    });

    barrier.wait();
    let first = first
        .join()
        .map_err(|_| io::Error::other("first section editor panicked"))??;
    let last = last
        .join()
        .map_err(|_| io::Error::other("last section editor panicked"))??;

    assert_eq!(
        first.package().section_text(SectionSelector::index(0))?,
        "parallel first"
    );
    assert_eq!(
        first.package().section_text(SectionSelector::index(1))?,
        "Second東京"
    );
    assert_eq!(
        first.package().section_text(SectionSelector::index(2))?,
        "Third"
    );
    assert_eq!(
        last.package().section_text(SectionSelector::index(0))?,
        "First😀"
    );
    assert_eq!(
        last.package().section_text(SectionSelector::index(1))?,
        "Second東京"
    );
    assert_eq!(
        last.package().section_text(SectionSelector::index(2))?,
        "parallel last"
    );
    let first_bytes = exact_bytes(first.package())?;
    let last_bytes = exact_bytes(last.package())?;
    assert_ne!(first_bytes, last_bytes);
    assert_eq!(original_bytes, bytes);

    let first_restored = first
        .package()
        .apply_section_text(&first.patch().inverse())?;
    assert_eq!(exact_bytes(first_restored.package())?, bytes);
    let last_restored = last.package().apply_section_text(&last.patch().inverse())?;
    assert_eq!(exact_bytes(last_restored.package())?, bytes);
    assert!(matches!(
        first.package().apply_section_text(last.patch()),
        Err(SectionTextError::PatchConflict)
    ));
    Ok(())
}

#[test]
fn page_table_has_no_inline_selector() -> TestResult<()> {
    use litchi_pages::drawable::PageDrawable;
    let source = include_bytes!("../../../test-data/iwork/pages/floating-table.pages");
    let package = Package::from_bytes(source)?;
    let [
        (first, PageDrawable::TextBox(label)),
        (
            second,
            PageDrawable::Table {
                cells,
                merges,
                title,
            },
        ),
    ] = package.page_drawables()?
    else {
        return Err(io::Error::other("expected page text and a floating table").into());
    };
    assert_eq!(first.get(), 0);
    assert_eq!(first, second);
    assert_eq!(label, "LAYOUT_TABLE_PAGE_MARKER");
    assert_eq!(cells.table().name(), "TinyFloatingTable");
    assert_eq!(cells.table().cell_count(), 4);
    assert!(merges.is_empty());
    assert!(!title.is_visible());
    assert!(package.body_tables()?.is_empty());
    assert!(package.body_attachments()?.is_empty());
    assert_eq!(exact_bytes(&package)?, source.as_slice());
    Ok(())
}

#[test]
fn rotated_page_line_has_a_scaled_path_and_rises_to_the_right() -> TestResult<()> {
    use litchi_iwa_codecs::drawable::shape_style as codec;
    use litchi_iwa_common::shape::{geometry::Point, line::Segment};

    let source = include_bytes!("../../../test-data/iwork/pages/floating-text.pages");
    let payload = message_payload(source, 1_732_679, 2011)?;
    let (segment, flip) = litchi_iwa_style::shape_path::line_segment(&payload)?
        .ok_or_else(|| io::Error::other("expected a straight line"))?;
    assert!(!flip);
    // The page path starts at the bottom left and ends at the top right.
    let expected = Segment::new(
        Point {
            x: 131.349,
            y: 495.390,
        },
        Point {
            x: 378.651,
            y: 352.610,
        },
    )?;
    assert!(segment.matches(expected), "{segment:?}");
    let stored = codec::line(&payload, codec::Limits::DEFAULT)?.unwrap();
    let (point, size, angle) = expected.geometry();
    assert!((point.x - 112.22045).abs() < 0.001);
    assert!((point.y - 424.0).abs() < 0.001);
    assert!((size.width - stored.natural_width).abs() < 0.001);
    assert!((angle - 30.0).abs() < 0.001);
    let identical = codec::rewrite_line(
        &payload,
        stored.geometry,
        stored.natural_width,
        codec::Limits::DEFAULT,
    )?;
    assert!(!identical.changed());
    assert_eq!(identical.as_bytes(), payload);
    Ok(())
}

/// Remove one storage field from the shape information of a floating
/// drawable, leaving its storage links unprovable.
fn without_shape_storage_field(source: &[u8], identifier: u64, field: u32) -> TestResult<Vec<u8>> {
    const SHAPE_INFO: u32 = 2_011;
    let catalog = Catalog::from_bytes(source, Default::default())?;
    let entry = catalog
        .iter()
        .find(|entry| entry.name() == DOCUMENT_MEMBER)
        .ok_or_else(|| io::Error::other("missing Pages document member"))?;
    let mut archive = Archive::parse(
        &SnappyStream::decompress(entry.data(), Default::default())?.into_bytes(),
        Default::default(),
    )?;
    let object = archive
        .objects
        .iter_mut()
        .find(|object| object.archive_info.identifier == Some(identifier))
        .ok_or_else(|| io::Error::other("missing floating drawable"))?;
    let index = object
        .messages
        .iter()
        .position(|message| message.type_ == SHAPE_INFO)
        .ok_or_else(|| io::Error::other("missing shape information"))?;
    let data = object.messages[index].data.clone();
    let view = WireView::parse(&data, litchi_iwa_common::WireLimits::DEFAULT)?;
    assert!(view.fields().any(|f| f.number() == field));
    let mut kept = Vec::with_capacity(data.len());
    for f in view.fields().filter(|f| f.number() != field) {
        kept.extend_from_slice(f.raw());
    }
    object.replace_message_preserving_header(
        index,
        RawMessage {
            type_: SHAPE_INFO,
            data: kept,
        },
        Default::default(),
    )?;
    let compressed =
        SnappyStream::compress(&archive.to_bytes(Default::default())?, Default::default())?;
    Ok(catalog.reassemble_to_bytes(
        &[litchi_iwa_archive::package::EntryEdit::new(
            DOCUMENT_MEMBER,
            compressed.as_slice(),
        )],
        Limits::default(),
    )?)
}

#[test]
fn readers_skip_a_floating_drawable_whose_storage_cannot_be_proven() -> TestResult<()> {
    use litchi_pages::drawable::PageDrawable;

    const TEXT_BOX: u64 = 1_732_644;
    const SHAPE: u64 = 1_732_663;
    let source = include_bytes!("../../../test-data/iwork/pages/floating-text.pages");
    // A plain shape needs both storage links; a text box needs the owned one.
    for (identifier, field, kept) in [
        (SHAPE, 2, "TEXT_BOX_rot30"),
        (SHAPE, 4, "TEXT_BOX_rot30"),
        (TEXT_BOX, 4, "SHAPE_rot30"),
    ] {
        let bytes = without_shape_storage_field(source, identifier, field)?;
        let package = Package::from_bytes(&bytes)?;
        let items = package.page_drawables()?;
        assert_eq!(items.len(), 1, "drawable {identifier}, field {field}");
        assert!(matches!(
            &items[0],
            (_, PageDrawable::TextBox(text) | PageDrawable::Shape(text)) if text == kept
        ));
        assert_eq!(package.page_text_blocks()?.join("\n"), kept);
        assert_eq!(package.text()?.trim(), kept);
    }
    Ok(())
}

/// Append `count` empty text fragments to the storage that holds `marker`.
fn with_padded_storage(source: &[u8], marker: &[u8], count: usize) -> TestResult<Vec<u8>> {
    let catalog = Catalog::from_bytes(source, Default::default())?;
    let entry = catalog
        .iter()
        .find(|entry| entry.name() == DOCUMENT_MEMBER)
        .ok_or_else(|| io::Error::other("missing Pages document member"))?;
    let mut archive = Archive::parse(
        &SnappyStream::decompress(entry.data(), Default::default())?.into_bytes(),
        Default::default(),
    )?;
    let (object, index) = archive
        .objects
        .iter_mut()
        .find_map(|object| {
            let index = object.messages.iter().position(|message| {
                message.type_ == STORAGE_MESSAGE_TYPE
                    && message
                        .data
                        .windows(marker.len())
                        .any(|bytes| bytes == marker)
            })?;
            Some((object, index))
        })
        .ok_or_else(|| io::Error::other("missing marked storage"))?;
    let mut data = object.messages[index].data.clone();
    for _ in 0..count {
        // Field 3, length-delimited, empty.
        data.extend_from_slice(&[0x1a, 0x00]);
    }
    object.replace_message_preserving_header(
        index,
        RawMessage {
            type_: STORAGE_MESSAGE_TYPE,
            data,
        },
        Default::default(),
    )?;
    let compressed =
        SnappyStream::compress(&archive.to_bytes(Default::default())?, Default::default())?;
    Ok(catalog.reassemble_to_bytes(
        &[litchi_iwa_archive::package::EntryEdit::new(
            DOCUMENT_MEMBER,
            compressed.as_slice(),
        )],
        Limits::default(),
    )?)
}

#[test]
fn page_text_box_over_the_fragment_limit_fails_the_read() -> TestResult<()> {
    let source = include_bytes!("../../../test-data/iwork/pages/floating-text.pages");
    // The default profile admits 100,000 root fields, and so as many text
    // fragments, in one storage.
    let bytes = with_padded_storage(source, b"TEXT_BOX_rot30", 100_000)?;
    let package = Package::from_bytes(&bytes)?;
    match package.page_drawables() {
        Err(PackageError::PayloadLimit { observed, limit }) => {
            assert_eq!(limit, 100_000);
            assert!(observed > limit, "observed {observed}");
        },
        other => return Err(format!("expected a payload limit, got {other:?}").into()),
    }
    assert!(matches!(
        package.page_text_blocks(),
        Err(PackageError::PayloadLimit { .. })
    ));
    // A storage just under the limit still reads.
    let bytes = with_padded_storage(source, b"TEXT_BOX_rot30", 99_000)?;
    assert_page_text(&bytes, &["TEXT_BOX_rot30", "SHAPE_rot30"])?;
    Ok(())
}

#[test]
fn body_shape_text_over_the_fragment_limit_is_a_limit_on_the_edit_path() -> TestResult<()> {
    use litchi_pages::drawable::text::{Error as DrawableTextError, LimitKind};
    use litchi_pages::drawable::{DrawableSelector, Point, Size, properties::Preset};

    const MARKER: &str = "OVERSIZED_BODY_SHAPE";
    let source = include_bytes!("../../../test-data/iwork/pages/body-table-catalog-native.pages");
    let package = Package::from_bytes(source)?;
    let mut edit = package.edit_body_media();
    edit.add_shape(
        TextPosition::from_utf16_index(0)?,
        MARKER,
        Point { x: 30., y: 40. },
        Size {
            width: 100.,
            height: 60.,
        },
        Preset::Rectangle,
    )?;
    let created = exact_bytes(edit.commit()?.package())?;
    let selector = DrawableSelector::shape(0);
    // The edit path reads the storage with the same 100,000 root-field
    // profile as the page reader.
    let bytes = with_padded_storage(&created, MARKER.as_bytes(), 100_000)?;
    let package = Package::from_bytes(&bytes)?;
    for result in [
        package.body_drawable_text(selector),
        package
            .edit_body_drawable_text(selector)
            .map(|edit| edit.text().to_owned()),
    ] {
        match result {
            Err(DrawableTextError::Limit {
                kind: LimitKind::WireFields | LimitKind::PayloadItems,
                observed,
                maximum,
            }) => assert!(observed > maximum, "observed {observed}, maximum {maximum}"),
            other => return Err(format!("expected a limit, got {other:?}").into()),
        }
    }
    // A storage just under the limit still reads and edits.
    let bytes = with_padded_storage(&created, MARKER.as_bytes(), 99_000)?;
    let package = Package::from_bytes(&bytes)?;
    assert_eq!(package.body_drawable_text(selector)?, MARKER);
    let mut edit = package.edit_body_drawable_text(selector)?;
    edit.set("Edited")?;
    let edited = exact_bytes(edit.commit()?.package())?;
    assert_eq!(
        Package::from_bytes(&edited)?.body_drawable_text(selector)?,
        "Edited"
    );
    Ok(())
}

/// Point both storage slots of a floating drawable at `storage`.
fn with_shape_storage(source: &[u8], identifier: u64, storage: u64) -> TestResult<Vec<u8>> {
    const SHAPE_INFO: u32 = 2_011;
    let catalog = Catalog::from_bytes(source, Default::default())?;
    let entry = catalog
        .iter()
        .find(|entry| entry.name() == DOCUMENT_MEMBER)
        .ok_or_else(|| io::Error::other("missing Pages document member"))?;
    let mut archive = Archive::parse(
        &SnappyStream::decompress(entry.data(), Default::default())?.into_bytes(),
        Default::default(),
    )?;
    let object = archive
        .objects
        .iter_mut()
        .find(|object| object.archive_info.identifier == Some(identifier))
        .ok_or_else(|| io::Error::other("missing floating drawable"))?;
    let index = object
        .messages
        .iter()
        .position(|message| message.type_ == SHAPE_INFO)
        .ok_or_else(|| io::Error::other("missing shape information"))?;
    let data = object.messages[index].data.clone();
    let view = WireView::parse(&data, litchi_iwa_common::WireLimits::DEFAULT)?;
    let mut reference = vec![0x08];
    encode_varint_into(&mut reference, storage);
    let mut rewritten = Vec::with_capacity(data.len());
    for field in view.fields() {
        if matches!(field.number(), 2 | 4) {
            rewritten.extend_from_slice(field.key());
            encode_varint_into(&mut rewritten, reference.len() as u64);
            rewritten.extend_from_slice(&reference);
        } else {
            rewritten.extend_from_slice(field.raw());
        }
    }
    object.replace_message_preserving_header(
        index,
        RawMessage {
            type_: SHAPE_INFO,
            data: rewritten,
        },
        Default::default(),
    )?;
    let compressed =
        SnappyStream::compress(&archive.to_bytes(Default::default())?, Default::default())?;
    Ok(catalog.reassemble_to_bytes(
        &[litchi_iwa_archive::package::EntryEdit::new(
            DOCUMENT_MEMBER,
            compressed.as_slice(),
        )],
        Limits::default(),
    )?)
}

const FLOATING_TEXT_BOX: u64 = 1_732_644;
const FLOATING_SHAPE: u64 = 1_732_663;
const FLOATING_LINE: u64 = 1_732_679;
const FLOATING_SHAPE_STORAGE: u64 = 1_732_666;
const FLOATING_BODY: u64 = 1_732_535;

fn assert_page_text(bytes: &[u8], expected: &[&str]) -> TestResult<()> {
    use litchi_pages::drawable::PageDrawable;

    let package = Package::from_bytes(bytes)?;
    let texts: Vec<&str> = package
        .page_drawables()?
        .iter()
        .map(|(_, item)| match item {
            PageDrawable::TextBox(text) | PageDrawable::Shape(text) => text.as_str(),
            _ => "",
        })
        .collect();
    assert_eq!(texts, expected);
    assert_eq!(package.page_text_blocks()?.join("\n"), expected.join("\n"));
    assert_eq!(package.text()?.trim(), expected.join("\n"));
    Ok(())
}

#[test]
fn linked_frames_sharing_one_storage_show_its_text_once() -> TestResult<()> {
    let source = include_bytes!("../../../test-data/iwork/pages/floating-text.pages");
    // The text box comes first in page order, so it carries the shared text.
    let shared = with_shape_storage(source, FLOATING_TEXT_BOX, FLOATING_SHAPE_STORAGE)?;
    assert_page_text(&shared, &["SHAPE_rot30"])?;
    // A line that shares the shape's storage leaves one copy of its text.
    let line = with_shape_storage(source, FLOATING_LINE, FLOATING_SHAPE_STORAGE)?;
    assert_page_text(&line, &["TEXT_BOX_rot30", "SHAPE_rot30"])?;
    Ok(())
}

#[test]
fn readers_skip_a_floating_shape_whose_storage_is_not_shape_text() -> TestResult<()> {
    let source = include_bytes!("../../../test-data/iwork/pages/floating-text.pages");
    // The body, the drawable itself and a missing object hold no shape text.
    for storage in [FLOATING_BODY, FLOATING_SHAPE, 9_999_999] {
        let bytes = with_shape_storage(source, FLOATING_SHAPE, storage)?;
        assert_page_text(&bytes, &["TEXT_BOX_rot30"])?;
    }
    Ok(())
}

#[test]
fn floating_text_uses_page_order_without_body_anchors() -> TestResult<()> {
    use litchi_pages::drawable::PageDrawable;

    let source = include_bytes!("../../../test-data/iwork/pages/floating-text.pages");
    let package = Package::from_bytes(source)?;
    assert!(!package.body_is_enabled()?);
    assert!(package.body_attachments()?.is_empty());
    let items = package.page_drawables()?;
    assert!(matches!(
        items,
        [(page, PageDrawable::TextBox(first)), (same, PageDrawable::Shape(second))]
            if page.get() == 0 && same == page && first == "TEXT_BOX_rot30" && second == "SHAPE_rot30"
    ));
    assert_eq!(
        package.page_text_blocks()?.join("\n"),
        "TEXT_BOX_rot30\nSHAPE_rot30"
    );
    assert!(std::ptr::eq(items, package.page_drawables()?));
    assert_eq!(package.text()?.trim(), "TEXT_BOX_rot30\nSHAPE_rot30");
    assert_eq!(exact_bytes(&package)?, source.as_slice());

    let limited = |maximum| -> TestResult<Package> {
        let limits = litchi_pages::SemanticLimits::builder()
            .max_text_bytes(maximum)?
            .build()?;
        let options = litchi_pages::OpenOptions::new().semantic_limits(limits);
        Ok(Package::from_bytes_with_options(source, options)?)
    };
    let total = "TEXT_BOX_rot30".len() + "SHAPE_rot30".len();
    assert_eq!(limited(total)?.page_drawables()?.len(), 2);
    let short = limited(total - 1)?;
    assert!(short.page_drawables().is_err());
    assert!(short.page_text_blocks().is_err());
    assert_eq!(exact_bytes(&short)?, source.as_slice());
    Ok(())
}

#[test]
fn unattached_replacement_character_is_preserved_in_visible_text() -> TestResult<()> {
    let bytes = synthetic_package_with_text(["First\u{fffc}\u{0004}Se", "cond東京\u{0004}Third"])?;
    let package = Package::from_bytes(&bytes)?;
    let visible = package.with_visible_text_blocks(|blocks| blocks.join("\n"))?;
    assert!(visible.contains("First\u{fffc}"));
    Ok(())
}

#[test]
fn selectors_spans_reserved_markers_and_dependent_content_are_typed() -> TestResult<()> {
    let bytes = synthetic_package()?;
    let package = Package::from_bytes(&bytes)?;
    assert!(matches!(
        package.edit_section_text(SectionSelector::name("Missing")),
        Err(SectionTextError::Refused(
            litchi_pages::section::text::Refusal::NameNotFound
        ))
    ));
    assert!(matches!(
        package.edit_section_text(SectionSelector::index(3)),
        Err(SectionTextError::Refused(litchi_pages::section::text::Refusal::PositionNotFound { position })) if position == Position::new(3)
    ));

    let mut edit = package.edit_section_text(SectionSelector::index(0))?;
    assert!(matches!(
        edit.insert(TextPosition::ZERO, "bad\u{0004}break"),
        Err(SectionTextError::Refused(
            litchi_pages::section::text::Refusal::SectionBreakReplacement
        ))
    ));
    assert!(matches!(
        edit.insert(TextPosition::ZERO, "bad\u{000e}footnote"),
        Err(SectionTextError::Refused(
            litchi_pages::section::text::Refusal::FootnoteAnchorReplacement
        ))
    ));
    assert!(matches!(
        edit.insert(TextPosition::ZERO, "bad\u{fffc}object"),
        Err(SectionTextError::Refused(
            litchi_pages::section::text::Refusal::ObjectMarkerReplacement
        ))
    ));
    assert!(matches!(
        edit.delete(TextSpan::from_utf16_indexes(100, 100)?),
        Err(SectionTextError::Refused(
            litchi_pages::section::text::Refusal::SpanOutOfBounds { .. }
        ))
    ));
    assert!(matches!(
        edit.delete(TextSpan::from_utf16_indexes(6, 6)?),
        Err(SectionTextError::Refused(litchi_pages::section::text::Refusal::SurrogateBoundary { position }))
            if position == TextPosition::from_utf16_code_units(6)
    ));
    edit.insert(TextPosition::ZERO, "valid")?;
    assert!(matches!(
        edit.insert(TextPosition::ZERO, "second"),
        Err(SectionTextError::Refused(
            litchi_pages::section::text::Refusal::OperationAlreadyStaged
        ))
    ));

    let dependent_bytes =
        synthetic_package_with_text(["First\u{000e}\u{fffc}\u{0004}Se", "cond東京\u{0004}Third"])?;
    let dependent_package = Package::from_bytes(&dependent_bytes)?;
    let mut dependent_edit = dependent_package.edit_section_text(SectionSelector::index(0))?;
    assert!(matches!(
        dependent_edit.delete(TextSpan::from_utf16_indexes(5, 6)?),
        Err(SectionTextError::Refused(
            litchi_pages::section::text::Refusal::DependentContent
        ))
    ));
    let mut object_edit = dependent_package.edit_section_text(SectionSelector::index(0))?;
    assert!(matches!(
        object_edit.delete(TextSpan::from_utf16_indexes(6, 7)?),
        Err(SectionTextError::Refused(
            litchi_pages::section::text::Refusal::DependentContent
        ))
    ));

    let referenced_bytes = package_with_hidden_bookmark_reference()?;
    let referenced_package = Package::from_bytes(&referenced_bytes)?;
    let referenced_source = exact_bytes(&referenced_package)?;
    let mut referenced_edit = referenced_package.edit_section_text(SectionSelector::index(0))?;
    referenced_edit.delete(TextSpan::from_utf16_indexes(2, 3)?)?;
    assert!(matches!(
        referenced_edit.commit(),
        Err(SectionTextError::Refused(
            litchi_pages::section::text::Refusal::DependentContent
        ))
    ));
    assert_eq!(exact_bytes(&referenced_package)?, referenced_source);

    let duplicate_name_bytes = {
        let duplicate_source = synthetic_package()?;
        let stream = document_stream(&duplicate_source)?;
        let mut archive = Archive::parse(&stream, Default::default())?;
        let second = archive
            .object_mut(SECOND_SECTION_IDENTIFIER)
            .ok_or_else(|| io::Error::other("missing second section"))?;
        second.replace_message(
            0,
            RawMessage {
                type_: SECTION_MESSAGE_TYPE,
                data: tp::SectionArchive {
                    name: Some("First".to_owned()),
                    ..tp::SectionArchive::default()
                }
                .encode_to_vec(),
            },
            Default::default(),
        )?;
        let compressed =
            SnappyStream::compress(&archive.to_bytes(Default::default())?, Default::default())?;
        let catalog = Catalog::from_bytes(&duplicate_source, Default::default())?;
        catalog.reassemble_to_bytes(
            &[litchi_iwa_archive::package::EntryEdit::new(
                DOCUMENT_MEMBER,
                &compressed,
            )],
            Limits::default(),
        )?
    };
    let duplicate_name_package = Package::from_bytes(&duplicate_name_bytes)?;
    assert!(matches!(
        duplicate_name_package.edit_section_text(SectionSelector::name("First")),
        Err(SectionTextError::Refused(litchi_pages::section::text::Refusal::AmbiguousSelector { first, duplicate }))
            if first == Position::new(0) && duplicate == Position::new(1)
    ));
    Ok(())
}

#[test]
fn set_clear_and_delete_preserve_neighboring_sections() -> TestResult<()> {
    let bytes = synthetic_package()?;
    let package = Package::from_bytes(&bytes)?;

    let set_commit = package.set_section_text(SectionSelector::index(2), "尾😀")?;
    assert_eq!(
        set_commit
            .package()
            .section_text(SectionSelector::index(2))?,
        "尾😀"
    );
    assert_eq!(
        set_commit
            .package()
            .section_text(SectionSelector::index(0))?,
        "First😀"
    );
    assert_eq!(
        set_commit
            .package()
            .section_text(SectionSelector::index(1))?,
        "Second東京"
    );

    let set_package = set_commit.into_package();
    let set_bytes = exact_bytes(&set_package)?;
    let clear_commit = set_package.clear_section_text(SectionSelector::name("First"))?;
    assert_eq!(
        clear_commit
            .package()
            .section_text(SectionSelector::index(0))?,
        ""
    );
    assert_eq!(
        clear_commit
            .package()
            .section_text(SectionSelector::index(1))?,
        "Second東京"
    );

    let clear_inverse = clear_commit.patch().inverse();
    let restored = clear_commit.package().apply_section_text(&clear_inverse)?;
    assert_eq!(
        restored.package().section_text(SectionSelector::index(0))?,
        "First😀"
    );
    assert_eq!(exact_bytes(restored.package())?, set_bytes);

    let clear_package = clear_commit.into_package();
    let mut delete_edit = clear_package.edit_section_text(SectionSelector::index(1))?;
    delete_edit.delete(TextSpan::from_utf16_indexes(6, 8)?)?;
    let delete_commit = delete_edit.commit()?;
    assert_eq!(
        delete_commit
            .package()
            .section_text(SectionSelector::index(1))?,
        "Second"
    );
    assert_eq!(
        delete_commit
            .package()
            .section_text(SectionSelector::index(2))?,
        "尾😀"
    );
    Ok(())
}

#[test]
fn changed_text_respects_retained_output_limit() -> TestResult<()> {
    let bytes = synthetic_package()?;
    let input_bytes = u64::try_from(bytes.len())?;
    let limits = Limits::new(input_bytes, 8, 1_024 * 1_024, 1_024 * 1_024, 1_024 * 1_024)?;
    let package = Package::from_bytes_with_options(
        &bytes,
        litchi_pages::OpenOptions::new().__archive_limits(limits),
    )?;
    let mut edit = package.edit_section_text(SectionSelector::index(1))?;
    edit.insert(TextPosition::ZERO, &"expanded".repeat(1_024))?;
    assert!(matches!(
        edit.commit(),
        Err(SectionTextError::Limit {
            kind: SectionTextLimitKind::OutputBytes,
            ..
        })
    ));
    assert_eq!(exact_bytes(&package)?, bytes);
    Ok(())
}

#[test]
fn changed_text_replays_exact_public_output_limit_and_is_atomic() -> TestResult<()> {
    let bytes = synthetic_package()?;
    let replacement = "exact-output-limit";
    let unrestricted = Package::from_bytes(&bytes)?;
    let mut target_edit = unrestricted.edit_section_text(SectionSelector::index(1))?;
    target_edit.set(replacement)?;
    let target = target_edit.commit()?;
    let target_bytes = exact_bytes(target.package())?;
    assert!(target_bytes.len() > bytes.len());

    let defaults = Limits::default();
    let exact_limits = Limits::new(
        u64::try_from(target_bytes.len())?,
        defaults.max_entries(),
        defaults.max_entry_bytes(),
        defaults.max_total_bytes(),
        defaults.max_iwa_stream_bytes(),
    )?;
    let exact_package = Package::from_bytes_with_options(
        &bytes,
        litchi_pages::OpenOptions::new().__archive_limits(exact_limits),
    )?;
    let exact_commit = exact_package.set_section_text(SectionSelector::index(1), replacement)?;
    assert_eq!(exact_bytes(exact_commit.package())?, target_bytes);

    let limited_limits = Limits::new(
        u64::try_from(target_bytes.len() - 1)?,
        defaults.max_entries(),
        defaults.max_entry_bytes(),
        defaults.max_total_bytes(),
        defaults.max_iwa_stream_bytes(),
    )?;
    let limited_package = Package::from_bytes_with_options(
        &bytes,
        litchi_pages::OpenOptions::new().__archive_limits(limited_limits),
    )?;
    let source_before = exact_bytes(&limited_package)?;
    let mut limited_edit = limited_package.edit_section_text(SectionSelector::index(1))?;
    limited_edit.set(replacement)?;
    assert!(matches!(
        limited_edit.commit(),
        Err(SectionTextError::Limit {
            kind: SectionTextLimitKind::OutputBytes,
            ..
        })
    ));
    assert_eq!(exact_bytes(&limited_package)?, source_before);
    Ok(())
}

#[test]
fn public_physical_read_limits_fail_closed_without_mutating_source_bytes() -> TestResult<()> {
    let bytes = synthetic_package()?;
    let source_snapshot = bytes.clone();
    let defaults = Limits::default();
    let profiles = [
        Limits::new(
            u64::try_from(bytes.len() - 1)?,
            defaults.max_entries(),
            defaults.max_entry_bytes(),
            defaults.max_total_bytes(),
            defaults.max_iwa_stream_bytes(),
        )?,
        Limits::new(
            defaults.max_input_bytes(),
            2,
            defaults.max_entry_bytes(),
            defaults.max_total_bytes(),
            defaults.max_iwa_stream_bytes(),
        )?,
        Limits::new(
            defaults.max_input_bytes(),
            defaults.max_entries(),
            1,
            defaults.max_total_bytes(),
            defaults.max_iwa_stream_bytes(),
        )?,
        Limits::new(
            defaults.max_input_bytes(),
            defaults.max_entries(),
            defaults.max_entry_bytes(),
            1,
            defaults.max_iwa_stream_bytes(),
        )?,
        Limits::new(
            defaults.max_input_bytes(),
            defaults.max_entries(),
            defaults.max_entry_bytes(),
            defaults.max_total_bytes(),
            1,
        )?,
    ];
    for limits in profiles {
        assert!(
            Package::from_bytes_with_options(
                &bytes,
                litchi_pages::OpenOptions::new().__archive_limits(limits)
            )
            .is_err()
        );
        assert_eq!(bytes, source_snapshot);
    }
    Ok(())
}

#[test]
fn malformed_known_text_tables_fail_closed_before_lazy_projection() -> TestResult<()> {
    for (bytes, label) in [
        (
            package_with_duplicate_known_table()?,
            "duplicate known tables",
        ),
        (
            package_with_wrong_known_table_wire()?,
            "wrong-wire known table",
        ),
    ] {
        let error = Package::from_bytes(&bytes)
            .err()
            .ok_or_else(|| io::Error::other(format!("{label} must fail bounded ingress")))?;
        assert!(matches!(&error, PackageError::InvalidFormat(_)));
    }
    Ok(())
}
