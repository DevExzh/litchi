//! Exact-source integration coverage for Keynote slide-table appearance.
//!
//! The fixture is intentionally synthetic but follows the native ownership
//! shape: Document -> Show -> SlideNode -> Slide -> TableInfo in one member,
//! TableModel objects in CalculationEngine, and TableStyle/preset/network plus
//! the stylesheet registry in a co-located stylesheet member.  Metadata,
//! previews, and an unrelated sentinel make the package-level locality and
//! source-atomicity assertions observable.

use std::error::Error as StdError;
use std::io;

use litchi_iwa_archive::{
    Limits,
    package::{Catalog, EntryEdit},
};
use litchi_iwa_common::wire::{append_length_delimited_field, append_varint_field};
use litchi_iwa_core::{Archive, ArchiveObject, FieldInfo, FieldType, RawMessage, SnappyStream};
use litchi_iwa_protos::Message as _;
use litchi_iwa_protos::{kn, tsa, tsd, tsk, tsp, tss, tst, tswp};
use litchi_keynote::slide::table::appearance::transaction::{
    Commit, Diagnostics, Edit, Error, LimitKind, Patch, Path,
};
use litchi_keynote::slide::table::appearance::{
    Appearance, Banding, GridlineVisibility, Gridlines, RowSizing,
};
use litchi_keynote::{OpenOptions, Package, SemanticLimits, SlideSelector, TableSelector};

type TestResult<T = ()> = Result<T, Box<dyn StdError>>;

const DOCUMENT_MEMBER: &str = "Index/Document.iwa";
const MODEL_MEMBER: &str = "Index/CalculationEngine.iwa";
const STYLESHEET_MEMBER: &str = "Index/DocumentStylesheet.iwa";
const METADATA_MEMBER: &str = "Index/Metadata.iwa";
const SENTINEL_MEMBER: &str = "Data/appearance-sentinel.bin";
const PREVIEWS: [&str; 3] = ["preview.jpg", "preview-micro.jpg", "preview-web.jpg"];

const SHOW_ID: u64 = 2;
const SLIDE_NODE_ID: u64 = 3;
const SLIDE_ID: u64 = 4;
const TABLE_INFO_IDS: [u64; 4] = [100, 101, 102, 103];
const TABLE_MODEL_IDS: [u64; 4] = [110, 111, 112, 113];
const NON_TABLE_DRAWABLE_ID: u64 = 130;

const SHARED_STYLE_ID: u64 = 200;
const PARENT_STYLE_ID: u64 = 201;
const PRESET_STYLE_ID: u64 = 202;
const PRESET_ID: u64 = 300;
const NETWORK_ID: u64 = 301;
const STYLESHEET_ID: u64 = 302;

const METADATA_OBJECT_ID: u64 = 900;
const FOREIGN_INBOUND_ID: u64 = 902;

const DOCUMENT_MESSAGE_TYPE: u32 = 1;
const SHOW_MESSAGE_TYPE: u32 = 2;
const SLIDE_NODE_MESSAGE_TYPE: u32 = 4;
const SLIDE_MESSAGE_TYPE: u32 = 5;
const TABLE_INFO_MESSAGE_TYPE: u32 = 6_000;
const TABLE_MODEL_MESSAGE_TYPE: u32 = 6_001;
const SHAPE_INFO_MESSAGE_TYPE: u32 = 2_011;
const TABLE_STYLE_MESSAGE_TYPE: u32 = 6_003;
const TABLE_STYLE_PRESET_MESSAGE_TYPE: u32 = 6_008;
const TABLE_STYLE_NETWORK_MESSAGE_TYPE: u32 = 6_247;
const STYLESHEET_MESSAGE_TYPE: u32 = 401;
const METADATA_MESSAGE_TYPE: u32 = 11_006;

const TABLE_MODEL_STYLE_FIELD: u32 = 3;
const TABLE_MODEL_PRESET_FIELD: u32 = 48;
const TABLE_STYLE_SUPER_FIELD: u32 = 1;
const TABLE_STYLE_OVERRIDE_COUNT_FIELD: u32 = 10;
const TABLE_STYLE_PARENT_FIELD: u32 = 3;
const TABLE_STYLE_STYLESHEET_FIELD: u32 = 5;
const UNKNOWN_MODEL_FIELD: u32 = 90;
const UNKNOWN_MODEL_VALUE: u64 = 0xfeed_beef;

fn reference(identifier: u64) -> tsp::Reference {
    tsp::Reference {
        identifier,
        ..Default::default()
    }
}

fn field_reference(path: Vec<u32>, identifiers: &[u64]) -> FieldInfo {
    let mut field = FieldInfo::new(
        litchi_iwa_core::FieldPath::new(path, litchi_iwa_core::Limits::default()).unwrap(),
        litchi_iwa_core::Limits::default(),
    )
    .unwrap();
    field.r#type = Some(FieldType::ObjectReference);
    field.object_references.extend_from_slice(identifiers);
    field
}

fn object(
    identifier: u64,
    type_: u32,
    data: Vec<u8>,
    references: &[u64],
) -> TestResult<ArchiveObject> {
    let mut object = ArchiveObject::new(
        identifier,
        vec![RawMessage { type_, data }],
        Default::default(),
    )?;
    object.archive_info.message_infos[0]
        .object_references
        .extend_from_slice(references);
    Ok(object)
}

fn model_payload(
    name: &str,
    style_identifier: u64,
    preset_identifier: Option<u64>,
    with_unknown: bool,
) -> TestResult<Vec<u8>> {
    let mut payload = tst::TableModelArchive {
        table_id: format!("appearance-table-{name}"),
        table_name: name.to_owned(),
        number_of_rows: 5,
        number_of_columns: 4,
        table_style: reference(style_identifier),
        table_style_preset: preset_identifier.map(reference),
        default_row_height: 20.0,
        default_column_width: 64.0,
        ..Default::default()
    }
    .encode_to_vec();
    if with_unknown {
        append_varint_field(&mut payload, UNKNOWN_MODEL_FIELD, UNKNOWN_MODEL_VALUE)?;
    }
    Ok(payload)
}

fn style_properties(overrides: [Option<bool>; 7]) -> tst::TableStylePropertiesArchive {
    tst::TableStylePropertiesArchive {
        banded_rows: overrides[0],
        auto_resize: overrides[1],
        v_strokes_visible: overrides[2],
        h_strokes_visible: overrides[3],
        table_hc_divider_visible: overrides[4],
        table_hr_divider_visible: overrides[5],
        table_footer_divider_visible: overrides[6],
        ..Default::default()
    }
}

fn style_payload(
    identifier: u64,
    parent_identifier: Option<u64>,
    overrides: [Option<bool>; 7],
    with_unknown_group: bool,
) -> TestResult<Vec<u8>> {
    let mut payload = tst::TableStyleArchive {
        super_: tss::StyleArchive {
            name: Some(format!("Appearance style {identifier}")),
            style_identifier: Some(format!("appearance-style-{identifier}")),
            parent: parent_identifier.map(reference),
            is_variation: Some(parent_identifier.is_some()),
            stylesheet: Some(reference(STYLESHEET_ID)),
        },
        override_count: Some(u32::try_from(
            overrides.iter().filter(|value| value.is_some()).count(),
        )?),
        table_properties: Some(style_properties(overrides)),
    }
    .encode_to_vec();
    if with_unknown_group {
        // Canonical balanced unknown group: strict reads accept it and the
        // raw-preserving path has to retain it in the source style.
        payload.extend_from_slice(&[0x93, 0x05, 0x98, 0x05, 0x01, 0x94, 0x05]);
    }
    Ok(payload)
}

fn preset_payload() -> Vec<u8> {
    tst::TableStylePresetArchive {
        style_network: Some(reference(NETWORK_ID)),
        ..Default::default()
    }
    .encode_to_vec()
}

fn network_payload() -> Vec<u8> {
    tst::TableStyleNetworkArchive {
        body_text_style: reference(PRESET_STYLE_ID),
        header_row_text_style: reference(PRESET_STYLE_ID),
        header_column_text_style: reference(PRESET_STYLE_ID),
        footer_row_text_style: reference(PRESET_STYLE_ID),
        body_cell_style: reference(PRESET_STYLE_ID),
        header_row_style: reference(PRESET_STYLE_ID),
        header_column_style: reference(PRESET_STYLE_ID),
        footer_row_style: reference(PRESET_STYLE_ID),
        table_style: reference(PRESET_STYLE_ID),
        ..Default::default()
    }
    .encode_to_vec()
}

fn stylesheet_payload() -> Vec<u8> {
    tss::StylesheetArchive {
        styles: vec![
            reference(SHARED_STYLE_ID),
            reference(PARENT_STYLE_ID),
            reference(PRESET_STYLE_ID),
        ],
        identifier_to_style_map: vec![
            tss::stylesheet_archive::IdentifiedStyleEntry {
                identifier: "shared".to_owned(),
                style: reference(SHARED_STYLE_ID),
            },
            tss::stylesheet_archive::IdentifiedStyleEntry {
                identifier: "parent".to_owned(),
                style: reference(PARENT_STYLE_ID),
            },
            tss::stylesheet_archive::IdentifiedStyleEntry {
                identifier: "preset".to_owned(),
                style: reference(PRESET_STYLE_ID),
            },
        ],
        parent_to_children_style_map: vec![tss::stylesheet_archive::StyleChildrenEntry {
            parent: reference(PARENT_STYLE_ID),
            children: vec![reference(SHARED_STYLE_ID)],
        }],
        is_locked: Some(false),
        can_cull_styles: Some(true),
        ..Default::default()
    }
    .encode_to_vec()
}

fn uuid_entry(identifier: u64) -> tsp::ObjectUuidMapEntry {
    tsp::ObjectUuidMapEntry {
        identifier,
        uuid: tsp::Uuid {
            lower: identifier.saturating_add(10_000),
            upper: identifier.saturating_add(20_000),
        },
    }
}

fn metadata_component(
    identifier: u64,
    locator: &str,
    token: u64,
    object_ids: &[u64],
    external_references: &[tsp::ComponentExternalReference],
) -> Vec<u8> {
    tsp::ComponentInfo {
        identifier,
        preferred_locator: locator.to_owned(),
        locator: Some(locator.to_owned()),
        save_token: Some(token),
        object_uuid_map_entries: object_ids.iter().copied().map(uuid_entry).collect(),
        external_references: external_references.to_vec(),
        ..Default::default()
    }
    .encode_to_vec()
}

fn metadata_payload() -> TestResult<Vec<u8>> {
    let document_external_references = TABLE_MODEL_IDS
        .iter()
        .copied()
        .map(|object_identifier| tsp::ComponentExternalReference {
            component_identifier: 200,
            object_identifier: Some(object_identifier),
            is_weak: Some(false),
        })
        .collect::<Vec<_>>();
    let document = metadata_component(
        100,
        "Document",
        1,
        &[
            1,
            SHOW_ID,
            SLIDE_NODE_ID,
            SLIDE_ID,
            TABLE_INFO_IDS[0],
            TABLE_INFO_IDS[1],
            TABLE_INFO_IDS[2],
            TABLE_INFO_IDS[3],
            NON_TABLE_DRAWABLE_ID,
        ],
        &document_external_references,
    );
    let calculation_external_references = vec![
        tsp::ComponentExternalReference {
            component_identifier: 300,
            object_identifier: Some(SHARED_STYLE_ID),
            is_weak: Some(false),
        },
        tsp::ComponentExternalReference {
            component_identifier: 300,
            object_identifier: Some(PARENT_STYLE_ID),
            is_weak: Some(false),
        },
        tsp::ComponentExternalReference {
            component_identifier: 300,
            object_identifier: Some(PRESET_STYLE_ID),
            is_weak: Some(false),
        },
        tsp::ComponentExternalReference {
            component_identifier: 300,
            object_identifier: Some(PRESET_ID),
            is_weak: Some(false),
        },
        tsp::ComponentExternalReference {
            component_identifier: 300,
            object_identifier: Some(NETWORK_ID),
            is_weak: Some(false),
        },
        tsp::ComponentExternalReference {
            component_identifier: 300,
            object_identifier: Some(STYLESHEET_ID),
            is_weak: Some(false),
        },
    ];
    let calculation = metadata_component(
        200,
        "CalculationEngine",
        2,
        &TABLE_MODEL_IDS,
        &calculation_external_references,
    );
    let stylesheet = metadata_component(
        300,
        "DocumentStylesheet",
        3,
        &[
            SHARED_STYLE_ID,
            PARENT_STYLE_ID,
            PRESET_STYLE_ID,
            PRESET_ID,
            NETWORK_ID,
            STYLESHEET_ID,
        ],
        &[],
    );
    let mut payload = tsp::PackageMetadata {
        last_object_identifier: 1_000,
        save_token: Some(10),
        ..Default::default()
    }
    .encode_to_vec();
    append_length_delimited_field(
        &mut payload,
        3,
        &document,
        litchi_iwa_common::WireLimits::DEFAULT,
    )?;
    append_length_delimited_field(
        &mut payload,
        3,
        &calculation,
        litchi_iwa_common::WireLimits::DEFAULT,
    )?;
    append_length_delimited_field(
        &mut payload,
        3,
        &stylesheet,
        litchi_iwa_common::WireLimits::DEFAULT,
    )?;
    Ok(payload)
}

fn shape_info_payload() -> Vec<u8> {
    tswp::ShapeInfoArchive {
        super_: tsd::ShapeArchive {
            super_: tsd::DrawableArchive::default(),
            ..Default::default()
        },
        ..Default::default()
    }
    .encode_to_vec()
}

fn synthetic_package(locked: bool, with_unknown_group: bool) -> TestResult<Vec<u8>> {
    let document = kn::DocumentArchive {
        super_: tsa::DocumentArchive {
            super_: tsk::DocumentArchive::default(),
            ..Default::default()
        },
        show: reference(SHOW_ID),
        ..Default::default()
    };
    let show = kn::ShowArchive {
        slide_tree: kn::SlideTreeArchive {
            slides: vec![reference(SLIDE_NODE_ID)],
            ..Default::default()
        },
        ..Default::default()
    };
    let node = kn::SlideNodeArchive {
        slide: Some(reference(SLIDE_ID)),
        ..Default::default()
    };
    let drawables = [
        TABLE_INFO_IDS[0],
        NON_TABLE_DRAWABLE_ID,
        TABLE_INFO_IDS[1],
        TABLE_INFO_IDS[2],
        TABLE_INFO_IDS[3],
    ];
    let slide = kn::SlideArchive {
        owned_drawables: drawables.iter().copied().map(reference).collect(),
        drawables_z_order: drawables.iter().copied().map(reference).collect(),
        name: Some("Appearance Tables".to_owned()),
        in_document: true,
        ..Default::default()
    };

    let mut document_objects = vec![
        object(
            1,
            DOCUMENT_MESSAGE_TYPE,
            document.encode_to_vec(),
            &[SHOW_ID],
        )?,
        object(
            SHOW_ID,
            SHOW_MESSAGE_TYPE,
            show.encode_to_vec(),
            &[SLIDE_NODE_ID],
        )?,
        object(
            SLIDE_NODE_ID,
            SLIDE_NODE_MESSAGE_TYPE,
            node.encode_to_vec(),
            &[SLIDE_ID],
        )?,
    ];
    let mut slide_object = object(
        SLIDE_ID,
        SLIDE_MESSAGE_TYPE,
        slide.encode_to_vec(),
        &drawables,
    )?;
    slide_object.archive_info.message_infos[0]
        .field_infos
        .extend([
            field_reference(vec![7], &drawables),
            field_reference(vec![42], &drawables),
        ]);
    document_objects.push(slide_object);
    document_objects.push(object(
        NON_TABLE_DRAWABLE_ID,
        SHAPE_INFO_MESSAGE_TYPE,
        shape_info_payload(),
        &[SLIDE_ID],
    )?);

    let model_style = [SHARED_STYLE_ID, SHARED_STYLE_ID, 0, 0];
    let model_preset = [None, None, Some(PRESET_ID), None];
    for index in 0..TABLE_INFO_IDS.len() {
        let info = tst::TableInfoArchive {
            super_: tsd::DrawableArchive {
                parent: Some(reference(SLIDE_ID)),
                locked: Some(locked),
                ..Default::default()
            },
            table_model: reference(TABLE_MODEL_IDS[index]),
            ..Default::default()
        };
        let mut info_object = object(
            TABLE_INFO_IDS[index],
            TABLE_INFO_MESSAGE_TYPE,
            info.encode_to_vec(),
            &[TABLE_MODEL_IDS[index]],
        )?;
        info_object.archive_info.message_infos[0]
            .field_infos
            .push(field_reference(vec![2], &[TABLE_MODEL_IDS[index]]));
        document_objects.push(info_object);
    }

    let mut model_objects = Vec::new();
    for index in 0..TABLE_MODEL_IDS.len() {
        let style = model_style[index];
        let preset = model_preset[index];
        let model_references = if style == 0 {
            preset.into_iter().collect::<Vec<_>>()
        } else {
            vec![style]
        };
        let mut model = object(
            TABLE_MODEL_IDS[index],
            TABLE_MODEL_MESSAGE_TYPE,
            model_payload(
                match index {
                    0 => "Direct",
                    1 => "Shared",
                    2 => "Preset",
                    _ => "Default",
                },
                style,
                preset,
                with_unknown_group && index == 0,
            )?,
            &model_references,
        )?;
        if style != 0 {
            model.archive_info.message_infos[0]
                .field_infos
                .push(field_reference(vec![3], &[style]));
        } else if let Some(preset) = preset {
            model.archive_info.message_infos[0]
                .field_infos
                .push(field_reference(vec![48], &[preset]));
        }
        model_objects.push(model);
    }

    let direct_overrides = [
        Some(true),
        None,
        Some(false),
        None,
        Some(true),
        None,
        Some(false),
    ];
    let parent_overrides = [
        Some(false),
        Some(true),
        None,
        Some(true),
        None,
        Some(false),
        Some(true),
    ];
    let preset_overrides = [
        Some(false),
        Some(false),
        Some(true),
        Some(false),
        Some(false),
        Some(true),
        Some(true),
    ];
    let mut stylesheet_objects = vec![
        {
            let mut style = object(
                SHARED_STYLE_ID,
                TABLE_STYLE_MESSAGE_TYPE,
                style_payload(
                    SHARED_STYLE_ID,
                    Some(PARENT_STYLE_ID),
                    direct_overrides,
                    with_unknown_group,
                )?,
                &[PARENT_STYLE_ID, STYLESHEET_ID],
            )?;
            style.archive_info.message_infos[0].field_infos.extend([
                field_reference(
                    vec![TABLE_STYLE_SUPER_FIELD, TABLE_STYLE_PARENT_FIELD],
                    &[PARENT_STYLE_ID],
                ),
                field_reference(
                    vec![TABLE_STYLE_SUPER_FIELD, TABLE_STYLE_STYLESHEET_FIELD],
                    &[STYLESHEET_ID],
                ),
            ]);
            style
        },
        {
            let mut style = object(
                PARENT_STYLE_ID,
                TABLE_STYLE_MESSAGE_TYPE,
                style_payload(PARENT_STYLE_ID, None, parent_overrides, false)?,
                &[STYLESHEET_ID],
            )?;
            style.archive_info.message_infos[0]
                .field_infos
                .push(field_reference(
                    vec![TABLE_STYLE_SUPER_FIELD, TABLE_STYLE_STYLESHEET_FIELD],
                    &[STYLESHEET_ID],
                ));
            style
        },
        {
            let mut style = object(
                PRESET_STYLE_ID,
                TABLE_STYLE_MESSAGE_TYPE,
                style_payload(PRESET_STYLE_ID, None, preset_overrides, false)?,
                &[STYLESHEET_ID],
            )?;
            style.archive_info.message_infos[0]
                .field_infos
                .push(field_reference(
                    vec![TABLE_STYLE_SUPER_FIELD, TABLE_STYLE_STYLESHEET_FIELD],
                    &[STYLESHEET_ID],
                ));
            style
        },
        object(
            PRESET_ID,
            TABLE_STYLE_PRESET_MESSAGE_TYPE,
            preset_payload(),
            &[NETWORK_ID],
        )?,
        object(
            NETWORK_ID,
            TABLE_STYLE_NETWORK_MESSAGE_TYPE,
            network_payload(),
            &[PRESET_STYLE_ID; 9],
        )?,
    ];
    stylesheet_objects.push({
        let mut registry = object(
            STYLESHEET_ID,
            STYLESHEET_MESSAGE_TYPE,
            stylesheet_payload(),
            &[SHARED_STYLE_ID, PARENT_STYLE_ID, PRESET_STYLE_ID],
        )?;
        registry.archive_info.message_infos[0]
            .field_infos
            .push(field_reference(
                vec![1],
                &[SHARED_STYLE_ID, PARENT_STYLE_ID, PRESET_STYLE_ID],
            ));
        registry
    });

    let document_component = SnappyStream::compress(
        &Archive {
            objects: document_objects,
        }
        .to_bytes(Default::default())?,
        Default::default(),
    )?;
    let model_component = SnappyStream::compress(
        &Archive {
            objects: model_objects,
        }
        .to_bytes(Default::default())?,
        Default::default(),
    )?;
    let stylesheet_component = SnappyStream::compress(
        &Archive {
            objects: stylesheet_objects,
        }
        .to_bytes(Default::default())?,
        Default::default(),
    )?;
    let metadata_component = SnappyStream::compress(
        &Archive {
            objects: vec![object(
                METADATA_OBJECT_ID,
                METADATA_MESSAGE_TYPE,
                metadata_payload()?,
                &[],
            )?],
        }
        .to_bytes(Default::default())?,
        Default::default(),
    )?;

    let mut members: Vec<(&str, &[u8])> = vec![
        (SENTINEL_MEMBER, b"unrelated appearance sentinel"),
        (DOCUMENT_MEMBER, document_component.as_slice()),
        (MODEL_MEMBER, model_component.as_slice()),
        (STYLESHEET_MEMBER, stylesheet_component.as_slice()),
        (METADATA_MEMBER, metadata_component.as_slice()),
    ];
    members.extend(
        PREVIEWS
            .into_iter()
            .map(|name| (name, b"appearance preview".as_slice())),
    );
    Ok(litchi_iwa_archive::package::to_bytes(
        members,
        Limits::default(),
    )?)
}

fn exact_bytes(package: &Package) -> TestResult<Vec<u8>> {
    let mut bytes = Vec::new();
    package.write_to(&mut bytes)?;
    Ok(bytes)
}

fn member_bytes(source: &[u8], name: &str) -> TestResult<Vec<u8>> {
    Ok(Catalog::from_bytes(source, Default::default())?
        .iter()
        .find(|entry| entry.name() == name)
        .ok_or_else(|| io::Error::other(format!("missing member {name}")))?
        .data()
        .to_vec())
}

fn member_archive(source: &[u8], name: &str) -> TestResult<Archive> {
    Ok(Archive::parse(
        SnappyStream::decompress(&member_bytes(source, name)?, Default::default())?.as_bytes(),
        Default::default(),
    )?)
}

fn replace_member_archive(
    source: &[u8],
    name: &str,
    mutate: impl FnOnce(&mut Archive) -> TestResult,
) -> TestResult<Vec<u8>> {
    let catalog = Catalog::from_bytes(source, Default::default())?;
    let mut archive = member_archive(source, name)?;
    mutate(&mut archive)?;
    let replacement =
        SnappyStream::compress(&archive.to_bytes(Default::default())?, Default::default())?;
    Ok(catalog.reassemble_to_bytes(&[EntryEdit::new(name, &replacement)], Limits::default())?)
}

fn rewrite_object_message<F>(
    source: &[u8],
    member: &str,
    identifier: u64,
    rewrite: F,
) -> TestResult<Vec<u8>>
where
    F: FnOnce(&mut RawMessage) -> TestResult,
{
    replace_member_archive(source, member, |archive| {
        let object = archive
            .object_mut(identifier)
            .ok_or_else(|| io::Error::other(format!("missing object {identifier}")))?;
        let message = object
            .messages
            .first_mut()
            .ok_or_else(|| io::Error::other("object has no message"))?;
        let mut replacement = RawMessage {
            type_: message.type_,
            data: message.data.clone(),
        };
        rewrite(&mut replacement)?;
        object.replace_message_preserving_header(0, replacement, Default::default())?;
        Ok(())
    })
}

fn rewrite_model_payload<F>(source: &[u8], identifier: u64, rewrite: F) -> TestResult<Vec<u8>>
where
    F: FnOnce(&mut Vec<u8>) -> TestResult,
{
    rewrite_object_message(source, MODEL_MEMBER, identifier, |message| {
        rewrite(&mut message.data)
    })
}

fn rewrite_style_payload<F>(source: &[u8], identifier: u64, rewrite: F) -> TestResult<Vec<u8>>
where
    F: FnOnce(&mut Vec<u8>) -> TestResult,
{
    rewrite_object_message(source, STYLESHEET_MEMBER, identifier, |message| {
        rewrite(&mut message.data)
    })
}

fn rewrite_archive_info<F>(
    source: &[u8],
    member: &str,
    identifier: u64,
    rewrite: F,
) -> TestResult<Vec<u8>>
where
    F: FnOnce(&mut litchi_iwa_core::MessageInfo),
{
    replace_member_archive(source, member, |archive| {
        let object = archive
            .object_mut(identifier)
            .ok_or_else(|| io::Error::other(format!("missing object {identifier}")))?;
        let info = object
            .archive_info
            .message_infos
            .first_mut()
            .ok_or_else(|| io::Error::other("object has no archive info"))?;
        rewrite(info);
        Ok(())
    })
}

fn replace_model_type(source: &[u8], identifier: u64, type_: u32) -> TestResult<Vec<u8>> {
    rewrite_object_message(source, MODEL_MEMBER, identifier, |message| {
        message.type_ = type_;
        Ok(())
    })
}

fn metadata_payload_from_source(source: &[u8]) -> TestResult<Vec<u8>> {
    let archive = member_archive(source, METADATA_MEMBER)?;
    archive
        .objects
        .iter()
        .find(|object| object.archive_info.identifier == Some(METADATA_OBJECT_ID))
        .and_then(|object| {
            object
                .messages
                .iter()
                .find(|message| message.type_ == METADATA_MESSAGE_TYPE)
        })
        .map(|message| message.data.clone())
        .ok_or_else(|| io::Error::other("metadata payload is missing").into())
}

fn rewrite_metadata<F>(source: &[u8], rewrite: F) -> TestResult<Vec<u8>>
where
    F: FnOnce(&mut tsp::PackageMetadata),
{
    rewrite_object_message(source, METADATA_MEMBER, METADATA_OBJECT_ID, |message| {
        let mut metadata = tsp::PackageMetadata::decode_from_slice(message.data.as_slice())?;
        rewrite(&mut metadata);
        message.data = metadata.encode_to_vec();
        Ok(())
    })
}

fn custom_appearance() -> Appearance {
    Appearance {
        row_banding: Banding::Enabled,
        row_sizing: RowSizing::FitCellContents,
        gridlines: Gridlines {
            body_horizontal: GridlineVisibility::Hidden,
            header_columns_horizontal: GridlineVisibility::Visible,
            body_vertical: GridlineVisibility::Hidden,
            header_rows_vertical: GridlineVisibility::Visible,
            footer_rows_vertical: GridlineVisibility::Hidden,
        },
    }
}

fn direct_appearance() -> Appearance {
    Appearance {
        row_banding: Banding::Enabled,
        row_sizing: RowSizing::FitCellContents,
        gridlines: Gridlines {
            body_horizontal: GridlineVisibility::Hidden,
            header_columns_horizontal: GridlineVisibility::Visible,
            body_vertical: GridlineVisibility::Visible,
            header_rows_vertical: GridlineVisibility::Hidden,
            footer_rows_vertical: GridlineVisibility::Hidden,
        },
    }
}

fn preset_appearance() -> Appearance {
    Appearance {
        row_banding: Banding::Disabled,
        row_sizing: RowSizing::Fixed,
        gridlines: Gridlines {
            body_horizontal: GridlineVisibility::Visible,
            header_columns_horizontal: GridlineVisibility::Hidden,
            body_vertical: GridlineVisibility::Hidden,
            header_rows_vertical: GridlineVisibility::Visible,
            footer_rows_vertical: GridlineVisibility::Visible,
        },
    }
}

fn assert_rejected_atomically(source: &[u8], label: &str) -> TestResult {
    assert_rejected_atomically_at(source, 0, label)
}

fn assert_rejected_atomically_at(source: &[u8], table: usize, label: &str) -> TestResult {
    let Ok(package) = Package::from_bytes(source) else {
        return Ok(());
    };
    let before = exact_bytes(&package)?;
    let result = package
        .edit_slide_table_appearance(0usize, table)
        .and_then(|edit| edit.set(custom_appearance()).commit());
    assert!(
        result.is_err(),
        "hostile appearance graph was accepted: {label}"
    );
    assert_eq!(exact_bytes(&package)?, before);
    Ok(())
}

fn member_names(source: &[u8]) -> TestResult<Vec<String>> {
    let mut names = Catalog::from_bytes(source, Default::default())?
        .iter()
        .map(|entry| entry.name().to_owned())
        .collect::<Vec<_>>();
    names.sort_unstable();
    Ok(names)
}

fn common_changed_member_names(source: &[u8], target: &[u8]) -> TestResult<Vec<String>> {
    let source_names = member_names(source)?;
    let target_names = member_names(target)?;
    let mut changed = Vec::new();
    for name in source_names {
        if target_names.binary_search(&name).is_ok()
            && member_bytes(source, &name)? != member_bytes(target, &name)?
        {
            changed.push(name);
        }
    }
    changed.sort_unstable();
    Ok(changed)
}

fn assert_unaffected_members_exact(source: &[u8], target: &[u8], names: &[&str]) -> TestResult {
    for name in names {
        assert_eq!(
            member_bytes(source, name)?,
            member_bytes(target, name)?,
            "member {name} changed"
        );
    }
    Ok(())
}

fn assert_send_sync_debug<T: Send + Sync + std::fmt::Debug>() {}

#[test]
fn typed_selectors_effective_values_and_z_order_are_publicly_stable() -> TestResult {
    let source = synthetic_package(false, false)?;
    let package = Package::from_bytes(&source)?;

    assert_eq!(
        package.slide_table_appearance(
            SlideSelector::name("Appearance Tables"),
            TableSelector::index(0)
        )?,
        direct_appearance()
    );
    assert_eq!(
        package.slide_table_appearance(SlideSelector::index(0), TableSelector::index(1))?,
        direct_appearance()
    );
    assert_eq!(
        package.slide_table_appearance(SlideSelector::index(0), TableSelector::index(2))?,
        preset_appearance()
    );
    assert_eq!(
        package.slide_table_appearance(SlideSelector::index(0), TableSelector::index(3))?,
        Appearance::default()
    );
    assert!(
        package
            .slide_table_appearance(0usize, TableSelector::index(4))
            .is_err()
    );
    assert!(SlideSelector::try_name("").is_err());
    Ok(())
}

#[test]
fn appearance_reads_follow_selector_order() -> TestResult {
    let source = synthetic_package(false, false)?;
    let package = Package::from_bytes(&source)?;
    let expected = [
        direct_appearance(),
        direct_appearance(),
        preset_appearance(),
        Appearance::default(),
    ];
    for (table, expected) in expected.into_iter().enumerate() {
        assert_eq!(
            package.slide_table_appearance(0usize, table)?,
            expected,
            "appearance diverged at table position {table}"
        );
    }
    Ok(())
}

#[test]
fn appearance_read_rejects_a_malformed_preset_chain() -> TestResult {
    let source = rewrite_style_payload(
        &synthetic_package(false, false)?,
        PRESET_STYLE_ID,
        |payload| {
            *payload = style_payload(PRESET_STYLE_ID, Some(9_999), [Some(true); 7], false)?;
            Ok(())
        },
    )?;
    let package = Package::from_bytes(&source)?;
    assert!(package.slide_table_appearance(0usize, 0usize).is_err());
    Ok(())
}

#[test]
fn direct_preset_and_default_resolution_preserve_precedence() -> TestResult {
    let source = synthetic_package(false, false)?;
    let malformed_preset = rewrite_model_payload(&source, TABLE_MODEL_IDS[0], |payload| {
        append_length_delimited_field(
            payload,
            TABLE_MODEL_PRESET_FIELD,
            &reference_payload(9_999),
            litchi_iwa_common::WireLimits::DEFAULT,
        )?;
        Ok(())
    })?;
    let package = Package::from_bytes(&malformed_preset)?;
    assert_eq!(
        package.slide_table_appearance(0usize, 0usize)?,
        direct_appearance(),
        "direct style must win over an unavailable preset"
    );

    let missing_parent = rewrite_style_payload(&source, SHARED_STYLE_ID, |payload| {
        let replacement = style_payload(SHARED_STYLE_ID, Some(9_999), [Some(true); 7], false)?;
        *payload = replacement;
        Ok(())
    })?;
    let package = Package::from_bytes(&missing_parent)?;
    assert!(package.slide_table_appearance(0usize, 0usize).is_err());

    let cycle = rewrite_style_payload(&source, PARENT_STYLE_ID, |payload| {
        *payload = style_payload(
            PARENT_STYLE_ID,
            Some(SHARED_STYLE_ID),
            [Some(false); 7],
            false,
        )?;
        Ok(())
    })?;
    let package = Package::from_bytes(&cycle)?;
    assert!(package.slide_table_appearance(0usize, 0usize).is_err());
    Ok(())
}

#[test]
fn unknown_groups_are_admitted_for_read_and_source_remains_exact() -> TestResult {
    let source = synthetic_package(false, true)?;
    let package = Package::from_bytes(&source)
        .map_err(|error| io::Error::other(format!("producer-shape ingress: {error:?}")))?;
    assert_eq!(
        package
            .slide_table_appearance(0usize, 0usize)
            .map_err(|error| io::Error::other(format!("producer-shape read: {error:?}")))?,
        direct_appearance()
    );
    assert_eq!(exact_bytes(&package)?, source);
    Ok(())
}

#[test]
fn changed_appearance_cows_shared_style_and_preserves_locality() -> TestResult {
    let source = synthetic_package(false, true)?;
    let package = Package::from_bytes(&source)?;
    let before = package.slide_table_appearance(0usize, 0usize)?;
    let commit = package
        .edit_slide_table_appearance(0usize, 0usize)?
        .set(custom_appearance())
        .commit()
        .map_err(|error| io::Error::other(format!("producer-shape commit: {error:?}")))?;
    let target = exact_bytes(commit.package())?;
    assert_eq!(
        commit.package().slide_table_appearance(0usize, 0usize)?,
        custom_appearance()
    );
    assert_eq!(
        commit.package().slide_table_appearance(0usize, 1usize)?,
        before
    );
    assert_eq!(
        commit.package().slide_table_appearance(0usize, 2usize)?,
        preset_appearance()
    );
    let target_styles = member_archive(&target, STYLESHEET_MEMBER)?;
    let fresh_style = target_styles
        .objects
        .iter()
        .find(|object| {
            object.messages.iter().any(|message| {
                message.type_ == TABLE_STYLE_MESSAGE_TYPE
                    && ![SHARED_STYLE_ID, PARENT_STYLE_ID, PRESET_STYLE_ID]
                        .contains(&object.archive_info.identifier.unwrap_or(0))
            })
        })
        .ok_or_else(|| io::Error::other("missing fresh COW style"))?;
    let fresh_info = fresh_style
        .archive_info
        .message_infos
        .iter()
        .find(|info| info.type_ == TABLE_STYLE_MESSAGE_TYPE)
        .ok_or_else(|| io::Error::other("missing fresh style ArchiveInfo"))?;
    assert_eq!(
        fresh_info.object_references,
        [SHARED_STYLE_ID, STYLESHEET_ID]
    );
    assert_eq!(fresh_info.field_infos.len(), 2);
    assert_eq!(
        fresh_info.field_infos[0].path.as_slice(),
        [TABLE_STYLE_SUPER_FIELD, TABLE_STYLE_PARENT_FIELD]
    );
    assert_eq!(
        fresh_info.field_infos[0].object_references,
        [SHARED_STYLE_ID]
    );
    assert_eq!(
        fresh_info.field_infos[1].path.as_slice(),
        [TABLE_STYLE_SUPER_FIELD, TABLE_STYLE_STYLESHEET_FIELD]
    );
    assert_eq!(fresh_info.field_infos[1].object_references, [STYLESHEET_ID]);
    let source_names = member_names(&source)?;
    let target_names = member_names(&target)?;
    let mut expected_target_names = vec![
        SENTINEL_MEMBER,
        DOCUMENT_MEMBER,
        MODEL_MEMBER,
        STYLESHEET_MEMBER,
        METADATA_MEMBER,
    ]
    .into_iter()
    .map(str::to_owned)
    .collect::<Vec<_>>();
    expected_target_names.sort_unstable();
    assert_eq!(target_names, expected_target_names);
    let removed_names = source_names
        .iter()
        .filter(|name| target_names.binary_search(name).is_err())
        .cloned()
        .collect::<Vec<_>>();
    let mut expected_removed_names = PREVIEWS.into_iter().map(str::to_owned).collect::<Vec<_>>();
    expected_removed_names.sort_unstable();
    assert_eq!(removed_names, expected_removed_names);
    assert_eq!(
        common_changed_member_names(&source, &target)?,
        vec![
            MODEL_MEMBER.to_owned(),
            STYLESHEET_MEMBER.to_owned(),
            METADATA_MEMBER.to_owned(),
        ]
    );
    assert_unaffected_members_exact(&source, &target, &[DOCUMENT_MEMBER, SENTINEL_MEMBER])?;
    for preview in PREVIEWS {
        assert!(
            Catalog::from_bytes(&target, Default::default())?
                .iter()
                .all(|entry| entry.name() != preview)
        );
    }
    assert_ne!(
        member_bytes(&source, MODEL_MEMBER)?,
        member_bytes(&target, MODEL_MEMBER)?
    );
    assert_ne!(
        member_bytes(&source, STYLESHEET_MEMBER)?,
        member_bytes(&target, STYLESHEET_MEMBER)?
    );
    assert_ne!(
        member_bytes(&source, METADATA_MEMBER)?,
        member_bytes(&target, METADATA_MEMBER)?
    );
    assert!(commit.diagnostics().changed());
    assert!(commit.diagnostics().full_reparse_performed());
    let inverse = commit.patch().inverse();
    let restored = commit.package().apply_slide_table_appearance(&inverse)?;
    let restored_bytes = exact_bytes(restored.package())?;
    assert_eq!(restored_bytes, source);
    assert_eq!(member_names(&restored_bytes)?, source_names);
    Ok(())
}

#[test]
fn no_op_is_exact_and_apply_conflict_is_source_bound() -> TestResult {
    let source = synthetic_package(false, false)?;
    let package = Package::from_bytes(&source)?;
    let appearance = package.slide_table_appearance(0usize, 0usize)?;
    let edit = package.edit_slide_table_appearance(0usize, 0usize)?;
    assert!(format!("{edit:?}").contains("has_selection: false"));
    assert_eq!(edit.before()?, appearance);
    assert!(format!("{edit:?}").contains("has_selection: true"));
    let commit = edit.set(appearance).commit()?;
    assert!(commit.patch().is_noop());
    assert!(!commit.diagnostics().changed());
    assert_eq!(exact_bytes(commit.package())?, source);

    let changed = Package::from_bytes(&source)?
        .edit_slide_table_appearance(0usize, 0usize)?
        .set(custom_appearance())
        .commit()?;
    let unrelated = Catalog::from_bytes(&source, Default::default())?.reassemble_to_bytes(
        &[EntryEdit::new(SENTINEL_MEMBER, b"a different sentinel")],
        Limits::default(),
    )?;
    let unrelated_package = Package::from_bytes(&unrelated)?;
    assert!(matches!(
        unrelated_package.apply_slide_table_appearance(changed.patch()),
        Err(Error::PatchConflict)
    ));
    Ok(())
}

#[test]
fn locked_table_allows_noop_but_refuses_changed_source_atomically() -> TestResult {
    let source = synthetic_package(true, false)?;
    let package = Package::from_bytes(&source)?;
    let before = package.slide_table_appearance(0usize, 0usize)?;
    let noop = package
        .edit_slide_table_appearance(0usize, 0usize)?
        .set(before)
        .commit()?;
    assert!(noop.patch().is_noop());
    assert_eq!(exact_bytes(noop.package())?, source);
    assert_rejected_atomically(&source, "locked table")?;
    Ok(())
}

#[test]
fn malformed_role_and_archive_info_routes_fail_closed_atomically() -> TestResult {
    let source = synthetic_package(false, false)?;
    let duplicate_style = rewrite_style_payload(&source, SHARED_STYLE_ID, |payload| {
        append_varint_field(payload, TABLE_STYLE_OVERRIDE_COUNT_FIELD, 7)?;
        Ok(())
    })?;
    assert_rejected_atomically(&duplicate_style, "duplicate style field")?;

    let duplicate_model_style = rewrite_model_payload(&source, TABLE_MODEL_IDS[0], |payload| {
        append_length_delimited_field(
            payload,
            TABLE_MODEL_STYLE_FIELD,
            &reference_payload(SHARED_STYLE_ID),
            litchi_iwa_common::WireLimits::DEFAULT,
        )?;
        Ok(())
    })?;
    assert_rejected_atomically(&duplicate_model_style, "duplicate model style edge")?;

    let wrong_style_role =
        replace_model_type(&source, TABLE_MODEL_IDS[0], TABLE_STYLE_MESSAGE_TYPE)?;
    assert_rejected_atomically(&wrong_style_role, "model/style role alias")?;

    let missing_archive_edge =
        rewrite_archive_info(&source, MODEL_MEMBER, TABLE_MODEL_IDS[0], |info| {
            info.object_references.clear();
            info.field_infos.clear();
        })?;
    assert_rejected_atomically(&missing_archive_edge, "missing style ArchiveInfo edge")?;
    Ok(())
}

#[test]
fn duplicate_style_parent_field_without_stylesheet_field_is_rejected_atomically() -> TestResult {
    let source = synthetic_package(false, false)?;
    let duplicate_parent =
        rewrite_archive_info(&source, STYLESHEET_MEMBER, SHARED_STYLE_ID, |info| {
            info.field_infos = vec![
                field_reference(
                    vec![TABLE_STYLE_SUPER_FIELD, TABLE_STYLE_PARENT_FIELD],
                    &[PARENT_STYLE_ID],
                ),
                field_reference(
                    vec![TABLE_STYLE_SUPER_FIELD, TABLE_STYLE_PARENT_FIELD],
                    &[PARENT_STYLE_ID],
                ),
            ];
        })?;
    assert_rejected_atomically(
        &duplicate_parent,
        "duplicate style parent field without stylesheet field",
    )?;
    Ok(())
}

#[test]
fn broad_native_archive_metadata_and_omitted_false_flags_roundtrip_exactly() -> TestResult {
    let source = synthetic_package(false, false)?;
    let source = rewrite_archive_info(&source, DOCUMENT_MEMBER, SLIDE_ID, |info| {
        info.object_references.push(SHOW_ID);
        let mut unrelated = FieldInfo::new(
            litchi_iwa_core::FieldPath::new(vec![45], litchi_iwa_core::Limits::default()).unwrap(),
            litchi_iwa_core::Limits::default(),
        )
        .unwrap();
        unrelated.r#type = Some(FieldType::Message);
        info.field_infos = vec![unrelated];
    })?;
    let source = rewrite_archive_info(&source, DOCUMENT_MEMBER, TABLE_INFO_IDS[0], |info| {
        info.object_references.push(SHOW_ID);
        let mut unrelated = FieldInfo::new(
            litchi_iwa_core::FieldPath::new(vec![10], litchi_iwa_core::Limits::default()).unwrap(),
            litchi_iwa_core::Limits::default(),
        )
        .unwrap();
        unrelated.r#type = Some(FieldType::Message);
        info.field_infos = vec![unrelated];
    })?;
    let source = rewrite_archive_info(&source, MODEL_MEMBER, TABLE_MODEL_IDS[0], |info| {
        info.object_references.push(SHOW_ID);
        info.object_references.push(NON_TABLE_DRAWABLE_ID);
        let mut unrelated = FieldInfo::new(
            litchi_iwa_core::FieldPath::new(vec![70], litchi_iwa_core::Limits::default()).unwrap(),
            litchi_iwa_core::Limits::default(),
        )
        .unwrap();
        unrelated.r#type = Some(FieldType::Message);
        unrelated.object_references.push(NON_TABLE_DRAWABLE_ID);
        info.field_infos = vec![unrelated];
    })?;
    let source = rewrite_archive_info(&source, STYLESHEET_MEMBER, SHARED_STYLE_ID, |info| {
        info.object_references.clear();
        info.field_infos.clear();
    })?;
    let source = rewrite_archive_info(&source, STYLESHEET_MEMBER, STYLESHEET_ID, |info| {
        info.object_references
            .retain(|identifier| *identifier != PRESET_STYLE_ID);
        info.object_references.push(NON_TABLE_DRAWABLE_ID);
        let mut unrelated = FieldInfo::new(
            litchi_iwa_core::FieldPath::new(vec![14], litchi_iwa_core::Limits::default()).unwrap(),
            litchi_iwa_core::Limits::default(),
        )
        .unwrap();
        unrelated.r#type = Some(FieldType::Message);
        unrelated.object_references.push(NON_TABLE_DRAWABLE_ID);
        info.field_infos = vec![unrelated];
    })?;
    let source = rewrite_metadata(&source, |metadata| {
        if let Some(component) = metadata
            .components
            .iter_mut()
            .find(|component| component.identifier == 300)
        {
            component
                .object_uuid_map_entries
                .retain(|entry| entry.identifier != STYLESHEET_ID);
        }
        if let Some(component) = metadata
            .components
            .iter_mut()
            .find(|component| component.identifier == 200)
        {
            if let Some(edge) = component.external_references.iter_mut().find(|edge| {
                edge.component_identifier == 300 && edge.object_identifier == Some(SHARED_STYLE_ID)
            }) {
                edge.is_weak = None;
            }
        }
    })?;

    let package = Package::from_bytes(&source)?;
    assert_eq!(
        package.slide_table_appearance(0usize, 0usize)?,
        direct_appearance()
    );
    let changed = package
        .edit_slide_table_appearance(0usize, 0usize)?
        .set(custom_appearance())
        .commit()?;
    assert_eq!(
        changed.package().slide_table_appearance(0usize, 0usize)?,
        custom_appearance()
    );
    let changed_bytes = exact_bytes(changed.package())?;
    let changed_styles = member_archive(&changed_bytes, STYLESHEET_MEMBER)?;
    let fresh_style = changed_styles
        .objects
        .iter()
        .find(|object| {
            object.messages.iter().any(|message| {
                message.type_ == TABLE_STYLE_MESSAGE_TYPE
                    && ![SHARED_STYLE_ID, PARENT_STYLE_ID, PRESET_STYLE_ID]
                        .contains(&object.archive_info.identifier.unwrap_or(0))
            })
        })
        .ok_or_else(|| io::Error::other("missing omitted-metadata COW style"))?;
    let fresh_info = fresh_style
        .archive_info
        .message_infos
        .iter()
        .find(|info| info.type_ == TABLE_STYLE_MESSAGE_TYPE)
        .ok_or_else(|| io::Error::other("missing omitted-metadata COW ArchiveInfo"))?;
    assert!(fresh_info.object_references.is_empty());
    assert!(fresh_info.field_infos.is_empty());
    let restored = changed
        .package()
        .apply_slide_table_appearance(&changed.patch().inverse())?;
    assert_eq!(exact_bytes(restored.package())?, source);
    Ok(())
}

#[test]
fn preset_and_network_archive_reference_shapes_are_exact() -> TestResult {
    let source = synthetic_package(false, false)?;

    let missing_preset_network =
        rewrite_archive_info(&source, STYLESHEET_MEMBER, PRESET_ID, |info| {
            info.object_references.clear();
        })?;
    assert_rejected_atomically_at(
        &missing_preset_network,
        2,
        "missing preset network aggregate reference",
    )?;

    let extra_network_style =
        rewrite_archive_info(&source, STYLESHEET_MEMBER, NETWORK_ID, |info| {
            info.object_references.push(SHARED_STYLE_ID);
        })?;
    assert_rejected_atomically_at(
        &extra_network_style,
        2,
        "extra network style aggregate reference",
    )?;

    let wrong_network_field =
        rewrite_archive_info(&source, STYLESHEET_MEMBER, NETWORK_ID, |info| {
            info.field_infos
                .push(field_reference(vec![8], &[PRESET_STYLE_ID]));
        })?;
    assert_rejected_atomically_at(
        &wrong_network_field,
        2,
        "unexpected network field reference",
    )?;
    Ok(())
}

#[test]
fn stale_same_component_style_stylesheet_edge_is_rejected_atomically() -> TestResult {
    let source = synthetic_package(false, false)?;
    let stale_edge = rewrite_metadata(&source, |metadata| {
        if let Some(component) = metadata
            .components
            .iter_mut()
            .find(|component| component.identifier == 300)
        {
            component
                .external_references
                .push(tsp::ComponentExternalReference {
                    component_identifier: 300,
                    object_identifier: Some(STYLESHEET_ID),
                    is_weak: Some(false),
                });
        }
    })?;
    assert_rejected_atomically(&stale_edge, "stale same-component style stylesheet edge")?;
    Ok(())
}

#[test]
fn unrelated_archive_field_and_data_references_are_authoritative() -> TestResult {
    let source = synthetic_package(false, false)?;

    let undeclared_field_reference =
        rewrite_archive_info(&source, MODEL_MEMBER, TABLE_MODEL_IDS[0], |info| {
            let mut field = FieldInfo::new(
                litchi_iwa_core::FieldPath::new(vec![70], litchi_iwa_core::Limits::default())
                    .unwrap(),
                litchi_iwa_core::Limits::default(),
            )
            .unwrap();
            field.r#type = Some(FieldType::Message);
            field.object_references.push(9_999_999);
            info.field_infos.push(field);
        })?;
    assert_rejected_atomically(
        &undeclared_field_reference,
        "unresolved unrelated FieldInfo reference",
    )?;

    let unresolved_aggregate_reference =
        rewrite_archive_info(&source, MODEL_MEMBER, TABLE_MODEL_IDS[0], |info| {
            info.object_references.push(9_999_999);
        })?;
    assert_rejected_atomically(
        &unresolved_aggregate_reference,
        "unresolved unrelated aggregate reference",
    )?;

    let unregistered_data_reference =
        rewrite_archive_info(&source, MODEL_MEMBER, TABLE_MODEL_IDS[0], |info| {
            info.data_references.push(9_999_998);
        })?;
    assert_rejected_atomically(
        &unregistered_data_reference,
        "ArchiveInfo data reference absent from current Metadata",
    )?;
    Ok(())
}

#[test]
fn component_external_edges_are_complete_current_and_object_specific() -> TestResult {
    let source = synthetic_package(false, false)?;

    let wildcard = rewrite_metadata(&source, |metadata| {
        if let Some(component) = metadata
            .components
            .iter_mut()
            .find(|component| component.identifier == 200)
        {
            component
                .external_references
                .push(tsp::ComponentExternalReference {
                    component_identifier: 300,
                    object_identifier: None,
                    is_weak: Some(false),
                });
        }
    })?;
    assert_rejected_atomically(&wildcard, "wildcard model-to-style component edge")?;

    let duplicate = rewrite_metadata(&source, |metadata| {
        if let Some(component) = metadata
            .components
            .iter_mut()
            .find(|component| component.identifier == 200)
        {
            component
                .external_references
                .push(tsp::ComponentExternalReference {
                    component_identifier: 300,
                    object_identifier: Some(PARENT_STYLE_ID),
                    is_weak: Some(false),
                });
        }
    })?;
    assert_rejected_atomically(&duplicate, "duplicate model component object edge")?;

    let weak_sibling = rewrite_metadata(&source, |metadata| {
        if let Some(component) = metadata
            .components
            .iter_mut()
            .find(|component| component.identifier == 200)
            && let Some(edge) = component.external_references.iter_mut().find(|edge| {
                edge.component_identifier == 300 && edge.object_identifier == Some(PARENT_STYLE_ID)
            })
        {
            edge.is_weak = Some(true);
        }
    })?;
    assert_rejected_atomically(&weak_sibling, "weak sibling style component edge")?;
    Ok(())
}

#[test]
fn inbound_roles_are_classified_by_the_exact_referencing_message() -> TestResult {
    let source = synthetic_package(false, false)?;
    let mixed_role = replace_member_archive(&source, DOCUMENT_MEMBER, |archive| {
        let mut object = ArchiveObject::new(
            FOREIGN_INBOUND_ID,
            vec![
                RawMessage {
                    type_: 9_999,
                    data: vec![0x08, 0x01],
                },
                RawMessage {
                    type_: TABLE_STYLE_MESSAGE_TYPE,
                    data: style_payload(FOREIGN_INBOUND_ID, None, [None; 7], false)?,
                },
            ],
            Default::default(),
        )?;
        object.archive_info.message_infos[0]
            .object_references
            .push(SHARED_STYLE_ID);
        archive.objects.push(object);
        Ok(())
    })?;
    assert_rejected_atomically(
        &mixed_role,
        "wrong-type message on a mixed-role object references the selected style",
    )?;
    Ok(())
}

#[test]
fn surviving_style_uuid_ownership_accepts_unregistered_registry_and_rejects_conflicts() -> TestResult
{
    let source = synthetic_package(false, false)?;

    let duplicate_parent_uuid = rewrite_metadata(&source, |metadata| {
        if let Some(component) = metadata
            .components
            .iter_mut()
            .find(|component| component.identifier == 300)
        {
            component
                .object_uuid_map_entries
                .push(uuid_entry(PARENT_STYLE_ID));
        }
    })?;
    assert_rejected_atomically(
        &duplicate_parent_uuid,
        "duplicate current inherited style UUID",
    )?;

    let missing_model_uuid = rewrite_metadata(&source, |metadata| {
        if let Some(component) = metadata
            .components
            .iter_mut()
            .find(|component| component.identifier == 200)
        {
            component
                .object_uuid_map_entries
                .retain(|entry| entry.identifier != TABLE_MODEL_IDS[0]);
        }
    })?;
    assert_rejected_atomically(&missing_model_uuid, "missing current model UUID")?;

    let missing_stylesheet_uuid = rewrite_metadata(&source, |metadata| {
        if let Some(component) = metadata
            .components
            .iter_mut()
            .find(|component| component.identifier == 300)
        {
            component
                .object_uuid_map_entries
                .retain(|entry| entry.identifier != STYLESHEET_ID);
        }
    })?;
    let package = Package::from_bytes(&missing_stylesheet_uuid)?;
    let changed = package
        .edit_slide_table_appearance(0usize, 0usize)?
        .set(custom_appearance())
        .commit()?;
    assert_eq!(
        changed.package().slide_table_appearance(0usize, 0usize)?,
        custom_appearance()
    );

    let versioned_model_uuid = rewrite_metadata(&source, |metadata| {
        metadata.versioned_components.push(tsp::ComponentInfo {
            identifier: 400,
            preferred_locator: "HistoricalModel".to_owned(),
            locator: Some("HistoricalModel".to_owned()),
            object_uuid_map_entries: vec![uuid_entry(TABLE_MODEL_IDS[0])],
            ..Default::default()
        });
    })?;
    assert_rejected_atomically(&versioned_model_uuid, "versioned model UUID")?;

    let versioned_stylesheet_uuid = rewrite_metadata(&source, |metadata| {
        metadata.versioned_components.push(tsp::ComponentInfo {
            identifier: 401,
            preferred_locator: "HistoricalStylesheet".to_owned(),
            locator: Some("HistoricalStylesheet".to_owned()),
            object_uuid_map_entries: vec![uuid_entry(STYLESHEET_ID)],
            ..Default::default()
        });
    })?;
    assert_rejected_atomically(&versioned_stylesheet_uuid, "versioned stylesheet UUID")?;

    let versioned_parent_uuid = rewrite_metadata(&source, |metadata| {
        metadata.versioned_components.push(tsp::ComponentInfo {
            identifier: 402,
            preferred_locator: "HistoricalParentStyle".to_owned(),
            locator: Some("HistoricalParentStyle".to_owned()),
            object_uuid_map_entries: vec![uuid_entry(PARENT_STYLE_ID)],
            ..Default::default()
        });
    })?;
    assert_rejected_atomically(&versioned_parent_uuid, "versioned inherited style UUID")?;
    Ok(())
}

#[test]
fn missing_stylesheet_metadata_and_foreign_inbound_are_atomic() -> TestResult {
    let source = synthetic_package(false, false)?;
    let missing_metadata = Catalog::from_bytes(&source, Default::default())?
        .reassemble_with_deletions_to_bytes(&[], &[METADATA_MEMBER], Limits::default())?;
    assert_rejected_atomically(&missing_metadata, "missing PackageMetadata")?;

    let missing_style = replace_member_archive(&source, STYLESHEET_MEMBER, |archive| {
        archive
            .objects
            .retain(|object| object.archive_info.identifier != Some(SHARED_STYLE_ID));
        Ok(())
    })?;
    assert_rejected_atomically(&missing_style, "missing selected style")?;

    let foreign = replace_member_archive(&source, DOCUMENT_MEMBER, |archive| {
        archive.objects.push(object(
            FOREIGN_INBOUND_ID,
            9_999,
            vec![0x08, 0x01],
            &[SHARED_STYLE_ID],
        )?);
        Ok(())
    })?;
    assert_rejected_atomically(&foreign, "foreign inbound style owner")?;
    Ok(())
}

#[test]
fn metadata_uuid_and_locator_collisions_fail_before_publication() -> TestResult {
    let source = synthetic_package(false, false)?;
    let missing_uuid = rewrite_metadata(&source, |metadata| {
        if let Some(component) = metadata
            .components
            .iter_mut()
            .find(|component| component.identifier == 300)
        {
            component
                .object_uuid_map_entries
                .retain(|entry| entry.identifier != SHARED_STYLE_ID);
        }
    })?;
    assert_rejected_atomically(&missing_uuid, "missing current style UUID")?;

    let locator_disagreement = rewrite_metadata(&source, |metadata| {
        if let Some(component) = metadata
            .components
            .iter_mut()
            .find(|component| component.identifier == 300)
        {
            component.locator = Some("CalculationEngine".to_owned());
        }
    })?;
    assert_rejected_atomically(&locator_disagreement, "metadata locator disagreement")?;

    let stale_payload = metadata_payload_from_source(&source)?;
    assert!(!stale_payload.is_empty());
    Ok(())
}

#[test]
fn finite_semantic_limits_refuse_before_candidate_publication() -> TestResult {
    // Variation work is private to the prepared rewrite and has no public
    // OpenOptions/SemanticLimits setter, so a deterministic max-minus-one
    // variation case is not caller-accessible at this integration boundary.
    let source = synthetic_package(false, false)?;
    let mut saw_limit = false;
    for references in 1..=64 {
        let semantic = SemanticLimits::builder()
            .max_references(references)?
            .build()?;
        let options = OpenOptions::new().semantic_limits(semantic);
        let Ok(package) = Package::from_bytes_with_options(&source, options) else {
            continue;
        };
        let before = exact_bytes(&package)?;
        let result = package
            .edit_slide_table_appearance(0usize, 0usize)
            .and_then(|edit| edit.set(custom_appearance()).commit());
        if matches!(result, Err(Error::Limit { .. })) {
            assert_eq!(exact_bytes(&package)?, before);
            saw_limit = true;
            break;
        }
    }
    assert!(saw_limit, "semantic reference limit never reached");
    Ok(())
}

#[test]
fn transaction_values_are_typed_archive_free_and_redacted() {
    assert_send_sync_debug::<Edit<'static>>();
    assert_send_sync_debug::<Patch>();
    assert_send_sync_debug::<Commit>();
    assert_send_sync_debug::<Diagnostics>();
    assert_send_sync_debug::<Error>();
    assert_send_sync_debug::<LimitKind>();
    assert_send_sync_debug::<Path>();
    let appearance = custom_appearance();
    let debug = format!("{appearance:?}");
    assert!(!debug.contains("Archive"));
    assert!(!debug.contains("RawMessage"));
    assert!(!debug.contains("CalculationEngine"));
}

fn reference_payload(identifier: u64) -> Vec<u8> {
    let mut payload = Vec::new();
    append_varint_field(&mut payload, 1, identifier).expect("Vec cannot fail");
    payload
}

const NATIVE_CELLS: &[u8] =
    include_bytes!("../../../test-data/iwork/keynote/slide-table-read-native.key");

#[test]
fn table_reads_validate_partial_storage_declarations_without_allowing_edits() -> TestResult {
    let expected = Package::from_bytes(NATIVE_CELLS)?.text()?;
    let with_field = |ids: &[u64]| {
        replace_member_archive(NATIVE_CELLS, MODEL_MEMBER, |archive| {
            let model = archive.object_mut(2_653_184).unwrap();
            let info = &mut model.archive_info.message_infos[0];
            info.field_infos.push(field_reference(vec![4, 4], ids));
            Ok(())
        })
    };
    let source = with_field(&[2_653_156])?;
    let package = Package::from_bytes(&source)?;
    assert_eq!(package.text()?, expected);
    assert!(package.slide_table_cells(0usize, 0usize)?.cell_count() > 0);
    assert!(
        package
            .edit_slide_table_name(0usize, TableSelector::index(0))
            .is_err()
    );
    assert_eq!(exact_bytes(&package)?, source);
    // An empty declaration or a different route in the same aggregate
    // cannot stand in for the string table.
    for ids in [&[][..], &[2_653_157], &[2_653_156, 2_653_156]] {
        let package = Package::from_bytes(&with_field(ids)?)?;
        assert!(matches!(
            package.text(),
            Err(litchi_keynote::ReadError::InvalidFormat(_))
        ));
    }
    Ok(())
}

#[test]
fn optional_local_reference_fields_are_read_without_rewriting_the_slide() -> TestResult {
    let expected = Package::from_bytes(NATIVE_CELLS)?.text()?;
    let slide = rewrite_object_message(
        NATIVE_CELLS,
        "Index/Slide-2652150.iwa",
        2_652_150,
        |message| {
            let mut payload = kn::SlideArchive::decode_from_slice(message.data.as_slice())?;
            payload.owned_drawables.last_mut().unwrap().deprecated_type = Some(6000);
            payload
                .drawables_z_order
                .last_mut()
                .unwrap()
                .deprecated_is_external = Some(false);
            message.data = payload.encode_to_vec();
            Ok(())
        },
    )?;
    let bytes = rewrite_object_message(&slide, MODEL_MEMBER, 2_653_181, |message| {
        let mut info = tst::TableInfoArchive::decode_from_slice(message.data.as_slice())?;
        info.super_.parent.as_mut().unwrap().deprecated_is_external = Some(false);
        info.table_model.deprecated_type = Some(6001);
        info.table_model.deprecated_is_external = Some(false);
        message.data = info.encode_to_vec();
        Ok(())
    })?;
    let package = Package::from_bytes(&bytes)?;
    assert_eq!(package.text()?, expected);
    assert_eq!(exact_bytes(&package)?, bytes);
    // Editing still requires the canonical one-field reference.
    assert!(
        package
            .edit_slide_table_name(0usize, TableSelector::index(0))
            .is_err()
    );
    Ok(())
}

#[test]
fn table_admission_rejects_a_model_edge_to_the_table_info() -> TestResult {
    let bytes = rewrite_object_message(NATIVE_CELLS, MODEL_MEMBER, 2_653_181, |message| {
        let mut info = tst::TableInfoArchive::decode_from_slice(message.data.as_slice())?;
        info.table_model.identifier = 2_653_181;
        message.data = info.encode_to_vec();
        Ok(())
    })?;
    assert!(matches!(
        Package::from_bytes(&bytes)?.text(),
        Err(litchi_keynote::ReadError::InvalidFormat(_))
    ));
    Ok(())
}

#[test]
fn external_table_model_cannot_resolve_to_an_unrelated_local_object() -> TestResult {
    let bytes = rewrite_object_message(NATIVE_CELLS, MODEL_MEMBER, 2_653_181, |message| {
        let mut info = tst::TableInfoArchive::decode_from_slice(message.data.as_slice())?;
        info.table_model.deprecated_is_external = Some(true);
        message.data = info.encode_to_vec();
        Ok(())
    })?;
    assert!(matches!(
        Package::from_bytes(&bytes)?.text(),
        Err(litchi_keynote::ReadError::InvalidFormat(_))
    ));
    Ok(())
}

#[test]
fn slide_text_accepts_independent_reference_declarations_but_checks_ownership() -> TestResult {
    let member = "Index/Slide-2652150.iwa";
    let expected = Package::from_bytes(NATIVE_CELLS)?.text()?;
    assert!(expected.contains("Café 北京"));
    let data = replace_member_archive(NATIVE_CELLS, member, |archive| {
        let slide = archive.object_mut(2_652_150).unwrap();
        let payload = kn::SlideArchive::decode_from_slice(slide.messages[0].data.as_slice())?;
        let info = &mut slide.archive_info.message_infos[0];
        for (field, target) in [
            (1, payload.style),
            (5, payload.title_placeholder.unwrap()),
            (6, payload.body_placeholder.unwrap()),
            (17, payload.template_slide.unwrap()),
            (36, payload.user_defined_guide_storage.unwrap()),
        ] {
            assert!(info.object_references.contains(&target.identifier));
            info.field_infos
                .push(field_reference(vec![field], &[target.identifier]));
        }
        let owned: Vec<_> = payload
            .owned_drawables
            .iter()
            .map(|r| r.identifier)
            .collect();
        info.field_infos.push(field_reference(vec![7], &owned));
        Ok(())
    })?;
    assert_eq!(Package::from_bytes(&data)?.text()?, expected);

    let incomplete = replace_member_archive(&data, member, |archive| {
        let slide = archive.object_mut(2_652_150).unwrap();
        let fields = &mut slide.archive_info.message_infos[0].field_infos;
        fields.last_mut().unwrap().object_references.pop();
        Ok(())
    })?;
    assert!(matches!(
        Package::from_bytes(&incomplete)?.text(),
        Err(litchi_keynote::ReadError::InvalidFormat(_))
    ));
    Ok(())
}

#[test]
fn table_ownership_is_checked_even_without_an_owned_table() -> TestResult {
    for (remove_owned, remove_order, declare) in [
        (true, false, false),
        (true, false, true),
        (false, true, true),
        (true, true, true),
    ] {
        let member = "Index/Slide-2652150.iwa";
        let bytes = replace_member_archive(NATIVE_CELLS, member, |archive| {
            let slide = archive.object_mut(2_652_150).unwrap();
            let mut payload =
                kn::SlideArchive::decode_from_slice(slide.messages[0].data.as_slice())?;
            for (field, list, remove) in [
                (7, &mut payload.owned_drawables, remove_owned),
                (42, &mut payload.drawables_z_order, remove_order),
            ] {
                if declare {
                    let ids: Vec<_> = list.iter().map(|r| r.identifier).collect();
                    slide.archive_info.message_infos[0]
                        .field_infos
                        .push(field_reference(vec![field], &ids));
                }
                if remove {
                    assert_eq!(list.pop().unwrap().identifier, 2_653_181);
                }
            }
            slide.replace_message_preserving_header(
                0,
                RawMessage {
                    type_: SLIDE_MESSAGE_TYPE,
                    data: payload.encode_to_vec(),
                },
                Default::default(),
            )?;
            Ok(())
        })?;
        let package = Package::from_bytes(&bytes)?;
        assert!(matches!(
            package.text(),
            Err(litchi_keynote::ReadError::InvalidFormat(_))
        ));
        assert!(package.slides().is_err());
    }
    Ok(())
}

#[test]
fn populated_tile_storage_requires_a_nonzero_stride() -> TestResult {
    for size in [None, Some(0)] {
        let data = replace_member_archive(NATIVE_CELLS, MODEL_MEMBER, |archive| {
            let model = archive
                .objects
                .iter_mut()
                .find(|o| o.messages[0].type_ == TABLE_MODEL_MESSAGE_TYPE)
                .unwrap();
            let mut payload =
                tst::TableModelArchive::decode_from_slice(model.messages[0].data.as_slice())?;
            assert!(!payload.base_data_store.tiles.tiles.is_empty());
            payload.base_data_store.tiles.tile_size = size;
            model.replace_message_preserving_header(
                0,
                RawMessage {
                    type_: TABLE_MODEL_MESSAGE_TYPE,
                    data: payload.encode_to_vec(),
                },
                Default::default(),
            )?;
            Ok(())
        })?;
        assert!(matches!(
            Package::from_bytes(&data)?.text(),
            Err(litchi_keynote::ReadError::InvalidFormat(_))
        ));
    }
    Ok(())
}

#[test]
fn missing_tile_is_a_corrupt_table_not_an_empty_slide() -> TestResult {
    let data = replace_member_archive(NATIVE_CELLS, MODEL_MEMBER, |archive| {
        let model = archive
            .objects
            .iter_mut()
            .find(|o| o.messages[0].type_ == TABLE_MODEL_MESSAGE_TYPE)
            .unwrap();
        let mut payload =
            tst::TableModelArchive::decode_from_slice(model.messages[0].data.as_slice())?;
        payload.base_data_store.tiles.tiles[0].tile = reference(999_999_999);
        model.replace_message_preserving_header(
            0,
            RawMessage {
                type_: TABLE_MODEL_MESSAGE_TYPE,
                data: payload.encode_to_vec(),
            },
            Default::default(),
        )?;
        Ok(())
    })?;
    let package = Package::from_bytes(&data)?;
    assert!(matches!(
        package.text(),
        Err(litchi_keynote::ReadError::InvalidFormat(_))
    ));
    assert!(package.slides().is_err());
    Ok(())
}

#[test]
fn repeated_non_table_references_spend_the_budget_before_target_lookup() -> TestResult {
    use litchi_keynote::{ReadError, SemanticLimitKind};
    let basic = include_bytes!("../../../test-data/iwork/keynote/basic.key");
    let limits = SemanticLimits::builder().max_references(16)?.build()?;
    for count in [4_096, 8_192, 16_384] {
        for metadata in [false, true] {
            let bytes = replace_member_archive(basic, "Index/Slide-2652150.iwa", |archive| {
                let target = 9_999_901;
                let slide = archive.object_mut(2_652_150).unwrap();
                if metadata {
                    slide.archive_info.message_infos[0]
                        .field_infos
                        .push(field_reference(vec![42], &vec![target; count]));
                } else {
                    let mut payload =
                        kn::SlideArchive::decode_from_slice(slide.messages[0].data.as_slice())?;
                    payload
                        .drawables_z_order
                        .extend(std::iter::repeat_n(reference(target), count));
                    slide.replace_message_preserving_header(
                        0,
                        RawMessage {
                            type_: SLIDE_MESSAGE_TYPE,
                            data: payload.encode_to_vec(),
                        },
                        Default::default(),
                    )?;
                }
                let messages = (0..count)
                    .map(|_| RawMessage {
                        type_: 8888,
                        data: Vec::new(),
                    })
                    .collect();
                archive
                    .objects
                    .push(ArchiveObject::new(target, messages, Default::default())?);
                Ok(())
            })?;
            let limited = Package::from_bytes_with_options(
                &bytes,
                OpenOptions::new().semantic_limits(limits),
            )?;
            assert!(matches!(
                limited.text(),
                Err(ReadError::SemanticLimit { kind: SemanticLimitKind::References, observed, .. }) if observed >= count
            ));
            let package = Package::from_bytes(&bytes)?;
            assert!(matches!(package.text(), Err(ReadError::InvalidFormat(_))));
        }
    }
    Ok(())
}

#[test]
fn missing_drawable_fails_even_if_no_table_info_survives() -> TestResult {
    let missing = replace_member_archive(NATIVE_CELLS, MODEL_MEMBER, |archive| {
        archive
            .objects
            .retain(|o| o.archive_info.identifier != Some(2_653_181));
        Ok(())
    })?;
    let bytes =
        rewrite_object_message(&missing, "Index/Slide-2652150.iwa", 2_652_150, |message| {
            let mut payload = kn::SlideArchive::decode_from_slice(message.data.as_slice())?;
            payload.owned_drawables.pop();
            message.data = payload.encode_to_vec();
            Ok(())
        })?;
    for data in [missing, bytes] {
        let package = Package::from_bytes(&data)?;
        assert!(matches!(
            package.text(),
            Err(litchi_keynote::ReadError::InvalidFormat(_))
        ));
    }
    Ok(())
}

#[path = "slide_table_appearance/replacements.rs"]
mod replacements;

fn nested_table_fixture() -> TestResult<Vec<u8>> {
    let slide_member = "Index/Slide-2652150.iwa";
    let slide = 2_652_150;
    let table = 2_653_181;
    let group = 5_000_001;
    let nested = 5_000_002;
    let data = replace_member_archive(NATIVE_CELLS, slide_member, |archive| {
        let owner = archive.object_mut(slide).unwrap();
        let mut payload = kn::SlideArchive::decode_from_slice(owner.messages[0].data.as_slice())?;
        for item in payload
            .owned_drawables
            .iter_mut()
            .chain(&mut payload.drawables_z_order)
        {
            if item.identifier == table {
                item.identifier = group;
            }
        }
        owner.replace_message_preserving_header(
            0,
            RawMessage {
                type_: SLIDE_MESSAGE_TYPE,
                data: payload.encode_to_vec(),
            },
            Default::default(),
        )?;
        let info = &mut owner.archive_info.message_infos[0];
        for id in info.object_references.iter_mut().chain(
            info.field_infos
                .iter_mut()
                .flat_map(|f| &mut f.object_references),
        ) {
            if *id == table {
                *id = group;
            }
        }
        for (id, parent, ids) in [
            (group, slide, vec![5_100_000, nested, 5_100_002]),
            (nested, group, vec![5_100_004, table]),
        ] {
            let payload = tsd::GroupArchive {
                super_: tsd::DrawableArchive {
                    parent: Some(reference(parent)),
                    ..Default::default()
                },
                children: ids.iter().copied().map(reference).collect(),
                ..Default::default()
            };
            archive
                .objects
                .push(object(id, 3_008, payload.encode_to_vec(), &ids)?);
        }
        for (id, name) in [
            (5_100_000, "Before"),
            (5_100_002, "After"),
            (5_100_004, "Inside"),
        ] {
            let shape = tswp::ShapeInfoArchive {
                owned_storage: Some(reference(id + 1)),
                ..Default::default()
            };
            let text = tswp::StorageArchive {
                text: vec![name.to_owned()],
                ..Default::default()
            };
            archive.objects.push(object(
                id,
                SHAPE_INFO_MESSAGE_TYPE,
                shape.encode_to_vec(),
                &[id + 1],
            )?);
            archive
                .objects
                .push(object(id + 1, 2_001, text.encode_to_vec(), &[])?);
        }
        Ok(())
    })?;
    let data = rewrite_object_message(&data, MODEL_MEMBER, table, |message| {
        let mut info = tst::TableInfoArchive::decode_from_slice(message.data.as_slice())?;
        info.super_.parent = Some(reference(nested));
        message.data = info.encode_to_vec();
        Ok(())
    })?;
    Ok(data)
}

#[test]
fn nested_group_keeps_table_between_text_children() -> TestResult {
    let data = nested_table_fixture()?;
    let package = Package::from_bytes(&data)?;
    let text = package.text()?;
    assert!(text.contains("Before\nInside\nBuffa discovery"), "{text}");
    assert!(
        text.contains("Café 北京\t12.5\tTRUE\t13.5\nAfter"),
        "{text}"
    );
    assert_eq!(text.matches("Café 北京").count(), 1);
    Ok(())
}

#[test]
fn slide_and_group_declarations_must_agree_before_rendering_children() -> TestResult {
    let source = nested_table_fixture()?;
    let member = "Index/Slide-2652150.iwa";
    let orphan = replace_member_archive(&source, member, |archive| {
        let slide = archive.object_mut(2_652_150).unwrap();
        let mut payload = kn::SlideArchive::decode_from_slice(slide.messages[0].data.as_slice())?;
        let ids: Vec<_> = payload
            .owned_drawables
            .iter()
            .map(|r| r.identifier)
            .collect();
        for field in [7, 42] {
            slide.archive_info.message_infos[0]
                .field_infos
                .push(field_reference(vec![field], &ids));
        }
        assert_eq!(payload.owned_drawables.pop().unwrap().identifier, 5_000_001);
        slide.replace_message_preserving_header(
            0,
            RawMessage {
                type_: SLIDE_MESSAGE_TYPE,
                data: payload.encode_to_vec(),
            },
            Default::default(),
        )?;
        Ok(())
    })?;
    assert!(matches!(
        Package::from_bytes(&orphan)?.text(),
        Err(litchi_keynote::ReadError::InvalidFormat(_))
    ));
    for group in [5_000_001, 5_000_002] {
        for aggregate in [true, false] {
            let bytes = replace_member_archive(&source, member, |archive| {
                let info = &mut archive
                    .object_mut(group)
                    .unwrap()
                    .archive_info
                    .message_infos[0];
                if aggregate {
                    info.object_references.pop();
                } else {
                    let mut ids = info.object_references.clone();
                    ids.pop();
                    info.field_infos.push(field_reference(vec![2], &ids));
                }
                Ok(())
            })?;
            assert!(matches!(
                Package::from_bytes(&bytes)?.text(),
                Err(litchi_keynote::ReadError::InvalidFormat(_))
            ));
        }
    }
    Ok(())
}

#[test]
fn removing_all_slide_ownership_metadata_does_not_hide_table_edges() -> TestResult {
    let data = replace_member_archive(NATIVE_CELLS, "Index/Slide-2652150.iwa", |archive| {
        let slide = archive.object_mut(2_652_150).unwrap();
        slide.archive_info.message_infos[0]
            .object_references
            .clear();
        Ok(())
    })?;
    assert!(matches!(
        Package::from_bytes(&data)?.text(),
        Err(litchi_keynote::ReadError::InvalidFormat(_))
    ));
    Ok(())
}

#[test]
fn grouped_text_requires_consistent_local_storage_and_parent_edges() -> TestResult {
    let source = nested_table_fixture()?;
    let member = "Index/Slide-2652150.iwa";
    for mode in [
        "local",
        "parent",
        "external",
        "stale",
        "empty",
        "aggregate",
        "duplicate",
        "parent field",
    ] {
        let bytes = replace_member_archive(&source, member, |archive| {
            let child = archive.object_mut(5_100_004).unwrap();
            let mut shape =
                tswp::ShapeInfoArchive::decode_from_slice(child.messages[0].data.as_slice())?;
            let parent = if mode == "parent" {
                5_000_001
            } else {
                5_000_002
            };
            shape.super_.super_.parent = Some(reference(parent));
            shape.owned_storage.as_mut().unwrap().deprecated_is_external = Some(mode == "external");
            child.replace_message_preserving_header(
                0,
                RawMessage {
                    type_: SHAPE_INFO_MESSAGE_TYPE,
                    data: shape.encode_to_vec(),
                },
                Default::default(),
            )?;
            let info = &mut child.archive_info.message_infos[0];
            if mode == "aggregate" {
                info.object_references = vec![5_100_003];
            }
            let ids: &[u64] = match mode {
                "stale" => &[5_100_003],
                "empty" => &[],
                _ => &[5_100_005],
            };
            info.field_infos.push(field_reference(vec![4], ids));
            if mode == "duplicate" {
                info.field_infos.push(field_reference(vec![4], ids));
            }
            if mode == "parent field" {
                info.field_infos
                    .push(field_reference(vec![1, 1, 2], &[5_000_001]));
            }
            Ok(())
        })?;
        let package = Package::from_bytes(&bytes)?;
        if mode == "local" {
            assert!(package.text()?.contains("Inside"));
        } else {
            assert!(
                matches!(
                    package.text(),
                    Err(litchi_keynote::ReadError::InvalidFormat(_))
                ),
                "{mode}"
            );
            assert!(package.slides().is_err(), "{mode}");
        }
    }
    Ok(())
}

fn shared_group_storage(count: usize, noise: usize) -> TestResult<Vec<u8>> {
    let source = nested_table_fixture()?;
    replace_member_archive(&source, "Index/Slide-2652150.iwa", |archive| {
        let parent = 5_000_002;
        let storage = 8_000_001;
        let ids: Vec<_> = (9_000_000..).take(count).collect();
        let group = archive.object_mut(parent).unwrap();
        let mut payload = tsd::GroupArchive::decode_from_slice(group.messages[0].data.as_slice())?;
        payload.children.extend(ids.iter().copied().map(reference));
        group.replace_message_preserving_header(
            0,
            RawMessage {
                type_: 3_008,
                data: payload.encode_to_vec(),
            },
            Default::default(),
        )?;
        group.archive_info.message_infos[0]
            .object_references
            .extend_from_slice(&ids);
        let mut shape = tswp::ShapeInfoArchive {
            owned_storage: Some(reference(storage)),
            ..Default::default()
        };
        shape.super_.super_.parent = Some(reference(parent));
        for id in ids {
            archive.objects.push(object(
                id,
                SHAPE_INFO_MESSAGE_TYPE,
                shape.encode_to_vec(),
                &[storage],
            )?);
        }
        let mut messages: Vec<_> = (0..noise)
            .map(|_| RawMessage {
                type_: 8888,
                data: vec![],
            })
            .collect();
        messages.push(RawMessage {
            type_: 2001,
            data: tswp::StorageArchive {
                text: vec!["Z".into()],
                ..Default::default()
            }
            .encode_to_vec(),
        });
        archive
            .objects
            .push(ArchiveObject::new(storage, messages, Default::default())?);
        Ok(())
    })
}

#[test]
fn thousands_of_grouped_shapes_reuse_one_validated_storage() -> TestResult {
    for count in [4096, 8192, 16384] {
        let bytes = shared_group_storage(count, count)?;
        let package = Package::from_bytes(&bytes)?;
        assert_eq!(
            package.text()?.lines().filter(|line| *line == "Z").count(),
            count
        );
        let mut values = package.slides()?[0]
            .text_storages()
            .iter()
            .filter(|v| v.text() == "Z");
        let first = values.next().unwrap();
        assert!(
            values
                .all(|v| std::ptr::eq(first.text(), v.text())
                    && std::ptr::eq(first.runs(), v.runs()))
        );
        assert_eq!(exact_bytes(&package)?, bytes);
    }
    Ok(())
}

#[test]
fn shared_group_storage_charges_every_text_occurrence() -> TestResult {
    use litchi_keynote::{ReadError, SemanticLimitKind};
    let bytes = shared_group_storage(512, 1)?;
    for (kind, limits) in [
        (
            SemanticLimitKind::TextStorages,
            SemanticLimits::builder().max_text_storages(511)?,
        ),
        (
            SemanticLimitKind::TextFragments,
            SemanticLimits::builder().max_text_fragments(511)?,
        ),
        (
            SemanticLimitKind::TextBytes,
            SemanticLimits::builder().max_text_bytes(511)?,
        ),
    ] {
        let package = Package::from_bytes_with_options(
            &bytes,
            OpenOptions::new().semantic_limits(limits.build()?),
        )?;
        for _ in 0..2 {
            assert!(
                matches!(
                    package.text(),
                    Err(ReadError::SemanticLimit { kind: observed, maximum: 511, .. }) if observed == kind
                ),
                "{kind:?}"
            );
        }
    }
    Ok(())
}

#[test]
fn external_placeholder_is_not_resolved_through_a_matching_local_id() -> TestResult {
    let data = rewrite_object_message(
        NATIVE_CELLS,
        "Index/Slide-2652150.iwa",
        2_652_150,
        |message| {
            let mut payload = kn::SlideArchive::decode_from_slice(message.data.as_slice())?;
            payload
                .title_placeholder
                .as_mut()
                .unwrap()
                .deprecated_is_external = Some(true);
            message.data = payload.encode_to_vec();
            Ok(())
        },
    )?;
    let package = Package::from_bytes(&data)?;
    assert!(matches!(
        package.text(),
        Err(litchi_keynote::ReadError::InvalidFormat(_))
    ));
    Ok(())
}

#[test]
fn reading_opaque_storage_extensions_does_not_widen_table_edits() -> TestResult {
    use litchi_iwa_common::{WireLimits, wire::WireView};
    let source = rewrite_object_message(
        NATIVE_CELLS,
        "Index/Slide-2652150.iwa",
        2_652_163,
        |message| {
            let limits = WireLimits::default();
            let view = WireView::parse(&message.data, limits)?;
            let mut bytes = Vec::new();
            for field in view.fields() {
                if field.number() == 4 {
                    let mut reference = field.payload().to_vec();
                    reference.extend_from_slice(&[0x2b, 0x08, 9, 0x2c]);
                    append_length_delimited_field(&mut bytes, 4, &reference, limits)?;
                } else {
                    bytes.extend_from_slice(field.raw());
                }
            }
            message.data = bytes;
            Ok(())
        },
    )?;
    let package = Package::from_bytes(&source)?;
    assert_eq!(package.text()?, Package::from_bytes(NATIVE_CELLS)?.text()?);
    assert!(package.edit_slide_table_name(0usize, 0usize).is_err());
    assert_eq!(exact_bytes(&package)?, source);
    Ok(())
}

#[test]
fn declared_tile_and_optional_storage_edges_must_match_even_without_cells() -> TestResult {
    for (empty, route) in [
        (false, vec![4, 3, 1, 2]),
        (false, vec![4, 17]),
        (true, vec![4, 4]),
        (true, vec![4, 17]),
    ] {
        let source = replace_member_archive(NATIVE_CELLS, MODEL_MEMBER, |archive| {
            let model = archive.object_mut(2_653_184).unwrap();
            if empty {
                let mut payload =
                    tst::TableModelArchive::decode_from_slice(model.messages[0].data.as_slice())?;
                payload.base_data_store.tiles.tiles.clear();
                payload.base_data_store.tiles.tile_size = None;
                payload.base_data_store.row_tile_tree = Default::default();
                model.replace_message_preserving_header(
                    0,
                    RawMessage {
                        type_: TABLE_MODEL_MESSAGE_TYPE,
                        data: payload.encode_to_vec(),
                    },
                    Default::default(),
                )?;
            }
            let info = &mut model.archive_info.message_infos[0];
            info.field_infos.push(field_reference(route, &[2_653_162]));
            Ok(())
        })?;
        let package = Package::from_bytes(&source)?;
        assert!(matches!(
            package.text(),
            Err(litchi_keynote::ReadError::InvalidFormat(_))
        ));
        assert!(package.slide_table_cells(0usize, 0usize).is_err());
    }
    Ok(())
}

#[test]
fn nested_group_and_table_declarations_must_match_the_single_local_parent() -> TestResult {
    let source = nested_table_fixture()?;
    let expected = Package::from_bytes(&source)?.text()?;
    for (member, id, parent) in [
        ("Index/Slide-2652150.iwa", 5_000_002, 5_000_001),
        (MODEL_MEMBER, 2_653_181, 5_000_002),
    ] {
        for mode in ["correct", "wrong", "duplicate", "wrong type", "empty"] {
            let bytes = replace_member_archive(&source, member, |archive| {
                let info = &mut archive.object_mut(id).unwrap().archive_info.message_infos[0];
                let mut field = field_reference(vec![1, 2], &[parent]);
                match mode {
                    "wrong" => field.object_references[0] = 5_100_000,
                    "duplicate" => info.field_infos.push(field.clone()),
                    "wrong type" => field.r#type = Some(FieldType::Message),
                    "empty" => field.object_references.clear(),
                    _ => {},
                }
                info.field_infos.push(field);
                Ok(())
            })?;
            let package = Package::from_bytes(&bytes)?;
            if mode == "correct" {
                assert_eq!(package.text()?, expected);
            } else {
                assert!(
                    matches!(
                        package.text(),
                        Err(litchi_keynote::ReadError::InvalidFormat(_))
                    ),
                    "{id} {mode}"
                );
            }
        }
    }
    Ok(())
}

#[test]
fn repeated_navigator_entries_share_slide_decoding_and_charge_every_copy() -> TestResult {
    let source = nested_table_fixture()?;
    let expected = Package::from_bytes(&source)?.slides()?[0].plain_text();
    for n in [128, 512, 2048] {
        let repeated = rewrite_object_message(&source, DOCUMENT_MEMBER, 2_652_385, |message| {
            let mut show = kn::ShowArchive::decode_from_slice(message.data.as_slice())?;
            show.slide_tree.slides = vec![reference(2_652_149); n];
            message.data = show.encode_to_vec();
            Ok(())
        })?;
        let repeated =
            rewrite_object_message(&repeated, "Index/Slide-2652150.iwa", 2_652_150, |message| {
                for _ in 0..n {
                    append_varint_field(&mut message.data, 999, 1)?;
                }
                Ok(())
            })?;
        let package = Package::from_bytes(&repeated)?;
        assert_eq!(package.slides()?.len(), n);
        for (index, slide) in package.slides()?.iter().enumerate() {
            assert_eq!(slide.index(), index);
            assert_eq!(slide.plain_text(), expected);
        }
        let limits = SemanticLimits::builder()
            .max_text_storages(n - 1)?
            .build()?;
        let limited = Package::from_bytes_with_options(
            &repeated,
            OpenOptions::new().semantic_limits(limits),
        )?;
        assert!(limited.text().is_err());
    }
    Ok(())
}

#[test]
fn wide_lists_leave_the_original_slide_text_and_package_intact() -> TestResult {
    let expected = Package::from_bytes(NATIVE_CELLS)?.text()?;
    for width in [1u64, 8, 9, 64] {
        let input = replace_member_archive(NATIVE_CELLS, "Index/Tables/DataList.iwa", |archive| {
            let root = archive.object_mut(2_653_156).unwrap();
            let mut list = tst::TableDataList::decode_from_slice(root.messages[0].data.as_slice())?;
            let mut entries = std::mem::take(&mut list.entries);
            let ids = 8_200_000..8_200_000 + width;
            list.segments = ids
                .clone()
                .map(|identifier| tsp::Reference {
                    identifier,
                    ..Default::default()
                })
                .collect();
            root.replace_message_preserving_header(
                0,
                RawMessage {
                    type_: 6005,
                    data: list.encode_to_vec(),
                },
                Default::default(),
            )?;
            root.archive_info.message_infos[0]
                .object_references
                .extend(ids.clone());
            for id in ids {
                let segment = tst::TableDataListSegment {
                    list_type: list.list_type,
                    key_range: tsp::Range {
                        location: 0,
                        length: u32::MAX,
                    },
                    entries: std::mem::take(&mut entries),
                };
                archive
                    .objects
                    .push(object(id, 6011, segment.encode_to_vec(), &[])?);
            }
            Ok(())
        })?;
        let package = Package::from_bytes(&input)?;
        let text = package.text()?;
        if width <= 8 {
            assert_eq!(text, expected);
        } else {
            assert_eq!(
                text,
                "Litchi native Keynote fixture\nBuffa lazy-view migration verification\n2026-08-07"
            );
        }
        // This profile fits the slide and model edges, but not the
        // table catalog. Omitted tables never consume the catalog budget.
        let options = OpenOptions::new()
            .semantic_limits(SemanticLimits::builder().max_references(32)?.build()?);
        let limited = Package::from_bytes_with_options(&input, options)?;
        if width > 8 {
            assert_eq!(limited.text()?, text);
        } else {
            assert!(matches!(
                limited.text(),
                Err(litchi_keynote::ReadError::SemanticLimit { .. })
            ));
        }
        assert_eq!(package.to_bytes()?, input);
    }
    Ok(())
}
