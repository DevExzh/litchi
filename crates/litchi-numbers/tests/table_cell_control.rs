//! Exact-source integration coverage for the unified Numbers cell-control owner.
//!
//! The fixture contains one rooted five-row table.  Its rows exercise a
//! checkbox, star rating, slider, stepper, and Pop-Up Menu respectively.  A
//! second fixture mode leaves the cells scalar/automatic so creation and
//! allocator paths are tested against the same rooted graph.

#![allow(deprecated)]

use std::io;

use litchi_iwa_archive::{Limits, package::Catalog};
use litchi_iwa_common::wire::{WireView, append_length_delimited_field, append_varint_field};
use litchi_iwa_core::{Archive, ArchiveObject, FieldInfo, FieldType, RawMessage, SnappyStream};
use litchi_iwa_protos::Message as _;
use litchi_iwa_protos::{tn, tsce, tsd, tsk, tsp, tst};
use litchi_numbers::At;
use litchi_numbers::cell::data_format::control::{
    CellControl, DisplayFormat, Range, Slider, Stepper,
};
use litchi_numbers::cell::data_format::{Checkbox, Number, PopUpMenu, StarRating};
use litchi_numbers::{Package, SheetSelector, TableSelector};
use litchi_numbers_wire::{BncCell, CellDataFormatKind};

type TestResult<T = ()> = Result<T, Box<dyn std::error::Error>>;

const DOCUMENT_MEMBER: &str = "Index/Document.iwa";
const CALCULATION_MEMBER: &str = "Index/CalculationEngine.iwa";
const TILE_MEMBER: &str = "Index/Tables/Tile.iwa";
const FORMAT_MEMBER: &str = "Index/Tables/DataList-904498-2.iwa";
const CONTROL_MEMBER: &str = "Index/Tables/DataList-904499-2.iwa";
const POPUP_MEMBER: &str = "Index/Tables/Popup-905753.iwa";
const VIEW_STATE_MEMBER: &str = "Index/ViewState.iwa";
const METADATA_MEMBER: &str = "Index/Metadata.iwa";
const METADATA_TYPE: u32 = 11_006;
const TABLE_DATA_LIST_TYPE: u32 = 6_005;
const DOCUMENT_ID: u64 = 1;
const SHEET_ID: u64 = 2;
const TABLE_INFO_ID: u64 = 3;
const TABLE_MODEL_ID: u64 = 4;
const SIDECAR_ID: u64 = 5;
const TILE_ID: u64 = 6;
const FORMAT_LIST_ID: u64 = 7;
const CONTROL_LIST_ID: u64 = 8;
const CONTROL_MODEL_ID: u64 = 50;
const VIEW_STATE_ID: u64 = 300;
const METADATA_OBJECT_ID: u64 = 900;
const CALCULATION_COMPONENT_ID: u64 = 200;
const TILE_COMPONENT_ID: u64 = 201;
// Native anonymous format-list sidecars use the list object's identifier as
// the external target component identifier.
const FORMAT_COMPONENT_ID: u64 = FORMAT_LIST_ID;
const CONTROL_COMPONENT_ID: u64 = 203;
const POPUP_COMPONENT_ID: u64 = 204;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum FixtureMode {
    Mixed,
    SharedCheckbox,
    Empty,
    ScalarSeed,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Corruption {
    WrongInteraction,
    MissingCellSpec,
    ZeroRefcount,
    DuplicateControlKey,
    SegmentedControlList,
    DuplicateControlList,
    ControlAggregateMissing,
    ControlAggregateWrong,
    ControlFieldInfoMissing,
    ControlFieldInfoWrong,
    ControlFieldInfoExtra,
    ControlKeyOverflow,
    MissingPopupModel,
    WrongPopupModelType,
    DeprecatedReferenceType,
    DeprecatedExternalReference,
    WrongBncKind,
    MissingFormatEntry,
    FormatRefcountUndercount,
    ControlRefcountUndercount,
    FormatRefcountOvercount,
    ControlRefcountOvercount,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum MetadataCorruption {
    MissingControlUuid,
    VersionedOnlyControlUuid,
    DuplicateControlUuid,
    AmbiguousControlIdentifier,
    DataOwnerControlIdentifier,
    RootDataMapControlIdentifier,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum SplitMetadataCorruption {
    MissingCalculationExternal,
    MissingTileExternal,
    MissingControlExternal,
    MissingPopupExternal,
    DuplicateCalculationExternal,
    DuplicatePopupExternal,
    ComponentAndObjectFormatExternal,
    ComponentAndObjectTileExternal,
    ComponentAndObjectControlExternal,
    VersionedCalculationExternal,
    VersionedPopupExternal,
    MissingFormatComponent,
    MissingPopupComponent,
    DuplicateFormatComponent,
    WrongCalculationLocator,
    WrongFormatLocator,
    WrongControlLocator,
    WrongPopupLocator,
    OpaquePopupInbound,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum SplitPopupControlMetadataCorruption {
    DuplicateField,
    WrongPath,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum SplitModelReferenceCorruption {
    MissingFormatAggregate,
    DuplicateFormatAggregate,
    WrongFormatFieldType,
    DuplicateFormatField,
}

trait ExactBytes {
    fn exact_bytes(&self) -> Vec<u8>;
}

impl ExactBytes for Package {
    fn exact_bytes(&self) -> Vec<u8> {
        let mut bytes = Vec::new();
        self.write_to(&mut bytes)
            .expect("in-memory package serialization cannot fail");
        bytes
    }
}

fn reference(identifier: u64) -> tsp::Reference {
    tsp::Reference {
        identifier,
        ..Default::default()
    }
}

fn object(identifier: u64, type_: u32, data: Vec<u8>) -> TestResult<ArchiveObject> {
    Ok(ArchiveObject::new(
        identifier,
        vec![RawMessage { type_, data }],
        Default::default(),
    )?)
}

fn uuid_entry(identifier: u64) -> tsp::ObjectUuidMapEntry {
    tsp::ObjectUuidMapEntry {
        identifier,
        uuid: tsp::Uuid {
            lower: identifier,
            upper: identifier.saturating_add(0x1000),
        },
    }
}

fn menu() -> TestResult<PopUpMenu> {
    Ok(
        PopUpMenu::new(["Low", "Medium", "High"])?.with_initial_selection(
            litchi_numbers::cell::data_format::pop_up_menu::InitialSelection::FirstItem,
        ),
    )
}

fn serialization_growth_menu() -> TestResult<PopUpMenu> {
    let items = (0..4)
        .map(|seed| {
            let mut state = 0x9e37_79b9_7f4a_7c15_u64 ^ (seed as u64);
            (0..4_096)
                .map(|_| {
                    state = state
                        .wrapping_mul(6_364_136_223_846_793_005)
                        .wrapping_add(1_442_695_040_888_963_407);
                    char::from_u32(33 + (state % 94) as u32)
                        .expect("printable fixture character is valid")
                })
                .collect::<String>()
        })
        .collect::<Vec<_>>();
    Ok(PopUpMenu::new(items)?.with_initial_selection(
        litchi_numbers::cell::data_format::pop_up_menu::InitialSelection::Blank,
    ))
}

fn range(minimum: f64, maximum: f64, increment: f64) -> Range {
    Range::new(minimum, maximum, increment).expect("fixture range is finite and representable")
}

fn controls() -> TestResult<[CellControl; 5]> {
    Ok([
        CellControl::Checkbox(Checkbox),
        CellControl::StarRating(StarRating),
        CellControl::Slider(Slider::new(
            range(0.0, 100.0, 10.0),
            DisplayFormat::Number(Number::default()),
        )),
        CellControl::Stepper(Stepper::new(
            range(1.0, 10.0, 1.0),
            DisplayFormat::Number(Number::default()),
        )),
        CellControl::PopUpMenu(menu()?),
    ])
}

fn popup_item(value: &str) -> tsce::CellValueArchive {
    tsce::CellValueArchive {
        cell_value_type: tsce::cell_value_archive::CellValueType::StringType as i32,
        string_value: Some(tsce::StringCellValueArchive {
            value: value.to_owned(),
            format: tsk::FormatStructArchive {
                format_type: Some(260),
                ..Default::default()
            },
            format_is_implicit: None,
            format_is_explicit: Some(false),
            is_regex: Some(false),
            is_case_sensitive_regex: Some(false),
        }),
        ..Default::default()
    }
}

fn cell_for_control(
    format_identifier: u32,
    control_identifier: u32,
    kind: CellDataFormatKind,
    scalar: Option<f64>,
) -> TestResult<Vec<u8>> {
    let mut cell = BncCell::minimal();
    cell.set_data_format_identifier(format_identifier, kind, Some(control_identifier))?;
    if let Some(scalar) = scalar {
        cell.set_number(scalar)?;
    }
    Ok(cell.encode(&litchi_numbers_wire::Limits::DEFAULT).unwrap())
}

fn empty_cell() -> Vec<u8> {
    BncCell::minimal()
        .encode(&litchi_numbers_wire::Limits::DEFAULT)
        .unwrap()
}

fn number_cell(value: f64) -> TestResult<Vec<u8>> {
    let mut cell = BncCell::minimal();
    cell.set_data_format_identifier(1, CellDataFormatKind::NumberOrPercentage, None)?;
    cell.set_number(value)?;
    Ok(cell.encode(&litchi_numbers_wire::Limits::DEFAULT).unwrap())
}

fn pack_row(cells: Vec<Vec<u8>>) -> (Vec<u8>, Vec<u8>) {
    let mut storage = Vec::new();
    let mut offsets = Vec::with_capacity(cells.len() * 2);
    for cell in cells {
        let offset = u16::try_from(storage.len()).expect("fixture row fits narrow offsets");
        offsets.extend_from_slice(&offset.to_le_bytes());
        storage.extend_from_slice(&cell);
    }
    (storage, offsets)
}

fn tile(mode: FixtureMode) -> TestResult<tst::Tile> {
    let first_column = match mode {
        FixtureMode::Mixed => vec![
            cell_for_control(1, 1, CellDataFormatKind::Checkbox, Some(1.0))?,
            cell_for_control(2, 2, CellDataFormatKind::StarRating, Some(3.0))?,
            cell_for_control(
                3,
                3,
                CellDataFormatKind::NumericControlNumberOrPercentage,
                Some(40.0),
            )?,
            cell_for_control(
                4,
                4,
                CellDataFormatKind::NumericControlNumberOrPercentage,
                Some(4.0),
            )?,
            cell_for_control(5, 5, CellDataFormatKind::PopUpMenu, None)?,
        ],
        FixtureMode::SharedCheckbox => vec![
            cell_for_control(1, 1, CellDataFormatKind::Checkbox, Some(1.0))?,
            cell_for_control(1, 1, CellDataFormatKind::Checkbox, Some(0.0))?,
            empty_cell(),
            empty_cell(),
            empty_cell(),
        ],
        FixtureMode::ScalarSeed => vec![
            number_cell(7.0)?,
            empty_cell(),
            empty_cell(),
            empty_cell(),
            empty_cell(),
        ],
        FixtureMode::Empty => vec![empty_cell(); 5],
    };
    let rows = first_column
        .into_iter()
        .map(|first| pack_row(vec![first, empty_cell(), empty_cell()]))
        .collect::<Vec<_>>();
    Ok(tst::Tile {
        max_column: 2,
        max_row: 4,
        num_cells: 15,
        numrows: 5,
        row_infos: rows
            .into_iter()
            .enumerate()
            .map(|(row, (storage, offsets))| tst::TileRowInfo {
                tile_row_index: row as u32,
                cell_count: 3,
                storage_version: Some(5),
                cell_storage_buffer: Some(storage),
                cell_offsets: Some(offsets),
                ..Default::default()
            })
            .collect(),
        storage_version: Some(5),
        last_saved_in_bnc: Some(true),
        ..Default::default()
    })
}

fn format_entry(key: u32, refcount: u32, format_type: u32) -> tst::table_data_list::ListEntry {
    tst::table_data_list::ListEntry {
        key,
        refcount,
        format: Some(tsk::FormatStructArchive {
            format_type: Some(format_type),
            ..Default::default()
        }),
        ..Default::default()
    }
}

fn control_entry(
    key: u32,
    refcount: u32,
    interaction_type: u32,
    model_identifier: Option<u64>,
) -> tst::table_data_list::ListEntry {
    let mut spec = tst::CellSpecArchive {
        interaction_type,
        ..Default::default()
    };
    match interaction_type {
        6 => {
            spec.range_control_min = Some(0.0);
            spec.range_control_max = Some(5.0);
            spec.range_control_inc = Some(1.0);
        },
        5 => {
            spec.range_control_min = Some(0.0);
            spec.range_control_max = Some(100.0);
            spec.range_control_inc = Some(10.0);
        },
        4 => {
            spec.range_control_min = Some(1.0);
            spec.range_control_max = Some(10.0);
            spec.range_control_inc = Some(1.0);
        },
        7 => {
            spec.chooser_control_popup_model = model_identifier.map(reference);
            spec.chooser_control_start_w_first = Some(true);
        },
        _ => {},
    }
    tst::table_data_list::ListEntry {
        key,
        refcount,
        cell_spec: Some(spec),
        ..Default::default()
    }
}

fn sidecars(mode: FixtureMode) -> TestResult<ArchiveObject> {
    let (format_entries, control_entries) = match mode {
        FixtureMode::Mixed => (
            vec![
                format_entry(1, 1, 263),
                format_entry(2, 1, 267),
                format_entry(3, 1, 256),
                format_entry(4, 1, 256),
                format_entry(5, 1, 260),
            ],
            vec![
                control_entry(1, 1, 8, None),
                control_entry(2, 1, 6, None),
                control_entry(3, 1, 5, None),
                control_entry(4, 1, 4, None),
                control_entry(5, 1, 7, Some(CONTROL_MODEL_ID)),
            ],
        ),
        FixtureMode::SharedCheckbox => (
            vec![format_entry(1, 2, 263)],
            vec![control_entry(1, 2, 8, None)],
        ),
        FixtureMode::ScalarSeed => (vec![format_entry(1, 1, 256)], Vec::new()),
        FixtureMode::Empty => (Vec::new(), Vec::new()),
    };
    let list_specs = [
        (tst::table_data_list::ListType::String, Vec::new()),
        (tst::table_data_list::ListType::Formula, Vec::new()),
        (tst::table_data_list::ListType::Format, format_entries),
        (
            tst::table_data_list::ListType::ControlCellSpec,
            control_entries,
        ),
    ];
    let mut messages = Vec::new();
    let mut control_index = None;
    for (index, (list_type, entries)) in list_specs.into_iter().enumerate() {
        if list_type == tst::table_data_list::ListType::ControlCellSpec {
            control_index = Some(index);
        }
        messages.push(RawMessage {
            type_: TABLE_DATA_LIST_TYPE,
            data: tst::TableDataList {
                list_type: list_type as i32,
                next_list_id: entries.len() as u32 + 1,
                entries,
                is_new_for_bnc: Some(true),
                ..Default::default()
            }
            .encode_to_vec(),
        });
    }
    let mut sidecars = ArchiveObject::new(SIDECAR_ID, messages, Default::default())?;
    if let Some(index) = control_index
        && matches!(mode, FixtureMode::Mixed)
    {
        let info = sidecars
            .archive_info
            .message_infos
            .get_mut(index)
            .ok_or_else(|| io::Error::other("control message metadata is missing"))?;
        info.object_references = vec![CONTROL_MODEL_ID];
        let mut field = FieldInfo::new(
            litchi_iwa_core::FieldPath::new(vec![3, 5], litchi_iwa_core::Limits::default())
                .unwrap(),
            litchi_iwa_core::Limits::default(),
        )
        .unwrap();
        field.r#type = Some(FieldType::ObjectReference);
        field.object_references = vec![CONTROL_MODEL_ID];
        info.field_infos.push(field);
    }
    Ok(sidecars)
}

fn table_model() -> tst::TableModelArchive {
    tst::TableModelArchive {
        table_id: "cell-control-table-id".to_owned(),
        table_name: "Cell Controls".to_owned(),
        table_style: reference(SIDECAR_ID),
        body_text_style: reference(SIDECAR_ID),
        header_row_text_style: reference(SIDECAR_ID),
        header_column_text_style: reference(SIDECAR_ID),
        footer_row_text_style: reference(SIDECAR_ID),
        body_cell_style: reference(SIDECAR_ID),
        header_row_style: reference(SIDECAR_ID),
        header_column_style: reference(SIDECAR_ID),
        footer_row_style: reference(SIDECAR_ID),
        number_of_rows: 5,
        number_of_columns: 3,
        base_data_store: tst::DataStore {
            row_headers: tst::HeaderStorage {
                bucket_hash_function: 1,
                ..Default::default()
            },
            column_headers: reference(SIDECAR_ID),
            tiles: tst::TileStorage {
                tiles: vec![tst::tile_storage::Tile {
                    tileid: 0,
                    tile: reference(TILE_ID),
                }],
                tile_size: Some(256),
                ..Default::default()
            },
            string_table: reference(SIDECAR_ID),
            style_table: reference(SIDECAR_ID),
            formula_table: reference(SIDECAR_ID),
            format_table_pre_bnc: reference(SIDECAR_ID),
            format_table: Some(reference(SIDECAR_ID)),
            control_cell_spec_table: Some(reference(SIDECAR_ID)),
            next_row_strip_id: 1,
            next_column_strip_id: 1,
            row_tile_tree: tst::TableRbTree::default(),
            column_tile_tree: tst::TableRbTree::default(),
            ..Default::default()
        },
        ..Default::default()
    }
}

fn metadata_component(
    identifier: u64,
    locator: &str,
    save_token: u64,
    object_ids: &[u64],
) -> TestResult<Vec<u8>> {
    let mut data = tsp::ComponentInfo {
        identifier,
        preferred_locator: locator.to_owned(),
        locator: Some(locator.to_owned()),
        save_token: Some(save_token),
        object_uuid_map_entries: object_ids.iter().copied().map(uuid_entry).collect(),
        ..Default::default()
    }
    .encode_to_vec();
    append_varint_field(&mut data, 90, identifier.saturating_add(10_000))?;
    Ok(data)
}

fn metadata(mode: FixtureMode) -> TestResult<Vec<u8>> {
    let mut document_ids = vec![
        DOCUMENT_ID,
        SHEET_ID,
        TABLE_INFO_ID,
        TABLE_MODEL_ID,
        SIDECAR_ID,
        TILE_ID,
    ];
    if matches!(mode, FixtureMode::Mixed) {
        document_ids.push(CONTROL_MODEL_ID);
    }
    let document = metadata_component(100, "Document", 9, &document_ids)?;
    let view = metadata_component(300, "ViewState", 7, &[VIEW_STATE_ID])?;
    let versioned = metadata_component(100, "Document", 3, &[999])?;
    let mut data = tsp::PackageMetadata {
        last_object_identifier: 1_000,
        save_token: Some(10),
        ..Default::default()
    }
    .encode_to_vec();
    append_length_delimited_field(
        &mut data,
        3,
        &document,
        litchi_iwa_common::WireLimits::DEFAULT,
    )?;
    append_length_delimited_field(&mut data, 3, &view, litchi_iwa_common::WireLimits::DEFAULT)?;
    append_length_delimited_field(
        &mut data,
        11,
        &versioned,
        litchi_iwa_common::WireLimits::DEFAULT,
    )?;
    append_varint_field(&mut data, 90, 0xfeed_beef)?;
    Ok(data)
}

fn compressed(objects: Vec<ArchiveObject>) -> TestResult<Vec<u8>> {
    Ok(SnappyStream::compress(
        &Archive { objects }.to_bytes(Default::default())?,
        Default::default(),
    )?)
}

fn fixture(mode: FixtureMode) -> TestResult<Vec<u8>> {
    let mut document = object(
        DOCUMENT_ID,
        1,
        tn::DocumentArchive {
            sheets: vec![reference(SHEET_ID)],
            ..Default::default()
        }
        .encode_to_vec(),
    )?;
    document.archive_info.message_infos[0].object_references = vec![SHEET_ID];
    let mut sheet = object(
        SHEET_ID,
        2,
        tn::SheetArchive {
            name: "Cell Control Sheet".to_owned(),
            drawable_infos: vec![reference(TABLE_INFO_ID)],
            ..Default::default()
        }
        .encode_to_vec(),
    )?;
    sheet.archive_info.message_infos[0].object_references = vec![TABLE_INFO_ID];
    let mut info = object(
        TABLE_INFO_ID,
        6_000,
        tst::TableInfoArchive {
            super_: tsd::DrawableArchive::default(),
            table_model: reference(TABLE_MODEL_ID),
            ..Default::default()
        }
        .encode_to_vec(),
    )?;
    info.archive_info.message_infos[0].object_references = vec![TABLE_MODEL_ID];
    let mut model = object(TABLE_MODEL_ID, 6_001, table_model().encode_to_vec())?;
    model.archive_info.message_infos[0].object_references = vec![SIDECAR_ID, TILE_ID];
    let mut unknown = FieldInfo::new(
        litchi_iwa_core::FieldPath::new(vec![99, 1], litchi_iwa_core::Limits::default()).unwrap(),
        litchi_iwa_core::Limits::default(),
    )
    .unwrap();
    unknown.data_references = vec![700];
    model.archive_info.message_infos[0]
        .field_infos
        .push(unknown);
    let mut tile = object(TILE_ID, 6_002, tile(mode)?.encode_to_vec())?;
    tile.archive_info.message_infos[0].data_references = vec![701];
    let sidecars = sidecars(mode)?;
    let mut objects = vec![document, sheet, info, model, sidecars, tile];
    if matches!(mode, FixtureMode::Mixed) {
        let mut model = object(
            CONTROL_MODEL_ID,
            6_206,
            tst::PopUpMenuModel {
                item: Vec::new(),
                tsce_item: {
                    let mut values = vec![tsce::CellValueArchive {
                        cell_value_type: tsce::cell_value_archive::CellValueType::NilType as i32,
                        ..Default::default()
                    }];
                    values.extend(["Low", "Medium", "High"].into_iter().map(popup_item));
                    values
                },
            }
            .encode_to_vec(),
        )?;
        model.archive_info.message_infos[0].data_references = vec![702];
        objects.push(model);
    }
    let document_member = compressed(objects)?;
    let view_member = compressed(vec![object(
        VIEW_STATE_ID,
        210,
        b"unselected view-state bytes".to_vec(),
    )?])?;
    let metadata_member = compressed(vec![object(
        METADATA_OBJECT_ID,
        METADATA_TYPE,
        metadata(mode)?,
    )?])?;
    Ok(litchi_iwa_archive::package::to_bytes(
        [
            (DOCUMENT_MEMBER, document_member.as_slice()),
            (VIEW_STATE_MEMBER, view_member.as_slice()),
            (METADATA_MEMBER, metadata_member.as_slice()),
            ("preview.jpg", b"control preview".as_slice()),
            ("preview-micro.jpg", b"control micro".as_slice()),
            ("preview-web.jpg", b"control web".as_slice()),
            ("Data/sentinel.bin", b"unrelated control data".as_slice()),
        ],
        Limits::default(),
    )?)
}

/// Rebuild the synthetic graph with the component split used by the native
/// split-owner source: the rooted model lives in CalculationEngine, its tile is a
/// Tables member, format/control lists are separate list members, and the
/// popup model is a separate current component.  Scalar controls are fully
/// metadata-owned across those members; popup lifecycle tests use the same
/// rooted graph to prove cross-member placement and save-token ownership.
fn split_component_fixture() -> TestResult<Vec<u8>> {
    let source = fixture(FixtureMode::Mixed)?;
    let archive = member_archive(&source, DOCUMENT_MEMBER)?;
    let document = archive
        .object(DOCUMENT_ID)
        .cloned()
        .ok_or_else(|| io::Error::other("Document object is missing"))?;
    let sheet = archive
        .object(SHEET_ID)
        .cloned()
        .ok_or_else(|| io::Error::other("Sheet object is missing"))?;
    let info = archive
        .object(TABLE_INFO_ID)
        .cloned()
        .ok_or_else(|| io::Error::other("TableInfo object is missing"))?;
    let mut model = archive
        .object(TABLE_MODEL_ID)
        .cloned()
        .ok_or_else(|| io::Error::other("TableModel object is missing"))?;
    let sidecar = archive
        .object(SIDECAR_ID)
        .ok_or_else(|| io::Error::other("sidecar object is missing"))?;
    let tile = archive
        .object(TILE_ID)
        .cloned()
        .ok_or_else(|| io::Error::other("Tile object is missing"))?;
    let popup = archive
        .object(CONTROL_MODEL_ID)
        .cloned()
        .ok_or_else(|| io::Error::other("Pop-Up model is missing"))?;

    let mut model_payload = tst::TableModelArchive::decode_from_slice(
        model
            .messages
            .first()
            .ok_or_else(|| io::Error::other("TableModel payload is missing"))?
            .data
            .as_slice(),
    )?;
    model_payload.base_data_store.format_table_pre_bnc = reference(FORMAT_LIST_ID);
    model_payload.base_data_store.format_table = Some(reference(FORMAT_LIST_ID));
    model_payload.base_data_store.control_cell_spec_table = Some(reference(CONTROL_LIST_ID));
    model
        .messages
        .first_mut()
        .ok_or_else(|| io::Error::other("TableModel payload is missing"))?
        .data = model_payload.encode_to_vec();
    if let Some(info) = model.archive_info.message_infos.first_mut() {
        info.object_references = vec![SIDECAR_ID, TILE_ID, FORMAT_LIST_ID, CONTROL_LIST_ID];
    }

    let scalar_sidecar = object_with_messages(sidecar, &[0, 1])?;
    let format_sidecar = object_with_messages_with_identifier(sidecar, FORMAT_LIST_ID, &[2])?;
    let control_sidecar = object_with_messages_with_identifier(sidecar, CONTROL_LIST_ID, &[3])?;

    let document_member = compressed(vec![document, sheet, info])?;
    let calculation_member = compressed(vec![model, scalar_sidecar])?;
    let tile_member = compressed(vec![tile])?;
    let format_member = compressed(vec![format_sidecar])?;
    let control_member = compressed(vec![control_sidecar])?;
    let popup_member = compressed(vec![popup])?;
    let view_member = Catalog::from_bytes(&source, Default::default())?
        .iter()
        .find(|entry| entry.name() == VIEW_STATE_MEMBER)
        .ok_or_else(|| io::Error::other("ViewState member is missing"))?
        .data()
        .to_vec();
    let metadata_member = compressed(vec![object(
        METADATA_OBJECT_ID,
        METADATA_TYPE,
        split_metadata_payload()?,
    )?])?;

    Ok(litchi_iwa_archive::package::to_bytes(
        [
            (DOCUMENT_MEMBER, document_member.as_slice()),
            (CALCULATION_MEMBER, calculation_member.as_slice()),
            (TILE_MEMBER, tile_member.as_slice()),
            (FORMAT_MEMBER, format_member.as_slice()),
            (CONTROL_MEMBER, control_member.as_slice()),
            (POPUP_MEMBER, popup_member.as_slice()),
            (VIEW_STATE_MEMBER, view_member.as_slice()),
            (METADATA_MEMBER, metadata_member.as_slice()),
            ("preview.jpg", b"split control preview".as_slice()),
            ("preview-micro.jpg", b"split control micro".as_slice()),
            ("preview-web.jpg", b"split control web".as_slice()),
            (
                "Data/sentinel.bin",
                b"split unrelated control data".as_slice(),
            ),
        ],
        Limits::default(),
    )?)
}

/// The native split fixture has one rooted Pop-Up Menu cell.  Duplicate that
/// cell into the adjacent column and raise both list refcounts so lifecycle
/// tests can prove a cross-component copy-on-write transition without
/// changing the rooted table topology.  The second cell is intentionally the
/// same semantic menu: the first replacement must leave its sibling and the
/// original PopupModel byte-identical.
fn split_shared_popup_fixture() -> TestResult<Vec<u8>> {
    let source = split_component_fixture()?;
    let source = rewrite_member(&source, TILE_MEMBER, |archive| {
        let object = archive
            .object_mut(TILE_ID)
            .ok_or_else(|| io::Error::other("split tile object is missing"))?;
        let message = object
            .messages
            .first_mut()
            .ok_or_else(|| io::Error::other("split tile payload is missing"))?;
        let mut tile = tst::Tile::decode_from_slice(message.data.as_slice())?;
        let row = tile
            .row_infos
            .iter_mut()
            .find(|row| row.tile_row_index == 4)
            .ok_or_else(|| io::Error::other("split popup row is missing"))?;
        let popup_cell = cell_for_control(5, 5, CellDataFormatKind::PopUpMenu, None)?;
        let (storage, offsets) = pack_row(vec![popup_cell.clone(), popup_cell, empty_cell()]);
        row.cell_count = 3;
        row.cell_storage_buffer = Some(storage);
        row.cell_offsets = Some(offsets);
        message.data = tile.encode_to_vec();
        Ok(())
    })?;
    let source = rewrite_split_list(
        &source,
        FORMAT_MEMBER,
        FORMAT_LIST_ID,
        tst::table_data_list::ListType::Format,
        |list| {
            list.entries
                .iter_mut()
                .find(|entry| entry.key == 5)
                .ok_or_else(|| io::Error::other("split popup format entry is missing"))?
                .refcount = 2;
            Ok(())
        },
    )?;
    rewrite_split_list(
        &source,
        CONTROL_MEMBER,
        CONTROL_LIST_ID,
        tst::table_data_list::ListType::ControlCellSpec,
        |list| {
            list.entries
                .iter_mut()
                .find(|entry| entry.key == 5)
                .ok_or_else(|| io::Error::other("split popup control entry is missing"))?
                .refcount = 2;
            Ok(())
        },
    )
}

/// Match the aggregate-only metadata shape accepted by the native Numbers
/// reader: the selected ControlCellSpec message names its popup model in the
/// ArchiveInfo aggregate, but has no FieldInfo path for that reference. The
/// sidecar components may also omit UUID-map entries; the physical graph and
/// control-to-popup edge remain authoritative for this compatibility case.
fn split_native_compatible_popup_fixture() -> TestResult<Vec<u8>> {
    let source = split_component_fixture()?;
    let source = rewrite_control_info(&source, |info| {
        assert_eq!(info.object_references, [CONTROL_MODEL_ID]);
        info.field_infos.clear();
        Ok(())
    })?;
    rewrite_metadata_root(&source, |metadata| {
        for identifier in [CONTROL_COMPONENT_ID, POPUP_COMPONENT_ID] {
            let component = metadata
                .components
                .iter_mut()
                .find(|component| component.identifier == identifier)
                .ok_or_else(|| io::Error::other("split popup component is missing"))?;
            component.object_uuid_map_entries.clear();
        }
        Ok(())
    })
}

fn object_with_messages(source: &ArchiveObject, indices: &[usize]) -> TestResult<ArchiveObject> {
    object_with_messages_with_identifier(
        source,
        source
            .archive_info
            .identifier
            .ok_or_else(|| io::Error::other("source object identifier is missing"))?,
        indices,
    )
}

fn object_with_messages_with_identifier(
    source: &ArchiveObject,
    identifier: u64,
    indices: &[usize],
) -> TestResult<ArchiveObject> {
    let messages = indices
        .iter()
        .map(|index| {
            source
                .messages
                .get(*index)
                .cloned()
                .ok_or_else(|| io::Error::other("sidecar message is missing"))
        })
        .collect::<Result<Vec<_>, _>>()?;
    let mut object = ArchiveObject::new(identifier, messages, Default::default())?;
    object.archive_info = source.archive_info.clone();
    object.archive_info.identifier = Some(identifier);
    object.archive_info.message_infos = indices
        .iter()
        .map(|index| {
            source
                .archive_info
                .message_infos
                .get(*index)
                .cloned()
                .ok_or_else(|| io::Error::other("sidecar message metadata is missing"))
        })
        .collect::<Result<Vec<_>, _>>()?;
    Ok(object)
}

fn split_metadata_component(
    identifier: u64,
    locator: &str,
    token: u64,
    object_ids: &[u64],
    external_references: &[tsp::ComponentExternalReference],
) -> TestResult<Vec<u8>> {
    let mut data = tsp::ComponentInfo {
        identifier,
        preferred_locator: locator.to_owned(),
        locator: Some(locator.to_owned()),
        save_token: Some(token),
        object_uuid_map_entries: object_ids.iter().copied().map(uuid_entry).collect(),
        external_references: external_references.to_vec(),
        ..Default::default()
    }
    .encode_to_vec();
    append_varint_field(&mut data, 90, identifier.saturating_add(20_000))?;
    Ok(data)
}

fn split_metadata_payload() -> TestResult<Vec<u8>> {
    let external = |component_identifier, object_identifier| tsp::ComponentExternalReference {
        component_identifier,
        object_identifier: Some(object_identifier),
        is_weak: Some(false),
    };
    let external_component = |component_identifier| tsp::ComponentExternalReference {
        component_identifier,
        object_identifier: None,
        is_weak: Some(false),
    };
    let document = split_metadata_component(
        100,
        "Document",
        9,
        &[DOCUMENT_ID, SHEET_ID, TABLE_INFO_ID],
        &[external(CALCULATION_COMPONENT_ID, TABLE_MODEL_ID)],
    )?;
    let calculation = split_metadata_component(
        CALCULATION_COMPONENT_ID,
        "CalculationEngine",
        10,
        &[TABLE_MODEL_ID],
        &[
            external(100, TABLE_INFO_ID),
            external_component(TILE_COMPONENT_ID),
            external_component(FORMAT_COMPONENT_ID),
            external_component(CONTROL_COMPONENT_ID),
        ],
    )?;
    let tile = split_metadata_component(TILE_COMPONENT_ID, "Tables/Tile", 10, &[], &[])?;
    let format = split_metadata_component(
        FORMAT_COMPONENT_ID,
        "Tables/DataList-904498-2",
        10,
        &[],
        &[],
    )?;
    let control = split_metadata_component(
        CONTROL_COMPONENT_ID,
        "Tables/DataList-904499-2",
        10,
        &[],
        &[external(POPUP_COMPONENT_ID, CONTROL_MODEL_ID)],
    )?;
    let popup = split_metadata_component(
        POPUP_COMPONENT_ID,
        "Tables/Popup-905753",
        10,
        &[CONTROL_MODEL_ID],
        &[],
    )?;
    let view = split_metadata_component(300, "ViewState", 7, &[VIEW_STATE_ID], &[])?;
    let versioned = split_metadata_component(100, "Document", 3, &[999], &[])?;
    let mut data = tsp::PackageMetadata {
        last_object_identifier: 1_000,
        save_token: Some(10),
        ..Default::default()
    }
    .encode_to_vec();
    for component in [document, calculation, tile, format, control, popup, view] {
        append_length_delimited_field(
            &mut data,
            3,
            &component,
            litchi_iwa_common::WireLimits::DEFAULT,
        )?;
    }
    append_length_delimited_field(
        &mut data,
        11,
        &versioned,
        litchi_iwa_common::WireLimits::DEFAULT,
    )?;
    append_varint_field(&mut data, 90, 0xfeed_beef)?;
    Ok(data)
}

fn member_archive(source: &[u8], member: &str) -> TestResult<Archive> {
    let catalog = Catalog::from_bytes(source, Default::default())?;
    let entry = catalog
        .iter()
        .find(|entry| entry.name() == member)
        .ok_or_else(|| io::Error::other(format!("member {member} is missing")))?;
    Ok(Archive::parse(
        SnappyStream::decompress(entry.data(), Default::default())?.as_bytes(),
        Default::default(),
    )?)
}

fn rewrite_member(
    source: &[u8],
    member: &str,
    mut rewrite: impl FnMut(&mut Archive) -> TestResult,
) -> TestResult<Vec<u8>> {
    let catalog = Catalog::from_bytes(source, Default::default())?;
    let entry = catalog
        .iter()
        .find(|entry| entry.name() == member)
        .ok_or_else(|| io::Error::other(format!("member {member} is missing")))?;
    let mut archive = Archive::parse(
        SnappyStream::decompress(entry.data(), Default::default())?.as_bytes(),
        Default::default(),
    )?;
    rewrite(&mut archive)?;
    let compressed =
        SnappyStream::compress(&archive.to_bytes(Default::default())?, Default::default())?;
    Ok(catalog.reassemble_to_bytes(
        &[litchi_iwa_archive::package::EntryEdit::new(
            member,
            &compressed,
        )],
        Limits::default(),
    )?)
}

fn rewrite_sidecar(
    source: &[u8],
    list_type: tst::table_data_list::ListType,
    mut rewrite: impl FnMut(&mut tst::TableDataList) -> TestResult,
) -> TestResult<Vec<u8>> {
    rewrite_member(source, DOCUMENT_MEMBER, |archive| {
        let object = archive
            .object_mut(SIDECAR_ID)
            .ok_or_else(|| io::Error::other("sidecar object is missing"))?;
        let index = object
            .messages
            .iter()
            .position(|message| {
                message.type_ == TABLE_DATA_LIST_TYPE
                    && tst::TableDataList::decode_from_slice(message.data.as_slice())
                        .map(|list| list.list_type == list_type as i32)
                        .unwrap_or(false)
            })
            .ok_or_else(|| io::Error::other("requested table-data list is missing"))?;
        let previous =
            tst::TableDataList::decode_from_slice(object.messages[index].data.as_slice())?;
        let mut current = previous.clone();
        rewrite(&mut current)?;
        object.messages[index].data = current.encode_to_vec();
        Ok(())
    })
}

fn rewrite_control_list(
    source: &[u8],
    rewrite: impl FnMut(&mut tst::TableDataList) -> TestResult,
) -> TestResult<Vec<u8>> {
    rewrite_sidecar(
        source,
        tst::table_data_list::ListType::ControlCellSpec,
        rewrite,
    )
}

fn rewrite_format_list(
    source: &[u8],
    rewrite: impl FnMut(&mut tst::TableDataList) -> TestResult,
) -> TestResult<Vec<u8>> {
    rewrite_sidecar(source, tst::table_data_list::ListType::Format, rewrite)
}

fn rewrite_tile(
    source: &[u8],
    mut rewrite: impl FnMut(&mut tst::Tile) -> TestResult,
) -> TestResult<Vec<u8>> {
    rewrite_member(source, DOCUMENT_MEMBER, |archive| {
        let object = archive
            .object_mut(TILE_ID)
            .ok_or_else(|| io::Error::other("tile object is missing"))?;
        let message = object
            .messages
            .first_mut()
            .ok_or_else(|| io::Error::other("tile payload is missing"))?;
        let mut tile = tst::Tile::decode_from_slice(message.data.as_slice())?;
        rewrite(&mut tile)?;
        message.data = tile.encode_to_vec();
        Ok(())
    })
}

fn rewrite_metadata_root(
    source: &[u8],
    rewrite: impl FnMut(&mut tsp::PackageMetadata) -> TestResult,
) -> TestResult<Vec<u8>> {
    rewrite_metadata_object(source, METADATA_OBJECT_ID, rewrite)
}

fn rewrite_metadata_object(
    source: &[u8],
    object_identifier: u64,
    mut rewrite: impl FnMut(&mut tsp::PackageMetadata) -> TestResult,
) -> TestResult<Vec<u8>> {
    rewrite_member(source, METADATA_MEMBER, |archive| {
        let object = archive
            .object_mut(object_identifier)
            .ok_or_else(|| io::Error::other("metadata object is missing"))?;
        let message = object
            .messages
            .iter_mut()
            .find(|message| message.type_ == METADATA_TYPE)
            .ok_or_else(|| io::Error::other("metadata payload is missing"))?;
        let mut metadata = tsp::PackageMetadata::decode_from_slice(message.data.as_slice())?;
        rewrite(&mut metadata)?;
        message.data = metadata.encode_to_vec();
        Ok(())
    })
}

fn control_message_index(archive: &Archive) -> TestResult<usize> {
    let object = archive
        .object(SIDECAR_ID)
        .ok_or_else(|| io::Error::other("sidecar object is missing"))?;
    object
        .messages
        .iter()
        .position(|message| {
            message.type_ == TABLE_DATA_LIST_TYPE
                && tst::TableDataList::decode_from_slice(message.data.as_slice())
                    .map(|list| {
                        list.list_type == tst::table_data_list::ListType::ControlCellSpec as i32
                    })
                    .unwrap_or(false)
        })
        .ok_or_else(|| io::Error::other("control list message is missing").into())
}

fn rewrite_control_info(
    source: &[u8],
    mut rewrite: impl FnMut(&mut litchi_iwa_core::MessageInfo) -> TestResult,
) -> TestResult<Vec<u8>> {
    let catalog = Catalog::from_bytes(source, Default::default())?;
    let split = catalog.iter().any(|entry| entry.name() == CONTROL_MEMBER);
    let (member, object_identifier) = if split {
        (CONTROL_MEMBER, CONTROL_LIST_ID)
    } else {
        (DOCUMENT_MEMBER, SIDECAR_ID)
    };
    rewrite_member(source, member, |archive| {
        let object = archive
            .object_mut(object_identifier)
            .ok_or_else(|| io::Error::other("sidecar object is missing"))?;
        let index = object
            .messages
            .iter()
            .position(|message| {
                message.type_ == TABLE_DATA_LIST_TYPE
                    && tst::TableDataList::decode_from_slice(message.data.as_slice())
                        .map(|list| {
                            list.list_type == tst::table_data_list::ListType::ControlCellSpec as i32
                        })
                        .unwrap_or(false)
            })
            .ok_or_else(|| io::Error::other("control list message is missing"))?;
        let info = object
            .archive_info
            .message_infos
            .get_mut(index)
            .ok_or_else(|| io::Error::other("control message metadata is missing"))?;
        rewrite(info)
    })
}

fn with_split_popup_control_metadata_corruption(
    source: &[u8],
    corruption: SplitPopupControlMetadataCorruption,
) -> TestResult<Vec<u8>> {
    rewrite_control_info(source, |info| {
        let mut field = FieldInfo::new(
            litchi_iwa_core::FieldPath::new(
                match corruption {
                    SplitPopupControlMetadataCorruption::DuplicateField => vec![3, 5],
                    SplitPopupControlMetadataCorruption::WrongPath => vec![3, 6],
                },
                litchi_iwa_core::Limits::default(),
            )
            .unwrap(),
            litchi_iwa_core::Limits::default(),
        )
        .unwrap();
        field.r#type = Some(FieldType::ObjectReference);
        field.object_references = vec![CONTROL_MODEL_ID];
        match corruption {
            SplitPopupControlMetadataCorruption::DuplicateField => {
                info.field_infos.push(field.clone());
                info.field_infos.push(field);
            },
            SplitPopupControlMetadataCorruption::WrongPath => info.field_infos.push(field),
        }
        Ok(())
    })
}

fn object_messages(
    source: &[u8],
    member: &str,
    identifier: u64,
) -> TestResult<Vec<(u32, Vec<u8>)>> {
    Ok(member_archive(source, member)?
        .object(identifier)
        .ok_or_else(|| io::Error::other("object is missing"))?
        .messages
        .iter()
        .map(|message| (message.type_, message.data.clone()))
        .collect())
}

fn control_entries(source: &[u8]) -> TestResult<Vec<tst::table_data_list::ListEntry>> {
    let archive = member_archive(source, DOCUMENT_MEMBER)?;
    let object = archive
        .object(SIDECAR_ID)
        .ok_or_else(|| io::Error::other("sidecar object is missing"))?;
    for message in &object.messages {
        if message.type_ != TABLE_DATA_LIST_TYPE {
            continue;
        }
        let list = tst::TableDataList::decode_from_slice(message.data.as_slice())?;
        if list.list_type == tst::table_data_list::ListType::ControlCellSpec as i32 {
            return Ok(list.entries);
        }
    }
    Err(io::Error::other("control list is missing").into())
}

fn format_entries(source: &[u8]) -> TestResult<Vec<tst::table_data_list::ListEntry>> {
    let archive = member_archive(source, DOCUMENT_MEMBER)?;
    let object = archive
        .object(SIDECAR_ID)
        .ok_or_else(|| io::Error::other("sidecar object is missing"))?;
    for message in &object.messages {
        if message.type_ != TABLE_DATA_LIST_TYPE {
            continue;
        }
        let list = tst::TableDataList::decode_from_slice(message.data.as_slice())?;
        if list.list_type == tst::table_data_list::ListType::Format as i32 {
            return Ok(list.entries);
        }
    }
    Err(io::Error::other("format list is missing").into())
}

fn control_message_info(source: &[u8]) -> TestResult<litchi_iwa_core::MessageInfo> {
    let archive = member_archive(source, DOCUMENT_MEMBER)?;
    let index = control_message_index(&archive)?;
    archive
        .object(SIDECAR_ID)
        .and_then(|object| object.archive_info.message_infos.get(index))
        .cloned()
        .ok_or_else(|| io::Error::other("control message metadata is missing").into())
}

fn assert_control_metadata_exact(source: &[u8]) -> TestResult {
    let entries = control_entries(source)?;
    let info = control_message_info(source)?;
    let mut expected = Vec::new();
    for entry in &entries {
        if let Some(spec) = &entry.cell_spec
            && let Some(reference) = &spec.chooser_control_popup_model
        {
            expected.push((entry.key, reference.identifier));
        }
    }
    let expected_ids = expected
        .iter()
        .map(|(_, identifier)| *identifier)
        .collect::<Vec<_>>();
    assert_eq!(info.object_references, expected_ids);
    for (key, identifier) in expected {
        let matches = info
            .field_infos
            .iter()
            .filter(|field| field.path.as_slice() == [3, key])
            .collect::<Vec<_>>();
        assert_eq!(matches.len(), 1, "control FieldInfo path [{key}]");
        assert_eq!(matches[0].object_references.as_slice(), [identifier]);
    }
    assert!(info.field_infos.iter().all(|field| {
        field.path.as_slice().first() != Some(&3)
            || entries
                .iter()
                .any(|entry| field.path.as_slice() == [3, entry.key])
    }));
    Ok(())
}

fn changed_members(source: &[u8], target: &[u8]) -> TestResult<Vec<String>> {
    let before = Catalog::from_bytes(source, Default::default())?;
    let after = Catalog::from_bytes(target, Default::default())?;
    let mut changed = Vec::new();
    for entry in before.iter() {
        let other = after
            .iter()
            .find(|candidate| candidate.name() == entry.name());
        let Some(other) = other else {
            if entry.name().starts_with("preview") {
                continue;
            }
            return Err(io::Error::other("candidate member disappeared").into());
        };
        if entry.data() != other.data() {
            changed.push(entry.name().to_owned());
        }
    }
    Ok(changed)
}

fn metadata_payload(source: &[u8]) -> TestResult<tsp::PackageMetadata> {
    let archive = member_archive(source, METADATA_MEMBER)?;
    let object = archive
        .object(METADATA_OBJECT_ID)
        .ok_or_else(|| io::Error::other("metadata object is missing"))?;
    let message = object
        .messages
        .iter()
        .find(|message| message.type_ == METADATA_TYPE)
        .ok_or_else(|| io::Error::other("metadata payload is missing"))?;
    Ok(tsp::PackageMetadata::decode_from_slice(
        message.data.as_slice(),
    )?)
}

fn metadata_external_signature(
    source: &[u8],
) -> TestResult<Vec<(u64, u64, Option<u64>, Option<bool>)>> {
    let mut edges = Vec::new();
    for component in metadata_payload(source)?.components {
        for edge in component.external_references {
            edges.push((
                component.identifier,
                edge.component_identifier,
                edge.object_identifier,
                edge.is_weak,
            ));
        }
    }
    edges.sort();
    Ok(edges)
}

fn assert_split_native_metadata_shape(source: &[u8]) -> TestResult {
    let metadata = metadata_payload(source)?;
    for identifier in [TILE_COMPONENT_ID, FORMAT_COMPONENT_ID, CONTROL_COMPONENT_ID] {
        let component = metadata
            .components
            .iter()
            .find(|component| component.identifier == identifier)
            .ok_or_else(|| io::Error::other("required sidecar metadata is missing"))?;
        assert!(
            component.object_uuid_map_entries.is_empty(),
            "native sidecar object IDs must not be treated as UUID-owned: {identifier}"
        );
    }
    let calculation = metadata
        .components
        .iter()
        .find(|component| component.identifier == CALCULATION_COMPONENT_ID)
        .ok_or_else(|| io::Error::other("CalculationEngine metadata is missing"))?;
    for identifier in [TILE_COMPONENT_ID, FORMAT_COMPONENT_ID, CONTROL_COMPONENT_ID] {
        let edges = calculation
            .external_references
            .iter()
            .filter(|edge| edge.component_identifier == identifier)
            .collect::<Vec<_>>();
        assert_eq!(edges.len(), 1, "sidecar component edge {identifier}");
        assert_eq!(edges[0].object_identifier, None);
        assert_eq!(edges[0].is_weak, Some(false));
    }
    Ok(())
}

fn member_for_metadata_component(identifier: u64) -> Option<&'static str> {
    match identifier {
        CALCULATION_COMPONENT_ID => Some(CALCULATION_MEMBER),
        TILE_COMPONENT_ID => Some(TILE_MEMBER),
        FORMAT_COMPONENT_ID => Some(FORMAT_MEMBER),
        CONTROL_COMPONENT_ID => Some(CONTROL_MEMBER),
        POPUP_COMPONENT_ID => Some(POPUP_MEMBER),
        300 => Some(VIEW_STATE_MEMBER),
        _ => None,
    }
}

fn assert_split_metadata_transition(
    source: &[u8],
    target: &[u8],
    changed: &[String],
) -> TestResult {
    let before = metadata_payload(source)?;
    let after = metadata_payload(target)?;
    assert_eq!(
        after.save_token,
        before.save_token.and_then(|token| token.checked_add(1)),
        "the root metadata save token must advance exactly once",
    );
    assert_eq!(
        metadata_external_signature(source)?,
        metadata_external_signature(target)?,
        "scalar COW must not fabricate or drop external ownership edges",
    );
    for component in &before.components {
        let candidate = after
            .components
            .iter()
            .find(|other| other.identifier == component.identifier)
            .ok_or_else(|| io::Error::other("metadata component disappeared"))?;
        let member = member_for_metadata_component(component.identifier);
        let changed_member = member.is_some_and(|member| changed.iter().any(|name| name == member));
        assert_eq!(
            candidate.save_token,
            if changed_member {
                component.save_token.and_then(|token| token.checked_add(1))
            } else {
                component.save_token
            },
            "unexpected save-token transition for metadata component {}",
            component.identifier,
        );
    }
    for identifier in [TILE_COMPONENT_ID, FORMAT_COMPONENT_ID, CONTROL_COMPONENT_ID] {
        let source_component = before
            .components
            .iter()
            .find(|component| component.identifier == identifier)
            .ok_or_else(|| io::Error::other("required sidecar metadata is missing"))?;
        let target_component = after
            .components
            .iter()
            .find(|component| component.identifier == identifier)
            .ok_or_else(|| io::Error::other("required sidecar metadata disappeared"))?;
        assert_eq!(
            target_component.save_token,
            source_component
                .save_token
                .and_then(|token| token.checked_add(1)),
            "sidecar component {identifier} must advance exactly once",
        );
    }
    let source_model = before
        .components
        .iter()
        .find(|component| component.identifier == CALCULATION_COMPONENT_ID)
        .ok_or_else(|| io::Error::other("CalculationEngine metadata is missing"))?;
    let target_model = after
        .components
        .iter()
        .find(|component| component.identifier == CALCULATION_COMPONENT_ID)
        .ok_or_else(|| io::Error::other("CalculationEngine metadata disappeared"))?;
    assert_eq!(
        target_model.save_token, source_model.save_token,
        "the model component token must remain unchanged"
    );
    Ok(())
}

fn assert_split_scalar_locality(source: &[u8], target: &[u8], changed: &[String]) -> TestResult {
    let allowed = [
        TILE_MEMBER,
        FORMAT_MEMBER,
        CONTROL_MEMBER,
        METADATA_MEMBER,
        "preview.jpg",
        "preview-micro.jpg",
        "preview-web.jpg",
    ];
    assert!(
        changed
            .iter()
            .all(|member| allowed.contains(&member.as_str())),
        "unexpected split scalar member mutation: {changed:?}",
    );
    for required in [TILE_MEMBER, FORMAT_MEMBER, CONTROL_MEMBER, METADATA_MEMBER] {
        assert!(
            changed.iter().any(|member| member == required),
            "split scalar edit did not touch required member {required}"
        );
    }
    let before = Catalog::from_bytes(source, Default::default())?;
    let after = Catalog::from_bytes(target, Default::default())?;
    for member in [
        DOCUMENT_MEMBER,
        CALCULATION_MEMBER,
        POPUP_MEMBER,
        VIEW_STATE_MEMBER,
        "Data/sentinel.bin",
    ] {
        let source_entry = before
            .iter()
            .find(|entry| entry.name() == member)
            .ok_or_else(|| io::Error::other(format!("source member {member} is missing")))?;
        let target_entry = after
            .iter()
            .find(|entry| entry.name() == member)
            .ok_or_else(|| io::Error::other(format!("target member {member} is missing")))?;
        assert_eq!(
            source_entry.data(),
            target_entry.data(),
            "unselected split member {member} changed"
        );
    }
    Ok(())
}

fn split_popup_model_ids(source: &[u8]) -> TestResult<Vec<u64>> {
    let mut identifiers = Vec::new();
    for entry in Catalog::from_bytes(source, Default::default())?.iter() {
        if !entry.name().ends_with(".iwa") {
            continue;
        }
        let archive = Archive::parse(
            SnappyStream::decompress(entry.data(), Default::default())?.as_bytes(),
            Default::default(),
        )?;
        identifiers.extend(
            archive
                .objects
                .iter()
                .filter(|object| object.messages.iter().any(|message| message.type_ == 6_206))
                .filter_map(|object| object.archive_info.identifier),
        );
    }
    Ok(identifiers)
}

fn split_max_iwa_stream_bytes(source: &[u8]) -> TestResult<usize> {
    let mut maximum = 0;
    for entry in Catalog::from_bytes(source, Default::default())?.iter() {
        if !entry.name().ends_with(".iwa") {
            continue;
        }
        maximum = maximum.max(
            SnappyStream::decompress(entry.data(), Default::default())?
                .as_bytes()
                .len(),
        );
    }
    Ok(maximum)
}

fn split_popup_model_member(source: &[u8], identifier: u64) -> TestResult<&'static str> {
    for entry in Catalog::from_bytes(source, Default::default())?.iter() {
        if !entry.name().ends_with(".iwa") {
            continue;
        }
        let archive = Archive::parse(
            SnappyStream::decompress(entry.data(), Default::default())?.as_bytes(),
            Default::default(),
        )?;
        if archive.objects.iter().any(|object| {
            object.archive_info.identifier == Some(identifier)
                && object.messages.iter().any(|message| message.type_ == 6_206)
        }) {
            return match entry.name() {
                POPUP_MEMBER => Ok(POPUP_MEMBER),
                CONTROL_MEMBER => Ok(CONTROL_MEMBER),
                _ => Err(io::Error::other("popup model has an unsupported owner member").into()),
            };
        }
    }
    Err(io::Error::other("popup model owner member is missing").into())
}

fn split_component_for_member(member: &str) -> Option<u64> {
    match member {
        DOCUMENT_MEMBER => Some(100),
        CALCULATION_MEMBER => Some(CALCULATION_COMPONENT_ID),
        TILE_MEMBER => Some(TILE_COMPONENT_ID),
        FORMAT_MEMBER => Some(FORMAT_COMPONENT_ID),
        CONTROL_MEMBER => Some(CONTROL_COMPONENT_ID),
        POPUP_MEMBER => Some(POPUP_COMPONENT_ID),
        VIEW_STATE_MEMBER => Some(300),
        _ => None,
    }
}

fn split_popup_component_member(identifier: u64) -> Option<&'static str> {
    match identifier {
        100 => Some(DOCUMENT_MEMBER),
        CALCULATION_COMPONENT_ID => Some(CALCULATION_MEMBER),
        TILE_COMPONENT_ID => Some(TILE_MEMBER),
        FORMAT_COMPONENT_ID => Some(FORMAT_MEMBER),
        CONTROL_COMPONENT_ID => Some(CONTROL_MEMBER),
        POPUP_COMPONENT_ID => Some(POPUP_MEMBER),
        300 => Some(VIEW_STATE_MEMBER),
        _ => None,
    }
}

fn assert_split_popup_metadata_transition(
    source: &[u8],
    target: &[u8],
    changed: &[String],
) -> TestResult {
    let before = metadata_payload(source)?;
    let after = metadata_payload(target)?;
    assert_eq!(
        after.save_token,
        before.save_token.and_then(|token| token.checked_add(1)),
        "the split popup root metadata token must advance exactly once",
    );
    let before_edges = metadata_external_signature(source)?;
    let after_edges = metadata_external_signature(target)?;
    let source_models = split_popup_model_ids(source)?;
    let target_models = split_popup_model_ids(target)?;
    assert!(
        after_edges.iter().all(|(_, component, object, weak)| {
            *component != POPUP_COMPONENT_ID
                || (*weak != Some(true)
                    && object.is_none_or(|identifier| {
                        split_popup_model_ids(target)
                            .map(|ids| ids.contains(&identifier))
                            .unwrap_or(false)
                    }))
        }),
        "split popup external ownership contains a stale/weak target",
    );
    let has_cross_component_model = target_models.iter().copied().any(|identifier| {
        split_popup_model_member(target, identifier)
            .map(|member| member == POPUP_MEMBER)
            .unwrap_or(false)
    });
    if has_cross_component_model {
        assert!(
            after_edges
                .iter()
                .any(|(source_component, target_component, _, weak)| {
                    *source_component == CONTROL_COMPONENT_ID
                        && *target_component == POPUP_COMPONENT_ID
                        && *weak != Some(true)
                }),
            "split popup control component lost its current ownership edge",
        );
    }
    if target_models.len() > source_models.len() {
        let fresh_model = target_models
            .iter()
            .find(|identifier| !source_models.contains(identifier))
            .copied()
            .ok_or_else(|| io::Error::other("split popup fresh model is missing"))?;
        let fresh_member = split_popup_model_member(target, fresh_model)?;
        let fresh_component = split_component_for_member(fresh_member)
            .ok_or_else(|| io::Error::other("fresh popup component is unknown"))?;
        if fresh_component != CONTROL_COMPONENT_ID {
            assert!(
                after_edges
                    .iter()
                    .any(|(source_component, target_component, object, weak)| {
                        *source_component == CONTROL_COMPONENT_ID
                            && *target_component == fresh_component
                            && *weak != Some(true)
                            && (object.is_none() || object == &Some(fresh_model))
                    }),
                "split popup COW did not retain ownership for the fresh model",
            );
        }
    }
    if before_edges != after_edges {
        // A COW transition may replace one object-specific edge with another
        // object-specific edge; every edge remains checked above.  No
        // unrelated component edge may be manufactured by the popup owner.
        assert!(after_edges.iter().all(|edge| {
            edge.0 == CONTROL_COMPONENT_ID && edge.1 == POPUP_COMPONENT_ID
                || before_edges.contains(edge)
        }));
    }
    for component in &before.components {
        let candidate = after
            .components
            .iter()
            .find(|other| other.identifier == component.identifier)
            .ok_or_else(|| io::Error::other("split popup metadata component disappeared"))?;
        let Some(member) = split_popup_component_member(component.identifier) else {
            assert_eq!(candidate.save_token, component.save_token);
            continue;
        };
        let member_changed = changed.iter().any(|name| name == member);
        assert_eq!(
            candidate.save_token,
            if member_changed {
                after.save_token
            } else {
                component.save_token
            },
            "unexpected split popup save-token transition for component {}",
            component.identifier,
        );
    }
    Ok(())
}

fn assert_split_popup_locality(
    source: &[u8],
    target: &[u8],
    changed: &[String],
    popup_changed: bool,
) -> TestResult {
    let allowed = [
        TILE_MEMBER,
        FORMAT_MEMBER,
        CONTROL_MEMBER,
        POPUP_MEMBER,
        METADATA_MEMBER,
        "preview.jpg",
        "preview-micro.jpg",
        "preview-web.jpg",
    ];
    assert!(
        changed
            .iter()
            .all(|member| allowed.contains(&member.as_str())),
        "unexpected split popup member mutation: {changed:?}",
    );
    for required in [TILE_MEMBER, CONTROL_MEMBER, METADATA_MEMBER] {
        assert!(
            changed.iter().any(|member| member == required),
            "split popup edit did not touch required member {required}"
        );
    }
    if popup_changed {
        assert!(
            changed
                .iter()
                .any(|member| member == POPUP_MEMBER || member == CONTROL_MEMBER),
            "split popup graph transition did not mutate its model owner member",
        );
    } else {
        assert!(
            changed.iter().all(|member| member != POPUP_MEMBER),
            "split popup reuse unexpectedly rewrote the popup model member",
        );
    }
    let before = Catalog::from_bytes(source, Default::default())?;
    let after = Catalog::from_bytes(target, Default::default())?;
    for member in [
        DOCUMENT_MEMBER,
        CALCULATION_MEMBER,
        VIEW_STATE_MEMBER,
        "Data/sentinel.bin",
    ] {
        let source_entry = before
            .iter()
            .find(|entry| entry.name() == member)
            .ok_or_else(|| io::Error::other(format!("source member {member} is missing")))?;
        let target_entry = after
            .iter()
            .find(|entry| entry.name() == member)
            .ok_or_else(|| io::Error::other(format!("target member {member} is missing")))?;
        assert_eq!(
            source_entry.data(),
            target_entry.data(),
            "unselected split popup member {member} changed"
        );
    }
    if !popup_changed {
        let source_entry = before
            .iter()
            .find(|entry| entry.name() == POPUP_MEMBER)
            .ok_or_else(|| io::Error::other("source popup member is missing"))?;
        let target_entry = after
            .iter()
            .find(|entry| entry.name() == POPUP_MEMBER)
            .ok_or_else(|| io::Error::other("target popup member is missing"))?;
        assert_eq!(source_entry.data(), target_entry.data());
    }
    Ok(())
}

fn split_list_entries(
    source: &[u8],
    member: &str,
    object_identifier: u64,
    list_type: tst::table_data_list::ListType,
) -> TestResult<Vec<tst::table_data_list::ListEntry>> {
    let archive = member_archive(source, member)?;
    let object = archive
        .object(object_identifier)
        .ok_or_else(|| io::Error::other("split list object is missing"))?;
    for message in &object.messages {
        if message.type_ != TABLE_DATA_LIST_TYPE {
            continue;
        }
        let list = tst::TableDataList::decode_from_slice(message.data.as_slice())?;
        if list.list_type == list_type as i32 {
            return Ok(list.entries);
        }
    }
    Err(io::Error::other("split table-data list is missing").into())
}

fn rewrite_split_list(
    source: &[u8],
    member: &str,
    object_identifier: u64,
    list_type: tst::table_data_list::ListType,
    mut rewrite: impl FnMut(&mut tst::TableDataList) -> TestResult,
) -> TestResult<Vec<u8>> {
    rewrite_member(source, member, |archive| {
        let object = archive
            .object_mut(object_identifier)
            .ok_or_else(|| io::Error::other("split list object is missing"))?;
        let index = object
            .messages
            .iter()
            .position(|message| {
                message.type_ == TABLE_DATA_LIST_TYPE
                    && tst::TableDataList::decode_from_slice(message.data.as_slice())
                        .map(|list| list.list_type == list_type as i32)
                        .unwrap_or(false)
            })
            .ok_or_else(|| io::Error::other("split table-data list is missing"))?;
        let mut list =
            tst::TableDataList::decode_from_slice(object.messages[index].data.as_slice())?;
        rewrite(&mut list)?;
        object.messages[index].data = list.encode_to_vec();
        Ok(())
    })
}

fn assert_previews_invalidated(source: &[u8], target: &[u8]) -> TestResult {
    let before = Catalog::from_bytes(source, Default::default())?;
    let after = Catalog::from_bytes(target, Default::default())?;
    for name in ["preview.jpg", "preview-micro.jpg", "preview-web.jpg"] {
        assert!(before.iter().any(|entry| entry.name() == name));
        assert!(after.iter().all(|entry| entry.name() != name));
    }
    Ok(())
}

fn assert_changed_edit_rejects(source: &[u8], label: &str) -> TestResult {
    let package = match Package::from_bytes(source) {
        Err(_) => return Ok(()),
        Ok(package) => package,
    };
    let before = package.exact_bytes();
    let edit = match package.edit_table_cell_control_format(
        SheetSelector::index(0),
        TableSelector::index(0),
        At::new(0, 0),
    ) {
        Err(_) => return Ok(()),
        Ok(edit) => edit,
    };
    assert!(
        edit.set(CellControl::StarRating(StarRating))
            .commit()
            .is_err(),
        "hostile control graph published: {label}"
    );
    assert_eq!(package.exact_bytes(), before);
    Ok(())
}

fn assert_read_rejects(source: &[u8], label: &str) -> TestResult {
    let package = match Package::from_bytes(source) {
        Err(_) => return Ok(()),
        Ok(package) => package,
    };
    match package.table_cell_control_format(
        SheetSelector::index(0),
        TableSelector::index(0),
        At::new(0, 0),
    ) {
        Err(_) => Ok(()),
        Ok(value) => Err(io::Error::other(format!(
            "hostile control graph accepted: {label}: {value:?}"
        ))
        .into()),
    }
}

fn assert_split_owner_rejects(source: &[u8], label: &str) -> TestResult {
    let package = match Package::from_bytes(source) {
        Err(_) => return Ok(()),
        Ok(package) => package,
    };
    let before = package.exact_bytes();
    assert!(
        package
            .table_cell_control_format(
                SheetSelector::index(0),
                TableSelector::index(0),
                At::new(0, 0),
            )
            .is_err(),
        "hostile split graph read was accepted: {label}"
    );
    let result = package
        .edit_table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(0, 0),
        )
        .and_then(|edit| edit.set(CellControl::StarRating(StarRating)).commit());
    assert!(result.is_err(), "hostile split graph published: {label}");
    assert_eq!(package.exact_bytes(), before);
    Ok(())
}

fn assert_split_popup_owner_rejects(source: &[u8], label: &str) -> TestResult {
    let package = match Package::from_bytes(source) {
        Err(_) => return Ok(()),
        Ok(package) => package,
    };
    let before = package.exact_bytes();
    let position = At::new(4, 0);
    assert!(
        package
            .table_cell_control_format(SheetSelector::index(0), TableSelector::index(0), position)
            .is_err(),
        "hostile split popup read was accepted: {label}"
    );
    let replacement = CellControl::PopUpMenu(PopUpMenu::new(["Rejected"])?);
    let result = package
        .edit_table_cell_control_format(SheetSelector::index(0), TableSelector::index(0), position)
        .and_then(|edit| edit.set(replacement).commit());
    assert!(result.is_err(), "hostile split popup published: {label}");
    assert_eq!(package.exact_bytes(), before);
    Ok(())
}

fn with_corruption(source: &[u8], corruption: Corruption) -> TestResult<Vec<u8>> {
    match corruption {
        Corruption::WrongInteraction => rewrite_control_list(source, |list| {
            list.entries[0]
                .cell_spec
                .as_mut()
                .ok_or_else(|| io::Error::other("control spec missing"))?
                .interaction_type = 999;
            Ok(())
        }),
        Corruption::MissingCellSpec => rewrite_control_list(source, |list| {
            list.entries[0].cell_spec = None;
            Ok(())
        }),
        Corruption::ZeroRefcount => rewrite_control_list(source, |list| {
            list.entries[0].refcount = 0;
            Ok(())
        }),
        Corruption::DuplicateControlKey => rewrite_control_list(source, |list| {
            let duplicate = list
                .entries
                .first()
                .cloned()
                .ok_or_else(|| io::Error::other("control entry missing"))?;
            list.entries.push(duplicate);
            Ok(())
        }),
        Corruption::SegmentedControlList => rewrite_control_list(source, |list| {
            list.segments.push(reference(999));
            Ok(())
        }),
        Corruption::DuplicateControlList => rewrite_member(source, DOCUMENT_MEMBER, |archive| {
            let index = control_message_index(archive)?;
            let object = archive
                .object_mut(SIDECAR_ID)
                .ok_or_else(|| io::Error::other("sidecar object missing"))?;
            let message = object.messages[index].clone();
            let info = object
                .archive_info
                .message_infos
                .get(index)
                .cloned()
                .ok_or_else(|| io::Error::other("control metadata missing"))?;
            object.messages.push(message);
            object.archive_info.message_infos.push(info);
            Ok(())
        }),
        Corruption::ControlAggregateWrong => rewrite_control_info(source, |info| {
            info.object_references = vec![999];
            Ok(())
        }),
        Corruption::ControlAggregateMissing => rewrite_control_info(source, |info| {
            info.object_references.clear();
            Ok(())
        }),
        Corruption::ControlFieldInfoMissing => rewrite_control_info(source, |info| {
            info.field_infos.clear();
            Ok(())
        }),
        Corruption::ControlFieldInfoWrong => rewrite_control_info(source, |info| {
            let field = info
                .field_infos
                .first_mut()
                .ok_or_else(|| io::Error::other("control field metadata missing"))?;
            field.object_references = vec![999];
            Ok(())
        }),
        Corruption::ControlFieldInfoExtra => rewrite_control_info(source, |info| {
            let mut field = FieldInfo::new(
                litchi_iwa_core::FieldPath::new(vec![3, 99], litchi_iwa_core::Limits::default())
                    .unwrap(),
                litchi_iwa_core::Limits::default(),
            )
            .unwrap();
            field.r#type = Some(FieldType::ObjectReference);
            field.object_references = vec![999];
            info.field_infos.push(field);
            Ok(())
        }),
        Corruption::ControlKeyOverflow => rewrite_control_list(source, |list| {
            list.next_list_id = u32::MAX;
            if let Some(entry) = list.entries.first_mut() {
                entry.key = u32::MAX;
            }
            Ok(())
        }),
        Corruption::MissingPopupModel => rewrite_member(source, DOCUMENT_MEMBER, |archive| {
            archive
                .objects
                .retain(|object| object.archive_info.identifier != Some(CONTROL_MODEL_ID));
            Ok(())
        }),
        Corruption::WrongPopupModelType => rewrite_member(source, DOCUMENT_MEMBER, |archive| {
            let object = archive
                .object_mut(CONTROL_MODEL_ID)
                .ok_or_else(|| io::Error::other("control model missing"))?;
            object.messages[0].type_ += 1;
            Ok(())
        }),
        Corruption::DeprecatedReferenceType => rewrite_control_list(source, |list| {
            let reference = list
                .entries
                .iter_mut()
                .find_map(|entry| {
                    entry
                        .cell_spec
                        .as_mut()
                        .and_then(|spec| spec.chooser_control_popup_model.as_mut())
                })
                .ok_or_else(|| io::Error::other("popup reference missing"))?;
            reference.deprecated_type = Some(1);
            Ok(())
        }),
        Corruption::DeprecatedExternalReference => rewrite_control_list(source, |list| {
            let reference = list
                .entries
                .iter_mut()
                .find_map(|entry| {
                    entry
                        .cell_spec
                        .as_mut()
                        .and_then(|spec| spec.chooser_control_popup_model.as_mut())
                })
                .ok_or_else(|| io::Error::other("popup reference missing"))?;
            reference.deprecated_is_external = Some(true);
            Ok(())
        }),
        Corruption::WrongBncKind => rewrite_tile(source, |tile| {
            let row = tile
                .row_infos
                .first_mut()
                .ok_or_else(|| io::Error::other("tile row missing"))?;
            let (storage, offsets) = pack_row(vec![number_cell(1.0)?, empty_cell(), empty_cell()]);
            row.cell_storage_buffer = Some(storage);
            row.cell_offsets = Some(offsets);
            row.cell_count = 3;
            Ok(())
        }),
        Corruption::MissingFormatEntry => rewrite_format_list(source, |list| {
            list.entries.clear();
            Ok(())
        }),
        Corruption::FormatRefcountUndercount => rewrite_format_list(source, |list| {
            list.entries
                .first_mut()
                .ok_or_else(|| io::Error::other("format entry missing"))?
                .refcount = 0;
            Ok(())
        }),
        Corruption::ControlRefcountUndercount => rewrite_control_list(source, |list| {
            list.entries
                .first_mut()
                .ok_or_else(|| io::Error::other("control entry missing"))?
                .refcount = 0;
            Ok(())
        }),
        Corruption::FormatRefcountOvercount => rewrite_format_list(source, |list| {
            list.entries
                .first_mut()
                .ok_or_else(|| io::Error::other("format entry missing"))?
                .refcount = 99;
            Ok(())
        }),
        Corruption::ControlRefcountOvercount => rewrite_control_list(source, |list| {
            list.entries
                .first_mut()
                .ok_or_else(|| io::Error::other("control entry missing"))?
                .refcount = 99;
            Ok(())
        }),
    }
}

fn with_metadata_corruption(source: &[u8], corruption: MetadataCorruption) -> TestResult<Vec<u8>> {
    rewrite_metadata_root(source, |metadata| {
        let document = metadata
            .components
            .iter_mut()
            .find(|component| component.identifier == 100)
            .ok_or_else(|| io::Error::other("Document metadata is missing"))?;
        match corruption {
            MetadataCorruption::MissingControlUuid => {
                document
                    .object_uuid_map_entries
                    .retain(|entry| entry.identifier != CONTROL_MODEL_ID);
            },
            MetadataCorruption::VersionedOnlyControlUuid => {
                document
                    .object_uuid_map_entries
                    .retain(|entry| entry.identifier != CONTROL_MODEL_ID);
                let versioned = metadata
                    .versioned_components
                    .iter_mut()
                    .find(|component| component.identifier == 100)
                    .ok_or_else(|| io::Error::other("versioned Document is missing"))?;
                versioned
                    .object_uuid_map_entries
                    .push(uuid_entry(CONTROL_MODEL_ID));
            },
            MetadataCorruption::DuplicateControlUuid => {
                document
                    .object_uuid_map_entries
                    .push(uuid_entry(CONTROL_MODEL_ID));
            },
            MetadataCorruption::AmbiguousControlIdentifier => {
                document.ambiguous_object_identifiers.push(CONTROL_MODEL_ID);
            },
            MetadataCorruption::DataOwnerControlIdentifier => {
                document.data_references.push(tsp::ComponentDataReference {
                    data_identifier: 1_001,
                    object_reference_list: vec![tsp::component_data_reference::ObjectReference {
                        object_identifier: CONTROL_MODEL_ID,
                        count: 1,
                    }],
                });
            },
            MetadataCorruption::RootDataMapControlIdentifier => {
                metadata.data_metadata_map = Some(reference(CONTROL_MODEL_ID));
            },
        }
        Ok(())
    })
}

fn with_physical_alias(source: &[u8]) -> TestResult<Vec<u8>> {
    with_physical_alias_for_member(source, DOCUMENT_MEMBER, "Index/ControlAlias.iwa")
}

fn with_physical_alias_for_member(source: &[u8], member: &str, alias: &str) -> TestResult<Vec<u8>> {
    let catalog = Catalog::from_bytes(source, Default::default())?;
    let aliased = catalog
        .iter()
        .find(|entry| entry.name() == member)
        .ok_or_else(|| io::Error::other(format!("{member} member missing")))?
        .data()
        .to_vec();
    let mut entries = catalog
        .iter()
        .map(|entry| (entry.name().to_owned(), entry.data().to_vec()))
        .collect::<Vec<_>>();
    entries.push((alias.to_owned(), aliased));
    Ok(litchi_iwa_archive::package::to_bytes(
        entries
            .iter()
            .map(|(name, data)| (name.as_str(), data.as_slice())),
        Limits::default(),
    )?)
}

fn with_explicit_locator(source: &[u8]) -> TestResult<Vec<u8>> {
    rewrite_metadata_root(source, |metadata| {
        let document = metadata
            .components
            .iter_mut()
            .find(|component| component.identifier == 100)
            .ok_or_else(|| io::Error::other("Document metadata is missing"))?;
        document.preferred_locator = "Document-preferred-alias".to_owned();
        document.locator = Some("Document".to_owned());
        Ok(())
    })
}

fn with_reserved_identifier(source: &[u8], identifier: u64) -> TestResult<Vec<u8>> {
    rewrite_metadata_root(source, |metadata| {
        let document = metadata
            .components
            .iter_mut()
            .find(|component| component.identifier == 100)
            .ok_or_else(|| io::Error::other("Document metadata is missing"))?;
        document.ambiguous_object_identifiers.push(identifier);
        Ok(())
    })
}

fn with_split_metadata_corruption(
    source: &[u8],
    corruption: SplitMetadataCorruption,
) -> TestResult<Vec<u8>> {
    if matches!(corruption, SplitMetadataCorruption::OpaquePopupInbound) {
        return rewrite_member(source, VIEW_STATE_MEMBER, |archive| {
            let object = archive
                .object_mut(VIEW_STATE_ID)
                .ok_or_else(|| io::Error::other("ViewState object is missing"))?;
            let info = object
                .archive_info
                .message_infos
                .first_mut()
                .ok_or_else(|| io::Error::other("ViewState message metadata is missing"))?;
            info.object_references.push(CONTROL_MODEL_ID);
            Ok(())
        });
    }
    rewrite_metadata_root(source, |metadata| {
        let calculation_index = metadata
            .components
            .iter()
            .position(|component| component.identifier == CALCULATION_COMPONENT_ID)
            .ok_or_else(|| io::Error::other("CalculationEngine metadata is missing"))?;
        match corruption {
            SplitMetadataCorruption::MissingCalculationExternal => {
                metadata.components[calculation_index]
                    .external_references
                    .retain(|reference| reference.component_identifier != FORMAT_COMPONENT_ID);
            },
            SplitMetadataCorruption::MissingTileExternal => {
                metadata.components[calculation_index]
                    .external_references
                    .retain(|reference| reference.component_identifier != TILE_COMPONENT_ID);
            },
            SplitMetadataCorruption::MissingControlExternal => {
                metadata.components[calculation_index]
                    .external_references
                    .retain(|reference| reference.component_identifier != CONTROL_COMPONENT_ID);
            },
            SplitMetadataCorruption::MissingPopupExternal => {
                let control = metadata
                    .components
                    .iter_mut()
                    .find(|component| component.identifier == CONTROL_COMPONENT_ID)
                    .ok_or_else(|| io::Error::other("control metadata is missing"))?;
                control
                    .external_references
                    .retain(|reference| reference.component_identifier != POPUP_COMPONENT_ID);
            },
            SplitMetadataCorruption::DuplicateCalculationExternal => {
                let reference = metadata.components[calculation_index]
                    .external_references
                    .iter()
                    .find(|reference| reference.component_identifier == FORMAT_COMPONENT_ID)
                    .cloned()
                    .ok_or_else(|| io::Error::other("format external edge is missing"))?;
                metadata.components[calculation_index]
                    .external_references
                    .push(reference);
            },
            SplitMetadataCorruption::DuplicatePopupExternal => {
                let control = metadata
                    .components
                    .iter_mut()
                    .find(|component| component.identifier == CONTROL_COMPONENT_ID)
                    .ok_or_else(|| io::Error::other("control metadata is missing"))?;
                let reference = control
                    .external_references
                    .iter()
                    .find(|reference| reference.component_identifier == POPUP_COMPONENT_ID)
                    .cloned()
                    .ok_or_else(|| io::Error::other("popup external edge is missing"))?;
                control.external_references.push(reference);
            },
            SplitMetadataCorruption::ComponentAndObjectFormatExternal => {
                metadata.components[calculation_index]
                    .external_references
                    .push(tsp::ComponentExternalReference {
                        component_identifier: FORMAT_COMPONENT_ID,
                        object_identifier: Some(FORMAT_LIST_ID),
                        is_weak: None,
                    });
            },
            SplitMetadataCorruption::ComponentAndObjectTileExternal => {
                metadata.components[calculation_index]
                    .external_references
                    .push(tsp::ComponentExternalReference {
                        component_identifier: TILE_COMPONENT_ID,
                        object_identifier: Some(TILE_ID),
                        is_weak: Some(false),
                    });
            },
            SplitMetadataCorruption::ComponentAndObjectControlExternal => {
                metadata.components[calculation_index]
                    .external_references
                    .push(tsp::ComponentExternalReference {
                        component_identifier: CONTROL_COMPONENT_ID,
                        object_identifier: Some(CONTROL_LIST_ID),
                        is_weak: Some(false),
                    });
            },
            SplitMetadataCorruption::VersionedCalculationExternal => {
                let reference = metadata.components[calculation_index]
                    .external_references
                    .iter()
                    .find(|reference| reference.component_identifier == FORMAT_COMPONENT_ID)
                    .cloned()
                    .ok_or_else(|| io::Error::other("format external edge is missing"))?;
                metadata.components[calculation_index]
                    .external_references
                    .retain(|candidate| candidate.component_identifier != FORMAT_COMPONENT_ID);
                metadata.components[calculation_index]
                    .versioned_external_references
                    .push(reference);
            },
            SplitMetadataCorruption::VersionedPopupExternal => {
                let control = metadata
                    .components
                    .iter_mut()
                    .find(|component| component.identifier == CONTROL_COMPONENT_ID)
                    .ok_or_else(|| io::Error::other("control metadata is missing"))?;
                let reference = control
                    .external_references
                    .iter()
                    .find(|reference| reference.component_identifier == POPUP_COMPONENT_ID)
                    .cloned()
                    .ok_or_else(|| io::Error::other("popup external edge is missing"))?;
                control
                    .external_references
                    .retain(|candidate| candidate.component_identifier != POPUP_COMPONENT_ID);
                control.versioned_external_references.push(reference);
            },
            SplitMetadataCorruption::MissingFormatComponent => {
                metadata
                    .components
                    .retain(|component| component.identifier != FORMAT_COMPONENT_ID);
            },
            SplitMetadataCorruption::MissingPopupComponent => {
                metadata
                    .components
                    .retain(|component| component.identifier != POPUP_COMPONENT_ID);
            },
            SplitMetadataCorruption::DuplicateFormatComponent => {
                let format = metadata
                    .components
                    .iter()
                    .find(|component| component.identifier == FORMAT_COMPONENT_ID)
                    .cloned()
                    .ok_or_else(|| io::Error::other("format metadata is missing"))?;
                metadata.components.push(format);
            },
            SplitMetadataCorruption::WrongCalculationLocator => {
                metadata.components[calculation_index].preferred_locator =
                    "Wrong/CalculationEngine".to_owned();
                metadata.components[calculation_index].locator =
                    Some("Wrong/CalculationEngine".to_owned());
            },
            SplitMetadataCorruption::WrongFormatLocator => {
                let format = metadata
                    .components
                    .iter_mut()
                    .find(|component| component.identifier == FORMAT_COMPONENT_ID)
                    .ok_or_else(|| io::Error::other("format metadata is missing"))?;
                format.preferred_locator = "Wrong/Tables/Format".to_owned();
                format.locator = Some("Wrong/Tables/Format".to_owned());
            },
            SplitMetadataCorruption::WrongControlLocator => {
                let control = metadata
                    .components
                    .iter_mut()
                    .find(|component| component.identifier == CONTROL_COMPONENT_ID)
                    .ok_or_else(|| io::Error::other("control metadata is missing"))?;
                control.preferred_locator = "Wrong/Tables/Control".to_owned();
                control.locator = Some("Wrong/Tables/Control".to_owned());
            },
            SplitMetadataCorruption::WrongPopupLocator => {
                let popup = metadata
                    .components
                    .iter_mut()
                    .find(|component| component.identifier == POPUP_COMPONENT_ID)
                    .ok_or_else(|| io::Error::other("popup metadata is missing"))?;
                popup.preferred_locator = "Wrong/Tables/Popup".to_owned();
                popup.locator = Some("Wrong/Tables/Popup".to_owned());
            },
            SplitMetadataCorruption::OpaquePopupInbound => unreachable!(),
        }
        Ok(())
    })
}

fn with_locked_table(source: &[u8]) -> TestResult<Vec<u8>> {
    rewrite_member(source, DOCUMENT_MEMBER, |archive| {
        let object = archive
            .object_mut(TABLE_INFO_ID)
            .ok_or_else(|| io::Error::other("table info object is missing"))?;
        let message = object
            .messages
            .first_mut()
            .ok_or_else(|| io::Error::other("table info payload is missing"))?;
        let mut info = tst::TableInfoArchive::decode_from_slice(message.data.as_slice())?;
        info.super_.locked = Some(true);
        message.data = info.encode_to_vec();
        Ok(())
    })
}

fn with_split_model_reference_corruption(
    source: &[u8],
    corruption: SplitModelReferenceCorruption,
) -> TestResult<Vec<u8>> {
    rewrite_member(source, CALCULATION_MEMBER, |archive| {
        let object = archive
            .object_mut(TABLE_MODEL_ID)
            .ok_or_else(|| io::Error::other("TableModel object is missing"))?;
        let info = object
            .archive_info
            .message_infos
            .first_mut()
            .ok_or_else(|| io::Error::other("TableModel metadata is missing"))?;
        match corruption {
            SplitModelReferenceCorruption::MissingFormatAggregate => {
                info.object_references
                    .retain(|identifier| *identifier != FORMAT_LIST_ID);
            },
            SplitModelReferenceCorruption::DuplicateFormatAggregate => {
                info.object_references.push(FORMAT_LIST_ID);
            },
            SplitModelReferenceCorruption::WrongFormatFieldType => {
                let mut field = FieldInfo::new(
                    litchi_iwa_core::FieldPath::new(vec![99], litchi_iwa_core::Limits::default())
                        .unwrap(),
                    litchi_iwa_core::Limits::default(),
                )
                .unwrap();
                field.r#type = Some(FieldType::Value);
                field.object_references.push(FORMAT_LIST_ID);
                info.field_infos.push(field);
            },
            SplitModelReferenceCorruption::DuplicateFormatField => {
                for path in [vec![98], vec![99]] {
                    let mut field = FieldInfo::new(
                        litchi_iwa_core::FieldPath::new(path, litchi_iwa_core::Limits::default())
                            .unwrap(),
                        litchi_iwa_core::Limits::default(),
                    )
                    .unwrap();
                    field.r#type = Some(FieldType::ObjectReference);
                    field.object_references.push(FORMAT_LIST_ID);
                    info.field_infos.push(field);
                }
            },
        }
        Ok(())
    })
}

fn without_metadata(source: &[u8]) -> TestResult<Vec<u8>> {
    Ok(
        Catalog::from_bytes(source, Default::default())?.reassemble_with_deletions_to_bytes(
            &[],
            &[METADATA_MEMBER],
            Limits::default(),
        )?,
    )
}

#[test]
fn mixed_controls_read_through_one_typed_facade() -> TestResult {
    let source = fixture(FixtureMode::Mixed)?;
    let package = Package::from_bytes(&source)?;
    let expected = controls()?;
    for (row, expected) in expected.into_iter().enumerate() {
        assert_eq!(
            package.table_cell_control_format(
                SheetSelector::index(0),
                TableSelector::name("Cell Controls"),
                At::new(row as u32, 0),
            )?,
            Some(expected)
        );
    }
    assert_eq!(
        package.table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(0, 1),
        )?,
        None
    );
    Ok(())
}

#[test]
fn mixed_control_noop_is_byte_exact_and_does_not_touch_siblings() -> TestResult {
    let source = fixture(FixtureMode::Mixed)?;
    let package = Package::from_bytes(&source)?;
    let commit = package
        .edit_table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(0, 0),
        )?
        .set(CellControl::Checkbox(Checkbox))
        .commit()?;
    assert!(commit.patch().is_noop());
    assert!(!commit.diagnostics().changed());
    assert_eq!(commit.diagnostics().touched_components(), 0);
    assert_eq!(commit.package().exact_bytes(), source);
    Ok(())
}

#[test]
fn cross_kind_replacement_is_cow_reversible_and_column_aware() -> TestResult {
    let source = fixture(FixtureMode::Mixed)?;
    let package = Package::from_bytes(&source)?;
    let replacement = CellControl::Slider(Slider::new(
        range(-10.0, 30.0, 5.0),
        DisplayFormat::Number(Number::default()),
    ));
    let commit = package
        .edit_table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(0, 0),
        )?
        .set(replacement.clone())
        .commit()?;
    let target = commit.package().exact_bytes();
    assert_eq!(
        commit.package().table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(0, 0),
        )?,
        Some(replacement)
    );
    assert_eq!(
        commit.package().table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(1, 0),
        )?,
        Some(CellControl::StarRating(StarRating))
    );
    assert_eq!(
        commit.package().table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(0, 1),
        )?,
        None
    );
    assert_previews_invalidated(&source, &target)?;
    assert!(changed_members(&source, &target)?.contains(&DOCUMENT_MEMBER.to_owned()));
    assert_eq!(
        object_messages(&source, VIEW_STATE_MEMBER, VIEW_STATE_ID)?,
        object_messages(&target, VIEW_STATE_MEMBER, VIEW_STATE_ID)?,
    );
    assert_eq!(
        Package::from_bytes(&source)?
            .apply_table_cell_control_format(commit.patch())?
            .package()
            .exact_bytes(),
        target
    );
    assert!(
        Package::from_bytes(&target)?
            .apply_table_cell_control_format(commit.patch())
            .is_err()
    );
    assert_eq!(
        Package::from_bytes(&target)?
            .apply_table_cell_control_format(&commit.patch().inverse())?
            .package()
            .exact_bytes(),
        source
    );
    Ok(())
}

#[test]
fn every_control_kind_can_replace_an_existing_kind() -> TestResult {
    let source = fixture(FixtureMode::Mixed)?;
    let positions = [
        At::new(0, 0),
        At::new(1, 0),
        At::new(2, 0),
        At::new(3, 0),
        At::new(4, 0),
    ];
    for (position, replacement) in positions.into_iter().zip(controls()?) {
        let package = Package::from_bytes(&source)?;
        let commit = package
            .edit_table_cell_control_format(
                SheetSelector::index(0),
                TableSelector::index(0),
                position,
            )?
            .set(replacement.clone())
            .commit()?;
        assert_eq!(
            commit.package().table_cell_control_format(
                SheetSelector::index(0),
                TableSelector::index(0),
                position,
            )?,
            Some(replacement)
        );
        assert_eq!(
            Package::from_bytes(&commit.package().exact_bytes())?
                .apply_table_cell_control_format(&commit.patch().inverse())?
                .package()
                .exact_bytes(),
            source
        );
    }
    Ok(())
}

#[test]
fn empty_cells_seed_all_five_control_kinds_at_arbitrary_columns() -> TestResult {
    let source = fixture(FixtureMode::Empty)?;
    let package = Package::from_bytes(&source)?;
    let values = controls()?;
    let positions = [
        At::new(0, 0),
        At::new(0, 1),
        At::new(0, 2),
        At::new(1, 1),
        At::new(1, 2),
    ];
    for (position, value) in positions.into_iter().zip(values) {
        let commit = package
            .edit_table_cell_control_format(
                SheetSelector::index(0),
                TableSelector::index(0),
                position,
            )?
            .set(value.clone())
            .commit()?;
        assert_eq!(
            commit.package().table_cell_control_format(
                SheetSelector::index(0),
                TableSelector::index(0),
                position,
            )?,
            Some(value)
        );
        assert_control_metadata_exact(&commit.package().exact_bytes())?;
    }
    Ok(())
}

#[test]
fn numeric_scalar_seeding_preserves_cell_position_and_value_route() -> TestResult {
    let source = fixture(FixtureMode::ScalarSeed)?;
    let package = Package::from_bytes(&source)?;
    let replacement = CellControl::Stepper(Stepper::new(
        range(0.0, 20.0, 2.0),
        DisplayFormat::Number(Number::default()),
    ));
    let commit = package
        .edit_table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(0, 0),
        )?
        .set(replacement.clone())
        .commit()?;
    assert_eq!(
        commit.package().table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(0, 0),
        )?,
        Some(replacement)
    );
    assert_eq!(
        commit.package().table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(0, 2),
        )?,
        None
    );
    Ok(())
}

#[test]
fn shared_control_entries_are_refcounted_and_final_reset_culls() -> TestResult {
    let source = fixture(FixtureMode::SharedCheckbox)?;
    let package = Package::from_bytes(&source)?;
    assert_eq!(control_entries(&source)?[0].refcount, 2);
    assert_eq!(format_entries(&source)?[0].refcount, 2);
    let slider = CellControl::Slider(Slider::default());
    let changed = package
        .edit_table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(0, 0),
        )?
        .set(slider.clone())
        .commit()?;
    assert_eq!(
        changed.package().table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(1, 0),
        )?,
        Some(CellControl::Checkbox(Checkbox))
    );
    assert!(control_entries(&changed.package().exact_bytes())?.len() >= 2);
    let reset = changed
        .package()
        .edit_table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(0, 0),
        )?
        .reset()
        .commit()?;
    assert_eq!(
        reset.package().table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(0, 0),
        )?,
        None
    );
    let final_reset = reset
        .package()
        .edit_table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(1, 0),
        )?
        .reset()
        .commit()?;
    assert!(control_entries(&final_reset.package().exact_bytes())?.is_empty());
    assert!(format_entries(&final_reset.package().exact_bytes())?.is_empty());
    assert_control_metadata_exact(&final_reset.package().exact_bytes())?;
    assert_eq!(
        Package::from_bytes(&final_reset.package().exact_bytes())?
            .apply_table_cell_control_format(&final_reset.patch().inverse())?
            .package()
            .exact_bytes(),
        reset.package().exact_bytes()
    );
    Ok(())
}

#[test]
fn clear_and_reset_are_equivalent_automatic_transitions() -> TestResult {
    let source = fixture(FixtureMode::Mixed)?;
    let package = Package::from_bytes(&source)?;
    let cleared = package
        .edit_table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(0, 0),
        )?
        .clear()
        .commit()?;
    assert_eq!(
        cleared.package().table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(0, 0),
        )?,
        None
    );
    let restored = Package::from_bytes(&cleared.package().exact_bytes())?
        .apply_table_cell_control_format(&cleared.patch().inverse())?;
    assert_eq!(restored.package().exact_bytes(), source);

    let empty = Package::from_bytes(&fixture(FixtureMode::Empty)?)?;
    let noop = empty
        .edit_table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(2, 2),
        )?
        .clear()
        .commit()?;
    assert!(noop.patch().is_noop());
    assert_eq!(noop.package().exact_bytes(), empty.exact_bytes());
    Ok(())
}

#[test]
fn malformed_control_lists_cells_and_references_fail_closed_atomically() -> TestResult {
    let source = fixture(FixtureMode::Mixed)?;
    for corruption in [
        Corruption::WrongInteraction,
        Corruption::MissingCellSpec,
        Corruption::ZeroRefcount,
        Corruption::DuplicateControlKey,
        Corruption::SegmentedControlList,
        Corruption::DuplicateControlList,
        Corruption::ControlAggregateMissing,
        Corruption::ControlAggregateWrong,
        Corruption::ControlFieldInfoMissing,
        Corruption::ControlFieldInfoWrong,
        Corruption::ControlFieldInfoExtra,
        Corruption::ControlKeyOverflow,
        Corruption::MissingPopupModel,
        Corruption::WrongPopupModelType,
        Corruption::DeprecatedReferenceType,
        Corruption::DeprecatedExternalReference,
        Corruption::WrongBncKind,
        Corruption::MissingFormatEntry,
        Corruption::FormatRefcountUndercount,
    ] {
        let hostile = with_corruption(&source, corruption)?;
        assert_read_rejects(&hostile, &format!("{corruption:?}"))?;
        assert_changed_edit_rejects(&hostile, &format!("{corruption:?}"))?;
    }
    Ok(())
}

#[test]
fn format_and_control_refcount_undercounts_and_overcounts_are_rejected() -> TestResult {
    let shared = fixture(FixtureMode::SharedCheckbox)?;
    for corruption in [
        Corruption::FormatRefcountUndercount,
        Corruption::ControlRefcountUndercount,
        Corruption::FormatRefcountOvercount,
        Corruption::ControlRefcountOvercount,
    ] {
        let hostile = with_corruption(&shared, corruption)?;
        assert_changed_edit_rejects(&hostile, &format!("{corruption:?}"))?;
    }
    Ok(())
}

#[test]
fn metadata_uuid_and_registry_collisions_fail_before_control_publication() -> TestResult {
    let source = fixture(FixtureMode::Mixed)?;
    for corruption in [
        MetadataCorruption::MissingControlUuid,
        MetadataCorruption::VersionedOnlyControlUuid,
        MetadataCorruption::DuplicateControlUuid,
        MetadataCorruption::AmbiguousControlIdentifier,
        MetadataCorruption::DataOwnerControlIdentifier,
        MetadataCorruption::RootDataMapControlIdentifier,
    ] {
        let hostile = with_metadata_corruption(&source, corruption)?;
        assert_changed_edit_rejects(&hostile, &format!("{corruption:?}"))?;
    }
    Ok(())
}

#[test]
fn missing_metadata_and_unknown_root_fields_are_atomic() -> TestResult {
    let source = fixture(FixtureMode::Mixed)?;
    let missing = without_metadata(&source)?;
    assert_changed_edit_rejects(&missing, "missing Metadata.iwa")?;

    let unknown = rewrite_metadata_root(&source, |metadata| {
        metadata.data_metadata_map = Some(reference(0xfeed_beef));
        Ok(())
    })?;
    let package = match Package::from_bytes(&unknown) {
        Err(_) => return Ok(()),
        Ok(package) => package,
    };
    let before = package.exact_bytes();
    let result = package
        .edit_table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(0, 0),
        )?
        .set(CellControl::StarRating(StarRating))
        .commit();
    if result.is_err() {
        assert_eq!(package.exact_bytes(), before);
    }
    Ok(())
}

#[test]
fn explicit_locator_alias_and_reserved_identifier_policies_are_atomic() -> TestResult {
    let source = fixture(FixtureMode::Mixed)?;
    let explicit = with_explicit_locator(&source)?;
    let package = Package::from_bytes(&explicit)?;
    let replacement = CellControl::Checkbox(Checkbox);
    let commit = package
        .edit_table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(0, 0),
        )?
        .set(replacement.clone())
        .commit()?;
    assert_eq!(
        commit.package().table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(0, 0),
        )?,
        Some(replacement)
    );
    assert_eq!(
        Package::from_bytes(&commit.package().exact_bytes())?
            .apply_table_cell_control_format(&commit.patch().inverse())?
            .package()
            .exact_bytes(),
        explicit
    );

    let aliased = with_physical_alias(&source)?;
    assert_changed_edit_rejects(&aliased, "cross-component physical alias")?;
    let reserved = with_reserved_identifier(&fixture(FixtureMode::Empty)?, 1_001)?;
    let package = Package::from_bytes(&reserved)?;
    let before = package.exact_bytes();
    let result = package
        .edit_table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(2, 2),
        )?
        .set(CellControl::Checkbox(Checkbox))
        .commit();
    if result.is_err() {
        assert_eq!(package.exact_bytes(), before);
    }
    Ok(())
}

#[test]
fn unknown_control_and_metadata_framing_survives_admitted_rewrite() -> TestResult {
    let source = fixture(FixtureMode::Mixed)?;
    let hostile = rewrite_member(&source, DOCUMENT_MEMBER, |archive| {
        let index = control_message_index(archive)?;
        let object = archive
            .object_mut(SIDECAR_ID)
            .ok_or_else(|| io::Error::other("sidecar object missing"))?;
        append_varint_field(&mut object.messages[index].data, 90, 0x1234)?;
        Ok(())
    })?;
    let package = match Package::from_bytes(&hostile) {
        Err(_) => return Ok(()),
        Ok(package) => package,
    };
    let commit = match package
        .edit_table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(0, 0),
        )?
        .set(CellControl::StarRating(StarRating))
        .commit()
    {
        Err(_) => return Ok(()),
        Ok(commit) => commit,
    };
    let target = commit.package().exact_bytes();
    let payloads = object_messages(&target, DOCUMENT_MEMBER, SIDECAR_ID)?;
    assert!(payloads.iter().any(|(_, payload)| {
        WireView::parse(payload, litchi_iwa_common::WireLimits::DEFAULT)
            .map(|view| view.fields().any(|field| field.number() == 90))
            .unwrap_or(false)
    }));
    Ok(())
}

#[test]
fn selector_conflict_position_and_public_limits_are_typed_and_atomic() -> TestResult {
    let source = fixture(FixtureMode::Mixed)?;
    let package = Package::from_bytes(&source)?;
    assert!(
        package
            .table_cell_control_format(
                SheetSelector::index(0),
                TableSelector::index(0),
                At::new(99, 2),
            )
            .is_err()
    );
    let edit = package.edit_table_cell_control_format(
        SheetSelector::name("Cell Control Sheet"),
        TableSelector::name("Cell Controls"),
        At::new(1, 2),
    )?;
    let commit = edit.set(CellControl::Checkbox(Checkbox)).commit()?;
    assert!(
        Package::from_bytes(&commit.package().exact_bytes())?
            .apply_table_cell_control_format(commit.patch())
            .is_err()
    );

    let tight = litchi_numbers::SourceLimits::builder()
        .max_input_bytes(u64::try_from(source.len().saturating_sub(1))?)
        .and_then(|b| b.max_members(litchi_numbers::SourceLimits::MAXIMUM.max_members()))
        .and_then(|b| b.max_entry_bytes(litchi_numbers::SourceLimits::MAXIMUM.max_entry_bytes()))
        .and_then(|b| {
            b.max_aggregate_bytes(litchi_numbers::SourceLimits::MAXIMUM.max_aggregate_bytes())
        })
        .and_then(|b| {
            b.max_component_bytes(litchi_numbers::SourceLimits::MAXIMUM.max_component_bytes())
        })
        .and_then(|b| b.build())?;
    assert!(
        Package::from_bytes_with_options(
            &source,
            litchi_numbers::OpenOptions::new()
                .source_limits(tight)
                .semantic_limits(litchi_numbers::SemanticLimits::DEFAULT),
        )
        .is_err()
    );
    let semantic = litchi_numbers::SemanticLimits::builder()
        .max_objects(1)
        .and_then(|b| b.max_sheets(1))
        .and_then(|b| b.max_tables(1))
        .and_then(|b| b.max_references(1))
        .and_then(|b| b.build())?;
    assert!(
        Package::from_bytes_with_options(
            &source,
            litchi_numbers::OpenOptions::new().semantic_limits(semantic),
        )
        .is_err()
    );
    Ok(())
}

#[test]
fn locked_table_refuses_control_mutation_without_source_changes() -> TestResult {
    let source = with_locked_table(&fixture(FixtureMode::Mixed)?)?;
    let package = Package::from_bytes(&source)?;
    let before = package.exact_bytes();
    let result = package
        .edit_table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(0, 0),
        )?
        .set(CellControl::Checkbox(Checkbox))
        .commit();
    assert!(result.is_err());
    assert_eq!(package.exact_bytes(), before);
    Ok(())
}

fn assert_split_read_noop(source: &[u8], position: At, expected_before: CellControl) -> TestResult {
    let package = Package::from_bytes(source)?;
    let before = package.exact_bytes();
    let observed = package.table_cell_control_format(
        SheetSelector::index(0),
        TableSelector::index(0),
        position,
    )?;
    assert_eq!(observed, Some(expected_before.clone()));

    let no_op = package
        .edit_table_cell_control_format(SheetSelector::index(0), TableSelector::index(0), position)?
        .set(expected_before.clone())
        .commit()?;
    assert!(no_op.patch().is_noop());
    assert_eq!(no_op.package().exact_bytes(), source);

    assert_eq!(package.exact_bytes(), before);
    Ok(())
}

#[test]
fn split_native_control_list_keeps_its_scalar_neighbors_readable() -> TestResult {
    let source = split_native_compatible_popup_fixture()?;
    for (row, expected) in (0..).zip(controls()?) {
        assert_split_read_noop(&source, At::new(row, 0), expected)?;
    }
    let missing = rewrite_control_info(&source, |info| {
        info.object_references.clear();
        Ok(())
    })?;
    let extra = rewrite_control_info(&source, |info| {
        info.object_references.push(CONTROL_MODEL_ID);
        Ok(())
    })?;
    for invalid in [missing, extra] {
        let package = Package::from_bytes(&invalid)?;
        assert!(
            package
                .table_cell_control_format(0usize, 0usize, At::new(0, 0))
                .is_err()
        );
    }
    Ok(())
}

#[test]
fn inferred_boolean_is_distinct_from_a_checkbox() -> TestResult {
    use litchi_numbers::cell::data_format::DataFormat;

    let literals = include_bytes!("../../../test-data/iwork/numbers/cell-value-native.numbers");
    let package = Package::from_bytes(literals)?;
    let at = At::from_a1("B3")?;
    assert_eq!(package.table_cell_control_format(0usize, 0usize, at)?, None);
    assert_eq!(
        package.table_cell_data_format(0usize, 0usize, at)?,
        DataFormat::Automatic
    );

    let source = include_bytes!("../../../test-data/iwork/numbers/literal-if.numbers");
    let package = Package::from_bytes(source)?;
    assert_eq!(
        package.table_cell_data_format(0usize, 0usize, At::from_a1("B2")?)?,
        DataFormat::Checkbox(Checkbox)
    );
    // C2, D3 and E3 carry text, decimal and Boolean results of IF.
    for address in ["A1", "C2", "D3", "E3"] {
        assert_eq!(
            package.table_cell_data_format(0usize, 0usize, At::from_a1(address)?)?,
            DataFormat::Automatic,
            "{address}"
        );
    }
    Ok(())
}

#[test]
fn inferred_date_and_duration_formats_include_formula_results() -> TestResult {
    use litchi_numbers::cell::data_format::DataFormat;

    let chart = include_bytes!("../../../test-data/iwork/numbers/chart-arrangement-native.numbers");
    let package = Package::from_bytes(chart)?;
    assert_eq!(
        package.table_cell_data_format(0usize, 0usize, At::from_a1("B1")?)?,
        DataFormat::Automatic
    );
    let source = include_bytes!("../../../test-data/iwork/numbers/volatile-functions.numbers");
    let package = Package::from_bytes(source)?;
    for address in ["C26", "M2", "R2", "C2", "A1"] {
        assert_eq!(
            package.table_cell_data_format(0usize, 0usize, At::from_a1(address)?)?,
            DataFormat::Automatic,
            "{address}"
        );
    }
    Ok(())
}

#[test]
fn assigning_numbers_to_text_uses_the_active_numeric_key_on_both_sides_of_column_256() -> TestResult
{
    use litchi_numbers::cell::data_format::DataFormat;
    use litchi_numbers::table::cells::Input;
    use tst::table_data_list::ListType;

    let source = include_bytes!("../../../test-data/iwork/numbers/wide-text.numbers");
    let package = Package::from_bytes(source)?;
    let mut edit = package.edit_table_cells(0usize, 0usize)?;
    let assignments = [
        ("HD3", 212.125, true),
        ("IW2", 257.125, false),
        ("JA3", 261.125, false),
        ("JD4", 264.125, true),
    ];
    for (address, value, _) in assignments {
        edit = edit.set_a1(address, Input::number(value)?)?;
    }
    let changed = edit.commit()?;
    let bytes = changed.package().exact_bytes();
    let reopened = Package::from_bytes(&bytes)?;
    let archive = member_archive(&bytes, TILE_MEMBER)?;
    let tile = archive
        .object(904_481)
        .ok_or("missing tile")?
        .messages
        .first()
        .ok_or("missing tile data")?;
    for (address, value, explicit) in assignments {
        let at = At::from_a1(address)?;
        let data = litchi_iwa_table::cell_format::pop_up_menu_native::tile_cell(
            &tile.data,
            at.row(),
            at.column(),
        )?;
        let cell = BncCell::parse(data, &litchi_numbers_wire::Limits::DEFAULT)?;
        assert_eq!(cell.cell_format_kind(), Some(1), "{address}");
        assert_eq!(cell.format_identifier(), Some(2));
        assert_eq!(
            cell.explicit_format_flags(),
            if explicit { 0x80 } else { 0 }
        );
        assert_eq!(
            &data[8..12],
            &(if explicit { 0x23001u32 } else { 0x3001 }).to_le_bytes()
        );
        if explicit {
            assert_eq!(&data[36..], &1u32.to_le_bytes());
        }
        assert_eq!(
            reopened.table_cell_data_format(0usize, 0usize, at)?,
            DataFormat::Automatic
        );
        let table = reopened.sheets()[0]
            .tables()
            .next()
            .ok_or("missing table")?;
        assert!(
            matches!(table.get(at), Some(litchi_numbers::cell::Value::Number(number)) if number.get() == value)
        );
    }
    let formats = split_list_entries(&bytes, FORMAT_MEMBER, 904_498, ListType::Format)?;
    assert_eq!(
        formats
            .iter()
            .map(|e| (e.key, e.refcount))
            .collect::<Vec<_>>(),
        [(1, 6), (2, 6)]
    );
    assert!(
        reopened
            .table_cell_number_format(0usize, 0usize, At::from_a1("IV2")?)?
            .is_some()
    );
    let restored = reopened.apply_table_cells(&changed.patch().inverse())?;
    assert_eq!(restored.package().exact_bytes(), source);
    Ok(())
}

#[test]
fn numeric_assignment_restores_retained_text_on_replacement_and_clear() -> TestResult {
    use litchi_numbers::cell::data_format::DataFormat;
    use litchi_numbers::table::cells::Input;
    use tst::table_data_list::ListType;

    let source = include_bytes!("../../../test-data/iwork/numbers/wide-text.numbers");
    let package = Package::from_bytes(source)?;
    let first = package
        .edit_table_cells(0usize, 0usize)?
        .set_a1("HD3", Input::number(212.125)?)?
        .set_a1("JD4", Input::number(264.125)?)?
        .commit()?;
    let prior = first.package().exact_bytes();
    let edited = Package::from_bytes(&prior)?;
    // Both settings stay live when the decimal becomes active. A
    // subsequent string or blank can use the original Text setting.
    let changed = edited
        .edit_table_cells(0usize, 0usize)?
        .set_a1("HD3", Input::text("restored")?)?
        .clear_a1("JD4")?
        .set_a1("IW2", Input::number(257.125)?)?
        .commit()?;
    let bytes = changed.package().exact_bytes();
    let reopened = Package::from_bytes(&bytes)?;
    let archive = member_archive(&bytes, TILE_MEMBER)?;
    let tile = archive
        .object(904_481)
        .and_then(|object| object.messages.first())
        .ok_or("missing tile")?;
    for (address, mask) in [("HD3", 0x21008u32), ("JD4", 0x21000u32)] {
        let at = At::from_a1(address)?;
        assert_eq!(
            reopened.table_cell_data_format(0usize, 0usize, at)?,
            package.table_cell_data_format(0usize, 0usize, at)?
        );
        let data = litchi_iwa_table::cell_format::pop_up_menu_native::tile_cell(
            &tile.data,
            at.row(),
            at.column(),
        )?;
        let cell = BncCell::parse(data, &litchi_numbers_wire::Limits::DEFAULT)?;
        assert_eq!(&data[8..12], &mask.to_le_bytes());
        assert_eq!(cell.cell_format_kind(), Some(5));
        assert_eq!(cell.format_identifier(), Some(1));
        assert_eq!(cell.explicit_format_flags(), 0x80);
    }
    assert_eq!(
        reopened.table_cell_data_format(0usize, 0usize, At::from_a1("IW2")?)?,
        DataFormat::Automatic
    );
    let formats = split_list_entries(&bytes, FORMAT_MEMBER, 904_498, ListType::Format)?;
    assert_eq!(
        formats
            .iter()
            .map(|entry| (entry.key, entry.refcount))
            .collect::<Vec<_>>(),
        [(1, 7), (2, 3)]
    );
    let restored = reopened.apply_table_cells(&changed.patch().inverse())?;
    assert_eq!(restored.package().exact_bytes(), prior);
    Ok(())
}

#[test]
fn numeric_assignment_reuses_or_appends_number_and_releases_the_last_text_key() -> TestResult {
    use litchi_numbers::cell::data_format::DataFormat;
    use litchi_numbers::table::cells::Input;
    use tst::table_data_list::ListType;

    let basic = &include_bytes!("../../../test-data/iwork/numbers/basic.numbers")[..];
    let text_only =
        &include_bytes!("../../../test-data/iwork/numbers/audio-playback-native.numbers")[..];
    for (source, expected) in [(basic, 2), (text_only, 1)] {
        let package = Package::from_bytes(source)?;
        let changed = package
            .edit_table_cells(0usize, 0usize)?
            .set_a1("B2", Input::number(42.5)?)?
            .commit()?;
        let bytes = changed.package().exact_bytes();
        let reopened = Package::from_bytes(&bytes)?;
        assert_eq!(
            reopened.table_cell_data_format(0usize, 0usize, At::from_a1("B2")?)?,
            DataFormat::Automatic
        );
        let formats = split_list_entries(&bytes, FORMAT_MEMBER, 904_498, ListType::Format)?;
        assert_eq!(
            formats
                .iter()
                .map(|e| (e.key, e.refcount))
                .collect::<Vec<_>>(),
            [(2, expected)]
        );
        let restored = reopened.apply_table_cells(&changed.patch().inverse())?;
        assert_eq!(restored.package().exact_bytes(), source);
    }
    Ok(())
}

#[test]
fn numeric_assignment_releases_the_last_automatic_number_on_clear() -> TestResult {
    use litchi_numbers::cell::data_format::{DataFormat, Text};
    use litchi_numbers::table::cells::Input;
    use tst::table_data_list::ListType;

    let source = include_bytes!("../../../test-data/iwork/numbers/audio-playback-native.numbers");
    let package = Package::from_bytes(source)?;
    let at = At::from_a1("B2")?;
    let explicit = package
        .edit_table_cell_text_format(0usize, 0usize, at)?
        .set(Text)
        .commit()?;
    let decimal = explicit
        .package()
        .edit_table_cells(0usize, 0usize)?
        .set(at, Input::number(34.5)?)?
        .commit()?;
    let prior = decimal.package().exact_bytes();
    let formats = split_list_entries(&prior, FORMAT_MEMBER, 904_498, ListType::Format)?;
    assert_eq!(formats.len(), 2);
    let cleared = decimal
        .package()
        .edit_table_cells(0usize, 0usize)?
        .clear_a1("B2")?
        .commit()?;
    let bytes = cleared.package().exact_bytes();
    let reopened = Package::from_bytes(&bytes)?;
    assert_eq!(
        reopened.table_cell_data_format(0usize, 0usize, at)?,
        DataFormat::Text(Text)
    );
    let after = split_list_entries(&bytes, FORMAT_MEMBER, 904_498, ListType::Format)?;
    assert_eq!(after.as_slice(), &formats[..1]);
    assert_eq!(
        reopened
            .apply_table_cells(&cleared.patch().inverse())?
            .package()
            .exact_bytes(),
        prior
    );
    Ok(())
}

#[test]
fn numeric_assignment_transfers_a_reference_without_rewriting_the_list() -> TestResult {
    use litchi_numbers::cell::data_format::{DataFormat, Text};
    use litchi_numbers::table::cells::Input;

    let package = Package::from_bytes(include_bytes!(
        "../../../test-data/iwork/numbers/wide-text.numbers"
    ))?;
    let first = package
        .edit_table_cells(0usize, 0usize)?
        .set_a1("HD3", Input::number(212.125)?)?
        .commit()?;
    let old = first.package().exact_bytes();
    let swapped = first
        .package()
        .edit_table_cells(0usize, 0usize)?
        .set_a1("HD3", Input::text("back")?)?
        .set_a1("JD4", Input::number(264.125)?)?
        .commit()?;
    let bytes = swapped.package().exact_bytes();
    let reopened = Package::from_bytes(&bytes)?;
    assert_eq!(
        reopened.table_cell_data_format(0usize, 0usize, At::from_a1("HD3")?)?,
        DataFormat::Text(Text)
    );
    assert_eq!(
        reopened.table_cell_data_format(0usize, 0usize, At::from_a1("JD4")?)?,
        DataFormat::Automatic
    );
    let before = member_archive(&old, FORMAT_MEMBER)?;
    let after = member_archive(&bytes, FORMAT_MEMBER)?;
    assert_eq!(
        before
            .object(904_498)
            .ok_or("missing format list")?
            .messages[0]
            .data,
        after.object(904_498).ok_or("missing format list")?.messages[0].data
    );
    Ok(())
}

#[test]
fn numeric_assignment_counts_control_keys_and_untouched_row_strips() -> TestResult {
    use litchi_numbers::cell::data_format::{DataFormat, Text};
    use litchi_numbers::table::cells::Input;
    use tst::table_data_list::ListType;

    let base = Package::from_bytes(tiled_controls_source())?;
    let at = At::from_a1("B257")?;
    let seed = base
        .edit_table_cells(0usize, 0usize)?
        .set(at, Input::text("sample")?)?
        .commit()?;
    let explicit = seed
        .package()
        .edit_table_cell_text_format(0usize, 0usize, at)?
        .set(Text)
        .commit()?;
    let prior = explicit.package().exact_bytes();
    let changed = explicit
        .package()
        .edit_table_cells(0usize, 0usize)?
        .set(at, Input::number(103.25)?)?
        .commit()?;
    let bytes = changed.package().exact_bytes();
    let reopened = Package::from_bytes(&bytes)?;
    assert_eq!(
        reopened.table_cell_data_format(0usize, 0usize, at)?,
        DataFormat::Automatic
    );
    for address in ["A2", "B2", "C2", "A258", "B258", "C258", "C260"] {
        let other = At::from_a1(address)?;
        assert_eq!(
            reopened.table_cell_data_format(0usize, 0usize, other)?,
            base.table_cell_data_format(0usize, 0usize, other)?,
            "{address}"
        );
    }
    let entries = split_list_entries(&bytes, FORMAT_MEMBER, 904_498, ListType::Format)?;
    assert_eq!(
        entries
            .iter()
            .map(|entry| (entry.key, entry.refcount))
            .collect::<Vec<_>>(),
        [(1, 6), (2, 2), (3, 2)]
    );
    assert_eq!(
        reopened
            .apply_table_cells(&changed.patch().inverse())?
            .package()
            .exact_bytes(),
        prior
    );
    Ok(())
}

#[test]
fn numeric_assignment_rejects_inconsistent_source_format_counts() -> TestResult {
    use litchi_numbers::table::cells::Input;
    use tst::table_data_list::ListType;

    let source = include_bytes!("../../../test-data/iwork/numbers/wide-text.numbers");
    for key in [1, 2] {
        let invalid =
            rewrite_split_list(source, FORMAT_MEMBER, 904_498, ListType::Format, |list| {
                list.entries
                    .iter_mut()
                    .find(|entry| entry.key == key)
                    .ok_or("missing key")?
                    .refcount += 1;
                Ok(())
            })?;
        let package = Package::from_bytes(&invalid)?;
        let edit = package
            .edit_table_cells(0usize, 0usize)?
            .set_a1("IW2", Input::number(257.125)?)?;
        assert!(edit.commit().is_err());
        assert_eq!(package.exact_bytes(), invalid);
    }
    Ok(())
}

#[test]
fn native_decimal_with_retained_text_uses_its_number_key() -> TestResult {
    use litchi_numbers::cell::data_format::{DataFormat, number::DecimalPlaces};

    let source = include_bytes!("../../../test-data/iwork/numbers/value-after-text.numbers");
    let package = Package::from_bytes(source)?;
    let decimal = At::from_a1("A1")?;
    let explicit = At::from_a1("B1")?;
    let checkbox = At::from_a1("C1")?;
    assert_eq!(
        package.table_cell_data_format(0usize, 0usize, decimal)?,
        DataFormat::Automatic
    );
    assert_eq!(
        package.table_cell_control_format(0usize, 0usize, decimal)?,
        None
    );
    assert!(matches!(
        package.table_cell_data_format(0usize, 0usize, explicit)?,
        DataFormat::Number(_)
    ));
    assert_eq!(
        package.table_cell_data_format(0usize, 0usize, checkbox)?,
        DataFormat::Checkbox(Checkbox)
    );

    // The decimal and its neighbor share one Number key. Detaching the
    // neighbor must keep both live edges of the original decimal.
    let new = Number::default().with_decimal_places(DecimalPlaces::fixed(3)?);
    let changed = package
        .edit_table_cell_number_format(0usize, 0usize, explicit)?
        .set(new)
        .commit()?;
    let reopened = Package::from_bytes(&changed.package().exact_bytes())?;
    assert_eq!(
        reopened.table_cell_number_format(0usize, 0usize, explicit)?,
        Some(new)
    );
    assert_eq!(
        reopened.table_cell_data_format(0usize, 0usize, decimal)?,
        DataFormat::Automatic
    );
    assert_eq!(
        reopened.table_cell_data_format(0usize, 0usize, checkbox)?,
        DataFormat::Checkbox(Checkbox)
    );
    let restored = reopened.apply_table_cell_number_format(&changed.patch().inverse())?;
    assert_eq!(restored.package().exact_bytes(), source);
    Ok(())
}

#[test]
fn string_formula_and_date_formulas_resolve_their_active_formats() -> TestResult {
    use litchi_numbers::cell::data_format::DataFormat;

    let source =
        include_bytes!("../../../test-data/iwork/numbers/text-formula-with-number.numbers");
    let package = Package::from_bytes(source)?;
    let format = |position| package.table_cell_data_format(0usize, 0usize, position);
    assert_eq!(format(At::from_a1("H6")?)?, DataFormat::Automatic);
    assert!(matches!(format(At::from_a1("H2")?)?, DataFormat::Number(_)));
    assert!(matches!(
        format(At::from_a1("D2")?)?,
        DataFormat::Currency(_)
    ));
    for row in 1..=5 {
        assert!(matches!(format(At::new(row, 5))?, DataFormat::DateTime(_)));
    }
    Ok(())
}

#[test]
fn inferred_formats_require_the_correct_live_list_entry() -> TestResult {
    use tst::table_data_list::ListType;

    let literals = &include_bytes!("../../../test-data/iwork/numbers/literal-if.numbers")[..];
    let temporal =
        &include_bytes!("../../../test-data/iwork/numbers/volatile-functions.numbers")[..];
    let switched = &include_bytes!("../../../test-data/iwork/numbers/value-after-text.numbers")[..];
    let formulas =
        &include_bytes!("../../../test-data/iwork/numbers/text-formula-with-number.numbers")[..];
    for (source, address, key, wrong_type) in [
        (literals, "C2", 1, 263),
        (literals, "E3", 4, 263),
        (temporal, "M2", 3, 260),
        (temporal, "C26", 5, 260),
        (switched, "A1", 1, 256),
        (switched, "A1", 2, 260),
        (switched, "B1", 1, 256),
        (formulas, "H6", 1, 256),
        (formulas, "H6", 2, 260),
        (formulas, "F2", 3, 260),
        (formulas, "D2", 2, 260),
    ] {
        for replace in [true, false] {
            let invalid =
                rewrite_split_list(source, FORMAT_MEMBER, 904_498, ListType::Format, |list| {
                    let entry = list
                        .entries
                        .iter_mut()
                        .find(|item| item.key == key)
                        .ok_or_else(|| io::Error::other("missing display format"))?;
                    if replace {
                        entry.format = format_entry(key, entry.refcount, wrong_type).format;
                    } else {
                        entry.refcount = 0;
                    }
                    Ok(())
                })?;
            let package = Package::from_bytes(&invalid)?;
            assert!(
                package
                    .table_cell_data_format(0usize, 0usize, At::from_a1(address)?)
                    .is_err(),
                "{address} accepted a mismatched or unreferenced entry"
            );
        }
    }
    Ok(())
}

#[test]
fn numbers_mixed_controls_keep_the_popup_and_each_scalar_format() -> TestResult {
    use litchi_numbers::cell::data_format::pop_up_menu::InitialSelection;

    let source = include_bytes!("../../../test-data/iwork/numbers/mixed-controls.numbers");
    let package = Package::from_bytes(source)?;
    let expected = [
        CellControl::Checkbox(Checkbox),
        CellControl::Slider(Slider::new(
            range(0.0, 2.0, 1.0),
            DisplayFormat::Number(Number::default()),
        )),
        CellControl::Stepper(Stepper::new(
            range(0.0, 3.0, 1.0),
            DisplayFormat::Number(Number::default()),
        )),
        CellControl::StarRating(StarRating),
        CellControl::PopUpMenu(
            PopUpMenu::new(["Choice 2"])?.with_initial_selection(InitialSelection::FirstItem),
        ),
    ];
    assert_eq!(
        package.table_cell_control_format(0usize, 0usize, At::new(0, 0))?,
        None
    );
    for (column, control) in (1..).zip(expected) {
        let at = At::new(0, column);
        assert_eq!(
            package.table_cell_data_format(0usize, 0usize, at)?,
            control.to_data_format()
        );
        assert_split_read_noop(source, at, control)?;
    }
    Ok(())
}

fn tiled_popup_source() -> &'static [u8] {
    include_bytes!("../../../test-data/iwork/numbers/tiled-popup.numbers")
}

#[test]
fn numbers_decimal_edits_stay_in_the_selected_tile() -> TestResult {
    use litchi_numbers::cell::data_format::number::DecimalPlaces;

    let source = tiled_popup_source();
    let package = Package::from_bytes(source)?;
    let original = package.table_cell_data_format(0usize, 0usize, At::new(1, 0))?;
    let at = At::new(257, 0);
    assert_eq!(package.table_cell_number_format(0usize, 0usize, at)?, None);
    let new = Number::default().with_decimal_places(DecimalPlaces::fixed(3)?);
    let changed = package
        .edit_table_cell_number_format(0usize, 0usize, at)?
        .set(new)
        .commit()?;
    let reopened = Package::from_bytes(&changed.package().exact_bytes())?;
    assert_eq!(
        reopened.table_cell_number_format(0usize, 0usize, at)?,
        Some(new)
    );
    assert_eq!(
        reopened.table_cell_data_format(0usize, 0usize, At::new(1, 0))?,
        original
    );
    let restored = reopened.apply_table_cell_number_format(&changed.patch().inverse())?;
    assert_eq!(restored.package().exact_bytes(), source);
    Ok(())
}

#[test]
fn numbers_menu_reopens_in_a_sparse_second_tile() -> TestResult {
    use litchi_numbers::cell::data_format::pop_up_menu::InitialSelection;

    let source = tiled_popup_source();
    let package = Package::from_bytes(source)?;
    let at = At::new(259, 2);
    let original =
        PopUpMenu::new(["Choice B"])?.with_initial_selection(InitialSelection::FirstItem);
    assert_split_read_noop(source, at, CellControl::PopUpMenu(original))?;
    let next = PopUpMenu::new(["Choice A", "Choice B"])?
        .with_initial_selection(InitialSelection::FirstItem);
    let changed = package
        .edit_table_cell_control_format(0usize, 0usize, at)?
        .set(CellControl::PopUpMenu(next.clone()))
        .commit()?;
    let reopened = Package::from_bytes(&changed.package().exact_bytes())?;
    assert_eq!(
        reopened.table_cell_pop_up_menu_format(0usize, 0usize, at)?,
        Some(next)
    );
    let restored = reopened.apply_table_cell_control_format(&changed.patch().inverse())?;
    assert_eq!(restored.package().exact_bytes(), source);
    Ok(())
}

#[test]
fn numbers_controls_select_local_rows_in_distinct_tiles() -> TestResult {
    let source = tiled_controls_source();
    let package = Package::from_bytes(source)?;
    for row in [1, 257] {
        assert_eq!(
            package.table_cell_control_format(0usize, 0usize, At::new(row, 0))?,
            None
        );
        assert_split_read_noop(source, At::new(row, 1), CellControl::Checkbox(Checkbox))?;
    }
    assert_split_read_noop(
        source,
        At::new(1, 2),
        CellControl::Slider(Slider::new(
            range(0.0, 1.0, 1.0),
            DisplayFormat::Number(Number::default()),
        )),
    )?;
    assert_split_read_noop(
        source,
        At::new(257, 2),
        CellControl::Stepper(Stepper::new(
            range(0.0, 2.0, 1.0),
            DisplayFormat::Number(Number::default()),
        )),
    )?;
    Ok(())
}

fn tiled_controls_source() -> &'static [u8] {
    include_bytes!("../../../test-data/iwork/numbers/tiled-controls.numbers")
}

fn numeric_menu_bytes(source: &[u8]) -> TestResult<Vec<u8>> {
    let tile = member_archive(source, "Index/Tables/Tile-905204.iwa")?;
    let message = tile
        .object(905_204)
        .and_then(|object| {
            object
                .messages
                .iter()
                .find(|message| message.type_ == 6_002)
        })
        .ok_or_else(|| io::Error::other("second tile is missing"))?;
    let cell = litchi_iwa_table::cell_format::pop_up_menu_native::tile_cell(&message.data, 3, 2)?;
    Ok(cell.to_vec())
}

fn numeric_menu() -> TestResult<PopUpMenu> {
    use litchi_numbers::cell::data_format::pop_up_menu::InitialSelection;

    Ok(PopUpMenu::new(["Item 1", "Item 2", "Item 3"])?
        .with_initial_selection(InitialSelection::FirstItem))
}

#[test]
fn numbers_numeric_menu_keeps_both_formats_and_the_saved_value() -> TestResult {
    let source = tiled_controls_source();
    let package = Package::from_bytes(source)?;
    let menu = numeric_menu()?;
    let at = At::new(259, 2);
    let control = CellControl::PopUpMenu(menu.clone());
    assert_split_read_noop(source, at, control.clone())?;
    assert_eq!(
        package.table_cell_pop_up_menu_format(0usize, 0usize, at)?,
        Some(menu)
    );
    assert_eq!(
        package.table_cell_data_format(0usize, 0usize, at)?,
        control.to_data_format()
    );
    // Changing or removing the menu must never discard the independent decimal.
    for replacement in [
        CellControl::PopUpMenu(PopUpMenu::new(["New option"])?),
        CellControl::Checkbox(Checkbox),
    ] {
        assert!(
            package
                .edit_table_cell_control_format(0usize, 0usize, at)?
                .set(replacement)
                .commit()
                .is_err()
        );
    }
    assert!(
        package
            .edit_table_cell_control_format(0usize, 0usize, at)?
            .clear()
            .commit()
            .is_err()
    );
    assert_eq!(package.exact_bytes(), source);
    Ok(())
}

#[test]
fn numbers_numeric_menu_preserves_other_format_edits() -> TestResult {
    use litchi_numbers::cell::data_format::number::DecimalPlaces;

    let source = tiled_controls_source();
    let package = Package::from_bytes(source)?;
    let at = At::new(257, 0);
    for row in [1, 257] {
        assert_eq!(
            package.table_cell_number_format(0usize, 0usize, At::new(row, 0))?,
            None
        );
    }
    let new = Number::default().with_decimal_places(DecimalPlaces::fixed(3)?);
    let changed = package
        .edit_table_cell_number_format(0usize, 0usize, at)?
        .set(new)
        .commit()?;
    let reopened = Package::from_bytes(&changed.package().exact_bytes())?;
    assert_eq!(
        reopened.table_cell_number_format(0usize, 0usize, at)?,
        Some(new)
    );
    assert_eq!(
        reopened.table_cell_number_format(0usize, 0usize, At::new(1, 0))?,
        None
    );
    assert_eq!(
        reopened.table_cell_pop_up_menu_format(0usize, 0usize, At::new(259, 2))?,
        Some(numeric_menu()?)
    );
    assert_eq!(
        numeric_menu_bytes(&reopened.exact_bytes())?,
        numeric_menu_bytes(source)?
    );
    let restored = reopened.apply_table_cell_number_format(&changed.patch().inverse())?;
    assert_eq!(restored.package().exact_bytes(), source);
    Ok(())
}

#[test]
fn numbers_numeric_menu_survives_a_neighboring_stepper_edit() -> TestResult {
    let source = tiled_controls_source();
    let package = Package::from_bytes(source)?;
    let at = At::new(257, 2);
    let slider = package.table_cell_control_format(0usize, 0usize, At::new(1, 2))?;
    let next = CellControl::Stepper(Stepper::new(
        range(0.0, 7.0, 1.0),
        DisplayFormat::Number(Number::default()),
    ));
    let changed = package
        .edit_table_cell_control_format(0usize, 0usize, at)?
        .set(next.clone())
        .commit()?;
    let reopened = Package::from_bytes(&changed.package().exact_bytes())?;
    assert_eq!(
        reopened.table_cell_control_format(0usize, 0usize, at)?,
        Some(next)
    );
    assert_eq!(
        reopened.table_cell_control_format(0usize, 0usize, At::new(1, 2))?,
        slider
    );
    assert_eq!(
        numeric_menu_bytes(&reopened.exact_bytes())?,
        numeric_menu_bytes(source)?
    );
    assert_eq!(
        reopened.table_cell_pop_up_menu_format(0usize, 0usize, At::new(259, 2))?,
        Some(numeric_menu()?)
    );
    let restored = reopened.apply_table_cell_control_format(&changed.patch().inverse())?;
    assert_eq!(restored.package().exact_bytes(), source);
    Ok(())
}

#[test]
fn numbers_numeric_menu_requires_live_typed_formats_and_a_popup() -> TestResult {
    use tst::table_data_list::ListType;

    let source = tiled_controls_source();
    let menu = At::new(259, 2);
    let number = At::new(1, 0);
    for (key, replacement) in [(1, 260), (3, 256), (3, 0)] {
        let invalid =
            rewrite_split_list(source, FORMAT_MEMBER, 904_498, ListType::Format, |list| {
                let entry = list
                    .entries
                    .iter_mut()
                    .find(|entry| entry.key == key)
                    .ok_or_else(|| io::Error::other("missing menu format"))?;
                if replacement == 0 {
                    entry.refcount = 0;
                } else {
                    entry.format = format_entry(key, 1, replacement).format;
                }
                Ok(())
            })?;
        let package = Package::from_bytes(&invalid)?;
        assert!(
            package
                .table_cell_control_format(0usize, 0usize, menu)
                .is_err()
        );
        assert!(
            package
                .table_cell_number_format(0usize, 0usize, number)
                .is_err()
        );
    }
    for replacement in [
        control_entry(4, 1, 4, None),
        control_entry(4, 1, 7, None),
        control_entry(4, 1, 7, Some(905_204)),
    ] {
        let invalid = rewrite_split_list(
            source,
            CONTROL_MEMBER,
            904_499,
            ListType::ControlCellSpec,
            |list| {
                let entry = list
                    .entries
                    .iter_mut()
                    .find(|entry| entry.key == 4)
                    .ok_or_else(|| io::Error::other("missing menu control"))?;
                *entry = replacement.clone();
                Ok(())
            },
        )?;
        let package = Package::from_bytes(&invalid)?;
        assert!(
            package
                .table_cell_control_format(0usize, 0usize, menu)
                .is_err()
        );
        assert!(
            package
                .table_cell_number_format(0usize, 0usize, number)
                .is_err()
        );
    }
    for (member, id, kind, key) in [
        (FORMAT_MEMBER, 904_498, ListType::Format, 1),
        (FORMAT_MEMBER, 904_498, ListType::Format, 3),
        (CONTROL_MEMBER, 904_499, ListType::ControlCellSpec, 4),
    ] {
        let invalid = rewrite_split_list(source, member, id, kind, |list| {
            let entry = list
                .entries
                .iter_mut()
                .find(|entry| entry.key == key)
                .ok_or_else(|| io::Error::other("missing list entry"))?;
            entry.refcount += 1;
            Ok(())
        })?;
        let package = Package::from_bytes(&invalid)?;
        assert!(
            package
                .table_cell_number_format(0usize, 0usize, number)
                .is_err()
        );
        assert_eq!(package.exact_bytes(), invalid);
    }
    Ok(())
}

#[test]
fn numbers_colocated_menu_requires_consistent_uuid_ownership() -> TestResult {
    let source = tiled_controls_source();
    for (owner, copies, valid) in [(904_499, 1, true), (904_499, 2, false), (904_498, 1, false)] {
        let data = rewrite_metadata_object(source, 2, |metadata| {
            let component = metadata
                .components
                .iter_mut()
                .find(|component| component.identifier == owner)
                .ok_or_else(|| io::Error::other("missing list component"))?;
            for _ in 0..copies {
                component.object_uuid_map_entries.push(uuid_entry(905_328));
            }
            Ok(())
        })?;
        let package = Package::from_bytes(&data)?;
        let edit = package
            .edit_table_cell_control_format(0usize, 0usize, At::new(257, 2))
            .and_then(|edit| {
                edit.set(CellControl::Stepper(Stepper::new(
                    range(0.0, 7.0, 1.0),
                    DisplayFormat::Number(Number::default()),
                )))
                .commit()
            });
        assert_eq!(edit.is_ok(), valid, "owner {owner}, entries {copies}");
        assert_eq!(package.exact_bytes(), data);
    }
    Ok(())
}

#[test]
fn numbers_format_readers_distinguish_sparse_holes_from_corrupt_cells() -> TestResult {
    use litchi_numbers::cell::data_format::{
        number::transaction as number, pop_up_menu::transaction as menu,
    };

    let source = tiled_controls_source();
    let package = Package::from_bytes(source)?;
    // Both strips omit entire rows. In the last stored row only C260 exists.
    for at in [
        At::new(0, 0),
        At::new(256, 2),
        At::new(259, 0),
        At::new(259, 1),
    ] {
        assert!(
            matches!(
                package.table_cell_number_format(0usize, 0usize, at),
                Err(number::Error::Refused(number::Refusal::CellNotFound))
            ),
            "{at:?}"
        );
        assert!(
            matches!(
                package.table_cell_control_format(0usize, 0usize, at),
                Err(menu::Error::Refused(menu::Refusal::CellNotFound))
            ),
            "{at:?}"
        );
        assert!(
            matches!(
                package.table_cell_pop_up_menu_format(0usize, 0usize, at),
                Err(menu::Error::Refused(menu::Refusal::CellNotFound))
            ),
            "{at:?}"
        );
    }
    assert_eq!(package.exact_bytes(), source);
    Ok(())
}

#[test]
fn split_components_read_noop_and_popup_transition_remains_atomic() -> TestResult {
    let source = split_component_fixture()?;
    let package = Package::from_bytes(&source)?;
    let no_op = package
        .edit_table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(0, 0),
        )?
        .set(controls()?[0].clone())
        .commit()?;
    assert!(no_op.patch().is_noop());
    assert_eq!(no_op.package().exact_bytes(), source);

    let positions = [
        At::new(0, 0),
        At::new(1, 0),
        At::new(2, 0),
        At::new(3, 0),
        At::new(4, 0),
    ];
    for (position, expected) in positions.into_iter().zip(controls()?) {
        assert_split_read_noop(&source, position, expected)?;
    }
    let package = Package::from_bytes(&source)?;
    let before = package.exact_bytes();
    let replacement = CellControl::Checkbox(Checkbox);
    let commit = package
        .edit_table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(4, 0),
        )?
        .set(replacement.clone())
        .commit()?;
    assert_eq!(
        commit.package().table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(4, 0),
        )?,
        Some(replacement),
    );
    assert_eq!(
        commit
            .package()
            .apply_table_cell_control_format(&commit.patch().inverse())?
            .package()
            .exact_bytes(),
        before,
    );
    Ok(())
}

fn split_scalar_replacements() -> [CellControl; 4] {
    [
        CellControl::StarRating(StarRating),
        CellControl::Slider(Slider::new(
            range(-20.0, 40.0, 5.0),
            DisplayFormat::Number(Number::default()),
        )),
        CellControl::Stepper(Stepper::new(
            range(2.0, 30.0, 2.0),
            DisplayFormat::Number(Number::default()),
        )),
        CellControl::Checkbox(Checkbox),
    ]
}

#[test]
fn split_scalar_controls_support_cross_kind_cow_inverse_apply_and_locality() -> TestResult {
    let source = split_component_fixture()?;
    assert_split_native_metadata_shape(&source)?;
    let positions = [At::new(0, 0), At::new(1, 0), At::new(2, 0), At::new(3, 0)];
    for (position, replacement) in positions.into_iter().zip(split_scalar_replacements()) {
        let package = Package::from_bytes(&source)?;
        let before = package.table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            position,
        )?;
        assert!(before.is_some());
        let commit = package
            .edit_table_cell_control_format(
                SheetSelector::index(0),
                TableSelector::index(0),
                position,
            )?
            .set(replacement.clone())
            .commit()?;
        assert_eq!(commit.patch().before(), before.as_ref());
        assert_eq!(commit.patch().after(), Some(&replacement));
        assert_eq!(
            commit.package().table_cell_control_format(
                SheetSelector::index(0),
                TableSelector::index(0),
                position,
            )?,
            Some(replacement.clone()),
        );
        assert!(commit.diagnostics().changed());
        assert!(commit.diagnostics().full_reparse_performed());
        let target = commit.package().exact_bytes();
        let changed = changed_members(&source, &target)?;
        assert_previews_invalidated(&source, &target)?;
        assert_split_scalar_locality(&source, &target, &changed)?;
        assert_split_metadata_transition(&source, &target, &changed)?;
        assert!(
            split_list_entries(
                &target,
                FORMAT_MEMBER,
                FORMAT_LIST_ID,
                tst::table_data_list::ListType::Format
            )?
            .iter()
            .all(|entry| entry.refcount > 0)
        );
        assert!(
            split_list_entries(
                &target,
                CONTROL_MEMBER,
                CONTROL_LIST_ID,
                tst::table_data_list::ListType::ControlCellSpec,
            )?
            .iter()
            .all(|entry| entry.refcount > 0)
        );

        let applied =
            Package::from_bytes(&source)?.apply_table_cell_control_format(commit.patch())?;
        assert_eq!(applied.package().exact_bytes(), target);
        assert!(
            Package::from_bytes(&target)?
                .apply_table_cell_control_format(commit.patch())
                .is_err(),
            "the exact split scalar patch must conflict after publication"
        );
        let inverse = Package::from_bytes(&target)?
            .apply_table_cell_control_format(&commit.patch().inverse())?;
        assert_eq!(inverse.package().exact_bytes(), source);
    }
    Ok(())
}

#[test]
fn split_scalar_create_reset_culls_entries_and_preserves_inverse() -> TestResult {
    let source = split_component_fixture()?;
    assert_split_native_metadata_shape(&source)?;
    let position = At::new(0, 1);
    let package = Package::from_bytes(&source)?;
    assert_eq!(
        package.table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            position
        )?,
        None
    );
    let original_format = split_list_entries(
        &source,
        FORMAT_MEMBER,
        FORMAT_LIST_ID,
        tst::table_data_list::ListType::Format,
    )?;
    let original_control = split_list_entries(
        &source,
        CONTROL_MEMBER,
        CONTROL_LIST_ID,
        tst::table_data_list::ListType::ControlCellSpec,
    )?;
    let create = package
        .edit_table_cell_control_format(SheetSelector::index(0), TableSelector::index(0), position)?
        .set(CellControl::Checkbox(Checkbox))
        .commit()?;
    let created_bytes = create.package().exact_bytes();
    assert_eq!(
        create.package().table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            position,
        )?,
        Some(CellControl::Checkbox(Checkbox))
    );
    let changed = changed_members(&source, &created_bytes)?;
    assert_previews_invalidated(&source, &created_bytes)?;
    assert_split_scalar_locality(&source, &created_bytes, &changed)?;
    assert_split_metadata_transition(&source, &created_bytes, &changed)?;
    assert!(
        split_list_entries(
            &created_bytes,
            FORMAT_MEMBER,
            FORMAT_LIST_ID,
            tst::table_data_list::ListType::Format,
        )?
        .iter()
        .all(|entry| entry.refcount > 0)
    );
    assert!(
        split_list_entries(
            &created_bytes,
            CONTROL_MEMBER,
            CONTROL_LIST_ID,
            tst::table_data_list::ListType::ControlCellSpec,
        )?
        .iter()
        .all(|entry| entry.refcount > 0)
    );

    let reset = create
        .package()
        .edit_table_cell_control_format(SheetSelector::index(0), TableSelector::index(0), position)?
        .clear()
        .commit()?;
    let reset_bytes = reset.package().exact_bytes();
    assert_eq!(
        reset.package().table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            position,
        )?,
        None
    );
    assert_eq!(
        split_list_entries(
            &reset_bytes,
            FORMAT_MEMBER,
            FORMAT_LIST_ID,
            tst::table_data_list::ListType::Format,
        )?,
        original_format
    );
    assert_eq!(
        split_list_entries(
            &reset_bytes,
            CONTROL_MEMBER,
            CONTROL_LIST_ID,
            tst::table_data_list::ListType::ControlCellSpec,
        )?,
        original_control
    );
    assert!(
        Package::from_bytes(&reset_bytes)?
            .apply_table_cell_control_format(&reset.patch().inverse())?
            .package()
            .exact_bytes()
            == created_bytes
    );
    assert_eq!(
        Package::from_bytes(&created_bytes)?
            .apply_table_cell_control_format(&create.patch().inverse())?
            .package()
            .exact_bytes(),
        source
    );
    Ok(())
}

#[test]
fn split_scalar_refcounts_locks_and_limits_remain_atomic() -> TestResult {
    let source = split_component_fixture()?;
    for (member, identifier, list_type, label) in [
        (
            FORMAT_MEMBER,
            FORMAT_LIST_ID,
            tst::table_data_list::ListType::Format,
            "format",
        ),
        (
            CONTROL_MEMBER,
            CONTROL_LIST_ID,
            tst::table_data_list::ListType::ControlCellSpec,
            "control",
        ),
    ] {
        let hostile = rewrite_split_list(&source, member, identifier, list_type, |list| {
            list.entries
                .first_mut()
                .ok_or_else(|| io::Error::other("split list entry is missing"))?
                .refcount = 0;
            Ok(())
        })?;
        let package = Package::from_bytes(&hostile)?;
        let before = package.exact_bytes();
        let result = package
            .edit_table_cell_control_format(
                SheetSelector::index(0),
                TableSelector::index(0),
                At::new(0, 0),
            )
            .and_then(|edit| edit.set(CellControl::StarRating(StarRating)).commit());
        assert!(
            result.is_err(),
            "undercounted split {label} list was accepted"
        );
        assert_eq!(package.exact_bytes(), before);
    }

    let locked = with_locked_table(&source)?;
    let package = Package::from_bytes(&locked)?;
    let before = package.exact_bytes();
    assert!(
        package
            .edit_table_cell_control_format(
                SheetSelector::index(0),
                TableSelector::index(0),
                At::new(0, 0),
            )?
            .set(CellControl::StarRating(StarRating))
            .commit()
            .is_err()
    );
    assert_eq!(package.exact_bytes(), before);

    let tight = litchi_numbers::SourceLimits::builder()
        .max_input_bytes(u64::try_from(source.len().saturating_sub(1))?)
        .and_then(|b| b.max_members(litchi_numbers::SourceLimits::MAXIMUM.max_members()))
        .and_then(|b| b.max_entry_bytes(litchi_numbers::SourceLimits::MAXIMUM.max_entry_bytes()))
        .and_then(|b| {
            b.max_aggregate_bytes(litchi_numbers::SourceLimits::MAXIMUM.max_aggregate_bytes())
        })
        .and_then(|b| {
            b.max_component_bytes(litchi_numbers::SourceLimits::MAXIMUM.max_component_bytes())
        })
        .and_then(|b| b.build())?;
    assert!(
        Package::from_bytes_with_options(
            &source,
            litchi_numbers::OpenOptions::new()
                .source_limits(tight)
                .semantic_limits(litchi_numbers::SemanticLimits::DEFAULT),
        )
        .is_err()
    );
    Ok(())
}

#[test]
fn split_scalar_clear_is_reversible_and_local() -> TestResult {
    let source = split_component_fixture()?;
    let package = Package::from_bytes(&source)?;
    let commit = package
        .edit_table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(0, 0),
        )?
        .clear()
        .commit()?;
    let target = commit.package().exact_bytes();
    assert_eq!(
        commit.package().table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(0, 0),
        )?,
        None
    );
    let changed = changed_members(&source, &target)?;
    assert_previews_invalidated(&source, &target)?;
    assert_split_scalar_locality(&source, &target, &changed)?;
    assert_split_metadata_transition(&source, &target, &changed)?;
    assert_eq!(
        Package::from_bytes(&target)?
            .apply_table_cell_control_format(&commit.patch().inverse())?
            .package()
            .exact_bytes(),
        source
    );
    Ok(())
}

#[test]
fn split_components_reject_bad_edges_aliases_and_opaque_inbound_refs_atomically() -> TestResult {
    let source = split_component_fixture()?;
    for corruption in [
        SplitMetadataCorruption::MissingCalculationExternal,
        SplitMetadataCorruption::MissingTileExternal,
        SplitMetadataCorruption::MissingControlExternal,
        SplitMetadataCorruption::MissingPopupExternal,
        SplitMetadataCorruption::DuplicateCalculationExternal,
        SplitMetadataCorruption::DuplicatePopupExternal,
        SplitMetadataCorruption::ComponentAndObjectFormatExternal,
        SplitMetadataCorruption::ComponentAndObjectTileExternal,
        SplitMetadataCorruption::ComponentAndObjectControlExternal,
        SplitMetadataCorruption::VersionedCalculationExternal,
        SplitMetadataCorruption::VersionedPopupExternal,
        SplitMetadataCorruption::DuplicateFormatComponent,
        SplitMetadataCorruption::MissingPopupComponent,
        SplitMetadataCorruption::WrongCalculationLocator,
        SplitMetadataCorruption::WrongFormatLocator,
        SplitMetadataCorruption::WrongControlLocator,
        SplitMetadataCorruption::WrongPopupLocator,
    ] {
        let hostile = with_split_metadata_corruption(&source, corruption)?;
        assert_split_owner_rejects(&hostile, &format!("split edge {corruption:?}"))?;
    }
    // Reads deliberately admit read-only compatibility for a uniquely
    // edge-owned sidecar without its own ComponentInfo. Mutation is
    // stricter because it cannot advance a missing component save token.
    let missing_format =
        with_split_metadata_corruption(&source, SplitMetadataCorruption::MissingFormatComponent)?;
    assert_changed_edit_rejects(&missing_format, "split edge MissingFormatComponent")?;
    for corruption in [
        SplitModelReferenceCorruption::MissingFormatAggregate,
        SplitModelReferenceCorruption::DuplicateFormatAggregate,
        SplitModelReferenceCorruption::WrongFormatFieldType,
        SplitModelReferenceCorruption::DuplicateFormatField,
    ] {
        let hostile = with_split_model_reference_corruption(&source, corruption)?;
        assert_split_owner_rejects(&hostile, &format!("split model edge {corruption:?}"))?;
    }
    let opaque =
        with_split_metadata_corruption(&source, SplitMetadataCorruption::OpaquePopupInbound)?;
    let package = Package::from_bytes(&opaque)?;
    assert_eq!(
        package.table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(4, 0),
        )?,
        Some(CellControl::PopUpMenu(menu()?)),
    );
    let before = package.exact_bytes();
    let result = package
        .edit_table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(4, 0),
        )
        .and_then(|edit| edit.clear().commit());
    assert!(result.is_err());
    assert_eq!(package.exact_bytes(), before);
    for (member, alias) in [
        (CALCULATION_MEMBER, "Index/CalculationAlias.iwa"),
        (TILE_MEMBER, "Index/Tables/TileAlias.iwa"),
        (FORMAT_MEMBER, "Index/Tables/FormatAlias.iwa"),
        (CONTROL_MEMBER, "Index/Tables/ControlAlias.iwa"),
        (POPUP_MEMBER, "Index/Tables/PopupAlias.iwa"),
    ] {
        let aliased = with_physical_alias_for_member(&source, member, alias)?;
        assert_split_owner_rejects(&aliased, &format!("split physical alias {member}"))?;
    }
    Ok(())
}

#[test]
fn split_popup_native_aggregate_only_metadata_mutates_and_reopens() -> TestResult {
    let source = split_native_compatible_popup_fixture()?;
    let position = At::new(4, 0);
    let package = Package::from_bytes(&source)?;
    let original = CellControl::PopUpMenu(menu()?);
    assert_eq!(
        package.table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            position,
        )?,
        Some(original.clone()),
    );
    let noop = package
        .edit_table_cell_control_format(SheetSelector::index(0), TableSelector::index(0), position)?
        .set(original)
        .commit()?;
    assert!(noop.patch().is_noop());
    assert_eq!(noop.package().exact_bytes(), source);

    let replacement = CellControl::PopUpMenu(
        PopUpMenu::new(["Draft", "Published"])?.with_initial_selection(
            litchi_numbers::cell::data_format::pop_up_menu::InitialSelection::Blank,
        ),
    );
    let commit = package
        .edit_table_cell_control_format(SheetSelector::index(0), TableSelector::index(0), position)?
        .set(replacement.clone())
        .commit()?;
    let target = commit.package().exact_bytes();
    assert_eq!(
        commit.patch().before(),
        Some(&CellControl::PopUpMenu(menu()?))
    );
    assert_eq!(commit.patch().after(), Some(&replacement));
    assert_eq!(
        commit.package().table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            position,
        )?,
        Some(replacement.clone()),
    );
    assert_eq!(
        Package::from_bytes(&target)?.table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            position,
        )?,
        Some(replacement),
    );
    assert_ne!(target, source);
    let changed = changed_members(&source, &target)?;
    assert_previews_invalidated(&source, &target)?;
    assert_split_popup_locality(&source, &target, &changed, true)?;
    assert_split_popup_metadata_transition(&source, &target, &changed)?;
    assert_eq!(
        Package::from_bytes(&target)?
            .apply_table_cell_control_format(&commit.patch().inverse())?
            .package()
            .exact_bytes(),
        source,
    );

    for corruption in [
        SplitPopupControlMetadataCorruption::DuplicateField,
        SplitPopupControlMetadataCorruption::WrongPath,
    ] {
        let hostile = with_split_popup_control_metadata_corruption(&source, corruption)?;
        assert_split_popup_owner_rejects(&hostile, &format!("aggregate-only {corruption:?}"))?;
    }
    Ok(())
}

#[test]
fn split_popup_candidate_serialization_limits_are_inclusive_and_atomic() -> TestResult {
    let source_with_previews = split_component_fixture()?;
    let source = Catalog::from_bytes(&source_with_previews, Default::default())?
        .reassemble_with_deletions_to_bytes(
            &[],
            &["preview.jpg", "preview-micro.jpg", "preview-web.jpg"],
            Limits::default(),
        )?;
    let desired = CellControl::PopUpMenu(serialization_growth_menu()?);
    let unrestricted = Package::from_bytes(&source)?;
    let unrestricted_commit = unrestricted
        .edit_table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(4, 0),
        )?
        .set(desired.clone())
        .commit()?;
    let target = unrestricted_commit.package().exact_bytes();
    assert!(
        target.len() > source.len().saturating_add(1),
        "split candidate must grow beyond the source for an output ceiling test"
    );
    let source_stream = split_max_iwa_stream_bytes(&source)?;
    let target_stream = split_max_iwa_stream_bytes(&target)?;
    assert!(
        target_stream > source_stream.saturating_add(1),
        "split candidate IWA stream must grow beyond the source for a stream ceiling test"
    );

    let exact_output_limits = litchi_numbers::SourceLimits::builder()
        .max_input_bytes(u64::try_from(target.len())?)
        .and_then(|b| b.max_members(litchi_numbers::SourceLimits::MAXIMUM.max_members()))
        .and_then(|b| b.max_entry_bytes(litchi_numbers::SourceLimits::MAXIMUM.max_entry_bytes()))
        .and_then(|b| {
            b.max_aggregate_bytes(litchi_numbers::SourceLimits::MAXIMUM.max_aggregate_bytes())
        })
        .and_then(|b| b.max_component_bytes(target_stream))
        .and_then(|b| b.build())?;
    let exact = Package::from_bytes_with_options(
        &source,
        litchi_numbers::OpenOptions::new()
            .source_limits(exact_output_limits)
            .semantic_limits(litchi_numbers::SemanticLimits::DEFAULT),
    )?;
    let exact_commit = exact
        .edit_table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(4, 0),
        )?
        .set(desired.clone())
        .commit()?;
    assert_eq!(exact_commit.package().exact_bytes(), target);

    let output_minus_one_limits = litchi_numbers::SourceLimits::builder()
        .max_input_bytes(u64::try_from(target.len().saturating_sub(1))?)
        .and_then(|b| b.max_members(litchi_numbers::SourceLimits::MAXIMUM.max_members()))
        .and_then(|b| b.max_entry_bytes(litchi_numbers::SourceLimits::MAXIMUM.max_entry_bytes()))
        .and_then(|b| {
            b.max_aggregate_bytes(litchi_numbers::SourceLimits::MAXIMUM.max_aggregate_bytes())
        })
        .and_then(|b| b.max_component_bytes(target_stream))
        .and_then(|b| b.build())?;
    let output_limited = Package::from_bytes_with_options(
        &source,
        litchi_numbers::OpenOptions::new()
            .source_limits(output_minus_one_limits)
            .semantic_limits(litchi_numbers::SemanticLimits::DEFAULT),
    )?;
    let output_before = output_limited.exact_bytes();
    assert!(
        output_limited
            .edit_table_cell_control_format(
                SheetSelector::index(0),
                TableSelector::index(0),
                At::new(4, 0),
            )?
            .set(desired.clone())
            .commit()
            .is_err(),
        "split candidate output max-minus-one must reject before publication"
    );
    assert_eq!(output_limited.exact_bytes(), output_before);

    let stream_minus_one_limits = litchi_numbers::SourceLimits::builder()
        .max_input_bytes(u64::try_from(target.len())?)
        .and_then(|b| b.max_members(litchi_numbers::SourceLimits::MAXIMUM.max_members()))
        .and_then(|b| b.max_entry_bytes(litchi_numbers::SourceLimits::MAXIMUM.max_entry_bytes()))
        .and_then(|b| {
            b.max_aggregate_bytes(litchi_numbers::SourceLimits::MAXIMUM.max_aggregate_bytes())
        })
        .and_then(|b| b.max_component_bytes(target_stream.saturating_sub(1)))
        .and_then(|b| b.build())?;
    let stream_limited = Package::from_bytes_with_options(
        &source,
        litchi_numbers::OpenOptions::new()
            .source_limits(stream_minus_one_limits)
            .semantic_limits(litchi_numbers::SemanticLimits::DEFAULT),
    )?;
    let stream_before = stream_limited.exact_bytes();
    assert!(
        stream_limited
            .edit_table_cell_control_format(
                SheetSelector::index(0),
                TableSelector::index(0),
                At::new(4, 0),
            )?
            .set(desired)
            .commit()
            .is_err(),
        "split candidate IWA stream max-minus-one must reject before publication"
    );
    assert_eq!(stream_limited.exact_bytes(), stream_before);
    Ok(())
}

#[test]
fn split_popup_some_to_some_cow_apply_conflict_inverse_and_locality() -> TestResult {
    let source = split_shared_popup_fixture()?;
    let package = Package::from_bytes(&source)?;
    let original = CellControl::PopUpMenu(menu()?);
    for position in [At::new(4, 0), At::new(4, 1)] {
        assert_eq!(
            package.table_cell_control_format(
                SheetSelector::index(0),
                TableSelector::index(0),
                position,
            )?,
            Some(original.clone()),
        );
    }
    let noop = package
        .edit_table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(4, 0),
        )?
        .set(original.clone())
        .commit()?;
    assert!(noop.patch().is_noop());
    assert_eq!(noop.package().exact_bytes(), source);

    let replacement = CellControl::PopUpMenu(
        PopUpMenu::new(["Draft", "Published"])?.with_initial_selection(
            litchi_numbers::cell::data_format::pop_up_menu::InitialSelection::Blank,
        ),
    );
    let commit = package
        .edit_table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(4, 0),
        )?
        .set(replacement.clone())
        .commit()?;
    let target = commit.package().exact_bytes();
    assert_eq!(commit.patch().before(), Some(&original));
    assert_eq!(commit.patch().after(), Some(&replacement));
    assert_eq!(
        commit.package().table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(4, 0),
        )?,
        Some(replacement),
    );
    assert_eq!(
        commit.package().table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(4, 1),
        )?,
        Some(original),
    );
    let source_models = split_popup_model_ids(&source)?;
    let target_models = split_popup_model_ids(&target)?;
    assert_eq!(source_models, vec![CONTROL_MODEL_ID]);
    assert_eq!(target_models.len(), 2);
    let fresh = target_models
        .iter()
        .copied()
        .find(|identifier| *identifier != CONTROL_MODEL_ID)
        .ok_or_else(|| io::Error::other("split popup COW did not allocate a model"))?;
    assert!(fresh > 1_000);
    assert!(
        split_list_entries(
            &target,
            CONTROL_MEMBER,
            CONTROL_LIST_ID,
            tst::table_data_list::ListType::ControlCellSpec,
        )?
        .iter()
        .filter(|entry| entry.refcount > 0)
        .count()
            >= 2
    );
    assert_previews_invalidated(&source, &target)?;
    let changed = changed_members(&source, &target)?;
    assert_split_popup_locality(&source, &target, &changed, true)?;
    assert_split_popup_metadata_transition(&source, &target, &changed)?;
    let fresh_member = split_popup_model_member(&target, fresh)?;
    let fresh_component = split_component_for_member(fresh_member)
        .ok_or_else(|| io::Error::other("fresh popup component is unknown"))?;
    let popup_metadata = metadata_payload(&target)?
        .components
        .into_iter()
        .find(|component| component.identifier == fresh_component)
        .ok_or_else(|| io::Error::other("split popup metadata component is missing"))?;
    assert!(
        popup_metadata
            .object_uuid_map_entries
            .iter()
            .any(|entry| entry.identifier == fresh),
        "fresh split popup model is not registered in current metadata"
    );
    let applied = Package::from_bytes(&source)?.apply_table_cell_control_format(commit.patch())?;
    assert_eq!(applied.package().exact_bytes(), target);
    assert!(
        Package::from_bytes(&target)?
            .apply_table_cell_control_format(commit.patch())
            .is_err(),
        "split popup patch did not conflict after publication"
    );
    assert_eq!(
        Package::from_bytes(&target)?
            .apply_table_cell_control_format(&commit.patch().inverse())?
            .package()
            .exact_bytes(),
        source
    );
    Ok(())
}

#[test]
fn split_popup_create_reuse_clear_and_final_cull_are_reversible() -> TestResult {
    let source = split_component_fixture()?;
    let package = Package::from_bytes(&source)?;
    let position = At::new(0, 1);
    assert_eq!(
        package.table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            position,
        )?,
        None,
    );
    let original_models = split_popup_model_ids(&source)?;
    assert_eq!(original_models, vec![CONTROL_MODEL_ID]);
    let create = package
        .edit_table_cell_control_format(SheetSelector::index(0), TableSelector::index(0), position)?
        .set(CellControl::PopUpMenu(menu()?))
        .commit()?;
    let created = create.package().exact_bytes();
    assert_eq!(
        create.package().table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            position,
        )?,
        Some(CellControl::PopUpMenu(menu()?)),
    );
    assert_eq!(split_popup_model_ids(&created)?, original_models);
    assert_eq!(
        split_list_entries(
            &created,
            CONTROL_MEMBER,
            CONTROL_LIST_ID,
            tst::table_data_list::ListType::ControlCellSpec,
        )?
        .iter()
        .find(|entry| entry.key == 5)
        .map(|entry| entry.refcount),
        Some(2),
    );
    let changed = changed_members(&source, &created)?;
    assert_split_popup_locality(&source, &created, &changed, false)?;
    assert_split_popup_metadata_transition(&source, &created, &changed)?;
    assert_previews_invalidated(&source, &created)?;

    let clear = create
        .package()
        .edit_table_cell_control_format(SheetSelector::index(0), TableSelector::index(0), position)?
        .clear()
        .commit()?;
    let cleared = clear.package().exact_bytes();
    assert_eq!(
        clear.package().table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            position,
        )?,
        None,
    );
    assert_eq!(split_popup_model_ids(&cleared)?, original_models);
    let clear_changed = changed_members(&created, &cleared)?;
    assert_split_popup_locality(&created, &cleared, &clear_changed, false)?;
    assert_split_popup_metadata_transition(&created, &cleared, &clear_changed)?;
    assert_eq!(
        Package::from_bytes(&cleared)?
            .apply_table_cell_control_format(&clear.patch().inverse())?
            .package()
            .exact_bytes(),
        created,
    );
    assert_eq!(
        Package::from_bytes(&created)?
            .apply_table_cell_control_format(&create.patch().inverse())?
            .package()
            .exact_bytes(),
        source,
    );

    let shared = split_shared_popup_fixture()?;
    let first = Package::from_bytes(&shared)?
        .edit_table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(4, 0),
        )?
        .clear()
        .commit()?;
    let first_bytes = first.package().exact_bytes();
    assert_eq!(split_popup_model_ids(&first_bytes)?, vec![CONTROL_MODEL_ID]);
    assert_eq!(
        split_list_entries(
            &first_bytes,
            CONTROL_MEMBER,
            CONTROL_LIST_ID,
            tst::table_data_list::ListType::ControlCellSpec,
        )?
        .iter()
        .find(|entry| entry.key == 5)
        .map(|entry| entry.refcount),
        Some(1),
    );
    let final_commit = first
        .package()
        .edit_table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(4, 1),
        )?
        .clear()
        .commit()?;
    let final_bytes = final_commit.package().exact_bytes();
    assert!(split_popup_model_ids(&final_bytes)?.is_empty());
    let final_changed = changed_members(&first_bytes, &final_bytes)?;
    assert_split_popup_locality(&first_bytes, &final_bytes, &final_changed, true)?;
    assert_split_popup_metadata_transition(&first_bytes, &final_bytes, &final_changed)?;
    assert!(
        split_list_entries(
            &final_bytes,
            CONTROL_MEMBER,
            CONTROL_LIST_ID,
            tst::table_data_list::ListType::ControlCellSpec,
        )?
        .iter()
        .all(|entry| entry.key != 5)
    );
    let final_metadata = metadata_payload(&final_bytes)?;
    let popup_component = final_metadata
        .components
        .iter()
        .find(|component| component.identifier == POPUP_COMPONENT_ID)
        .ok_or_else(|| io::Error::other("split popup component was removed unexpectedly"))?;
    assert!(
        popup_component
            .object_uuid_map_entries
            .iter()
            .all(|entry| entry.identifier != CONTROL_MODEL_ID)
    );
    assert!(final_metadata.components.iter().all(|component| {
        component.external_references.iter().all(|edge| {
            !(component.identifier == CONTROL_COMPONENT_ID
                && edge.component_identifier == POPUP_COMPONENT_ID
                && edge.object_identifier == Some(CONTROL_MODEL_ID))
        })
    }));
    assert_eq!(
        Package::from_bytes(&final_bytes)?
            .apply_table_cell_control_format(&final_commit.patch().inverse())?
            .package()
            .exact_bytes(),
        first_bytes,
    );
    assert_eq!(
        Package::from_bytes(&first_bytes)?
            .apply_table_cell_control_format(&first.patch().inverse())?
            .package()
            .exact_bytes(),
        shared,
    );
    Ok(())
}

#[test]
fn split_popup_ownership_aliases_undercounts_inbound_and_limits_fail_closed() -> TestResult {
    let source = split_shared_popup_fixture()?;
    for corruption in [
        SplitMetadataCorruption::MissingPopupExternal,
        SplitMetadataCorruption::VersionedPopupExternal,
        SplitMetadataCorruption::MissingPopupComponent,
        SplitMetadataCorruption::WrongPopupLocator,
    ] {
        let hostile = with_split_metadata_corruption(&source, corruption)?;
        assert_split_owner_rejects(&hostile, &format!("popup split {corruption:?}"))?;
    }
    for member in [POPUP_MEMBER, CONTROL_MEMBER, TILE_MEMBER] {
        let aliased = with_physical_alias_for_member(
            &source,
            member,
            match member {
                POPUP_MEMBER => "Index/Tables/PopupAlias.iwa",
                CONTROL_MEMBER => "Index/Tables/ControlAlias.iwa",
                _ => "Index/Tables/TileAlias.iwa",
            },
        )?;
        assert_split_owner_rejects(&aliased, &format!("popup physical alias {member}"))?;
    }
    for (member, object_identifier, list_type, label) in [
        (
            FORMAT_MEMBER,
            FORMAT_LIST_ID,
            tst::table_data_list::ListType::Format,
            "format",
        ),
        (
            CONTROL_MEMBER,
            CONTROL_LIST_ID,
            tst::table_data_list::ListType::ControlCellSpec,
            "control",
        ),
    ] {
        let hostile = rewrite_split_list(&source, member, object_identifier, list_type, |list| {
            list.entries
                .iter_mut()
                .find(|entry| entry.key == 5)
                .ok_or_else(|| io::Error::other("popup split entry is missing"))?
                .refcount = 1;
            Ok(())
        })?;
        let package = Package::from_bytes(&hostile)?;
        let before = package.exact_bytes();
        let result = package
            .edit_table_cell_control_format(
                SheetSelector::index(0),
                TableSelector::index(0),
                At::new(4, 0),
            )
            .and_then(|edit| edit.clear().commit());
        assert!(
            result.is_err(),
            "split popup {label} refcount undercount was accepted"
        );
        assert_eq!(package.exact_bytes(), before);
    }
    let opaque =
        with_split_metadata_corruption(&source, SplitMetadataCorruption::OpaquePopupInbound)?;
    let package = Package::from_bytes(&opaque)?;
    assert_eq!(
        package.table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(4, 0),
        )?,
        Some(CellControl::PopUpMenu(menu()?)),
    );
    let before = package.exact_bytes();
    let result = package
        .edit_table_cell_control_format(
            SheetSelector::index(0),
            TableSelector::index(0),
            At::new(4, 0),
        )
        .and_then(|edit| edit.clear().commit());
    assert!(result.is_err());
    assert_eq!(package.exact_bytes(), before);

    let without = without_metadata(&source)?;
    let package = Package::from_bytes(&without)?;
    let before = package.exact_bytes();
    let desired = PopUpMenu::new(["No", "Metadata"])?.with_initial_selection(
        litchi_numbers::cell::data_format::pop_up_menu::InitialSelection::Blank,
    );
    assert!(
        package
            .edit_table_cell_control_format(
                SheetSelector::index(0),
                TableSelector::index(0),
                At::new(4, 0),
            )
            .and_then(|edit| { edit.set(CellControl::PopUpMenu(desired.clone())).commit() })
            .is_err()
    );
    assert_eq!(package.exact_bytes(), before);

    let tight = litchi_numbers::SourceLimits::builder()
        .max_input_bytes(u64::try_from(source.len().saturating_sub(1))?)
        .and_then(|b| b.max_members(litchi_numbers::SourceLimits::MAXIMUM.max_members()))
        .and_then(|b| b.max_entry_bytes(litchi_numbers::SourceLimits::MAXIMUM.max_entry_bytes()))
        .and_then(|b| {
            b.max_aggregate_bytes(litchi_numbers::SourceLimits::MAXIMUM.max_aggregate_bytes())
        })
        .and_then(|b| {
            b.max_component_bytes(litchi_numbers::SourceLimits::MAXIMUM.max_component_bytes())
        })
        .and_then(|b| b.build())?;
    assert!(
        Package::from_bytes_with_options(
            &source,
            litchi_numbers::OpenOptions::new()
                .source_limits(tight)
                .semantic_limits(litchi_numbers::SemanticLimits::DEFAULT),
        )
        .is_err()
    );
    assert!(
        Package::from_bytes_with_options(
            &source,
            litchi_numbers::OpenOptions::new().semantic_limits(
                litchi_numbers::SemanticLimits::builder()
                    .max_objects(1)
                    .and_then(|b| b.max_sheets(1))
                    .and_then(|b| b.max_tables(1))
                    .and_then(|b| b.max_references(1))
                    .and_then(|b| b.build())?,
            ),
        )
        .is_err()
    );
    Ok(())
}

/// Callgrind probe: set each of the five controls on empty cells and
/// clear the first, serializing each output. Measured before and after
/// the shared `litchi-iwa-table` engine move with
/// `--toggle-collect=*table_cell_control::control_probe_routes*`.
#[inline(never)]
fn control_probe_routes(source: &[u8]) -> TestResult<usize> {
    let package = Package::from_bytes(source)?;
    let positions = [
        At::new(0, 0),
        At::new(0, 1),
        At::new(0, 2),
        At::new(1, 1),
        At::new(1, 2),
    ];
    let mut total = 0;
    for (position, value) in positions.into_iter().zip(controls()?) {
        let commit = package
            .edit_table_cell_control_format(0usize, 0usize, position)?
            .set(value)
            .commit()?;
        total += commit.package().exact_bytes().len();
        let cleared = commit
            .package()
            .edit_table_cell_control_format(0usize, 0usize, position)?
            .clear()
            .commit()?;
        total += cleared.package().exact_bytes().len();
    }
    Ok(total)
}

#[test]
#[ignore = "callgrind probe; run explicitly"]
fn control_cost_probe() -> TestResult {
    let source = fixture(FixtureMode::Empty)?;
    assert!(control_probe_routes(&source)? > 0);
    Ok(())
}
