// Strict source-backed integration coverage for Pages body-table hidden axes.
//
// The package fixture below is intentionally assembled as a native IWA graph:
// a body table attachment owns a table-info record, the table-info record
// points at a model and a column/row UID map, and the model owns hidden-state
// extents through formula-owner records.  The semantic value is therefore
// read through the same ownership proof used by a real package.  Several
// fields are appended with literal wire helpers after protobuf construction;
// this keeps unknown-field and malformed-wire checks independent of the
// focused hidden-axis writer.

use std::error::Error as StdError;
use std::sync::Arc;
use std::thread;

use litchi_iwa_archive::Limits;
use litchi_iwa_archive::package::{Catalog, EntryEdit};
use litchi_iwa_common::{
    decode_varint_from_bytes,
    wire::{RawWireField, RawWireFields, WireView},
};
use litchi_iwa_core::{Archive, ArchiveObject, FieldInfo, RawMessage, SnappyStream};
use litchi_iwa_protos::Message as _;
use litchi_iwa_protos::{tp, tsa, tsce, tsd, tsp, tst, tswp};
use litchi_pages::table::hidden_axes::{AxisIndex, HiddenAxes};
use litchi_pages::{
    BodyTableSelector, Package, table::hidden_axes::transaction::Error,
    table::hidden_axes::transaction::LimitKind as BodyTableHiddenAxesLimitKind,
};

const DOCUMENT_MEMBER: &str = "Index/Document.iwa";
const CALCULATION_ENGINE_MEMBER: &str = "Index/CalculationEngine.iwa";
const CALCULATION_ENGINE_OBJECT_BASE: u64 = 900;
const ROOT_IDENTIFIER: u64 = 1;
const BODY_IDENTIFIER: u64 = 42;
const TABLE_COUNT: usize = 2;
const ATTACHMENT_BASE: u64 = 100;
const DRAWABLE_BASE: u64 = 200;
const MODEL_BASE: u64 = 300;
const UID_MAP_BASE: u64 = 400;
const FORMULA_OWNER_BASE: u64 = 500;
const FILTER_SET_BASE: u64 = 600;
const FORMULA_OBJECT_BASE: u64 = 700;
const TABLE_INFO_MESSAGE_TYPE: u32 = 6_000;
const TABLE_MODEL_MESSAGE_TYPE: u32 = 6_001;
// Native Pages table UID maps are carried by the 6267 archive message.  The
// nearby 6005 family is a Numbers table-data list, not this map.
const UID_MAP_MESSAGE_TYPE: u32 = 6_267;
const FORMULA_OWNER_MESSAGE_TYPE: u32 = 4_008;
const HIDDEN_STATE_FORMULA_OWNER_MESSAGE_TYPE: u32 = 6_204;
const FILTER_SET_MESSAGE_TYPE: u32 = 6_220;
const ROOT_MESSAGE_TYPE: u32 = 10_000;
const BODY_MESSAGE_TYPE: u32 = 2_001;
const ATTACHMENT_MESSAGE_TYPE: u32 = 2_003;
const METADATA_MEMBER: &str = "Index/Metadata.iwa";
const METADATA_OBJECT_IDENTIFIER: u64 = 50_000;
const METADATA_MESSAGE_TYPE: u32 = 11_006;
const METADATA_WATERMARK: u64 = METADATA_OBJECT_IDENTIFIER;
const METADATA_ORPHAN_IDENTIFIER: u64 = 90_000;
const METADATA_UUID_LOWER_OFFSET: u64 = 10_000;
const METADATA_UUID_UPPER_OFFSET: u64 = 20_000;
const UNRELATED_MEMBER: &str = "Index/Other.iwa";
const UNRELATED_OBJECT_IDENTIFIER: u64 = 800;
const UNRELATED_MESSAGE_TYPE: u32 = 12_000;
const UNRELATED_SAVE_TOKEN: u64 = 1;
const NATIVE_TABLE_MODEL_IDENTIFIER: u64 = 1_733_258;
const NATIVE_FORMULA_OWNER_IDENTIFIER: u64 = 1_733_486;
const NATIVE_COLUMN_FILTER_IDENTIFIER: u64 = 1_733_511;
const TABLE_ROWS: u32 = 4;
const TABLE_COLUMNS: u32 = 4;
const PREVIEWS: [&str; 3] = ["preview.jpg", "preview-micro.jpg", "preview-web.jpg"];
// These names resemble preview assets but are not canonical lifecycle
// authorities.  A focused hidden-axis rewrite must retain them byte-for-byte.
const NONCANONICAL_PREVIEWS: [&str; 2] = ["Preview/preview.jpg", "preview.jpeg"];

// Unknown fields deliberately sit outside every selected native projection.
const UNKNOWN_MODEL_FIELD: u32 = 99;
const UNKNOWN_MODEL_VALUE: u64 = 0xfeed_beef;
const UNKNOWN_INFO_FIELD: u32 = 98;
const UNKNOWN_INFO_VALUE: u64 = 0xcafe_babe;
const UNKNOWN_OWNER_FIELD: u32 = 97;
const UNKNOWN_OWNER_VALUE: u64 = 0xabad_1dea;
const UNKNOWN_FORMULA_OWNER_FIELD: u32 = 96;
const UNKNOWN_FORMULA_OWNER_VALUE: u64 = 0xfeed_cafe;
const UNKNOWN_FILTER_FIELD: u32 = 95;
const UNKNOWN_FILTER_VALUE: u64 = 0xface_b00c;
const UNKNOWN_EXTENT_FIELD: u32 = 94;
const UNKNOWN_EXTENT_VALUE: u64 = 0xbeef_cafe;
const UNKNOWN_HIDDEN_FORMULA_FIELD: u32 = 93;
const UNKNOWN_HIDDEN_FORMULA_VALUE: u64 = 0xabcd_1234;
const UNKNOWN_FIXED64_FIELD: u32 = 91;
const UNKNOWN_FIXED32_FIELD: u32 = 92;
const UNKNOWN_GROUP_FIELD: u32 = 90;
// Keep this outside the known fields of every nested TST fixture message;
// unlike a generated native round-trip, the source-owned wire helper retains
// its opaque length-delimited payload.
const UNKNOWN_LENGTH_FIELD: u32 = 120;

type TestResult<T = ()> = Result<T, Box<dyn StdError>>;

fn is_package_limit_error(error: &litchi_pages::PackageError) -> bool {
    matches!(
        error,
        litchi_pages::PackageError::Archive(litchi_iwa_archive::Error::Limit { .. })
            | litchi_pages::PackageError::Archive(litchi_iwa_archive::Error::Iwa(
                litchi_iwa_core::Error::Limit { .. },
            ))
            | litchi_pages::PackageError::ObjectLimit { .. }
            | litchi_pages::PackageError::PayloadLimit { .. }
    )
}

trait ExactBytes {
    fn exact_bytes(&self) -> Vec<u8>;
}

impl ExactBytes for Package {
    fn exact_bytes(&self) -> Vec<u8> {
        let mut bytes = Vec::new();
        self.write_to(&mut bytes)
            .expect("an in-memory Vec accepts package bytes");
        bytes
    }
}

#[derive(Clone, Copy, Debug, Default)]
struct TableOptions {
    /// Include a user-hidden row and column in the active state.
    user_hidden: bool,
    /// Add non-user filtered/pivot markers that must not be discarded.
    filtered_or_pivot: bool,
    /// Mark the table as a pivot topology unsupported by this transaction.
    pivot_table: bool,
    /// Mark the table's drawable as locked.
    locked: bool,
    /// Emit optional count scalars with an explicit zero value.  Presence is
    /// meaningful in the native model and must survive a rewrite.
    explicit_zero_counts: bool,
}

fn reference(identifier: u64) -> tsp::Reference {
    tsp::Reference {
        identifier,
        ..tsp::Reference::default()
    }
}

fn external_reference(identifier: u64) -> tsp::Reference {
    tsp::Reference {
        identifier,
        deprecated_is_external: Some(true),
        ..tsp::Reference::default()
    }
}

fn uuid(lower: u64, upper: u64) -> tsp::Uuid {
    tsp::Uuid { lower, upper }
}

fn table_identifier(base: u64, index: usize) -> u64 {
    base + u64::try_from(index).expect("fixture index fits")
}

fn table_attachment(index: usize) -> u64 {
    table_identifier(ATTACHMENT_BASE, index)
}

fn table_drawable(index: usize) -> u64 {
    table_identifier(DRAWABLE_BASE, index)
}

fn table_model(index: usize) -> u64 {
    table_identifier(MODEL_BASE, index)
}

fn table_uid_map(index: usize) -> u64 {
    table_identifier(UID_MAP_BASE, index)
}

fn table_formula_owner(index: usize) -> u64 {
    table_identifier(FORMULA_OWNER_BASE, index)
}

fn table_filter_set(index: usize, column: bool) -> u64 {
    FILTER_SET_BASE + u64::try_from(index * 2 + usize::from(!column)).expect("fixture index fits")
}

fn table_formula_object(index: usize, column: bool) -> u64 {
    FORMULA_OBJECT_BASE
        + u64::try_from(index * 2 + usize::from(!column)).expect("fixture index fits")
}

fn field_reference(path: Vec<u32>, identifier: u64) -> FieldInfo {
    let mut field = FieldInfo::new(
        litchi_iwa_core::FieldPath::new(path, litchi_iwa_core::Limits::default()).unwrap(),
        litchi_iwa_core::Limits::default(),
    )
    .unwrap();
    field.object_references.push(identifier);
    field
}

// Frame a test field independently: the generic append helper scans existing
// output and rejects groups, while these fixtures intentionally retain them.
fn append_message_field(output: &mut Vec<u8>, number: u32, payload: &[u8]) -> TestResult {
    let mut field = Vec::new();
    litchi_iwa_common::wire::append_length_delimited_field(
        &mut field,
        number,
        payload,
        litchi_iwa_common::WireLimits::DEFAULT,
    )?;
    output.extend_from_slice(&field);
    Ok(())
}

fn raw_wire_fields(source: &[u8]) -> TestResult<Vec<RawWireField<'_>>> {
    let mut scanner = RawWireFields::new(source, litchi_iwa_common::wire::RawWireLimits::default());
    let mut fields = Vec::new();
    while let Some(field) = scanner.next()? {
        fields.push(field);
    }
    Ok(fields)
}

fn insert_raw_after_field(source: &[u8], after_field: u32, unknown: &[u8]) -> TestResult<Vec<u8>> {
    let fields = raw_wire_fields(source)?;
    let mut offset = 0usize;
    for field in fields {
        let end = offset
            .checked_add(field.raw().len())
            .ok_or("wire field offset overflow")?;
        if field.number() == after_field {
            let mut result = Vec::with_capacity(
                source
                    .len()
                    .checked_add(unknown.len())
                    .ok_or("wire insertion length overflow")?,
            );
            result.extend_from_slice(&source[..end]);
            result.extend_from_slice(unknown);
            result.extend_from_slice(&source[end..]);
            return Ok(result);
        }
        offset = end;
    }
    Err(format!("missing field {after_field} for unknown insertion").into())
}

fn insert_unknown_varint_after_field(
    source: &[u8],
    after_field: u32,
    field_number: u32,
    value: u64,
) -> TestResult<Vec<u8>> {
    let mut unknown = Vec::new();
    litchi_iwa_common::wire::append_varint_field(&mut unknown, field_number, value)?;
    insert_raw_after_field(source, after_field, &unknown)
}

fn insert_raw_after_nested_path(
    source: &[u8],
    path: &[u32],
    after_field: u32,
    unknown: &[u8],
) -> TestResult<Vec<u8>> {
    if path.is_empty() {
        return insert_raw_after_field(source, after_field, unknown);
    }
    let fields = raw_wire_fields(source)?;
    let mut offset = 0usize;
    let mut result = Vec::with_capacity(source.len());
    let mut changed = false;
    for field in fields {
        let end = offset
            .checked_add(field.raw().len())
            .ok_or("wire field offset overflow")?;
        if !changed && field.number() == path[0] && field.wire_type() == 2 {
            let nested =
                insert_raw_after_nested_path(field.payload(), &path[1..], after_field, unknown)?;
            append_message_field(&mut result, field.number(), &nested)?;
            changed = true;
        } else {
            result.extend_from_slice(field.raw());
        }
        offset = end;
    }
    if !changed {
        return Err(format!("missing nested field path {path:?}").into());
    }
    Ok(result)
}

fn insert_unknown_after_nested_path(
    source: &[u8],
    path: &[u32],
    after_field: u32,
    field_number: u32,
    value: u64,
) -> TestResult<Vec<u8>> {
    let mut unknown = Vec::new();
    litchi_iwa_common::wire::append_varint_field(&mut unknown, field_number, value)?;
    insert_raw_after_nested_path(source, path, after_field, &unknown)
}

fn unknown_fixed32_wire() -> [u8; 6] {
    // field 92, fixed32 wire type (5), followed by four arbitrary bytes
    [0xe5, 0x05, 0x01, 0x23, 0x45, 0x67]
}

fn unknown_fixed64_wire() -> [u8; 10] {
    // field 91, fixed64 wire type (1), followed by eight arbitrary bytes
    [0xd9, 0x05, 0x89, 0xab, 0xcd, 0xef, 0x01, 0x23, 0x45, 0x67]
}

fn unknown_group_wire() -> [u8; 7] {
    // A balanced unknown group (field 90) with one unknown varint member.
    [0xd3, 0x05, 0xc8, 0x05, 0x01, 0xd4, 0x05]
}

fn unknown_length_delimited_wire() -> TestResult<Vec<u8>> {
    let mut raw = Vec::new();
    append_message_field(&mut raw, UNKNOWN_LENGTH_FIELD, b"opaque-source-owned-bytes")?;
    Ok(raw)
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

fn table_uids(index: usize) -> (Vec<tsp::Uuid>, Vec<tsp::Uuid>) {
    let upper = 0x100 + u64::try_from(index).expect("fixture index fits");
    let columns = (0..TABLE_COLUMNS)
        .map(|offset| uuid(0x1000 + u64::from(offset), upper))
        .collect();
    let rows = (0..TABLE_ROWS)
        .map(|offset| uuid(0x2000 + u64::from(offset), upper))
        .collect();
    (rows, columns)
}

fn uid_map_payload(index: usize) -> Vec<u8> {
    let (rows, columns) = table_uids(index);
    tst::ColumnRowUidMapArchive {
        sorted_column_uids: columns,
        column_index_for_uid: (0..TABLE_COLUMNS).collect(),
        column_uid_for_index: (0..TABLE_COLUMNS).collect(),
        sorted_row_uids: rows,
        row_index_for_uid: (0..TABLE_ROWS).collect(),
        row_uid_for_index: (0..TABLE_ROWS).collect(),
    }
    .encode_to_vec()
}

fn extent_state(
    uid: tsp::Uuid,
    user_hidden: Option<bool>,
    filtered: Option<bool>,
    pivot_hidden: Option<bool>,
) -> tst::hidden_state_extent_archive::RowOrColumnState {
    tst::hidden_state_extent_archive::RowOrColumnState {
        row_or_column_uid: uid,
        user_hidden,
        filtered,
        pivot_hidden,
    }
}

fn hidden_owner_payload(
    index: usize,
    options: TableOptions,
) -> (tst::HiddenStatesOwnerArchive, tsp::Uuid) {
    let (rows, columns) = table_uids(index);
    let formula_owner_uid = uuid(
        0x3000 + u64::try_from(index).expect("fixture index fits"),
        0x100 + u64::try_from(index).expect("fixture index fits"),
    );
    let hidden_states_uid = uuid(formula_owner_uid.lower + 4, formula_owner_uid.upper);
    let column_extent_uid = uuid(hidden_states_uid.lower + 7, hidden_states_uid.upper);
    let row_states = if options.user_hidden {
        vec![
            // Native Pages may retain an explicit visible marker.  It is not
            // part of the public semantic value, but an existing-owner edit
            // must preserve it while the axis remains visible.
            extent_state(rows[0], Some(false), None, None),
            extent_state(rows[1], Some(true), None, None),
            // This marker is not user-owned and must survive a rewrite.
            extent_state(
                rows[2],
                None,
                options.filtered_or_pivot.then_some(true),
                None,
            ),
        ]
    } else if options.filtered_or_pivot {
        vec![extent_state(rows[2], None, Some(true), None)]
    } else {
        Vec::new()
    };
    let column_states = if options.user_hidden {
        vec![
            extent_state(columns[0], Some(false), None, None),
            extent_state(columns[2], Some(true), None, None),
            extent_state(
                columns[1],
                None,
                None,
                options.filtered_or_pivot.then_some(true),
            ),
        ]
    } else if options.filtered_or_pivot {
        vec![extent_state(columns[1], None, None, Some(true))]
    } else {
        Vec::new()
    };
    let column_extent = tst::HiddenStateExtentArchive {
        hidden_state_extent_uid: column_extent_uid,
        base_hidden_states: column_states,
        row_or_column_direction:
            tst::hidden_state_extent_archive::RowOrColumnDirection::ColumnDirection as i32,
        filter_set: Some(reference(table_filter_set(index, true))),
        needs_to_update_filter_set_for_import: Some(false),
        ..tst::HiddenStateExtentArchive::default()
    };
    let row_extent = tst::HiddenStateExtentArchive {
        hidden_state_extent_uid: hidden_states_uid,
        base_hidden_states: row_states,
        row_or_column_direction:
            tst::hidden_state_extent_archive::RowOrColumnDirection::RowDirection as i32,
        filter_set: Some(reference(table_filter_set(index, false))),
        needs_to_update_filter_set_for_import: Some(false),
        ..tst::HiddenStateExtentArchive::default()
    };
    let owner = tst::HiddenStatesOwnerArchive {
        owner_uid: hidden_states_uid,
        hidden_states: vec![tst::HiddenStatesArchive {
            hidden_states_uid,
            column_hidden_state_extent: column_extent,
            row_hidden_state_extent: row_extent,
        }],
    };
    (owner, formula_owner_uid)
}

fn model_payload(index: usize, name: &str, options: TableOptions) -> TestResult<Vec<u8>> {
    let model_id = table_model(index);
    let map_id = table_uid_map(index);
    let (owner, _formula_owner_uid) = hidden_owner_payload(index, options);
    let model = tst::TableModelArchive {
        table_id: format!("table-{name}"),
        table_style: reference(model_id + 10_000),
        body_text_style: reference(model_id + 10_001),
        header_row_text_style: reference(model_id + 10_002),
        header_column_text_style: reference(model_id + 10_003),
        footer_row_text_style: reference(model_id + 10_004),
        body_cell_style: reference(model_id + 10_005),
        header_row_style: reference(model_id + 10_006),
        header_column_style: reference(model_id + 10_007),
        footer_row_style: reference(model_id + 10_008),
        base_column_row_uids: Some(reference(map_id)),
        number_of_rows: TABLE_ROWS,
        number_of_columns: TABLE_COLUMNS,
        table_name: name.to_owned(),
        default_row_height: 18.0,
        default_column_width: 64.0,
        hidden_state_formula_owner_for_columns: options
            .user_hidden
            .then(|| reference(table_formula_object(index, true))),
        hidden_state_formula_owner_for_rows: options
            .user_hidden
            .then(|| reference(table_formula_object(index, false))),
        // The owner is appended below as a raw length-delimited field after
        // adding an unknown nested field.  Protobuf's generated encoder would
        // otherwise discard that field before the package can test retention.
        hidden_states_owner: None,
        number_of_hidden_rows: (options.user_hidden || options.filtered_or_pivot)
            .then_some(u32::from(options.user_hidden) + u32::from(options.filtered_or_pivot)),
        number_of_hidden_columns: (options.user_hidden || options.filtered_or_pivot)
            .then_some(u32::from(options.user_hidden) + u32::from(options.filtered_or_pivot)),
        number_of_filtered_rows: if options.filtered_or_pivot {
            Some(1)
        } else {
            options.explicit_zero_counts.then_some(0)
        },
        number_of_user_hidden_rows: if options.user_hidden {
            Some(1)
        } else {
            options.explicit_zero_counts.then_some(0)
        },
        number_of_user_hidden_columns: if options.user_hidden {
            Some(1)
        } else {
            options.explicit_zero_counts.then_some(0)
        },
        pivot_owner: options.pivot_table.then(|| reference(model_id + 50_000)),
        ..tst::TableModelArchive::default()
    };
    let mut payload = model.encode_to_vec();
    if options.user_hidden {
        let mut owner_payload = owner.encode_to_vec();
        owner_payload = insert_unknown_after_nested_path(
            &owner_payload,
            &[2, 2],
            1,
            UNKNOWN_EXTENT_FIELD,
            UNKNOWN_EXTENT_VALUE,
        )?;
        owner_payload = insert_unknown_after_nested_path(
            &owner_payload,
            &[2, 3],
            1,
            UNKNOWN_EXTENT_FIELD,
            UNKNOWN_EXTENT_VALUE,
        )?;
        owner_payload =
            insert_raw_after_nested_path(&owner_payload, &[2, 2], 1, &unknown_fixed32_wire())?;
        owner_payload = insert_raw_after_nested_path(
            &owner_payload,
            &[2, 2],
            1,
            &unknown_length_delimited_wire()?,
        )?;
        owner_payload = insert_raw_after_nested_path(
            &owner_payload,
            &[2, 3],
            1,
            &unknown_length_delimited_wire()?,
        )?;
        owner_payload = insert_unknown_varint_after_field(
            &owner_payload,
            1,
            UNKNOWN_OWNER_FIELD,
            UNKNOWN_OWNER_VALUE,
        )?;
        owner_payload =
            insert_raw_after_field(&owner_payload, 1, &unknown_length_delimited_wire()?)?;
        owner_payload =
            insert_raw_after_nested_path(&owner_payload, &[2, 3], 1, &unknown_group_wire())?;
        owner_payload = insert_raw_after_field(&owner_payload, 1, &unknown_group_wire())?;
        append_message_field(&mut payload, 70, &owner_payload)?;
    }
    // Literal unknown model field: no focused codec can manufacture this
    // field, so source preservation is tested against an independent shape.
    litchi_iwa_common::wire::append_varint_field(
        &mut payload,
        UNKNOWN_MODEL_FIELD,
        UNKNOWN_MODEL_VALUE,
    )
    .expect("unknown model field fits");
    payload.extend_from_slice(&unknown_length_delimited_wire()?);
    Ok(payload)
}

fn table_info_payload(
    index: usize,
    options: TableOptions,
    hidden_uuid: Option<tsp::Uuid>,
) -> Vec<u8> {
    let info = tst::TableInfoArchive {
        super_: tsd::DrawableArchive {
            parent: Some(reference(BODY_IDENTIFIER)),
            locked: options.locked.then_some(true),
            ..tsd::DrawableArchive::default()
        },
        table_model: reference(table_model(index)),
        // The selected/user-hidden table deliberately exercises the model's
        // native field-46 fallback.  The second table retains the table-info
        // field-6 form so both accepted native ownership shapes are covered.
        view_column_row_uids: (index != 0).then(|| reference(table_uid_map(index))),
        hidden_states_uuid: hidden_uuid,
        is_a_pivot_table: options.pivot_table.then_some(true),
        ..tst::TableInfoArchive::default()
    };
    let mut payload = info.encode_to_vec();
    litchi_iwa_common::wire::append_varint_field(
        &mut payload,
        UNKNOWN_INFO_FIELD,
        UNKNOWN_INFO_VALUE,
    )
    .expect("unknown info field fits");
    payload.extend_from_slice(&unknown_length_delimited_wire().expect("unknown info field fits"));
    payload
}

fn formula_owner_payload(index: usize, hidden_uuid: tsp::Uuid) -> TestResult<Vec<u8>> {
    let formula_owner_uid = uuid(hidden_uuid.lower - 4, hidden_uuid.upper);
    let payload = tsce::FormulaOwnerDependenciesArchive {
        formula_owner_uid,
        internal_formula_owner_id: 1,
        formula_owner: Some(reference(table_drawable(index))),
        ..tsce::FormulaOwnerDependenciesArchive::default()
    }
    .encode_to_vec();
    let payload = insert_unknown_varint_after_field(
        &payload,
        1,
        UNKNOWN_FORMULA_OWNER_FIELD,
        UNKNOWN_FORMULA_OWNER_VALUE,
    )?;
    let payload = insert_raw_after_field(&payload, 1, &unknown_fixed64_wire())?;
    insert_raw_after_field(&payload, 1, &unknown_length_delimited_wire()?)
}

fn hidden_formula_owner_payload(extent_uid: tsp::Uuid) -> TestResult<Vec<u8>> {
    let payload = tst::HiddenStateFormulaOwnerArchive {
        owner_id: Some(tsp::CfuuidArchive {
            uuid_bytes: None,
            uuid_w0: Some(extent_uid.lower as u32),
            uuid_w1: Some((extent_uid.lower >> 32) as u32),
            uuid_w2: Some(extent_uid.upper as u32),
            uuid_w3: Some((extent_uid.upper >> 32) as u32),
        }),
        needs_to_update_filter_set_for_import: Some(false),
        ..tst::HiddenStateFormulaOwnerArchive::default()
    }
    .encode_to_vec();
    let payload = insert_unknown_varint_after_field(
        &payload,
        1,
        UNKNOWN_HIDDEN_FORMULA_FIELD,
        UNKNOWN_HIDDEN_FORMULA_VALUE,
    )?;
    let payload = insert_raw_after_field(&payload, 1, &unknown_length_delimited_wire()?)?;
    // Keep the group last for the same reason as the owner fixture above.
    insert_raw_after_field(&payload, 1, &unknown_group_wire())
}

fn filter_set_payload() -> TestResult<Vec<u8>> {
    let payload = tst::FilterSetArchive {
        r#type: Some(tst::filter_set_archive::FilterSetType::FilterSetArchiveTypeAll as i32),
        is_enabled: Some(false),
        needs_formula_rewrite_for_import: Some(false),
        filter_offsets: vec![0],
        ..tst::FilterSetArchive::default()
    }
    .encode_to_vec();
    let payload =
        insert_unknown_varint_after_field(&payload, 1, UNKNOWN_FILTER_FIELD, UNKNOWN_FILTER_VALUE)?;
    let payload = insert_raw_after_field(&payload, 1, &unknown_fixed32_wire())?;
    insert_raw_after_field(&payload, 1, &unknown_length_delimited_wire()?)
}

fn hidden_state_uuid(index: usize) -> tsp::Uuid {
    uuid(
        0x3000 + u64::try_from(index).expect("fixture index fits") + 4,
        0x100 + u64::try_from(index).expect("fixture index fits"),
    )
}

fn source_formula_owner_uuid(index: usize) -> tsp::Uuid {
    let hidden = hidden_state_uuid(index);
    uuid(hidden.lower - 4, hidden.upper)
}

fn source_formula_owner_cfuuid(index: usize) -> tsp::CfuuidArchive {
    let owner = source_formula_owner_uuid(index);
    tsp::CfuuidArchive {
        uuid_bytes: None,
        uuid_w0: Some(owner.lower as u32),
        uuid_w1: Some((owner.lower >> 32) as u32),
        uuid_w2: Some(owner.upper as u32),
        uuid_w3: Some((owner.upper >> 32) as u32),
    }
}

fn synthetic_package(
    options: [TableOptions; TABLE_COUNT],
    names: [&str; TABLE_COUNT],
) -> TestResult<Vec<u8>> {
    let root = tp::DocumentArchive {
        super_: tsa::DocumentArchive::default(),
        body_storage: Some(reference(BODY_IDENTIFIER)),
        ..tp::DocumentArchive::default()
    };
    let body = tswp::StorageArchive {
        kind: Some(tswp::storage_archive::KindType::Body as i32),
        text: vec!["\u{fffc}\u{fffc}".to_owned()],
        table_attachment: Some(tswp::ObjectAttributeTable {
            entries: (0..TABLE_COUNT)
                .map(|index| tswp::object_attribute_table::ObjectAttribute {
                    character_index: u32::try_from(index).expect("fixture index fits"),
                    object: Some(reference(table_attachment(index))),
                })
                .collect(),
        }),
        ..tswp::StorageArchive::default()
    };
    let mut root_object = object(
        ROOT_IDENTIFIER,
        ROOT_MESSAGE_TYPE,
        root.encode_to_vec(),
        &[BODY_IDENTIFIER],
    )?;
    root_object.archive_info.message_infos[0]
        .field_infos
        .push(field_reference(vec![4], BODY_IDENTIFIER));
    let attachment_ids = (0..TABLE_COUNT).map(table_attachment).collect::<Vec<_>>();
    let mut body_object = object(
        BODY_IDENTIFIER,
        BODY_MESSAGE_TYPE,
        body.encode_to_vec(),
        &attachment_ids,
    )?;
    body_object.archive_info.message_infos[0].field_infos = (0..TABLE_COUNT)
        .map(|index| field_reference(vec![9], table_attachment(index)))
        .collect();

    let mut objects = vec![root_object, body_object];
    for index in 0..TABLE_COUNT {
        let model_id = table_model(index);
        let info_id = table_drawable(index);
        let map_id = table_uid_map(index);
        let owner_uuid = hidden_state_uuid(index);
        let attachment_payload = tswp::DrawableAttachmentArchive {
            drawable: Some(reference(info_id)),
            ..tswp::DrawableAttachmentArchive::default()
        }
        .encode_to_vec();
        let mut attachment_object = object(
            table_attachment(index),
            ATTACHMENT_MESSAGE_TYPE,
            attachment_payload,
            &[info_id],
        )?;
        attachment_object.archive_info.message_infos[0]
            .field_infos
            .push(field_reference(vec![1], info_id));

        let info_references = if index == 0 {
            vec![BODY_IDENTIFIER, model_id]
        } else {
            vec![BODY_IDENTIFIER, model_id, map_id]
        };
        let mut info_object = object(
            info_id,
            TABLE_INFO_MESSAGE_TYPE,
            table_info_payload(
                index,
                options[index],
                options[index].user_hidden.then_some(owner_uuid),
            ),
            &info_references,
        )?;
        info_object.archive_info.message_infos[0]
            .field_infos
            .extend([
                field_reference(vec![1, 2], BODY_IDENTIFIER),
                field_reference(vec![2], model_id),
            ]);
        if index != 0 {
            info_object.archive_info.message_infos[0]
                .field_infos
                .push(field_reference(vec![6], map_id));
        }

        let mut model_references = vec![map_id];
        if options[index].user_hidden {
            model_references.extend([
                table_formula_object(index, true),
                table_formula_object(index, false),
                table_filter_set(index, true),
                table_filter_set(index, false),
            ]);
        }
        let mut model_object = object(
            model_id,
            TABLE_MODEL_MESSAGE_TYPE,
            model_payload(index, names[index], options[index])?,
            &model_references,
        )?;
        model_object.archive_info.message_infos[0]
            .field_infos
            .push(field_reference(vec![46], map_id));
        if options[index].user_hidden {
            model_object.archive_info.message_infos[0]
                .field_infos
                .extend([
                    field_reference(vec![34], table_formula_object(index, true)),
                    field_reference(vec![35], table_formula_object(index, false)),
                ]);
        }

        let uid_map_object = object(map_id, UID_MAP_MESSAGE_TYPE, uid_map_payload(index), &[])?;
        objects.extend([attachment_object, info_object, model_object, uid_map_object]);

        // Every native table has the formula-owner dependency record.  The
        // hidden-state owner itself is optional, but the dependency UUID is
        // still the stable identity used by the absence/read path.
        let formula_owner_object = object(
            table_formula_owner(index),
            FORMULA_OWNER_MESSAGE_TYPE,
            formula_owner_payload(index, owner_uuid)?,
            &[info_id],
        )?;
        if options[index].user_hidden {
            let (rows, columns) = table_uids(index);
            let column_extent_uid = uuid(owner_uuid.lower + 7, owner_uuid.upper);
            let formula_columns = object(
                table_formula_object(index, true),
                HIDDEN_STATE_FORMULA_OWNER_MESSAGE_TYPE,
                hidden_formula_owner_payload(column_extent_uid)?,
                &[],
            )?;
            let formula_rows = object(
                table_formula_object(index, false),
                HIDDEN_STATE_FORMULA_OWNER_MESSAGE_TYPE,
                hidden_formula_owner_payload(owner_uuid)?,
                &[],
            )?;
            let filter_columns = object(
                table_filter_set(index, true),
                FILTER_SET_MESSAGE_TYPE,
                filter_set_payload()?,
                &[],
            )?;
            let filter_rows = object(
                table_filter_set(index, false),
                FILTER_SET_MESSAGE_TYPE,
                filter_set_payload()?,
                &[],
            )?;
            // Keep the row/column UUIDs live in the archive metadata too; the
            // semantic resolver must not infer a positional map from payload
            // ordering alone.
            let _ = (rows, columns);
            objects.extend([
                formula_owner_object,
                formula_columns,
                formula_rows,
                filter_columns,
                filter_rows,
            ]);
        } else {
            objects.push(formula_owner_object);
        }
    }

    let archive = Archive { objects };
    let component =
        SnappyStream::compress(&archive.to_bytes(Default::default())?, Default::default())?;
    let mut members: Vec<(&str, &[u8])> = vec![
        ("Data/sentinel.bin", b"untouched-sentinel"),
        (DOCUMENT_MEMBER, component.as_slice()),
    ];
    members.extend(
        PREVIEWS
            .into_iter()
            .map(|name| (name, b"preview".as_slice())),
    );
    members.extend(
        NONCANONICAL_PREVIEWS
            .into_iter()
            .map(|name| (name, b"noncanonical-preview".as_slice())),
    );
    Ok(litchi_iwa_archive::package::to_bytes(
        members,
        Limits::default(),
    )?)
}

fn normal_package() -> TestResult<Vec<u8>> {
    let source = synthetic_package(
        [
            TableOptions {
                user_hidden: true,
                ..TableOptions::default()
            },
            TableOptions::default(),
        ],
        ["Revenue", "Costs"],
    )?;
    Ok(source)
}

fn metadata_uuid(identifier: u64) -> tsp::Uuid {
    uuid(
        identifier.saturating_add(METADATA_UUID_LOWER_OFFSET),
        identifier.saturating_add(METADATA_UUID_UPPER_OFFSET),
    )
}

fn metadata_uuid_entry(identifier: u64) -> tsp::ObjectUuidMapEntry {
    tsp::ObjectUuidMapEntry {
        identifier,
        uuid: metadata_uuid(identifier),
    }
}

/// Add strict current PackageMetadata components to an ownerless document.
/// The ordinary fixture stays metadata-free so the compatibility creation
/// shape remains covered separately; these tests opt into a registry-bearing
/// shape with one unrelated physical component as well.
fn metadata_package(source: &[u8]) -> TestResult<Vec<u8>> {
    let source_catalog = Catalog::from_bytes(source, Default::default())?;
    let document = source_catalog
        .iter()
        .find(|entry| entry.name() == DOCUMENT_MEMBER)
        .ok_or("missing document member")?;
    let archive = Archive::parse(
        SnappyStream::decompress(document.data(), Default::default())?.as_bytes(),
        Default::default(),
    )?;
    let mut identifiers = archive
        .objects
        .iter()
        .map(|object| {
            object
                .archive_info
                .identifier
                .ok_or("document object has no identifier")
        })
        .collect::<Result<Vec<_>, _>>()?;
    identifiers.sort_unstable();
    identifiers.dedup();
    let metadata = tsp::PackageMetadata {
        last_object_identifier: METADATA_WATERMARK,
        save_token: Some(1),
        components: vec![
            tsp::ComponentInfo {
                identifier: 1,
                preferred_locator: "Document".to_owned(),
                // The native metadata uses the preferred locator for this
                // current component and leaves the explicit locator absent.
                locator: None,
                save_token: Some(1),
                object_uuid_map_entries: identifiers.into_iter().map(metadata_uuid_entry).collect(),
                ..tsp::ComponentInfo::default()
            },
            tsp::ComponentInfo {
                identifier: 2,
                preferred_locator: "Other".to_owned(),
                locator: None,
                save_token: Some(UNRELATED_SAVE_TOKEN),
                object_uuid_map_entries: vec![metadata_uuid_entry(UNRELATED_OBJECT_IDENTIFIER)],
                ..tsp::ComponentInfo::default()
            },
        ],
        ..tsp::PackageMetadata::default()
    }
    .encode_to_vec();
    let metadata_component = SnappyStream::compress(
        &Archive {
            objects: vec![object(
                METADATA_OBJECT_IDENTIFIER,
                METADATA_MESSAGE_TYPE,
                metadata,
                &[],
            )?],
        }
        .to_bytes(Default::default())?,
        Default::default(),
    )?;
    let mut members = source_catalog
        .iter()
        .filter(|entry| entry.name() != METADATA_MEMBER)
        .map(|entry| (entry.name().to_owned(), entry.data().to_vec()))
        .collect::<Vec<_>>();
    let unrelated_component = SnappyStream::compress(
        &Archive {
            objects: vec![object(
                UNRELATED_OBJECT_IDENTIFIER,
                UNRELATED_MESSAGE_TYPE,
                b"unrelated-component-preservation-witness".to_vec(),
                &[],
            )?],
        }
        .to_bytes(Default::default())?,
        Default::default(),
    )?;
    members.push((UNRELATED_MEMBER.to_owned(), unrelated_component));
    members.push((METADATA_MEMBER.to_owned(), metadata_component));
    let references = members
        .iter()
        .map(|(name, data)| (name.as_str(), data.as_slice()))
        .collect::<Vec<_>>();
    Ok(litchi_iwa_archive::package::to_bytes(
        references,
        Limits::default(),
    )?)
}

fn ownerless_metadata_package() -> TestResult<Vec<u8>> {
    metadata_package(&synthetic_package(
        [TableOptions::default(), TableOptions::default()],
        ["Revenue", "Costs"],
    )?)
}

fn native_visible_package() -> TestResult<Vec<u8>> {
    Ok(std::fs::read(
        std::path::PathBuf::from(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/iwork/pages/body-table-visible.pages"),
    )?)
}

fn filtered_package() -> TestResult<Vec<u8>> {
    synthetic_package(
        [
            TableOptions {
                user_hidden: true,
                filtered_or_pivot: true,
                ..TableOptions::default()
            },
            TableOptions::default(),
        ],
        ["Revenue", "Costs"],
    )
}

fn pivot_package() -> TestResult<Vec<u8>> {
    synthetic_package(
        [
            TableOptions {
                user_hidden: true,
                pivot_table: true,
                ..TableOptions::default()
            },
            TableOptions::default(),
        ],
        ["Revenue", "Costs"],
    )
}

fn locked_package() -> TestResult<Vec<u8>> {
    synthetic_package(
        [
            TableOptions {
                user_hidden: true,
                locked: true,
                ..TableOptions::default()
            },
            TableOptions::default(),
        ],
        ["Revenue", "Costs"],
    )
}

fn explicit_zero_count_package() -> TestResult<Vec<u8>> {
    synthetic_package(
        [
            TableOptions {
                user_hidden: true,
                explicit_zero_counts: true,
                ..TableOptions::default()
            },
            TableOptions::default(),
        ],
        ["Revenue", "Costs"],
    )
}

fn document_archive(package: &[u8]) -> TestResult<Archive> {
    let catalog = Catalog::from_bytes(package, Default::default())?;
    let entry = catalog
        .iter()
        .find(|entry| entry.name() == DOCUMENT_MEMBER)
        .ok_or("missing document member")?;
    Ok(Archive::parse(
        SnappyStream::decompress(entry.data(), Default::default())?.as_bytes(),
        Default::default(),
    )?)
}

fn assert_aggregate_rewrite_preserves_unselected_source(
    source: &[u8],
    target: &[u8],
    index: usize,
) -> TestResult {
    let source_archive = document_archive(source)?;
    let target_archive = document_archive(target)?;
    for source_object in source_archive.objects {
        let identifier = source_object
            .archive_info
            .identifier
            .ok_or("source object is missing its identifier")?;
        if [
            table_model(index),
            table_drawable(index),
            table_formula_owner(index),
        ]
        .contains(&identifier)
        {
            continue;
        }
        let target_object = target_archive
            .object(identifier)
            .ok_or_else(|| format!("unselected object {identifier} disappeared"))?;
        assert!(
            source_object.same_content_ignoring_offsets(target_object),
            "unselected object {identifier} changed during aggregate rewrite"
        );
    }
    assert_eq!(
        member_bytes(source, CALCULATION_ENGINE_MEMBER)?,
        member_bytes(target, CALCULATION_ENGINE_MEMBER)?,
        "the physically separate formula-owner component was rewritten"
    );
    for (before, after, fields) in [
        (
            model_payload_from_package(source, index)?,
            model_payload_from_package(target, index)?,
            [UNKNOWN_MODEL_FIELD, UNKNOWN_LENGTH_FIELD],
        ),
        (
            info_payload(source, index)?,
            info_payload(target, index)?,
            [UNKNOWN_INFO_FIELD, UNKNOWN_LENGTH_FIELD],
        ),
    ] {
        assert_eq!(
            raw_fields_at_path(&before, &[], &fields)?,
            raw_fields_at_path(&after, &[], &fields)?,
            "selected source-owned unknown fields changed"
        );
    }
    Ok(())
}

fn member_bytes(package: &[u8], name: &str) -> TestResult<Vec<u8>> {
    let catalog = Catalog::from_bytes(package, Default::default())?;
    Ok(catalog
        .iter()
        .find(|entry| entry.name() == name)
        .ok_or_else(|| format!("missing package member {name}"))?
        .data()
        .to_vec())
}

fn metadata_payload_from_package(package: &[u8]) -> TestResult<Vec<u8>> {
    let catalog = Catalog::from_bytes(package, Default::default())?;
    let entry = catalog
        .iter()
        .find(|entry| entry.name() == METADATA_MEMBER)
        .ok_or("missing metadata member")?;
    let archive = Archive::parse(
        SnappyStream::decompress(entry.data(), Default::default())?.as_bytes(),
        Default::default(),
    )?;
    archive
        .object(METADATA_OBJECT_IDENTIFIER)
        .ok_or("missing metadata object")?
        .messages
        .iter()
        .find(|message| message.type_ == METADATA_MESSAGE_TYPE)
        .map(|message| message.data.clone())
        .ok_or_else(|| "missing metadata message".into())
}

fn metadata_from_package(package: &[u8]) -> TestResult<tsp::PackageMetadata> {
    Ok(tsp::PackageMetadata::decode_from_slice(
        metadata_payload_from_package(package)?.as_slice(),
    )?)
}

fn rewrite_metadata(
    package: &[u8],
    mutate: impl FnOnce(&mut tsp::PackageMetadata) -> TestResult<()>,
) -> TestResult<Vec<u8>> {
    let catalog = Catalog::from_bytes(package, Default::default())?;
    let entry = catalog
        .iter()
        .find(|entry| entry.name() == METADATA_MEMBER)
        .ok_or("missing metadata member")?;
    let mut archive = Archive::parse(
        SnappyStream::decompress(entry.data(), Default::default())?.as_bytes(),
        Default::default(),
    )?;
    let metadata_object = archive
        .object_mut(METADATA_OBJECT_IDENTIFIER)
        .ok_or("missing metadata object")?;
    let message_index = metadata_object
        .messages
        .iter()
        .position(|message| message.type_ == METADATA_MESSAGE_TYPE)
        .ok_or("missing metadata message")?;
    let mut metadata = tsp::PackageMetadata::decode_from_slice(
        metadata_object.messages[message_index].data.as_slice(),
    )?;
    mutate(&mut metadata)?;
    metadata_object.replace_message_preserving_header(
        message_index,
        RawMessage {
            type_: METADATA_MESSAGE_TYPE,
            data: metadata.encode_to_vec(),
        },
        Default::default(),
    )?;
    let component =
        SnappyStream::compress(&archive.to_bytes(Default::default())?, Default::default())?;
    Ok(catalog.reassemble_to_bytes(
        &[EntryEdit::new(METADATA_MEMBER, component.as_slice())],
        Limits::default(),
    )?)
}

fn metadata_component_mut(
    metadata: &mut tsp::PackageMetadata,
) -> TestResult<&mut tsp::ComponentInfo> {
    metadata
        .components
        .iter_mut()
        .find(|component| {
            component.identifier == 1
                && component
                    .locator
                    .as_deref()
                    .unwrap_or(component.preferred_locator.as_str())
                    == "Document"
        })
        .ok_or_else(|| "missing Document metadata component".into())
}

fn metadata_dangling_registry(package: &[u8]) -> TestResult<Vec<u8>> {
    rewrite_metadata(package, |metadata| {
        metadata_component_mut(metadata)?
            .object_uuid_map_entries
            .push(metadata_uuid_entry(METADATA_ORPHAN_IDENTIFIER));
        Ok(())
    })
}

fn metadata_duplicate_registry_identifier(package: &[u8]) -> TestResult<Vec<u8>> {
    rewrite_metadata(package, |metadata| {
        let component = metadata_component_mut(metadata)?;
        let mut duplicate = component
            .object_uuid_map_entries
            .first()
            .cloned()
            .ok_or("metadata registry is empty")?;
        duplicate.uuid = uuid(0xdead_beef, 0xcafe_babe);
        component.object_uuid_map_entries.push(duplicate);
        Ok(())
    })
}

fn metadata_duplicate_uuid(package: &[u8]) -> TestResult<Vec<u8>> {
    rewrite_metadata(package, |metadata| {
        let component = metadata_component_mut(metadata)?;
        let first_uuid = component
            .object_uuid_map_entries
            .first()
            .map(|entry| entry.uuid)
            .ok_or("metadata registry is empty")?;
        let second = component
            .object_uuid_map_entries
            .get_mut(1)
            .ok_or("metadata registry has fewer than two entries")?;
        // Keep identifiers, membership, and cardinality intact.  Only the
        // second binding's UUID is made equal to the first binding's UUID so
        // this case isolates duplicate UUID identity from dangling IDs.
        second.uuid = first_uuid;
        Ok(())
    })
}

fn metadata_missing_registry_binding(package: &[u8], identifier: u64) -> TestResult<Vec<u8>> {
    rewrite_metadata(package, |metadata| {
        metadata_component_mut(metadata)?
            .object_uuid_map_entries
            .retain(|entry| entry.identifier != identifier);
        Ok(())
    })
}

fn metadata_watermark_near_max(package: &[u8]) -> TestResult<Vec<u8>> {
    rewrite_metadata(package, |metadata| {
        metadata.last_object_identifier = u64::MAX - 2;
        Ok(())
    })
}

fn metadata_physical_id_collision(package: &[u8]) -> TestResult<Vec<u8>> {
    rewrite_document_archive(package, |archive| {
        archive.insert_object(
            object(
                METADATA_OBJECT_IDENTIFIER,
                FILTER_SET_MESSAGE_TYPE,
                filter_set_payload()?,
                &[],
            )?,
            Default::default(),
        )?;
        Ok(())
    })
}

fn metadata_misrouted_member(package: &[u8]) -> TestResult<Vec<u8>> {
    let catalog = Catalog::from_bytes(package, Default::default())?;
    let metadata = catalog
        .iter()
        .find(|entry| entry.name() == METADATA_MEMBER)
        .ok_or("missing metadata member")?
        .data()
        .to_vec();
    let members = catalog
        .iter()
        .filter(|entry| entry.name() != METADATA_MEMBER)
        .map(|entry| (entry.name().to_owned(), entry.data().to_vec()))
        .chain(std::iter::once((
            "Index/NotMetadata.iwa".to_owned(),
            metadata,
        )))
        .collect::<Vec<_>>();
    let references = members
        .iter()
        .map(|(name, data)| (name.as_str(), data.as_slice()))
        .collect::<Vec<_>>();
    Ok(litchi_iwa_archive::package::to_bytes(
        references,
        Limits::default(),
    )?)
}

fn append_metadata_unknown(package: &[u8]) -> TestResult<Vec<u8>> {
    let catalog = Catalog::from_bytes(package, Default::default())?;
    let entry = catalog
        .iter()
        .find(|entry| entry.name() == METADATA_MEMBER)
        .ok_or("missing metadata member")?;
    let mut archive = Archive::parse(
        SnappyStream::decompress(entry.data(), Default::default())?.as_bytes(),
        Default::default(),
    )?;
    let metadata_object = archive
        .object_mut(METADATA_OBJECT_IDENTIFIER)
        .ok_or("missing metadata object")?;
    let message_index = metadata_object
        .messages
        .iter()
        .position(|message| message.type_ == METADATA_MESSAGE_TYPE)
        .ok_or("missing metadata message")?;
    let mut payload = metadata_object.messages[message_index].data.clone();
    litchi_iwa_common::wire::append_varint_field(&mut payload, 90, 0xdecafbad)?;
    metadata_object.replace_message_preserving_header(
        message_index,
        RawMessage {
            type_: METADATA_MESSAGE_TYPE,
            data: payload,
        },
        Default::default(),
    )?;
    let compressed =
        SnappyStream::compress(&archive.to_bytes(Default::default())?, Default::default())?;
    Ok(catalog.reassemble_to_bytes(
        &[EntryEdit::new(METADATA_MEMBER, compressed.as_slice())],
        Limits::default(),
    )?)
}

fn rewrite_document_archive(
    package: &[u8],
    mutate: impl FnOnce(&mut Archive) -> TestResult<()>,
) -> TestResult<Vec<u8>> {
    let catalog = Catalog::from_bytes(package, Default::default())?;
    let entry = catalog
        .iter()
        .find(|entry| entry.name() == DOCUMENT_MEMBER)
        .ok_or("missing document member")?;
    let mut archive = Archive::parse(
        SnappyStream::decompress(entry.data(), Default::default())?.as_bytes(),
        Default::default(),
    )?;
    mutate(&mut archive)?;
    let component =
        SnappyStream::compress(&archive.to_bytes(Default::default())?, Default::default())?;
    Ok(catalog.reassemble_to_bytes(
        &[EntryEdit::new(DOCUMENT_MEMBER, &component)],
        Limits::default(),
    )?)
}

fn object_header_bytes(package: &[u8], identifier: u64) -> TestResult<Vec<u8>> {
    let catalog = Catalog::from_bytes(package, Default::default())?;
    let entry = catalog
        .iter()
        .find(|entry| entry.name() == DOCUMENT_MEMBER)
        .ok_or("missing document member")?;
    let decompressed = SnappyStream::decompress(entry.data(), Default::default())?.into_bytes();
    let archive = Archive::parse(&decompressed, Default::default())?;
    let object = archive
        .object(identifier)
        .ok_or_else(|| format!("missing object {identifier}"))?;
    let object_start = usize::try_from(object.header_offset)?;
    let (header_length, prefix_length) = decode_varint_from_bytes(&decompressed[object_start..])?;
    let header_length = usize::try_from(header_length)?;
    let header_start = object_start
        .checked_add(prefix_length)
        .ok_or("object header offset overflow")?;
    let header_end = header_start
        .checked_add(header_length)
        .ok_or("object header range overflow")?;
    Ok(decompressed
        .get(header_start..header_end)
        .ok_or("object header is truncated")?
        .to_vec())
}

fn rewrite_raw_object_header(
    package: &[u8],
    identifier: u64,
    mutate: impl FnOnce(&[u8]) -> TestResult<Vec<u8>>,
) -> TestResult<Vec<u8>> {
    let catalog = Catalog::from_bytes(package, Default::default())?;
    let entry = catalog
        .iter()
        .find(|entry| entry.name() == DOCUMENT_MEMBER)
        .ok_or("missing document member")?;
    let decompressed = SnappyStream::decompress(entry.data(), Default::default())?.into_bytes();
    let archive = Archive::parse(&decompressed, Default::default())?;
    let object = archive
        .object(identifier)
        .ok_or_else(|| format!("missing object {identifier}"))?;
    let object_start = usize::try_from(object.header_offset)?;
    let (old_header_length, prefix_length) =
        decode_varint_from_bytes(&decompressed[object_start..])?;
    let old_header_length = usize::try_from(old_header_length)?;
    let header_start = object_start
        .checked_add(prefix_length)
        .ok_or("object header offset overflow")?;
    let header_end = header_start
        .checked_add(old_header_length)
        .ok_or("object header range overflow")?;
    let header = decompressed
        .get(header_start..header_end)
        .ok_or("object header is truncated")?
        .to_vec();
    let header = mutate(&header)?;

    let mut rewritten = Vec::with_capacity(
        decompressed
            .len()
            .checked_add(header.len().saturating_sub(old_header_length))
            .ok_or("component length overflow")?,
    );
    rewritten.extend_from_slice(&decompressed[..object_start]);
    litchi_iwa_common::varint::encode_varint_into(&mut rewritten, u64::try_from(header.len())?);
    rewritten.extend_from_slice(&header);
    rewritten.extend_from_slice(
        decompressed
            .get(header_end..)
            .ok_or("object payload is truncated")?,
    );
    let component = SnappyStream::compress(&rewritten, Default::default())?;
    Ok(catalog.reassemble_to_bytes(
        &[EntryEdit::new(DOCUMENT_MEMBER, &component)],
        Limits::default(),
    )?)
}

fn with_noncanonical_model_header(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_raw_object_header(package, table_model(index), |source| {
        let mut header = source.to_vec();
        litchi_iwa_common::wire::append_varint_field(
            &mut header,
            UNKNOWN_LENGTH_FIELD,
            0xdecafbad,
        )?;
        Ok(header)
    })
}

fn mismatched_uid_map_message_info_type(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_raw_object_header(package, table_uid_map(index), |source| {
        let mut replacement = Vec::new();
        litchi_iwa_common::wire::append_varint_field(
            &mut replacement,
            1,
            u64::from(UID_MAP_MESSAGE_TYPE + 1),
        )?;
        replace_first_raw_field_at_nested_path(source, &[2], 1, &replacement)
    })
}

fn rewrite_model_raw(package: &[u8], index: usize, raw: &[u8]) -> TestResult<Vec<u8>> {
    rewrite_document_archive(package, |archive| {
        let model = archive
            .object_mut(table_model(index))
            .ok_or("missing table model")?;
        let message = model
            .messages
            .iter_mut()
            .find(|message| message.type_ == TABLE_MODEL_MESSAGE_TYPE)
            .ok_or("missing table-model message")?;
        message.data.extend_from_slice(raw);
        Ok(())
    })
}

fn rewrite_model_payload(package: &[u8], index: usize, payload: Vec<u8>) -> TestResult<Vec<u8>> {
    rewrite_document_archive(package, |archive| {
        let model = archive
            .object_mut(table_model(index))
            .ok_or("missing table model")?;
        let message = model
            .messages
            .iter_mut()
            .find(|message| message.type_ == TABLE_MODEL_MESSAGE_TYPE)
            .ok_or("missing table-model message")?;
        message.data = payload;
        Ok(())
    })
}

fn rewrite_native_model_payload(package: &[u8], payload: Vec<u8>) -> TestResult<Vec<u8>> {
    rewrite_native_archive(package, |archive| {
        let model = archive
            .object_mut(NATIVE_TABLE_MODEL_IDENTIFIER)
            .ok_or("missing native table model")?;
        let message = model
            .messages
            .iter_mut()
            .find(|message| message.type_ == TABLE_MODEL_MESSAGE_TYPE)
            .ok_or("missing native table-model message")?;
        message.data = payload;
        Ok(())
    })
}

fn rewrite_native_archive(
    package: &[u8],
    mutate: impl FnOnce(&mut Archive) -> TestResult<()>,
) -> TestResult<Vec<u8>> {
    let catalog = Catalog::from_bytes(package, Default::default())?;
    let entry_name = catalog
        .iter()
        .find(|entry| {
            SnappyStream::decompress(entry.data(), Default::default())
                .ok()
                .and_then(|bytes| Archive::parse(bytes.as_bytes(), Default::default()).ok())
                .is_some_and(|archive| archive.object(NATIVE_TABLE_MODEL_IDENTIFIER).is_some())
        })
        .map(|entry| entry.name().to_owned())
        .ok_or("missing native table-model archive")?;
    let entry = catalog
        .iter()
        .find(|entry| entry.name() == entry_name)
        .ok_or("missing native table-model archive")?;
    let decompressed = SnappyStream::decompress(entry.data(), Default::default())?.into_bytes();
    let mut archive = Archive::parse(&decompressed, Default::default())?;
    mutate(&mut archive)?;
    let component =
        SnappyStream::compress(&archive.to_bytes(Default::default())?, Default::default())?;
    Ok(catalog.reassemble_to_bytes(
        &[EntryEdit::new(&entry_name, &component)],
        Limits::default(),
    )?)
}

/// Reproduce the source-built Pages placement where the kind-1 formula owner
/// lives in CalculationEngine while the selected table-info/model pair stays
/// in Document.  This is deliberately a physical move, not a metadata-only
/// alias, so the focused owner must prove the package-wide dependency route.
fn move_formula_owner_to_calculation_engine(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    let catalog = Catalog::from_bytes(package, Default::default())?;
    if catalog
        .iter()
        .any(|entry| entry.name() == CALCULATION_ENGINE_MEMBER)
    {
        return Err("calculation-engine fixture member already exists".into());
    }
    let document_entry = catalog
        .iter()
        .find(|entry| entry.name() == DOCUMENT_MEMBER)
        .ok_or("missing document member")?;
    let mut document = Archive::parse(
        SnappyStream::decompress(document_entry.data(), Default::default())?.as_bytes(),
        Default::default(),
    )?;
    let owner_identifier = table_formula_owner(index);
    let owner_position = document
        .objects
        .iter()
        .position(|object| object.archive_info.identifier == Some(owner_identifier))
        .ok_or("missing formula-owner object")?;
    let owner = document.objects.remove(owner_position);
    let owner_payload = owner
        .messages
        .iter()
        .find(|message| message.type_ == FORMULA_OWNER_MESSAGE_TYPE)
        .ok_or("missing formula-owner message")?
        .data
        .as_slice();
    let owner_payload = tsce::FormulaOwnerDependenciesArchive::decode_from_slice(owner_payload)?;
    let owner_id = tsp::CfuuidArchive {
        uuid_bytes: None,
        uuid_w0: Some(owner_payload.formula_owner_uid.lower as u32),
        uuid_w1: Some((owner_payload.formula_owner_uid.lower >> 32) as u32),
        uuid_w2: Some(owner_payload.formula_owner_uid.upper as u32),
        uuid_w3: Some((owner_payload.formula_owner_uid.upper >> 32) as u32),
    };
    let engine = object(
        CALCULATION_ENGINE_OBJECT_BASE
            .checked_add(u64::try_from(index).expect("fixture index fits"))
            .ok_or("calculation-engine object identifier overflow")?,
        4_000,
        tsce::CalculationEngineArchive {
            dependency_tracker: tsce::DependencyTrackerArchive {
                owner_id_map: Some(tsce::OwnerIdMapArchive {
                    map_entry: vec![tsce::owner_id_map_archive::OwnerIdMapArchiveEntry {
                        internal_owner_id: owner_payload.internal_formula_owner_id,
                        owner_id,
                    }],
                    ..tsce::OwnerIdMapArchive::default()
                }),
                number_of_formulas: Some(0),
                formula_owner_dependencies: vec![reference(owner_identifier)],
                ..tsce::DependencyTrackerArchive::default()
            },
            ..tsce::CalculationEngineArchive::default()
        }
        .encode_to_vec(),
        &[owner_identifier],
    )?;
    let calculation = SnappyStream::compress(
        &Archive {
            objects: vec![engine, owner],
        }
        .to_bytes(Default::default())?,
        Default::default(),
    )?;
    let document =
        SnappyStream::compress(&document.to_bytes(Default::default())?, Default::default())?;

    let mut members = catalog
        .iter()
        .map(|entry| {
            if entry.name() == DOCUMENT_MEMBER {
                (entry.name().to_owned(), document.clone())
            } else {
                (entry.name().to_owned(), entry.data().to_vec())
            }
        })
        .collect::<Vec<_>>();
    members.push((CALCULATION_ENGINE_MEMBER.to_owned(), calculation));
    let references = members
        .iter()
        .map(|(name, data)| (name.as_str(), data.as_slice()))
        .collect::<Vec<_>>();
    Ok(litchi_iwa_archive::package::to_bytes(
        references,
        Limits::default(),
    )?)
}

fn clear_calculation_engine_formula_owner_metadata(
    package: &[u8],
    index: usize,
) -> TestResult<Vec<u8>> {
    let catalog = Catalog::from_bytes(package, Default::default())?;
    let entry = catalog
        .iter()
        .find(|entry| entry.name() == CALCULATION_ENGINE_MEMBER)
        .ok_or("missing calculation-engine member")?;
    let mut archive = Archive::parse(
        SnappyStream::decompress(entry.data(), Default::default())?.as_bytes(),
        Default::default(),
    )?;
    let owner = archive
        .object_mut(table_formula_owner(index))
        .ok_or("missing calculation-engine formula-owner object")?;
    let message_index = owner
        .messages
        .iter()
        .position(|message| message.type_ == FORMULA_OWNER_MESSAGE_TYPE)
        .ok_or("missing calculation-engine formula-owner message")?;
    let metadata = owner
        .archive_info
        .message_infos
        .get_mut(message_index)
        .ok_or("missing calculation-engine formula-owner metadata")?;
    metadata.object_references.clear();
    metadata.data_references.clear();
    metadata.field_infos.clear();
    let component =
        SnappyStream::compress(&archive.to_bytes(Default::default())?, Default::default())?;
    Ok(catalog.reassemble_to_bytes(
        &[EntryEdit::new(CALCULATION_ENGINE_MEMBER, &component)],
        Limits::default(),
    )?)
}

fn rewrite_calculation_engine_archive(
    package: &[u8],
    index: usize,
    mutate: impl FnOnce(&mut ArchiveObject, &mut tsce::CalculationEngineArchive) -> TestResult<()>,
) -> TestResult<Vec<u8>> {
    let catalog = Catalog::from_bytes(package, Default::default())?;
    let entry = catalog
        .iter()
        .find(|entry| entry.name() == CALCULATION_ENGINE_MEMBER)
        .ok_or("missing calculation-engine member")?;
    let mut archive = Archive::parse(
        SnappyStream::decompress(entry.data(), Default::default())?.as_bytes(),
        Default::default(),
    )?;
    let engine = archive
        .object_mut(
            CALCULATION_ENGINE_OBJECT_BASE
                .checked_add(u64::try_from(index).expect("fixture index fits"))
                .ok_or("calculation-engine object identifier overflow")?,
        )
        .ok_or("missing calculation-engine object")?;
    let message_index = engine
        .messages
        .iter()
        .position(|message| message.type_ == 4_000)
        .ok_or("missing calculation-engine message")?;
    let mut decoded = tsce::CalculationEngineArchive::decode_from_slice(
        engine.messages[message_index].data.as_slice(),
    )?;
    mutate(engine, &mut decoded)?;
    engine.messages[message_index].data = decoded.encode_to_vec();
    let component =
        SnappyStream::compress(&archive.to_bytes(Default::default())?, Default::default())?;
    Ok(catalog.reassemble_to_bytes(
        &[EntryEdit::new(CALCULATION_ENGINE_MEMBER, &component)],
        Limits::default(),
    )?)
}

fn forge_calculation_engine_formula_owner_reference(
    package: &[u8],
    index: usize,
) -> TestResult<Vec<u8>> {
    rewrite_calculation_engine_archive(package, index, |_, engine| {
        let foreign_identifier = table_formula_owner(index + 1);
        engine
            .dependency_tracker
            .formula_owner_dependencies
            .first_mut()
            .ok_or("missing calculation-engine formula-owner edge")?
            .identifier = foreign_identifier;
        Ok(())
    })
}

#[allow(
    deprecated,
    reason = "The fixture intentionally exercises the legacy dirty-leaf tracker field."
)]
fn source_built_provenance_variants(
    package: &[u8],
    index: usize,
) -> TestResult<Vec<(&'static str, Vec<u8>)>> {
    let wrong_internal_owner_id =
        rewrite_calculation_engine_archive(package, index, |_, engine| {
            let map = engine
                .dependency_tracker
                .owner_id_map
                .as_mut()
                .ok_or("missing calculation-engine owner map")?;
            map.map_entry
                .first_mut()
                .ok_or("missing calculation-engine owner-map entry")?
                .internal_owner_id = 2;
            Ok(())
        })?;
    let wrong_owner_uid = rewrite_calculation_engine_archive(package, index, |_, engine| {
        let map = engine
            .dependency_tracker
            .owner_id_map
            .as_mut()
            .ok_or("missing calculation-engine owner map")?;
        let entry = map
            .map_entry
            .first_mut()
            .ok_or("missing calculation-engine owner-map entry")?;
        let mut owner = source_formula_owner_cfuuid(index);
        owner.uuid_w0 = Some(
            owner
                .uuid_w0
                .ok_or("missing owner UUID word")?
                .wrapping_add(1),
        );
        entry.owner_id = owner;
        Ok(())
    })?;
    let second_owner_map_entry =
        rewrite_calculation_engine_archive(package, index, |_, engine| {
            let map = engine
                .dependency_tracker
                .owner_id_map
                .as_mut()
                .ok_or("missing calculation-engine owner map")?;
            map.map_entry
                .push(tsce::owner_id_map_archive::OwnerIdMapArchiveEntry {
                    internal_owner_id: 77,
                    owner_id: source_formula_owner_cfuuid(index),
                });
            Ok(())
        })?;
    let unregistered_owner_id = rewrite_calculation_engine_archive(package, index, |_, engine| {
        let map = engine
            .dependency_tracker
            .owner_id_map
            .as_mut()
            .ok_or("missing calculation-engine owner map")?;
        map.unregistered_internal_owner_id.push(77);
        Ok(())
    })?;
    let cfuuid_bytes_form = rewrite_calculation_engine_archive(package, index, |_, engine| {
        let map = engine
            .dependency_tracker
            .owner_id_map
            .as_mut()
            .ok_or("missing calculation-engine owner map")?;
        let entry = map
            .map_entry
            .first_mut()
            .ok_or("missing calculation-engine owner-map entry")?;
        entry.owner_id = tsp::CfuuidArchive {
            uuid_bytes: Some(vec![0; 16]),
            ..tsp::CfuuidArchive::default()
        };
        Ok(())
    })?;
    let nonzero_number_of_formulas =
        rewrite_calculation_engine_archive(package, index, |_, engine| {
            engine.dependency_tracker.number_of_formulas = Some(1);
            Ok(())
        })?;
    let opaque_formula_owner_info =
        rewrite_calculation_engine_archive(package, index, |_, engine| {
            engine
                .dependency_tracker
                .formula_owner_info
                .push(tsce::FormulaOwnerInfoArchive {
                    formula_owner_id: source_formula_owner_cfuuid(index),
                    ..tsce::FormulaOwnerInfoArchive::default()
                });
            Ok(())
        })?;
    let dirty_leaf = rewrite_calculation_engine_archive(package, index, |_, engine| {
        engine
            .dependency_tracker
            .dirty_leaf
            .push(tsce::CellReferenceArchive {
                column: 0,
                row: 0,
                table_id: source_formula_owner_cfuuid(index),
            });
        Ok(())
    })?;
    let duplicate_foreign_formula_owner =
        rewrite_calculation_engine_archive(package, index, |_, engine| {
            engine
                .dependency_tracker
                .formula_owner_dependencies
                .push(reference(table_formula_owner(index + 1)));
            Ok(())
        })?;
    let extra_engine_header_edge =
        rewrite_calculation_engine_archive(package, index, |engine, _| {
            let info = engine
                .archive_info
                .message_infos
                .first_mut()
                .ok_or("missing calculation-engine message metadata")?;
            info.object_references.push(table_formula_owner(index + 1));
            Ok(())
        })?;
    let extra_engine_field_info_edge =
        rewrite_calculation_engine_archive(package, index, |engine, _| {
            let info = engine
                .archive_info
                .message_infos
                .first_mut()
                .ok_or("missing calculation-engine message metadata")?;
            let mut field = FieldInfo::new(
                litchi_iwa_core::FieldPath::new(vec![99], litchi_iwa_core::Limits::default())
                    .unwrap(),
                litchi_iwa_core::Limits::default(),
            )
            .unwrap();
            field.object_references.push(table_formula_owner(index + 1));
            info.field_infos.push(field);
            Ok(())
        })?;
    Ok(vec![
        ("wrong internal owner ID", wrong_internal_owner_id),
        ("wrong owner UUID", wrong_owner_uid),
        ("second owner-map entry", second_owner_map_entry),
        ("unregistered owner ID", unregistered_owner_id),
        ("CFUUID bytes form", cfuuid_bytes_form),
        ("nonzero number of formulas", nonzero_number_of_formulas),
        ("opaque formula-owner info", opaque_formula_owner_info),
        ("dirty leaf", dirty_leaf),
        (
            "duplicate foreign formula owner",
            duplicate_foreign_formula_owner,
        ),
        ("extra type-4000 header edge", extra_engine_header_edge),
        (
            "extra type-4000 FieldInfo edge",
            extra_engine_field_info_edge,
        ),
    ])
}

fn replace_first_raw_field(source: &[u8], number: u32, replacement: &[u8]) -> TestResult<Vec<u8>> {
    let fields = raw_wire_fields(source)?;
    let mut result = Vec::with_capacity(source.len());
    let mut replaced = false;
    for field in fields {
        if !replaced && field.number() == number {
            result.extend_from_slice(replacement);
            replaced = true;
        } else {
            result.extend_from_slice(field.raw());
        }
    }
    replaced
        .then_some(result)
        .ok_or_else(|| format!("missing field {number} for raw replacement").into())
}

fn remove_first_raw_field(source: &[u8], number: u32) -> TestResult<Vec<u8>> {
    let fields = raw_wire_fields(source)?;
    let mut result = Vec::with_capacity(source.len());
    let mut removed = false;
    for field in fields {
        if !removed && field.number() == number {
            removed = true;
        } else {
            result.extend_from_slice(field.raw());
        }
    }
    removed
        .then_some(result)
        .ok_or_else(|| format!("missing field {number} for raw removal").into())
}

fn replace_first_raw_field_at_nested_path(
    source: &[u8],
    path: &[u32],
    number: u32,
    replacement: &[u8],
) -> TestResult<Vec<u8>> {
    if path.is_empty() {
        return replace_first_raw_field(source, number, replacement);
    }
    let fields = raw_wire_fields(source)?;
    let mut result = Vec::with_capacity(source.len());
    let mut changed = false;
    for field in fields {
        if !changed && field.number() == path[0] && field.wire_type() == 2 {
            let nested = replace_first_raw_field_at_nested_path(
                field.payload(),
                &path[1..],
                number,
                replacement,
            )?;
            append_message_field(&mut result, field.number(), &nested)?;
            changed = true;
        } else {
            result.extend_from_slice(field.raw());
        }
    }
    changed
        .then_some(result)
        .ok_or_else(|| format!("missing nested field path {path:?}").into())
}

fn append_duplicate_model_message(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_document_archive(package, |archive| {
        let model = archive
            .object_mut(table_model(index))
            .ok_or("missing table model")?;
        let payload = model
            .messages
            .iter()
            .find(|message| message.type_ == TABLE_MODEL_MESSAGE_TYPE)
            .ok_or("missing table-model message")?
            .data
            .clone();
        model.push_message(
            RawMessage {
                type_: TABLE_MODEL_MESSAGE_TYPE,
                data: payload,
            },
            Default::default(),
        )?;
        Ok(())
    })
}

fn append_duplicate_info_message(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_document_archive(package, |archive| {
        let info = archive
            .object_mut(table_drawable(index))
            .ok_or("missing table info")?;
        let payload = info
            .messages
            .iter()
            .find(|message| message.type_ == TABLE_INFO_MESSAGE_TYPE)
            .ok_or("missing table-info message")?
            .data
            .clone();
        info.push_message(
            RawMessage {
                type_: TABLE_INFO_MESSAGE_TYPE,
                data: payload,
            },
            Default::default(),
        )?;
        Ok(())
    })
}

fn append_ambiguous_body_attachment_owner(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_document_archive(package, |archive| {
        let body = archive
            .object_mut(BODY_IDENTIFIER)
            .ok_or("missing body storage")?;
        let message = body.messages.first_mut().ok_or("missing body message")?;
        let mut storage = tswp::StorageArchive::decode_from_slice(message.data.as_slice())?;
        storage.text = vec!["\u{fffc}\u{fffc}\u{fffc}".to_owned()];
        storage
            .table_attachment
            .as_mut()
            .ok_or("missing table-attachment inventory")?
            .entries
            .push(tswp::object_attribute_table::ObjectAttribute {
                character_index: 2,
                object: Some(reference(table_attachment(index))),
            });
        message.data = storage.encode_to_vec();
        let message_info = body
            .archive_info
            .message_infos
            .first_mut()
            .ok_or("missing body message metadata")?;
        // The same attachment is now declared twice at the rooted field-9
        // ownership edge.  Keep the bytes parseable, then require the native
        // ownership proof to reject the ambiguity before any rewrite.
        message_info.object_references.push(table_attachment(index));
        message_info
            .field_infos
            .push(field_reference(vec![9], table_attachment(index)));
        Ok(())
    })
}

fn remove_object(package: &[u8], identifier: u64) -> TestResult<Vec<u8>> {
    rewrite_document_archive(package, |archive| {
        archive
            .objects
            .retain(|object| object.archive_info.identifier != Some(identifier));
        Ok(())
    })
}

fn append_duplicate_formula_owner(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_document_archive(package, |archive| {
        let owner = archive
            .object(table_formula_owner(index))
            .ok_or("missing formula-owner object")?
            .clone();
        let mut duplicate = owner;
        duplicate.archive_info.identifier = Some(table_formula_owner(index) + 10_000);
        archive.insert_object(duplicate, Default::default())?;
        Ok(())
    })
}

fn duplicate_active_hidden_state(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_model(package, index, |model| {
        if let Some(owner) = model.hidden_states_owner.as_mut() {
            if let Some(active) = owner.hidden_states.first().cloned() {
                owner.hidden_states.push(active);
            }
        }
    })
}

fn append_inactive_hidden_state(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_model(package, index, |model| {
        if let Some(owner) = model.hidden_states_owner.as_mut()
            && let Some(mut inactive) = owner.hidden_states.first().cloned()
        {
            let (rows, columns) = table_uids(index);
            // The table-info UUID still selects the original active view.  A
            // second, distinct stored view is therefore either preserved
            // byte-for-byte by an edit of the active view or conservatively
            // refused; it must never be silently rewritten as if active.
            inactive.hidden_states_uid.lower =
                inactive.hidden_states_uid.lower.saturating_add(0x400);
            inactive
                .column_hidden_state_extent
                .hidden_state_extent_uid
                .lower = inactive
                .column_hidden_state_extent
                .hidden_state_extent_uid
                .lower
                .saturating_add(0x400);
            inactive
                .row_hidden_state_extent
                .hidden_state_extent_uid
                .lower = inactive
                .row_hidden_state_extent
                .hidden_state_extent_uid
                .lower
                .saturating_add(0x400);
            // Give the inactive view markers that cannot be mistaken for the
            // active view.  Both UIDs remain members of the same physical
            // row/column map so a resolver must use the selected view rather
            // than blindly taking the first state.
            inactive.row_hidden_state_extent.base_hidden_states =
                vec![extent_state(rows[3], Some(true), None, None)];
            inactive.column_hidden_state_extent.base_hidden_states =
                vec![extent_state(columns[0], Some(true), None, None)];
            // The admitted read profile requires uniquely owned filter sets.
            // An inactive view without filters retains independent axis state.
            inactive.row_hidden_state_extent.filter_set = None;
            inactive.column_hidden_state_extent.filter_set = None;
            owner.hidden_states.push(inactive);
        }
    })
}

fn missing_active_hidden_state_uuid(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    let payload = info_payload(package, index)?;
    let mut info = tst::TableInfoArchive::decode_from_slice(payload.as_slice())?;
    info.hidden_states_uuid = None;
    let mut replacement = info.encode_to_vec();
    litchi_iwa_common::wire::append_varint_field(
        &mut replacement,
        UNKNOWN_INFO_FIELD,
        UNKNOWN_INFO_VALUE,
    )?;
    rewrite_document_archive(package, |archive| {
        let object = archive
            .object_mut(table_drawable(index))
            .ok_or("missing table info")?;
        let message = object
            .messages
            .iter_mut()
            .find(|message| message.type_ == TABLE_INFO_MESSAGE_TYPE)
            .ok_or("missing table-info message")?;
        message.data = replacement;
        Ok(())
    })
}

fn select_second_hidden_state_as_active(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    let source = append_inactive_hidden_state(package, index)?;
    let owner = tst::HiddenStatesOwnerArchive::decode_from_slice(
        hidden_owner_payload_from_package(&source, index)?.as_slice(),
    )?;
    let second = owner
        .hidden_states
        .get(1)
        .ok_or("missing inactive hidden-state view")?;
    let second_uuid = second.hidden_states_uid;
    let second_column_extent_uid = second.column_hidden_state_extent.hidden_state_extent_uid;
    let second_row_extent_uid = second.row_hidden_state_extent.hidden_state_extent_uid;
    let payload = info_payload(&source, index)?;
    let mut info = tst::TableInfoArchive::decode_from_slice(payload.as_slice())?;
    info.hidden_states_uuid = Some(second_uuid);
    let mut replacement = info.encode_to_vec();
    litchi_iwa_common::wire::append_varint_field(
        &mut replacement,
        UNKNOWN_INFO_FIELD,
        UNKNOWN_INFO_VALUE,
    )?;
    rewrite_document_archive(&source, |archive| {
        let object = archive
            .object_mut(table_drawable(index))
            .ok_or("missing table info")?;
        let message = object
            .messages
            .iter_mut()
            .find(|message| message.type_ == TABLE_INFO_MESSAGE_TYPE)
            .ok_or("missing table-info message")?;
        message.data = replacement;

        let model = archive
            .object_mut(table_model(index))
            .ok_or("missing model")?;
        let model_message = model
            .messages
            .iter_mut()
            .find(|message| message.type_ == TABLE_MODEL_MESSAGE_TYPE)
            .ok_or("missing model message")?;
        let mut model_value =
            tst::TableModelArchive::decode_from_slice(model_message.data.as_slice())?;
        model_value
            .hidden_states_owner
            .as_mut()
            .ok_or("missing hidden owner")?
            .owner_uid = second_uuid;
        model_message.data = model_value.encode_to_vec();

        // The 4008 formula-owner UUID is the owner-level predecessor of the
        // selected 6204 hidden-state UUID.  When the table-info selector
        // moves to the second view, update that identity as well; leaving it
        // tied to the first view would make a valid non-first active view
        // look like a dangling dependency.
        let formula = archive
            .object_mut(table_formula_owner(index))
            .ok_or("missing formula-owner object")?;
        let formula_message = formula
            .messages
            .iter_mut()
            .find(|message| message.type_ == FORMULA_OWNER_MESSAGE_TYPE)
            .ok_or("missing formula-owner message")?;
        let mut formula_owner = tsce::FormulaOwnerDependenciesArchive::decode_from_slice(
            formula_message.data.as_slice(),
        )?;
        formula_owner.formula_owner_uid =
            uuid(second_uuid.lower.saturating_sub(4), second_uuid.upper);
        formula_message.data = formula_owner.encode_to_vec();

        for (identifier, extent_uid) in [
            (table_formula_object(index, true), second_column_extent_uid),
            (table_formula_object(index, false), second_row_extent_uid),
        ] {
            let formula = archive
                .object_mut(identifier)
                .ok_or("missing hidden-state formula owner")?;
            let formula_message = formula
                .messages
                .iter_mut()
                .find(|message| message.type_ == HIDDEN_STATE_FORMULA_OWNER_MESSAGE_TYPE)
                .ok_or("missing hidden-state formula-owner message")?;
            formula_message.data = hidden_formula_owner_payload(extent_uid)?;
        }
        Ok(())
    })
}

fn duplicate_hidden_row_state(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_model(package, index, |model| {
        if let Some(owner) = model.hidden_states_owner.as_mut()
            && let Some(active) = owner.hidden_states.first_mut()
            && let Some(state) = active
                .row_hidden_state_extent
                .base_hidden_states
                .first()
                .cloned()
        {
            active
                .row_hidden_state_extent
                .base_hidden_states
                .push(state);
        }
    })
}

fn unknown_axis_uuid(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_model(package, index, |model| {
        if let Some(owner) = model.hidden_states_owner.as_mut()
            && let Some(active) = owner.hidden_states.first_mut()
            && let Some(state) = active
                .row_hidden_state_extent
                .base_hidden_states
                .first_mut()
        {
            state.row_or_column_uid = uuid(0xffff, 0xffff);
        }
    })
}

fn dangling_uid_map_reference(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_model(package, index, |model| {
        model.base_column_row_uids = Some(reference(0xdead_beef));
    })
}

fn cross_type_uid_map_reference(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_model(package, index, |model| {
        // The identifier exists, but its native payload is a hidden-state
        // formula owner rather than a UID map.
        model.base_column_row_uids = Some(reference(table_formula_object(index, true)));
    })
}

fn inconsistent_row_count(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_model(package, index, |model| {
        model.number_of_rows = TABLE_ROWS.saturating_sub(1);
    })
}

fn out_of_range_row_count(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_model(package, index, |model| {
        model.number_of_rows = TABLE_ROWS.saturating_add(1);
    })
}

fn overlong_known_row_count(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    // Field 6 is the known u32 row count.  This is the canonical key followed
    // by a varint for 2^32, which must not be truncated into a valid count.
    let payload = model_payload_from_package(package, index)?;
    rewrite_model_payload(
        package,
        index,
        replace_first_raw_field(&payload, 6, &[0x30, 0x80, 0x80, 0x80, 0x80, 0x10])?,
    )
}

fn stale_hidden_count(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_model(package, index, |model| {
        model.number_of_hidden_rows = Some(99);
    })
}

fn stale_filtered_count(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_model(package, index, |model| {
        model.number_of_filtered_rows = Some(1);
    })
}

fn replace_model_field_wire(
    package: &[u8],
    index: usize,
    field: u32,
    replacement: &[u8],
) -> TestResult<Vec<u8>> {
    let payload = model_payload_from_package(package, index)?;
    rewrite_model_payload(
        package,
        index,
        replace_first_raw_field(&payload, field, replacement)?,
    )
}

fn wrong_model_message_type(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_document_archive(package, |archive| {
        let model = archive
            .object_mut(table_model(index))
            .ok_or("missing table model")?;
        let message = model
            .messages
            .iter_mut()
            .find(|message| message.type_ == TABLE_MODEL_MESSAGE_TYPE)
            .ok_or("missing table-model message")?;
        message.type_ = TABLE_MODEL_MESSAGE_TYPE + 100;
        Ok(())
    })
}

fn wrong_hidden_owner_uuid(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_model(package, index, |model| {
        if let Some(owner) = model.hidden_states_owner.as_mut() {
            owner.owner_uid.lower = owner.owner_uid.lower.saturating_add(1);
        }
    })
}

fn zero_hidden_owner_uuid(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_model(package, index, |model| {
        if let Some(owner) = model.hidden_states_owner.as_mut() {
            owner.owner_uid = uuid(0, 0);
        }
    })
}

fn cross_axis_extent_uid_alias(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_model(package, index, |model| {
        if let Some(owner) = model.hidden_states_owner.as_mut()
            && let Some(active) = owner.hidden_states.first_mut()
        {
            active.column_hidden_state_extent.hidden_state_extent_uid =
                active.row_hidden_state_extent.hidden_state_extent_uid;
        }
    })
}

fn invalid_extent_boolean(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    let payload = model_payload_from_package(package, index)?;
    // `needs_to_update_filter_set_for_import` is a known bool at extent field
    // 6.  A protobuf bool is not an arbitrary integer: value 2 must be
    // rejected instead of being silently coerced to true.
    let payload = replace_first_raw_field_at_nested_path(&payload, &[70, 2, 2], 6, &[0x30, 0x02])?;
    rewrite_model_payload(package, index, payload)
}

fn pivot_owner_only(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_model(package, index, |model| {
        model.pivot_owner = Some(reference(table_model(index) + 50_000));
    })
}

fn merge_owner_only(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_model(package, index, |model| {
        model.merge_owner = Some(tst::MergeOwnerArchive {
            owner_id: tsp::CfuuidArchive {
                uuid_bytes: None,
                uuid_w0: Some(1),
                uuid_w1: Some(2),
                uuid_w2: Some(3),
                uuid_w3: Some(4),
            },
            formula_store: None,
        });
    })
}

fn role_sharing_object_reference(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    // A hidden-state formula-owner object is already occupied by another
    // native role.  Reusing it as the model's UID-map edge must not make the
    // graph appear valid merely because the identifier exists.
    cross_type_uid_map_reference(package, index)
}

fn rewrite_uid_map_metadata(
    package: &[u8],
    index: usize,
    mutate: impl FnOnce(&mut ArchiveObject, usize) -> TestResult<()>,
) -> TestResult<Vec<u8>> {
    rewrite_document_archive(package, |archive| {
        let map = archive
            .object_mut(table_uid_map(index))
            .ok_or("missing UID map")?;
        let message_index = map
            .messages
            .iter()
            .position(|message| message.type_ == UID_MAP_MESSAGE_TYPE || message.type_ == 6_200)
            .ok_or("missing UID-map message")?;
        mutate(map, message_index)
    })
}

fn qualified_legacy_uid_map(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_uid_map_metadata(package, index, |map, message_index| {
        map.messages[message_index].type_ = 6_200;
        let info = &mut map.archive_info.message_infos[message_index];
        info.type_ = 6_200;
        info.versions = vec![1, 0, 5].into();
        Ok(())
    })
}

fn unqualified_legacy_uid_map(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_uid_map_metadata(package, index, |map, message_index| {
        map.messages[message_index].type_ = 6_200;
        let info = &mut map.archive_info.message_infos[message_index];
        info.type_ = 6_200;
        // A legacy type without the native archive version tuple is not a
        // qualified Pages UID-map route.
        info.versions = vec![1, 0, 4].into();
        Ok(())
    })
}

fn mismatched_uid_map_header_type(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_uid_map_metadata(package, index, |map, message_index| {
        // Archive::to_bytes synchronizes MessageInfo.type_ from the raw
        // message.  Change the raw message type so both projections agree on
        // the wrong canonical type instead of accidentally normalizing this
        // case back to 6267.
        map.messages[message_index].type_ = UID_MAP_MESSAGE_TYPE + 1;
        Ok(())
    })
}

fn uid_map_should_merge(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_uid_map_metadata(package, index, |map, _| {
        map.archive_info.should_merge = Some(true);
        Ok(())
    })
}

fn uid_map_base_message(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_uid_map_metadata(package, index, |map, message_index| {
        map.archive_info.message_infos[message_index].base_message_index = Some(0);
        Ok(())
    })
}

fn uid_map_diff_merge_version(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_uid_map_metadata(package, index, |map, message_index| {
        map.archive_info.message_infos[message_index].diff_merge_version = vec![1];
        Ok(())
    })
}

fn uid_map_diff_field_path(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_uid_map_metadata(package, index, |map, message_index| {
        map.archive_info.message_infos[message_index].diff_field_path = Some(
            litchi_iwa_core::FieldPath::new(vec![1], litchi_iwa_core::Limits::default()).unwrap(),
        );
        Ok(())
    })
}

fn uid_map_fields_to_remove(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_uid_map_metadata(package, index, |map, message_index| {
        map.archive_info.message_infos[message_index].fields_to_remove = vec![
            litchi_iwa_core::FieldPath::new(vec![1], litchi_iwa_core::Limits::default()).unwrap(),
        ];
        Ok(())
    })
}

fn uid_map_diff_read_version(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_uid_map_metadata(package, index, |map, message_index| {
        map.archive_info.message_infos[message_index].diff_read_version = vec![1];
        Ok(())
    })
}

fn wrong_uid_map_lengths(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    let mut map = tst::ColumnRowUidMapArchive::decode_from_slice(
        document_archive(package)?
            .object(table_uid_map(index))
            .ok_or("missing UID map")?
            .messages
            .first()
            .ok_or("missing UID-map message")?
            .data
            .as_slice(),
    )?;
    map.row_uid_for_index.pop();
    rewrite_uid_map(package, index, map)
}

fn duplicate_uid_map_entry(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    let mut map = tst::ColumnRowUidMapArchive::decode_from_slice(
        document_archive(package)?
            .object(table_uid_map(index))
            .ok_or("missing UID map")?
            .messages
            .first()
            .ok_or("missing UID-map message")?
            .data
            .as_slice(),
    )?;
    map.row_uid_for_index[1] = map.row_uid_for_index[0];
    rewrite_uid_map(package, index, map)
}

fn duplicate_sorted_uid(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    let mut map = tst::ColumnRowUidMapArchive::decode_from_slice(
        document_archive(package)?
            .object(table_uid_map(index))
            .ok_or("missing UID map")?
            .messages
            .first()
            .ok_or("missing UID-map message")?
            .data
            .as_slice(),
    )?;
    map.sorted_row_uids[1] = map.sorted_row_uids[0];
    rewrite_uid_map(package, index, map)
}

fn malformed_uid_map_inverse(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    let mut map = tst::ColumnRowUidMapArchive::decode_from_slice(
        document_archive(package)?
            .object(table_uid_map(index))
            .ok_or("missing UID map")?
            .messages
            .first()
            .ok_or("missing UID-map message")?
            .data
            .as_slice(),
    )?;
    map.column_index_for_uid = vec![0, 0, 2, 3];
    rewrite_uid_map(package, index, map)
}

fn non_identity_uid_permutation(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    let mut map = tst::ColumnRowUidMapArchive::decode_from_slice(
        document_archive(package)?
            .object(table_uid_map(index))
            .ok_or("missing UID map")?
            .messages
            .first()
            .ok_or("missing UID-map message")?
            .data
            .as_slice(),
    )?;
    // `*_uid_for_index` maps physical positions to stable sorted entries;
    // the other arrays are their exact inverses.  Keep both pairs valid while
    // making positional projection depend on the map rather than list order.
    map.column_uid_for_index = vec![2, 0, 3, 1];
    map.column_index_for_uid = vec![1, 3, 0, 2];
    map.row_uid_for_index = vec![3, 1, 0, 2];
    map.row_index_for_uid = vec![2, 1, 3, 0];
    rewrite_uid_map(package, index, map)
}

fn wrong_active_uuid(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    let payload = info_payload(package, index)?;
    let mut info = tst::TableInfoArchive::decode_from_slice(payload.as_slice())?;
    info.hidden_states_uuid = Some(uuid(0xdead, 0xbeef));
    let mut replacement = info.encode_to_vec();
    litchi_iwa_common::wire::append_varint_field(
        &mut replacement,
        UNKNOWN_INFO_FIELD,
        UNKNOWN_INFO_VALUE,
    )?;
    rewrite_document_archive(package, |archive| {
        let object = archive
            .object_mut(table_drawable(index))
            .ok_or("missing table info")?;
        let message = object
            .messages
            .iter_mut()
            .find(|message| message.type_ == TABLE_INFO_MESSAGE_TYPE)
            .ok_or("missing table-info message")?;
        message.data = replacement;
        Ok(())
    })
}

fn duplicate_hidden_owner_field(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    let payload = model_payload_from_package(package, index)?;
    let owner = WireView::parse(&payload, litchi_iwa_common::WireLimits::DEFAULT)?
        .fields()
        .find(|field| field.number() == 70)
        .ok_or("missing hidden-state owner")?
        .payload()
        .to_vec();
    let mut duplicate = Vec::new();
    append_message_field(&mut duplicate, 70, &owner)?;
    rewrite_model_raw(package, index, &duplicate)
}

fn wrong_hidden_extent_direction(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_model(package, index, |model| {
        if let Some(owner) = model.hidden_states_owner.as_mut()
            && let Some(active) = owner.hidden_states.first_mut()
        {
            active.row_hidden_state_extent.row_or_column_direction =
                tst::hidden_state_extent_archive::RowOrColumnDirection::ColumnDirection as i32;
        }
    })
}

#[test]
fn malformed_and_ambiguous_native_ownership_fails_closed_atomically() -> TestResult {
    let source = normal_package()?;
    let malformed_sources = [
        append_duplicate_model_message(&source, 0)?,
        append_duplicate_info_message(&source, 0)?,
        append_ambiguous_body_attachment_owner(&source, 0)?,
        remove_object(&source, table_uid_map(0))?,
        remove_object(&source, table_formula_owner(0))?,
        append_duplicate_formula_owner(&source, 0)?,
        duplicate_active_hidden_state(&source, 0)?,
        duplicate_hidden_row_state(&source, 0)?,
        unknown_axis_uuid(&source, 0)?,
        zero_hidden_owner_uuid(&source, 0)?,
        cross_axis_extent_uid_alias(&source, 0)?,
        invalid_extent_boolean(&source, 0)?,
        pivot_owner_only(&source, 0)?,
        role_sharing_object_reference(&source, 0)?,
        formula_owner_external_reference(&source, 0)?,
        hidden_extent_external_filter_reference(&source, 0)?,
        dangling_uid_map_reference(&source, 0)?,
        cross_type_uid_map_reference(&source, 0)?,
        inconsistent_row_count(&source, 0)?,
        out_of_range_row_count(&source, 0)?,
        stale_hidden_count(&source, 0)?,
        stale_filtered_count(&source, 0)?,
        overlong_known_row_count(&source, 0)?,
        wrong_model_message_type(&source, 0)?,
        wrong_hidden_owner_uuid(&source, 0)?,
        unqualified_legacy_uid_map(&source, 0)?,
        mismatched_uid_map_header_type(&source, 0)?,
        mismatched_uid_map_message_info_type(&source, 0)?,
        uid_map_should_merge(&source, 0)?,
        uid_map_base_message(&source, 0)?,
        uid_map_diff_merge_version(&source, 0)?,
        uid_map_diff_field_path(&source, 0)?,
        uid_map_fields_to_remove(&source, 0)?,
        uid_map_diff_read_version(&source, 0)?,
        wrong_uid_map_lengths(&source, 0)?,
        duplicate_uid_map_entry(&source, 0)?,
        duplicate_sorted_uid(&source, 0)?,
        malformed_uid_map_inverse(&source, 0)?,
        remove_model_map_field(&source, 0)?,
        remove_model_map_payload_field(&source, 0)?,
        wrong_model_map_field_path(&source, 0)?,
        model_map_data_reference(&source, 0)?,
        model_map_extra_aggregate_reference(&source, 0)?,
        model_external_map_reference(&source, 0)?,
        wrong_active_uuid(&source, 0)?,
        duplicate_hidden_owner_field(&source, 0)?,
        wrong_hidden_extent_direction(&source, 0)?,
    ];
    for (case_index, bytes) in malformed_sources.into_iter().enumerate() {
        let Ok(package) = Package::from_bytes(&bytes) else {
            // A source-authoritative parser may reject malformed metadata
            // before the semantic transaction is opened.  That is still a
            // fail-closed result.
            continue;
        };
        let before = package.exact_bytes();
        assert_rejected_without_mutation(
            &package,
            package
                .edit_body_table_hidden_axes(0usize)
                .and_then(|edit| edit.set(HiddenAxes::empty()).commit()),
            &before,
            case_index,
        );
    }
    Ok(())
}

#[test]
fn uid_map_legacy_qualification_and_table_info_model_reference_edges_are_strict() -> TestResult {
    let source = normal_package()?;
    let qualified_source = qualified_legacy_uid_map(&source, 0)?;
    let qualified = Package::from_bytes(&qualified_source)?;
    assert_eq!(
        qualified.body_table_hidden_axes(0usize)?,
        HiddenAxes::new([AxisIndex::row(1), AxisIndex::column(2)])?
    );
    let qualified_commit = qualified
        .edit_body_table_hidden_axes(0usize)?
        .set(HiddenAxes::new([AxisIndex::row(0)])?)
        .commit()?;
    assert_eq!(
        Package::from_bytes(&qualified_commit.package().exact_bytes())?
            .body_table_hidden_axes(0usize)?,
        HiddenAxes::new([AxisIndex::row(0)])?
    );

    let permutation_source = non_identity_uid_permutation(&source, 0)?;
    let permutation = Package::from_bytes(&permutation_source)?;
    // The map's physical-position permutation moves the stable column UID
    // that was hidden at sorted index 2 to physical column 0.  A valid map
    // must be followed, not mistaken for malformed ordering.
    assert_eq!(
        permutation.body_table_hidden_axes(0usize)?,
        HiddenAxes::new([AxisIndex::row(1), AxisIndex::column(0)])?
    );
    let permutation_commit = permutation
        .edit_body_table_hidden_axes(0usize)?
        .set(HiddenAxes::new([AxisIndex::row(2), AxisIndex::column(3)])?)
        .commit()?;
    assert_eq!(
        Package::from_bytes(&permutation_commit.package().exact_bytes())?
            .body_table_hidden_axes(0usize)?,
        HiddenAxes::new([AxisIndex::row(2), AxisIndex::column(3)])?
    );

    // Exercise the optional table-info map edge against a table that has an
    // existing owner, so each case reaches graph validation independently of
    // the ownerless creation path.
    let both_owner_source = synthetic_package(
        [
            TableOptions {
                user_hidden: true,
                ..TableOptions::default()
            },
            TableOptions {
                user_hidden: true,
                ..TableOptions::default()
            },
        ],
        ["Revenue", "Costs"],
    )?;
    let table_one_cases = [
        disagreeing_info_map_reference(&both_owner_source, 1)?,
        disagreeing_model_map_reference(&both_owner_source, 1)?,
        remove_model_map_field(&both_owner_source, 1)?,
        remove_model_map_payload_field(&both_owner_source, 1)?,
        wrong_model_map_field_path(&both_owner_source, 1)?,
        model_map_data_reference(&both_owner_source, 1)?,
        model_map_extra_aggregate_reference(&both_owner_source, 1)?,
        model_external_map_reference(&both_owner_source, 1)?,
        remove_info_map_field(&both_owner_source, 1)?,
        wrong_info_map_field_path(&both_owner_source, 1)?,
        info_map_data_reference(&both_owner_source, 1)?,
        info_map_extra_aggregate_reference(&both_owner_source, 1)?,
        info_external_map_reference(&both_owner_source, 1)?,
    ];
    let rejected_axes = HiddenAxes::new([AxisIndex::row(0)])?;
    for (case_index, bytes) in table_one_cases.into_iter().enumerate() {
        let Ok(package) = Package::from_bytes(&bytes) else {
            continue;
        };
        let before = package.exact_bytes();
        let result = package
            .edit_body_table_hidden_axes(1usize)
            .and_then(|edit| edit.set(rejected_axes.clone()).commit());
        assert!(
            result.is_err(),
            "invalid table-info/model edge was accepted (case {case_index})"
        );
        assert_eq!(package.exact_bytes(), before);
    }
    Ok(())
}

#[test]
fn active_view_selection_and_multiview_writes_fail_closed() -> TestResult {
    let source = append_inactive_hidden_state(&normal_package()?, 0)?;
    let package = Package::from_bytes(&source)?;
    let owner_payload = hidden_owner_payload_from_package(&source, 0)?;
    let owner = tst::HiddenStatesOwnerArchive::decode_from_slice(owner_payload.as_slice())?;
    assert_eq!(owner.hidden_states.len(), 2);
    let (rows, columns) = table_uids(0);
    let inactive = owner.hidden_states.get(1).ok_or("missing inactive view")?;
    assert!(
        inactive
            .row_hidden_state_extent
            .base_hidden_states
            .iter()
            .any(|state| state.row_or_column_uid == rows[3] && state.user_hidden == Some(true))
    );
    assert!(
        inactive
            .column_hidden_state_extent
            .base_hidden_states
            .iter()
            .any(|state| state.row_or_column_uid == columns[0] && state.user_hidden == Some(true))
    );
    let before_read = package.exact_bytes();
    assert_eq!(
        package.body_table_hidden_axes(0usize)?,
        HiddenAxes::new([AxisIndex::row(1), AxisIndex::column(2)])?
    );
    assert_eq!(package.exact_bytes(), before_read);

    let before = before_read;
    let result = package
        .edit_body_table_hidden_axes(0usize)?
        .set(HiddenAxes::new([AxisIndex::row(0)])?)
        .commit();
    assert!(matches!(
        result,
        Err(Error::Refused(
            litchi_pages::table::hidden_axes::transaction::Refusal::UnsupportedDependency
        ) | Error::InvalidSource
            | Error::Refused(
                litchi_pages::table::hidden_axes::transaction::Refusal::UnsupportedSource
            ))
    ));
    assert_eq!(package.exact_bytes(), before);

    let second_active_source = select_second_hidden_state_as_active(&normal_package()?, 0)?;
    let second_active = Package::from_bytes(&second_active_source)?;
    let second_before = second_active.exact_bytes();
    // A read must honor the table-info-selected non-first view.  The write
    // remains conservative because the owner stores more than one view.
    assert_eq!(
        second_active.body_table_hidden_axes(0usize)?,
        HiddenAxes::new([AxisIndex::row(3), AxisIndex::column(0)])?
    );
    let second_owner = tst::HiddenStatesOwnerArchive::decode_from_slice(
        hidden_owner_payload_from_package(&second_active_source, 0)?.as_slice(),
    )?;
    assert!(
        second_owner
            .hidden_states
            .first()
            .ok_or("missing original hidden-state view")?
            .row_hidden_state_extent
            .base_hidden_states
            .iter()
            .any(|state| state.row_or_column_uid == rows[1] && state.user_hidden == Some(true))
    );
    assert!(
        second_owner
            .hidden_states
            .get(1)
            .ok_or("missing selected hidden-state view")?
            .row_hidden_state_extent
            .base_hidden_states
            .iter()
            .any(|state| state.row_or_column_uid == rows[3] && state.user_hidden == Some(true))
    );
    let formula_owner = tsce::FormulaOwnerDependenciesArchive::decode_from_slice(
        object_message_payload(
            &second_active_source,
            table_formula_owner(0),
            FORMULA_OWNER_MESSAGE_TYPE,
        )?
        .as_slice(),
    )?;
    let selected_uuid = second_owner
        .hidden_states
        .get(1)
        .ok_or("missing selected hidden-state view")?
        .hidden_states_uid;
    assert_eq!(
        formula_owner.formula_owner_uid,
        uuid(selected_uuid.lower.saturating_sub(4), selected_uuid.upper)
    );
    let second_result = second_active
        .edit_body_table_hidden_axes(0usize)?
        .clear()
        .commit();
    assert!(matches!(
        second_result,
        Err(Error::Refused(
            litchi_pages::table::hidden_axes::transaction::Refusal::UnsupportedDependency
        ) | Error::InvalidSource
            | Error::Refused(
                litchi_pages::table::hidden_axes::transaction::Refusal::UnsupportedSource
            ))
    ));
    assert_eq!(second_active.exact_bytes(), second_before);

    let missing_uuid_source = missing_active_hidden_state_uuid(&source, 0)?;
    let missing_uuid = Package::from_bytes(&missing_uuid_source)?;
    let missing_before = missing_uuid.exact_bytes();
    assert!(matches!(
        missing_uuid.body_table_hidden_axes(0usize),
        Err(Error::InvalidSource
            | Error::Refused(
                litchi_pages::table::hidden_axes::transaction::Refusal::UnsupportedDependency
            )
            | Error::Refused(
                litchi_pages::table::hidden_axes::transaction::Refusal::UnsupportedSource
            ))
    ));
    let mut missing_uuid_edit = missing_uuid.edit_body_table_hidden_axes(0usize)?;
    assert!(matches!(
        missing_uuid_edit.before(),
        Err(Error::InvalidSource
            | Error::Refused(
                litchi_pages::table::hidden_axes::transaction::Refusal::UnsupportedDependency
            )
            | Error::Refused(
                litchi_pages::table::hidden_axes::transaction::Refusal::UnsupportedSource
            ))
    ));
    assert_eq!(missing_uuid.exact_bytes(), missing_before);
    Ok(())
}

#[test]
fn literal_malformed_wire_fields_are_rejected_without_source_mutation() -> TestResult {
    let source = normal_package()?;
    // Field 70 is a length-delimited nested owner.  These are deliberately
    // literal wire shapes rather than protobuf-generated values.
    for raw in [
        &[0xb3, 0x04, 0x08, 0x01][..], // unbalanced group
        &[0xb0, 0x04, 0x01][..],       // owner with wrong wire type
        &[0xb2, 0x04, 0x80, 0x00][..], // non-canonical length varint
        &[0xb2, 0x04, 0x80][..],       // truncated length-delimited field
    ] {
        let malformed = replace_model_field_wire(&source, 0, 70, raw)?;
        let Ok(package) = Package::from_bytes(&malformed) else {
            // Rejection at package ingress is also a valid fail-closed result.
            continue;
        };
        let before = package.exact_bytes();
        let result = package.body_table_hidden_axes(0usize);
        assert!(
            result.is_err(),
            "literal malformed wire was accepted: {raw:?}"
        );
        assert_eq!(package.exact_bytes(), before);
    }
    Ok(())
}

#[test]
fn filtered_and_pivot_states_are_preserved_or_refused_fail_closed() -> TestResult {
    let source = filtered_package()?;
    let package = Package::from_bytes(&source)?;
    let helper_payloads = [
        (table_formula_owner(0), FORMULA_OWNER_MESSAGE_TYPE),
        (
            table_formula_object(0, true),
            HIDDEN_STATE_FORMULA_OWNER_MESSAGE_TYPE,
        ),
        (
            table_formula_object(0, false),
            HIDDEN_STATE_FORMULA_OWNER_MESSAGE_TYPE,
        ),
        (table_filter_set(0, true), FILTER_SET_MESSAGE_TYPE),
        (table_filter_set(0, false), FILTER_SET_MESSAGE_TYPE),
    ]
    .into_iter()
    .map(|(identifier, type_)| {
        Ok::<_, Box<dyn StdError>>((
            identifier,
            type_,
            object_message_payload(&source, identifier, type_)?,
        ))
    })
    .collect::<TestResult<Vec<_>>>()?;
    let before = package.body_table_hidden_axes(0usize)?;
    let source_model_payload = model_payload_from_package(&source, 0)?;
    let source_info_payload = info_payload(&source, 0)?;
    let source_owner_payload = hidden_owner_payload_from_package(&source, 0)?;
    let filtered_rows = WireView::parse(
        &source_model_payload,
        litchi_iwa_common::WireLimits::DEFAULT,
    )?
    .fields()
    .find(|field| field.number() == 40)
    .ok_or("filtered-row count field 40 is missing")?;
    assert_eq!(decode_varint_from_bytes(filtered_rows.payload())?.0, 1);
    assert!(before.contains(AxisIndex::row(1)));
    assert!(before.contains(AxisIndex::column(2)));

    let requested = HiddenAxes::new([AxisIndex::row(0), AxisIndex::column(3)])?;
    let commit = package
        .edit_body_table_hidden_axes(0usize)?
        .set(requested.clone())
        .commit()?;
    // A user edit may coexist with non-user filtered/pivot markers, but those
    // markers must remain present in the native extent.
    assert_eq!(commit.package().body_table_hidden_axes(0usize)?, requested);
    let reopened_filtered = Package::from_bytes(&commit.package().exact_bytes())?;
    assert_eq!(reopened_filtered.body_table_hidden_axes(0usize)?, requested);
    for (field, expected) in [(14, 2), (15, 2), (40, 1), (41, 1), (42, 1)] {
        assert_eq!(
            model_count_field(&commit.package().exact_bytes(), 0, field)?,
            Some(expected),
            "mixed filtered/user count field {field}"
        );
    }
    let owner = hidden_owner_payload_from_package(&commit.package().exact_bytes(), 0)?;
    let owner_view = raw_wire_fields(&owner)?;
    assert!(
        owner_view
            .iter()
            .any(|field| field.number() == UNKNOWN_OWNER_FIELD)
    );
    assert!(contains_field_at_path(
        &owner,
        &[2, 2],
        UNKNOWN_EXTENT_FIELD
    )?);
    assert!(contains_field_at_path(
        &owner,
        &[2, 3],
        UNKNOWN_EXTENT_FIELD
    )?);
    assert!(contains_field_at_path(
        &owner,
        &[2, 2],
        UNKNOWN_FIXED32_FIELD
    )?);
    assert!(contains_field_at_path(
        &owner,
        &[2, 2],
        UNKNOWN_LENGTH_FIELD
    )?);
    assert!(contains_field_at_path(
        &owner,
        &[2, 3],
        UNKNOWN_GROUP_FIELD
    )?);
    assert!(contains_field_at_path(
        &owner,
        &[2, 3],
        UNKNOWN_LENGTH_FIELD
    )?);
    assert!(contains_field_at_path(&owner, &[], UNKNOWN_GROUP_FIELD)?);
    assert!(contains_field_at_path(&owner, &[], UNKNOWN_LENGTH_FIELD)?);
    assert_eq!(
        raw_fields_at_path(
            &source_model_payload,
            &[],
            &[UNKNOWN_MODEL_FIELD, UNKNOWN_LENGTH_FIELD],
        )?,
        raw_fields_at_path(
            &model_payload_from_package(&commit.package().exact_bytes(), 0)?,
            &[],
            &[UNKNOWN_MODEL_FIELD, UNKNOWN_LENGTH_FIELD],
        )?
    );
    assert_eq!(
        raw_fields_at_path(
            &source_info_payload,
            &[],
            &[UNKNOWN_INFO_FIELD, UNKNOWN_LENGTH_FIELD],
        )?,
        raw_fields_at_path(
            &info_payload(&commit.package().exact_bytes(), 0)?,
            &[],
            &[UNKNOWN_INFO_FIELD, UNKNOWN_LENGTH_FIELD],
        )?
    );
    for (path, numbers) in [
        (
            &[][..],
            &[
                UNKNOWN_OWNER_FIELD,
                UNKNOWN_GROUP_FIELD,
                UNKNOWN_LENGTH_FIELD,
            ][..],
        ),
        (
            &[2, 2][..],
            &[
                UNKNOWN_EXTENT_FIELD,
                UNKNOWN_FIXED32_FIELD,
                UNKNOWN_LENGTH_FIELD,
            ][..],
        ),
        (
            &[2, 3][..],
            &[
                UNKNOWN_EXTENT_FIELD,
                UNKNOWN_GROUP_FIELD,
                UNKNOWN_LENGTH_FIELD,
            ][..],
        ),
    ] {
        assert_eq!(
            raw_fields_at_path(&source_owner_payload, path, numbers)?,
            raw_fields_at_path(&owner, path, numbers)?,
            "interleaved unknown fields changed at path {path:?}"
        );
    }
    let owner = tst::HiddenStatesOwnerArchive::decode_from_slice(owner.as_slice())?;
    let active = owner
        .hidden_states
        .first()
        .ok_or("rewritten hidden-state owner lost its active state")?;
    assert!(
        active
            .row_hidden_state_extent
            .base_hidden_states
            .iter()
            .any(|state| state.filtered == Some(true))
    );
    assert!(
        active
            .column_hidden_state_extent
            .base_hidden_states
            .iter()
            .any(|state| state.pivot_hidden == Some(true))
    );
    assert_eq!(
        active
            .column_hidden_state_extent
            .needs_to_update_filter_set_for_import,
        Some(false)
    );
    assert_eq!(
        active
            .row_hidden_state_extent
            .needs_to_update_filter_set_for_import,
        Some(false)
    );
    for (identifier, type_, before_payload) in helper_payloads {
        let after_payload =
            object_message_payload(&commit.package().exact_bytes(), identifier, type_)?;
        assert_eq!(
            &after_payload, &before_payload,
            "helper object {identifier} changed during a hidden-axis rewrite"
        );
        let expected_unknown = match identifier {
            id if id == table_formula_owner(0) => UNKNOWN_FIXED64_FIELD,
            id if id == table_formula_object(0, true) || id == table_formula_object(0, false) => {
                UNKNOWN_GROUP_FIELD
            },
            _ => UNKNOWN_FIXED32_FIELD,
        };
        assert!(contains_field_at_path(
            &before_payload,
            &[],
            expected_unknown
        )?);
        assert!(contains_field_at_path(
            &before_payload,
            &[],
            UNKNOWN_LENGTH_FIELD
        )?);
        if identifier == table_filter_set(0, true) || identifier == table_filter_set(0, false) {
            let filter = tst::FilterSetArchive::decode_from_slice(after_payload.as_slice())?;
            assert_eq!(filter.is_enabled, Some(false));
            assert_eq!(filter.needs_formula_rewrite_for_import, Some(false));
        }
        if identifier == table_formula_object(0, true)
            || identifier == table_formula_object(0, false)
        {
            let formula =
                tst::HiddenStateFormulaOwnerArchive::decode_from_slice(after_payload.as_slice())?;
            assert_eq!(formula.needs_to_update_filter_set_for_import, Some(false));
        }
    }

    let pivot = Package::from_bytes(&pivot_package()?)?;
    let before = pivot.exact_bytes();
    let pivot_noop = pivot
        .edit_body_table_hidden_axes(0usize)?
        .set(pivot.body_table_hidden_axes(0usize)?)
        .commit()?;
    assert!(pivot_noop.patch().is_noop());
    assert_eq!(pivot_noop.package().exact_bytes(), before);
    let result = pivot
        .edit_body_table_hidden_axes(0usize)?
        .set(HiddenAxes::new([AxisIndex::row(0)])?)
        .commit();
    assert!(
        matches!(
            &result,
            Err(Error::Refused(
                litchi_pages::table::hidden_axes::transaction::Refusal::UnsupportedDependency
            ) | Error::InvalidSource)
        ),
        "pivot topology must be refused: {result:?}"
    );
    assert_eq!(pivot.exact_bytes(), before);
    Ok(())
}

#[test]
fn explicit_visible_markers_survive_existing_owner_rewrites() -> TestResult {
    let source = normal_package()?;
    let package = Package::from_bytes(&source)?;
    let requested = HiddenAxes::new([AxisIndex::row(3), AxisIndex::column(2)])?;
    let commit = package
        .edit_body_table_hidden_axes(0usize)?
        .set(requested.clone())
        .commit()?;
    assert_eq!(commit.package().body_table_hidden_axes(0usize)?, requested);

    let (rows, columns) = table_uids(0);
    let owner = tst::HiddenStatesOwnerArchive::decode_from_slice(
        hidden_owner_payload_from_package(&commit.package().exact_bytes(), 0)?.as_slice(),
    )?;
    let active = owner
        .hidden_states
        .first()
        .ok_or("rewritten hidden-state owner lost its active state")?;
    let row_states = &active.row_hidden_state_extent.base_hidden_states;
    let column_states = &active.column_hidden_state_extent.base_hidden_states;

    assert_eq!(
        row_states
            .iter()
            .find(|state| state.row_or_column_uid == rows[0])
            .and_then(|state| state.user_hidden),
        Some(false),
        "an explicit visible row marker must survive when the row remains visible"
    );
    assert_eq!(
        column_states
            .iter()
            .find(|state| state.row_or_column_uid == columns[0])
            .and_then(|state| state.user_hidden),
        Some(false),
        "an explicit visible column marker must survive when the column remains visible"
    );
    assert!(
        row_states
            .iter()
            .find(|state| state.row_or_column_uid == rows[1])
            .is_some_and(|state| state.user_hidden.is_none()),
        "clearing visibility preserves the source state identity and removes the hidden flag"
    );
    assert_eq!(
        column_states
            .iter()
            .find(|state| state.row_or_column_uid == columns[2])
            .and_then(|state| state.user_hidden),
        Some(true)
    );
    Ok(())
}

#[test]
fn descendant_formula_and_filter_metadata_is_not_silently_accepted() -> TestResult {
    let source = normal_package()?;
    let malformed_sources = [
        formula_owner_owner_kind(&source, 0)?,
        formula_owner_base_uid(&source, 0)?,
        formula_owner_cell_dependencies(&source, 0)?,
        formula_owner_range_dependencies(&source, 0)?,
        formula_owner_uuid_references(&source, 0)?,
        formula_owner_bad_message_type(&source, table_formula_owner(0))?,
        formula_owner_message_info_type_mismatch(&source, 0)?,
        formula_owner_message_info_length_mismatch(&source, 0)?,
        formula_owner_bad_versions(&source, table_formula_owner(0))?,
        formula_owner_bad_merge(&source, table_formula_owner(0))?,
        formula_owner_bad_base(&source, table_formula_owner(0))?,
        formula_owner_bad_diff(&source, table_formula_owner(0))?,
        hidden_formula_owner_conflicting_cfuuid(&source, table_formula_object(0, true))?,
        hidden_formula_owner_bad_metadata(&source, table_formula_object(0, true))?,
        filter_set_prepivot_rules(&source, table_filter_set(0, true))?,
        filter_set_enabled_vector(&source, table_filter_set(0, true))?,
        filter_set_rules(&source, table_filter_set(0, true))?,
        filter_set_out_of_range_offset(&source, table_filter_set(0, true))?,
    ];
    let rejected_axes = HiddenAxes::new([AxisIndex::row(0)])?;
    for (case_index, bytes) in malformed_sources.into_iter().enumerate() {
        let Ok(package) = Package::from_bytes(&bytes) else {
            continue;
        };
        let before = package.exact_bytes();
        let result = package
            .edit_body_table_hidden_axes(0usize)
            .and_then(|edit| edit.set(rejected_axes.clone()).commit());
        assert!(
            result.is_err(),
            "descendant metadata was accepted (case {case_index})"
        );
        assert_eq!(package.exact_bytes(), before);
    }
    Ok(())
}

#[test]
fn pivot_owner_is_distinct_from_merge_owner_and_bool_values_are_strict() -> TestResult {
    let source = normal_package()?;
    let pivot_source = pivot_owner_only(&source, 0)?;
    let pivot = Package::from_bytes(&pivot_source)?;
    let pivot_before = pivot.exact_bytes();
    let pivot_result = pivot
        .edit_body_table_hidden_axes(0usize)?
        .set(HiddenAxes::new([AxisIndex::row(0)])?)
        .commit();
    assert!(matches!(
        pivot_result,
        Err(Error::Refused(
            litchi_pages::table::hidden_axes::transaction::Refusal::UnsupportedDependency
        ))
    ));
    assert_eq!(pivot.exact_bytes(), pivot_before);

    let merge_source = merge_owner_only(&source, 0)?;
    let merge = Package::from_bytes(&merge_source)?;
    let merge_commit = merge
        .edit_body_table_hidden_axes(0usize)?
        .set(HiddenAxes::new([AxisIndex::row(0)])?)
        .commit()?;
    assert_eq!(
        merge_commit.package().body_table_hidden_axes(0usize)?,
        HiddenAxes::new([AxisIndex::row(0)])?
    );

    let bool_source = invalid_extent_boolean(&source, 0)?;
    let bool_package = Package::from_bytes(&bool_source)?;
    let bool_before = bool_package.exact_bytes();
    let bool_result = bool_package.body_table_hidden_axes(0usize);
    assert!(matches!(bool_result, Err(Error::InvalidSource)));
    assert_eq!(bool_package.exact_bytes(), bool_before);
    Ok(())
}

fn model_count_field(package: &[u8], index: usize, number: u32) -> TestResult<Option<u64>> {
    let payload = model_payload_from_package(package, index)?;
    WireView::parse(&payload, litchi_iwa_common::WireLimits::DEFAULT)?
        .fields()
        .find(|field| field.number() == number)
        .map(|field| decode_varint_from_bytes(field.payload()).map(|(value, _)| value))
        .transpose()
        .map_err(Into::into)
}

#[test]
fn model_hidden_count_presence_tracks_user_and_non_user_state() -> TestResult {
    let filtered_source = filtered_package()?;
    for (field, expected) in [(14, 2), (15, 2), (40, 1), (41, 1), (42, 1)] {
        assert_eq!(
            model_count_field(&filtered_source, 0, field)?,
            Some(expected),
            "filtered source count field {field}"
        );
    }
    let filtered = Package::from_bytes(&filtered_source)?;
    let filtered_clear = filtered
        .edit_body_table_hidden_axes(0usize)?
        .clear()
        .commit()?;
    let filtered_target = filtered_clear.package().exact_bytes();
    for (field, expected) in [(14, 1), (15, 1), (40, 1), (41, 0), (42, 0)] {
        assert_eq!(
            model_count_field(&filtered_target, 0, field)?,
            Some(expected),
            "filtered clear count field {field}"
        );
    }
    assert_eq!(
        Package::from_bytes(&filtered_target)?.body_table_hidden_axes(0usize)?,
        HiddenAxes::empty()
    );

    let normal_source = normal_package()?;
    let normal = Package::from_bytes(&normal_source)?;
    let normal_clear = normal
        .edit_body_table_hidden_axes(0usize)?
        .clear()
        .commit()?;
    let normal_target = normal_clear.package().exact_bytes();
    for (field, expected) in [(14, 0), (15, 0), (41, 0), (42, 0)] {
        assert_eq!(
            model_count_field(&normal_target, 0, field)?,
            Some(expected),
            "normal clear count field {field}"
        );
    }
    assert_eq!(
        model_count_field(&normal_target, 0, 40)?,
        None,
        "an originally absent filtered-row count must remain absent"
    );

    let zero_source = explicit_zero_count_package()?;
    assert_eq!(model_count_field(&zero_source, 0, 40)?, Some(0));
    let zero = Package::from_bytes(&zero_source)?;
    let zero_clear = zero.edit_body_table_hidden_axes(0usize)?.clear().commit()?;
    let zero_target = zero_clear.package().exact_bytes();
    assert_eq!(
        model_count_field(&zero_target, 0, 40)?,
        Some(0),
        "an explicit zero filtered-row count must remain present"
    );
    for field in [41, 42] {
        assert_eq!(
            model_count_field(&zero_target, 0, field)?,
            Some(0),
            "an explicit user-hidden count field {field} must remain present"
        );
    }
    Ok(())
}

#[test]
fn unknown_model_info_and_nested_owner_wire_fields_survive_rewrite() -> TestResult {
    let source = normal_package()?;
    let package = Package::from_bytes(&source)?;
    let requested = HiddenAxes::new([AxisIndex::row(0), AxisIndex::column(3)])?;
    let commit = package
        .edit_body_table_hidden_axes(0usize)?
        .set(requested)
        .commit()?;
    let target = commit.package().exact_bytes();

    let model_payload = model_payload_from_package(&target, 0)?;
    let model = WireView::parse(&model_payload, litchi_iwa_common::WireLimits::DEFAULT)?;
    let model_unknown = model
        .fields()
        .find(|field| field.number() == UNKNOWN_MODEL_FIELD)
        .ok_or("unknown model field was dropped")?;
    assert_eq!(
        decode_varint_from_bytes(model_unknown.payload())?.0,
        UNKNOWN_MODEL_VALUE
    );
    assert!(
        model
            .fields()
            .any(|field| field.number() == UNKNOWN_LENGTH_FIELD)
    );
    let info_payload = info_payload(&target, 0)?;
    let info = WireView::parse(&info_payload, litchi_iwa_common::WireLimits::DEFAULT)?;
    let info_unknown = info
        .fields()
        .find(|field| field.number() == UNKNOWN_INFO_FIELD)
        .ok_or("unknown table-info field was dropped")?;
    assert_eq!(
        decode_varint_from_bytes(info_unknown.payload())?.0,
        UNKNOWN_INFO_VALUE
    );
    assert!(
        info.fields()
            .any(|field| field.number() == UNKNOWN_LENGTH_FIELD)
    );
    let owner = hidden_owner_payload_from_package(&target, 0)?;
    let owner_unknown = raw_wire_fields(&owner)?
        .into_iter()
        .find(|field| field.number() == UNKNOWN_OWNER_FIELD)
        .ok_or("unknown hidden-owner field was dropped")?;
    assert_eq!(
        decode_varint_from_bytes(owner_unknown.payload())?.0,
        UNKNOWN_OWNER_VALUE
    );
    Ok(())
}

#[test]
fn rewrite_is_local_to_selected_table_and_invalidates_only_root_previews() -> TestResult {
    let source = normal_package()?;
    let package = Package::from_bytes(&source)?;
    let second_model_before = model_payload_from_package(&source, 1)?;
    let second_info_before = info_payload(&source, 1)?;
    let sentinel_before = member_bytes(&source, "Data/sentinel.bin")?;
    let unselected_before = unselected_object_snapshot(&source, 0)?;
    let selected_non_target_before = selected_non_target_object_snapshot(&source, 0)?;
    let object_order_before = archive_object_order(&document_archive(&source)?)?;
    let commit = package
        .edit_body_table_hidden_axes(BodyTableSelector::name("Revenue"))?
        .set(HiddenAxes::new([AxisIndex::row(0), AxisIndex::column(3)])?)
        .commit()?;
    assert_eq!(commit.diagnostics().touched_components(), 1);
    assert_eq!(commit.diagnostics().deleted_previews(), PREVIEWS.len());
    assert!(commit.diagnostics().full_reparse_performed());
    let target = commit.package().exact_bytes();
    assert_eq!(model_payload_from_package(&target, 1)?, second_model_before);
    assert_eq!(info_payload(&target, 1)?, second_info_before);
    assert_eq!(member_bytes(&target, "Data/sentinel.bin")?, sentinel_before);
    let target_archive = document_archive(&target)?;
    assert_eq!(archive_object_order(&target_archive)?, object_order_before);
    for (identifier, before) in selected_non_target_before {
        let after = target_archive
            .object(identifier)
            .ok_or_else(|| format!("selected helper object {identifier} disappeared"))?;
        assert!(
            before.same_content_ignoring_offsets(after),
            "selected non-target object {identifier} or its metadata changed"
        );
    }
    for (identifier, before) in unselected_before {
        let after = target_archive
            .object(identifier)
            .ok_or_else(|| format!("unselected object {identifier} disappeared"))?;
        assert!(
            before.same_content_ignoring_offsets(after),
            "unselected object {identifier} or its archive metadata changed"
        );
    }
    let catalog = Catalog::from_bytes(&target, Default::default())?;
    for preview in PREVIEWS {
        assert!(catalog.iter().all(|entry| entry.name() != preview));
    }
    for preview in NONCANONICAL_PREVIEWS {
        assert!(
            catalog.iter().any(|entry| entry.name() == preview),
            "non-canonical preview-like member {preview} was removed"
        );
    }
    Ok(())
}

#[test]
fn selected_object_retains_noncanonical_header_while_payload_framing_changes_locally() -> TestResult
{
    let source = with_noncanonical_model_header(&normal_package()?, 0)?;
    let source_header = object_header_bytes(&source, table_model(0))?;
    let source_header_view =
        WireView::parse(&source_header, litchi_iwa_common::WireLimits::DEFAULT)?;
    assert!(
        source_header_view
            .fields()
            .any(|field| field.number() == UNKNOWN_LENGTH_FIELD)
    );
    let source_object = document_archive(&source)?
        .object(table_model(0))
        .ok_or("missing selected model")?
        .clone();

    let package = Package::from_bytes(&source)?;
    let commit = package
        .edit_body_table_hidden_axes(0usize)?
        .set(HiddenAxes::new([
            AxisIndex::row(0),
            AxisIndex::row(1),
            AxisIndex::row(2),
            AxisIndex::row(3),
            AxisIndex::column(0),
            AxisIndex::column(1),
            AxisIndex::column(2),
            AxisIndex::column(3),
        ])?)
        .commit()?;
    let target = commit.package().exact_bytes();
    let target_header = object_header_bytes(&target, table_model(0))?;
    let target_header_view =
        WireView::parse(&target_header, litchi_iwa_common::WireLimits::DEFAULT)?;
    let retained = target_header_view
        .fields()
        .find(|field| field.number() == UNKNOWN_LENGTH_FIELD)
        .ok_or("selected object's retained header field was dropped")?;
    assert_eq!(decode_varint_from_bytes(retained.payload())?.0, 0xdecafbad,);
    let target_archive = document_archive(&target)?;
    let target_object = target_archive
        .object(table_model(0))
        .ok_or("missing rewritten selected model")?;
    assert_eq!(
        target_object.archive_info.identifier,
        source_object.archive_info.identifier
    );
    assert_eq!(target_object.header_length, source_object.header_length);
    assert_ne!(
        target_object.data_length, source_object.data_length,
        "the selected payload framing should reflect the changed owner"
    );
    Ok(())
}

#[test]
fn output_and_wire_limits_reject_before_publication() -> TestResult {
    let source = without_previews(&normal_package()?)?;
    let package = Package::from_bytes(&source)?;
    // Native Pages does not synthesize a hidden-state owner for an otherwise
    // valid table.  Use the existing owner on table 0 when exercising output
    // growth and the output-byte limit.
    let requested = HiddenAxes::new([
        AxisIndex::row(0),
        AxisIndex::row(1),
        AxisIndex::row(2),
        AxisIndex::row(3),
        AxisIndex::column(0),
        AxisIndex::column(1),
        AxisIndex::column(2),
        AxisIndex::column(3),
    ])?;
    let unrestricted = package
        .edit_body_table_hidden_axes(0usize)?
        .set(requested.clone())
        .commit()?;
    let target = unrestricted.package().exact_bytes();
    assert!(
        target.len() > source.len(),
        "rewriting existing hidden-state ownership should grow the package"
    );
    assert_eq!(
        unrestricted.diagnostics().deleted_previews(),
        0,
        "a source with no canonical previews has nothing lifecycle-owned to delete"
    );

    let partial_source = without_preview_subset(&normal_package()?, &PREVIEWS[1..])?;
    let partial = Package::from_bytes(&partial_source)?;
    let partial_commit = partial
        .edit_body_table_hidden_axes(0usize)?
        .set(requested.clone())
        .commit()?;
    assert_eq!(partial_commit.diagnostics().deleted_previews(), 1);
    let partial_catalog =
        Catalog::from_bytes(&partial_commit.package().exact_bytes(), Default::default())?;
    assert!(
        partial_catalog
            .iter()
            .all(|entry| entry.name() != PREVIEWS[0])
    );
    for preview in NONCANONICAL_PREVIEWS {
        assert!(partial_catalog.iter().any(|entry| entry.name() == preview));
    }
    let bounded = Limits::new(
        u64::try_from(source.len())?,
        32,
        1024 * 1024,
        1024 * 1024,
        1024 * 1024,
    )?;
    let bounded_package = Package::from_bytes_with_options(
        &source,
        litchi_pages::OpenOptions::new().__archive_limits(bounded),
    )?;
    let before = bounded_package.exact_bytes();
    let result = bounded_package
        .edit_body_table_hidden_axes(0usize)?
        .set(requested.clone())
        .commit();
    assert!(matches!(result, Err(Error::Limit { .. })));
    assert_eq!(bounded_package.exact_bytes(), before);

    let normal_source = normal_package()?;
    let mut successful_fields = None;
    for fields in 1..=4_096 {
        let archive_limits = litchi_iwa_core::Limits::default().with_header_fields(fields)?;
        let limits = Limits::default().with_archive_limits(archive_limits)?;
        match Package::from_bytes_with_options(
            &normal_source,
            litchi_pages::OpenOptions::new().__archive_limits(limits),
        ) {
            Ok(package) => {
                let result = package
                    .edit_body_table_hidden_axes(0usize)
                    .map(|edit| edit.set(requested.clone()))
                    .and_then(|edit| edit.commit());
                if result.is_ok() {
                    successful_fields = Some(fields);
                    break;
                }
            },
            Err(error) => {
                assert!(
                    is_package_limit_error(&error),
                    "unexpected header-field preflight error: {error:?}"
                );
            },
        }
    }
    let exact_fields =
        successful_fields.ok_or("no finite hidden-axis wire limit boundary was observed")?;
    assert!(exact_fields > 1);
    let archive_limits = litchi_iwa_core::Limits::default().with_header_fields(exact_fields - 1)?;
    let limits = Limits::default().with_archive_limits(archive_limits)?;
    match Package::from_bytes_with_options(
        &normal_source,
        litchi_pages::OpenOptions::new().__archive_limits(limits),
    ) {
        Ok(package) => {
            let before = package.exact_bytes();
            let result = package
                .edit_body_table_hidden_axes(0usize)
                .map(|edit| edit.set(requested.clone()))
                .and_then(|edit| edit.commit());
            assert!(matches!(result, Err(Error::Limit { .. })));
            assert_eq!(package.exact_bytes(), before);
        },
        Err(error) => {
            assert!(
                is_package_limit_error(&error),
                "unexpected below-boundary preflight error: {error:?}"
            );
        },
    }
    Ok(())
}

#[test]
fn public_hidden_axis_transactions_are_send_sync_debug_and_redacted() -> TestResult {
    fn assert_send_sync_debug<T: Send + Sync + std::fmt::Debug>() {}

    fn assert_redacted(output: &str) {
        // Public Debug/Display output may report semantic state counts and
        // booleans, but it must not become a second package-inspection API.
        for forbidden in [
            DOCUMENT_MEMBER,
            "Data/sentinel.bin",
            "preview.jpg",
            "untouched-sentinel",
            "Revenue",
            "Costs",
            "fingerprint",
            "Row(0)",
            "Row(1)",
            "Column(2)",
            "Column(3)",
            "row 0",
            "row 1",
            "column 2",
            "column 3",
            // Native fixture identifiers and UUID words.  These are
            // intentionally distinct from the small count diagnostics.
            "300",
            "400",
            "500",
            "600",
            "700",
            "12292",
            "12296",
            "12299",
            "256",
        ] {
            assert!(
                !output.contains(forbidden),
                "public hidden-axis output leaked {forbidden:?}: {output}"
            );
        }
    }

    assert_send_sync_debug::<Package>();
    assert_send_sync_debug::<AxisIndex>();
    assert_send_sync_debug::<HiddenAxes>();
    assert_send_sync_debug::<litchi_pages::table::hidden_axes::transaction::Edit<'static>>();
    assert_send_sync_debug::<litchi_pages::table::hidden_axes::transaction::Patch>();
    assert_send_sync_debug::<litchi_pages::table::hidden_axes::transaction::Commit>();
    assert_send_sync_debug::<litchi_pages::table::hidden_axes::transaction::Diagnostics>();
    assert_send_sync_debug::<Error>();
    assert_send_sync_debug::<BodyTableHiddenAxesLimitKind>();

    let package = Package::from_bytes(&normal_package()?)?;
    let mut edit = package.edit_body_table_hidden_axes(0usize)?;
    let path = edit.path()?;
    assert_redacted(&format!("{path:?}"));
    assert_redacted(&format!("{edit:?}"));
    let commit = edit.set(HiddenAxes::new([AxisIndex::row(0)])?).commit()?;
    assert_redacted(&format!("{:?}", commit.patch().path()));
    assert_redacted(&format!("{:?}", commit.patch()));
    assert_redacted(&format!("{:?}", commit.patch().inverse()));
    assert_redacted(&format!("{commit:?}"));
    assert_redacted(&format!("{:?}", commit.diagnostics()));
    for error in [
        Error::Refused(litchi_pages::table::hidden_axes::transaction::Refusal::TableNotFound),
        Error::Refused(litchi_pages::table::hidden_axes::transaction::Refusal::TableLocked),
        Error::PatchConflict,
        Error::Limit {
            kind: BodyTableHiddenAxesLimitKind::WireBytes,
            observed: 17,
            maximum: 23,
        },
        Error::Allocation { amount: 5 },
    ] {
        assert_redacted(&format!("{error:?}"));
        assert_redacted(&error.to_string());
    }
    Ok(())
}

#[test]
fn cloned_packages_are_copy_on_write_and_safe_for_concurrent_reads_and_edits() -> TestResult {
    let source = normal_package()?;
    let package = Arc::new(Package::from_bytes(&source)?);
    let source_before = package.exact_bytes();
    let mut handles = Vec::new();
    for (thread_index, requested) in [
        HiddenAxes::new([AxisIndex::row(0)])?,
        HiddenAxes::new([AxisIndex::column(0)])?,
        HiddenAxes::new([AxisIndex::row(3), AxisIndex::column(3)])?,
        HiddenAxes::empty(),
    ]
    .into_iter()
    .enumerate()
    {
        let package = Arc::clone(&package);
        let requested_is_empty = requested.is_empty();
        let expected = requested.clone();
        handles.push(thread::spawn(move || {
            let selector = if thread_index % 2 == 0 {
                0usize
            } else {
                1usize
            };
            let _ = package
                .body_table_hidden_axes(selector)
                .expect("concurrent hidden-axis read succeeds");
            let edit = package
                .edit_body_table_hidden_axes(selector)
                .expect("concurrent hidden-axis edit opens")
                .set(requested);
            if selector == 1 {
                let result = edit.commit();
                if requested_is_empty {
                    assert!(
                        matches!(&result, Ok(commit) if commit.patch().is_noop()),
                        "an unchanged absent-owner edit must be a no-op: {result:?}"
                    );
                    package.exact_bytes()
                } else {
                    let commit = result.expect("valid absent-owner creation publishes");
                    assert_eq!(
                        commit
                            .package()
                            .body_table_hidden_axes(selector)
                            .expect("created hidden-axis state reads back"),
                        expected
                    );
                    commit.package().exact_bytes()
                }
            } else {
                edit.commit()
                    .expect("existing-owner edit publishes")
                    .package()
                    .exact_bytes()
            }
        }));
    }
    for handle in handles {
        let result = handle.join().expect("concurrent hidden-axis edit panicked");
        assert!(!result.is_empty());
    }
    assert_eq!(package.exact_bytes(), source_before);

    // A second immutable owner observes the same source after another owner
    // publishes a candidate, proving that edits use COW package state.
    let clone = (*package).clone();
    let candidate = clone
        .edit_body_table_hidden_axes(0usize)?
        .set(HiddenAxes::new([AxisIndex::row(2)])?)
        .commit()?;
    assert_eq!(package.exact_bytes(), source_before);
    assert_ne!(candidate.package().exact_bytes(), source_before);
    Ok(())
}

fn rewrite_uid_map(
    package: &[u8],
    index: usize,
    map: tst::ColumnRowUidMapArchive,
) -> TestResult<Vec<u8>> {
    rewrite_document_archive(package, |archive| {
        let map_object = archive
            .object_mut(table_uid_map(index))
            .ok_or("missing UID map")?;
        let message = map_object
            .messages
            .iter_mut()
            .find(|message| message.type_ == UID_MAP_MESSAGE_TYPE)
            .ok_or("missing UID-map message")?;
        message.data = map.encode_to_vec();
        Ok(())
    })
}

fn creation_uuid_candidates(package: &[u8], index: usize) -> TestResult<[tsp::Uuid; 2]> {
    let formula_owner = tsce::FormulaOwnerDependenciesArchive::decode_from_slice(
        document_archive(package)?
            .object(table_formula_owner(index))
            .ok_or("missing formula-owner object")?
            .messages
            .iter()
            .find(|message| message.type_ == FORMULA_OWNER_MESSAGE_TYPE)
            .ok_or("missing formula-owner message")?
            .data
            .as_slice(),
    )?;
    let active = tsp::Uuid {
        lower: formula_owner
            .formula_owner_uid
            .lower
            .checked_add(4)
            .ok_or("formula-owner UUID overflow")?,
        upper: formula_owner.formula_owner_uid.upper,
    };
    let column_extent = tsp::Uuid {
        lower: active.lower.checked_add(7).ok_or("active UUID overflow")?,
        upper: active.upper,
    };
    Ok([active, column_extent])
}

fn unselected_uid_map_with_creation_uuid(
    package: &[u8],
    map_index: usize,
    selected_index: usize,
    column: bool,
) -> TestResult<Vec<u8>> {
    let [active, column_extent] = creation_uuid_candidates(package, selected_index)?;
    let replacement = if column { column_extent } else { active };
    let mut map = tst::ColumnRowUidMapArchive::decode_from_slice(
        document_archive(package)?
            .object(table_uid_map(map_index))
            .ok_or("missing UID map")?
            .messages
            .iter()
            .find(|message| message.type_ == UID_MAP_MESSAGE_TYPE)
            .ok_or("missing UID-map message")?
            .data
            .as_slice(),
    )?;
    if column {
        *map.sorted_column_uids
            .last_mut()
            .ok_or("empty column UID map")? = replacement;
    } else {
        *map.sorted_row_uids.last_mut().ok_or("empty row UID map")? = replacement;
    }
    rewrite_uid_map(package, map_index, map)
}

fn rewrite_model(
    package: &[u8],
    index: usize,
    mutate: impl FnOnce(&mut tst::TableModelArchive),
) -> TestResult<Vec<u8>> {
    rewrite_document_archive(package, |archive| {
        let model = archive
            .object_mut(table_model(index))
            .ok_or("missing table model")?;
        let message = model
            .messages
            .iter_mut()
            .find(|message| message.type_ == TABLE_MODEL_MESSAGE_TYPE)
            .ok_or("missing table-model message")?;
        let mut decoded = tst::TableModelArchive::decode_from_slice(message.data.as_slice())?;
        mutate(&mut decoded);
        let mut payload = decoded.encode_to_vec();
        litchi_iwa_common::wire::append_varint_field(
            &mut payload,
            UNKNOWN_MODEL_FIELD,
            UNKNOWN_MODEL_VALUE,
        )?;
        message.data = payload;
        Ok(())
    })
}

fn rewrite_model_metadata(
    package: &[u8],
    index: usize,
    mutate: impl FnOnce(&mut ArchiveObject, usize) -> TestResult<()>,
) -> TestResult<Vec<u8>> {
    rewrite_document_archive(package, |archive| {
        let model = archive
            .object_mut(table_model(index))
            .ok_or("missing table model")?;
        let message_index = model
            .messages
            .iter()
            .position(|message| message.type_ == TABLE_MODEL_MESSAGE_TYPE)
            .ok_or("missing table-model message")?;
        mutate(model, message_index)
    })
}

fn rewrite_info_metadata(
    package: &[u8],
    index: usize,
    mutate: impl FnOnce(&mut ArchiveObject, usize) -> TestResult<()>,
) -> TestResult<Vec<u8>> {
    rewrite_document_archive(package, |archive| {
        let info = archive
            .object_mut(table_drawable(index))
            .ok_or("missing table info")?;
        let message_index = info
            .messages
            .iter()
            .position(|message| message.type_ == TABLE_INFO_MESSAGE_TYPE)
            .ok_or("missing table-info message")?;
        mutate(info, message_index)
    })
}

fn remove_model_map_field(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_model_metadata(package, index, |model, message_index| {
        let info = &mut model.archive_info.message_infos[message_index];
        info.field_infos
            .retain(|field| field.path.as_slice() != [46]);
        Ok(())
    })
}

fn remove_model_map_payload_field(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    let payload = model_payload_from_package(package, index)?;
    rewrite_model_payload(package, index, remove_first_raw_field(&payload, 46)?)
}

fn wrong_model_map_field_path(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_model_metadata(package, index, |model, message_index| {
        let field = model.archive_info.message_infos[message_index]
            .field_infos
            .iter_mut()
            .find(|field| field.path.as_slice() == [46])
            .ok_or("missing model map field declaration")?;
        field.path =
            litchi_iwa_core::FieldPath::new(vec![47], litchi_iwa_core::Limits::default()).unwrap();
        Ok(())
    })
}

fn model_map_data_reference(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_model_metadata(package, index, |model, message_index| {
        model.archive_info.message_infos[message_index]
            .data_references
            .push(table_uid_map(index));
        Ok(())
    })
}

fn model_map_extra_aggregate_reference(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_model_metadata(package, index, |model, message_index| {
        model.archive_info.message_infos[message_index]
            .object_references
            .push(table_uid_map(index));
        Ok(())
    })
}

fn model_external_map_reference(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_model(package, index, |model| {
        model.base_column_row_uids = Some(external_reference(table_uid_map(index)));
    })
}

fn remove_info_map_field(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_info_metadata(package, index, |info, message_index| {
        let metadata = &mut info.archive_info.message_infos[message_index];
        metadata
            .field_infos
            .retain(|field| field.path.as_slice() != [6]);
        Ok(())
    })
}

/// Pages source-built table graphs retain the selected payload references in
/// the aggregate object list while omitting their field-local declarations.
/// Keep this fixture mutation scoped to the selected model/info pair so the
/// rooted body and every unrelated table continue to exercise the ordinary
/// ownership census.
fn source_built_aggregate_metadata(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    let package = rewrite_model_metadata(package, index, |model, message_index| {
        model.archive_info.message_infos[message_index]
            .field_infos
            .retain(|field| matches!(field.path.as_slice(), [34] | [35]));
        Ok(())
    })?;
    rewrite_info_metadata(&package, index, |info, message_index| {
        info.archive_info.message_infos[message_index]
            .field_infos
            .clear();
        Ok(())
    })
}

/// Keep an aggregate-only route's source shape, then add one contradictory
/// field-local declaration.  The focused reader must reject this rather than
/// treating an incorrect path as equivalent to an omitted declaration.
fn source_built_aggregate_metadata_conflict(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    let package = rewrite_model_metadata(package, index, |model, message_index| {
        let metadata = &mut model.archive_info.message_infos[message_index];
        metadata
            .field_infos
            .retain(|field| matches!(field.path.as_slice(), [34] | [35]));
        let mut field = FieldInfo::new(
            litchi_iwa_core::FieldPath::new(vec![47], litchi_iwa_core::Limits::default()).unwrap(),
            litchi_iwa_core::Limits::default(),
        )
        .unwrap();
        field.object_references.push(table_uid_map(index));
        metadata.field_infos.push(field);
        Ok(())
    })?;
    rewrite_info_metadata(&package, index, |info, message_index| {
        info.archive_info.message_infos[message_index]
            .field_infos
            .clear();
        Ok(())
    })
}

fn wrong_info_map_field_path(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_info_metadata(package, index, |info, message_index| {
        let field = info.archive_info.message_infos[message_index]
            .field_infos
            .iter_mut()
            .find(|field| field.path.as_slice() == [6])
            .ok_or("missing info map field declaration")?;
        field.path =
            litchi_iwa_core::FieldPath::new(vec![7], litchi_iwa_core::Limits::default()).unwrap();
        Ok(())
    })
}

fn info_map_data_reference(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_info_metadata(package, index, |info, message_index| {
        info.archive_info.message_infos[message_index]
            .data_references
            .push(table_uid_map(index));
        Ok(())
    })
}

fn info_map_extra_aggregate_reference(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_info_metadata(package, index, |info, message_index| {
        info.archive_info.message_infos[message_index]
            .object_references
            .push(table_uid_map(index));
        Ok(())
    })
}

fn info_external_map_reference(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_info_metadata(package, index, |info, message_index| {
        let payload = info.messages[message_index].data.as_slice();
        let mut decoded = tst::TableInfoArchive::decode_from_slice(payload)?;
        decoded.view_column_row_uids = Some(external_reference(table_uid_map(index)));
        info.messages[message_index].data = decoded.encode_to_vec();
        Ok(())
    })
}

fn disagreeing_info_map_reference(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    debug_assert_eq!(index, 1);
    rewrite_info_metadata(package, index, |info, message_index| {
        let mut decoded =
            tst::TableInfoArchive::decode_from_slice(info.messages[message_index].data.as_slice())?;
        decoded.view_column_row_uids = Some(reference(table_uid_map(0)));
        info.messages[message_index].data = decoded.encode_to_vec();
        let metadata = &mut info.archive_info.message_infos[message_index];
        for identifier in &mut metadata.object_references {
            if *identifier == table_uid_map(index) {
                *identifier = table_uid_map(0);
            }
        }
        for field in &mut metadata.field_infos {
            if field.path.as_slice() == [6] {
                field.object_references = vec![table_uid_map(0)];
            }
        }
        Ok(())
    })
}

fn disagreeing_model_map_reference(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    debug_assert_eq!(index, 1);
    rewrite_model_metadata(package, index, |model, message_index| {
        let payload = model.messages[message_index].data.as_slice();
        let mut decoded = tst::TableModelArchive::decode_from_slice(payload)?;
        decoded.base_column_row_uids = Some(reference(table_uid_map(0)));
        model.messages[message_index].data = decoded.encode_to_vec();
        let metadata = &mut model.archive_info.message_infos[message_index];
        for identifier in &mut metadata.object_references {
            if *identifier == table_uid_map(index) {
                *identifier = table_uid_map(0);
            }
        }
        for field in &mut metadata.field_infos {
            if field.path.as_slice() == [46] {
                field.object_references = vec![table_uid_map(0)];
            }
        }
        Ok(())
    })
}

fn rewrite_object_metadata(
    package: &[u8],
    identifier: u64,
    message_type: u32,
    mutate: impl FnOnce(&mut ArchiveObject, usize) -> TestResult<()>,
) -> TestResult<Vec<u8>> {
    rewrite_document_archive(package, |archive| {
        let object = archive
            .object_mut(identifier)
            .ok_or_else(|| format!("missing object {identifier}"))?;
        let message_index = object
            .messages
            .iter()
            .position(|message| message.type_ == message_type)
            .ok_or_else(|| format!("missing message type {message_type}"))?;
        mutate(object, message_index)
    })
}

fn rewrite_native_object_metadata(
    package: &[u8],
    identifier: u64,
    message_type: u32,
    mutate: impl FnOnce(&mut ArchiveObject, usize) -> TestResult<()>,
) -> TestResult<Vec<u8>> {
    rewrite_native_archive(package, |archive| {
        let object = archive
            .object_mut(identifier)
            .ok_or_else(|| format!("missing native object {identifier}"))?;
        let message_index = object
            .messages
            .iter()
            .position(|message| message.type_ == message_type)
            .ok_or_else(|| format!("missing native message type {message_type}"))?;
        mutate(object, message_index)
    })
}

fn native_model_filter_field_mismatch(package: &[u8]) -> TestResult<Vec<u8>> {
    rewrite_native_object_metadata(
        package,
        NATIVE_TABLE_MODEL_IDENTIFIER,
        TABLE_MODEL_MESSAGE_TYPE,
        |object, message_index| {
            let field = object.archive_info.message_infos[message_index]
                .field_infos
                .iter_mut()
                .find(|field| field.path.as_slice() == [70])
                .ok_or("missing native hidden-state-owner metadata")?;
            let reference = field
                .object_references
                .first_mut()
                .ok_or("native filter field has no object reference")?;
            *reference = NATIVE_TABLE_MODEL_IDENTIFIER;
            Ok(())
        },
    )
}

fn native_model_filter_aggregate_duplicate(package: &[u8]) -> TestResult<Vec<u8>> {
    rewrite_native_object_metadata(
        package,
        NATIVE_TABLE_MODEL_IDENTIFIER,
        TABLE_MODEL_MESSAGE_TYPE,
        |object, message_index| {
            let info = &mut object.archive_info.message_infos[message_index];
            info.object_references.push(NATIVE_COLUMN_FILTER_IDENTIFIER);
            Ok(())
        },
    )
}

fn native_model_filter_aggregate_missing(package: &[u8]) -> TestResult<Vec<u8>> {
    rewrite_native_object_metadata(
        package,
        NATIVE_TABLE_MODEL_IDENTIFIER,
        TABLE_MODEL_MESSAGE_TYPE,
        |object, message_index| {
            object.archive_info.message_infos[message_index]
                .object_references
                .retain(|identifier| *identifier != NATIVE_COLUMN_FILTER_IDENTIFIER);
            Ok(())
        },
    )
}

fn native_model_filter_metadata_unsorted(package: &[u8]) -> TestResult<Vec<u8>> {
    rewrite_native_object_metadata(
        package,
        NATIVE_TABLE_MODEL_IDENTIFIER,
        TABLE_MODEL_MESSAGE_TYPE,
        |object, message_index| {
            let references =
                &mut object.archive_info.message_infos[message_index].object_references;
            let position = references
                .iter()
                .position(|identifier| *identifier == NATIVE_COLUMN_FILTER_IDENTIFIER)
                .ok_or("missing native column filter reference")?;
            let reference = references.remove(position);
            references.insert(0, reference);
            Ok(())
        },
    )
}

fn native_model_filter_wrong_path(package: &[u8]) -> TestResult<Vec<u8>> {
    rewrite_native_object_metadata(
        package,
        NATIVE_TABLE_MODEL_IDENTIFIER,
        TABLE_MODEL_MESSAGE_TYPE,
        |object, message_index| {
            let field = object.archive_info.message_infos[message_index]
                .field_infos
                .iter_mut()
                .find(|field| field.path.as_slice() == [70])
                .ok_or("missing native hidden-state-owner metadata")?;
            field.path =
                litchi_iwa_core::FieldPath::new(vec![71], litchi_iwa_core::Limits::default())
                    .unwrap();
            Ok(())
        },
    )
}

fn native_model_filter_unrelated_data_reference(package: &[u8]) -> TestResult<Vec<u8>> {
    rewrite_native_object_metadata(
        package,
        NATIVE_TABLE_MODEL_IDENTIFIER,
        TABLE_MODEL_MESSAGE_TYPE,
        |object, message_index| {
            let field = object.archive_info.message_infos[message_index]
                .field_infos
                .iter_mut()
                .find(|field| field.path.as_slice() == [70])
                .ok_or("missing native hidden-state-owner metadata")?;
            field.data_references.push(NATIVE_TABLE_MODEL_IDENTIFIER);
            Ok(())
        },
    )
}

fn native_formula_owner_version_mismatch(package: &[u8]) -> TestResult<Vec<u8>> {
    rewrite_native_object_metadata(
        package,
        NATIVE_FORMULA_OWNER_IDENTIFIER,
        FORMULA_OWNER_MESSAGE_TYPE,
        |object, message_index| {
            object.archive_info.message_infos[message_index].versions = vec![1, 0, 5].into();
            Ok(())
        },
    )
}

fn native_model_filter_data_alias_at_unrelated_path(package: &[u8]) -> TestResult<Vec<u8>> {
    rewrite_native_object_metadata(
        package,
        NATIVE_TABLE_MODEL_IDENTIFIER,
        TABLE_MODEL_MESSAGE_TYPE,
        |object, message_index| {
            let info = &mut object.archive_info.message_infos[message_index];
            let filter = *info
                .field_infos
                .iter()
                .find(|field| field.path.as_slice() == [70])
                .and_then(|field| field.object_references.first())
                .ok_or("missing native filter reference")?;
            let mut alias = FieldInfo::new(
                litchi_iwa_core::FieldPath::new(vec![71], litchi_iwa_core::Limits::default())
                    .unwrap(),
                litchi_iwa_core::Limits::default(),
            )
            .unwrap();
            alias.data_references.push(filter);
            info.field_infos.push(alias);
            Ok(())
        },
    )
}

fn native_formula_owner_unrelated_metadata(package: &[u8]) -> TestResult<Vec<u8>> {
    rewrite_native_object_metadata(
        package,
        NATIVE_FORMULA_OWNER_IDENTIFIER,
        FORMULA_OWNER_MESSAGE_TYPE,
        |object, message_index| {
            object.archive_info.message_infos[message_index]
                .object_references
                .push(NATIVE_TABLE_MODEL_IDENTIFIER);
            Ok(())
        },
    )
}

fn native_nonempty_hidden_state(package: &[u8]) -> TestResult<Vec<u8>> {
    let payload = native_object_message_payload(
        package,
        NATIVE_TABLE_MODEL_IDENTIFIER,
        TABLE_MODEL_MESSAGE_TYPE,
    )?;
    let state = tst::hidden_state_extent_archive::RowOrColumnState {
        row_or_column_uid: uuid(0xffff, 0xffff),
        user_hidden: Some(true),
        ..tst::hidden_state_extent_archive::RowOrColumnState::default()
    }
    .encode_to_vec();
    let mut raw_state = Vec::new();
    append_message_field(&mut raw_state, 2, &state)?;
    let payload = insert_raw_after_nested_path(&payload, &[70, 2, 3], 1, &raw_state)?;
    rewrite_native_model_payload(package, payload)
}

fn rewrite_formula_owner_payload(
    package: &[u8],
    index: usize,
    mutate: impl FnOnce(&mut tsce::FormulaOwnerDependenciesArchive),
) -> TestResult<Vec<u8>> {
    rewrite_document_archive(package, |archive| {
        let object = archive
            .object_mut(table_formula_owner(index))
            .ok_or("missing formula-owner object")?;
        let message = object
            .messages
            .iter_mut()
            .find(|message| message.type_ == FORMULA_OWNER_MESSAGE_TYPE)
            .ok_or("missing formula-owner message")?;
        let mut decoded =
            tsce::FormulaOwnerDependenciesArchive::decode_from_slice(message.data.as_slice())?;
        mutate(&mut decoded);
        message.data = decoded.encode_to_vec();
        Ok(())
    })
}

fn rewrite_hidden_formula_owner_payload(
    package: &[u8],
    identifier: u64,
    mutate: impl FnOnce(&mut tst::HiddenStateFormulaOwnerArchive),
) -> TestResult<Vec<u8>> {
    rewrite_object_payload(
        package,
        identifier,
        HIDDEN_STATE_FORMULA_OWNER_MESSAGE_TYPE,
        |data| {
            let mut decoded = tst::HiddenStateFormulaOwnerArchive::decode_from_slice(data)?;
            mutate(&mut decoded);
            Ok(decoded.encode_to_vec())
        },
    )
}

fn rewrite_filter_set_payload(
    package: &[u8],
    identifier: u64,
    mutate: impl FnOnce(&mut tst::FilterSetArchive),
) -> TestResult<Vec<u8>> {
    rewrite_object_payload(package, identifier, FILTER_SET_MESSAGE_TYPE, |data| {
        let mut decoded = tst::FilterSetArchive::decode_from_slice(data)?;
        mutate(&mut decoded);
        Ok(decoded.encode_to_vec())
    })
}

fn rewrite_object_payload(
    package: &[u8],
    identifier: u64,
    message_type: u32,
    mutate: impl FnOnce(&[u8]) -> TestResult<Vec<u8>>,
) -> TestResult<Vec<u8>> {
    rewrite_document_archive(package, |archive| {
        let object = archive
            .object_mut(identifier)
            .ok_or_else(|| format!("missing object {identifier}"))?;
        let message = object
            .messages
            .iter_mut()
            .find(|message| message.type_ == message_type)
            .ok_or_else(|| format!("missing message type {message_type}"))?;
        message.data = mutate(&message.data)?;
        Ok(())
    })
}

fn formula_owner_owner_kind(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_formula_owner_payload(package, index, |owner| owner.owner_kind = Some(1))
}

fn formula_owner_base_uid(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_formula_owner_payload(package, index, |owner| {
        owner.base_owner_uid = Some(uuid(0x9000, 0x9001));
    })
}

fn formula_owner_cell_dependencies(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_formula_owner_payload(package, index, |owner| {
        owner.cell_dependencies = Some(tsce::CellDependenciesExpandedArchive::default());
    })
}

fn source_built_kind_one_formula_owner(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_formula_owner_payload(package, index, |owner| {
        owner.owner_kind = Some(1);
        owner.cell_dependencies = Some(tsce::CellDependenciesExpandedArchive::default());
        owner.range_dependencies = Some(tsce::RangeDependenciesArchive::default());
        owner.volatile_dependencies = Some(tsce::VolatileDependenciesExpandedArchive {
            volatile_time_cells: Some(tsce::CellCoordSetArchive::default()),
            volatile_random_cells: Some(tsce::CellCoordSetArchive::default()),
            volatile_locale_cells: Some(tsce::CellCoordSetArchive::default()),
            volatile_sheet_table_name_cells: Some(tsce::CellCoordSetArchive::default()),
            volatile_remote_data_cells: Some(tsce::CellCoordSetArchive::default()),
            volatile_geometry_cell_refs: Some(tsce::InternalCellRefSetArchive::default()),
        });
        owner.spanning_column_dependencies =
            Some(tsce::SpanningDependenciesExpandedArchive::default());
        owner.spanning_row_dependencies =
            Some(tsce::SpanningDependenciesExpandedArchive::default());
        owner.whole_owner_dependencies = Some(tsce::WholeOwnerDependenciesExpandedArchive {
            dependent_cells: Some(tsce::InternalCellRefSetArchive::default()),
        });
        owner.cell_errors = Some(tsce::CellErrorsArchive::default());
        owner.tiled_cell_dependencies = Some(tsce::CellDependenciesTiledArchive::default());
        owner.uuid_references = Some(tsce::UuidReferencesArchive::default());
        owner.tiled_range_dependencies = Some(tsce::RangeDependenciesTiledArchive::default());
        owner.spill_range_sizes = Some(tsce::CellSpillSizesArchive::default());
    })
}

fn source_built_kind_one_formula_owner_with_nonempty_dependency(
    package: &[u8],
    index: usize,
) -> TestResult<Vec<u8>> {
    rewrite_formula_owner_payload(package, index, |owner| {
        owner.owner_kind = Some(1);
        owner.cell_dependencies = Some(tsce::CellDependenciesExpandedArchive {
            cell_record: vec![tsce::CellRecordExpandedArchive {
                column: 0,
                row: 0,
                ..tsce::CellRecordExpandedArchive::default()
            }],
        });
    })
}

fn formula_owner_range_dependencies(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_formula_owner_payload(package, index, |owner| {
        owner.range_dependencies = Some(tsce::RangeDependenciesArchive::default());
    })
}

fn formula_owner_uuid_references(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_formula_owner_payload(package, index, |owner| {
        owner.uuid_references = Some(tsce::UuidReferencesArchive::default());
    })
}

fn formula_owner_external_reference(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_formula_owner_payload(package, index, |owner| {
        owner.formula_owner = Some(external_reference(table_drawable(index)));
    })
}

fn hidden_extent_external_filter_reference(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_model(package, index, |model| {
        if let Some(owner) = model.hidden_states_owner.as_mut()
            && let Some(active) = owner.hidden_states.first_mut()
        {
            active.row_hidden_state_extent.filter_set =
                Some(external_reference(table_filter_set(index, false)));
        }
    })
}

fn hidden_formula_owner_conflicting_cfuuid(package: &[u8], identifier: u64) -> TestResult<Vec<u8>> {
    rewrite_hidden_formula_owner_payload(package, identifier, |owner| {
        if let Some(owner_id) = owner.owner_id.as_mut() {
            owner_id.uuid_bytes = Some(vec![0; 16]);
        }
    })
}

fn hidden_formula_owner_bad_metadata(package: &[u8], identifier: u64) -> TestResult<Vec<u8>> {
    rewrite_object_metadata(
        package,
        identifier,
        HIDDEN_STATE_FORMULA_OWNER_MESSAGE_TYPE,
        |object, message_index| {
            object.archive_info.message_infos[message_index].diff_read_version = vec![1];
            Ok(())
        },
    )
}

fn filter_set_prepivot_rules(package: &[u8], identifier: u64) -> TestResult<Vec<u8>> {
    rewrite_filter_set_payload(package, identifier, |filter| {
        filter
            .filter_rules_prepivot
            .push(tst::FilterRulePrePivotArchive::default());
    })
}

fn filter_set_enabled_vector(package: &[u8], identifier: u64) -> TestResult<Vec<u8>> {
    rewrite_filter_set_payload(package, identifier, |filter| {
        filter.filter_enabled.push(true);
    })
}

fn filter_set_rules(package: &[u8], identifier: u64) -> TestResult<Vec<u8>> {
    rewrite_filter_set_payload(package, identifier, |filter| {
        filter.filter_rules.push(tst::FilterRuleArchive::default());
    })
}

fn filter_set_out_of_range_offset(package: &[u8], identifier: u64) -> TestResult<Vec<u8>> {
    rewrite_filter_set_payload(package, identifier, |filter| {
        filter.filter_offsets = vec![u32::MAX];
    })
}

fn formula_owner_bad_message_type(package: &[u8], identifier: u64) -> TestResult<Vec<u8>> {
    rewrite_object_metadata(
        package,
        identifier,
        FORMULA_OWNER_MESSAGE_TYPE,
        |object, message_index| {
            object.messages[message_index].type_ = FORMULA_OWNER_MESSAGE_TYPE + 1;
            Ok(())
        },
    )
}

fn formula_owner_message_info_type_mismatch(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    rewrite_raw_object_header(package, table_formula_owner(index), |source| {
        let mut replacement = Vec::new();
        litchi_iwa_common::wire::append_varint_field(
            &mut replacement,
            1,
            u64::from(FORMULA_OWNER_MESSAGE_TYPE + 1),
        )?;
        replace_first_raw_field_at_nested_path(source, &[2], 1, &replacement)
    })
}

fn formula_owner_message_info_length_mismatch(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    let payload_length = object_message_payload(
        package,
        table_formula_owner(index),
        FORMULA_OWNER_MESSAGE_TYPE,
    )?
    .len();
    rewrite_raw_object_header(package, table_formula_owner(index), |source| {
        let mut replacement = Vec::new();
        litchi_iwa_common::wire::append_varint_field(
            &mut replacement,
            3,
            u64::try_from(payload_length.saturating_add(1))?,
        )?;
        replace_first_raw_field_at_nested_path(source, &[2], 3, &replacement)
    })
}

fn formula_owner_bad_versions(package: &[u8], identifier: u64) -> TestResult<Vec<u8>> {
    rewrite_object_metadata(
        package,
        identifier,
        FORMULA_OWNER_MESSAGE_TYPE,
        |object, message_index| {
            object.archive_info.message_infos[message_index].versions = vec![2, 0, 0].into();
            Ok(())
        },
    )
}

fn formula_owner_bad_merge(package: &[u8], identifier: u64) -> TestResult<Vec<u8>> {
    rewrite_object_metadata(
        package,
        identifier,
        FORMULA_OWNER_MESSAGE_TYPE,
        |object, _| {
            object.archive_info.should_merge = Some(true);
            Ok(())
        },
    )
}

fn formula_owner_bad_base(package: &[u8], identifier: u64) -> TestResult<Vec<u8>> {
    rewrite_object_metadata(
        package,
        identifier,
        FORMULA_OWNER_MESSAGE_TYPE,
        |object, message_index| {
            object.archive_info.message_infos[message_index].base_message_index = Some(0);
            Ok(())
        },
    )
}

fn formula_owner_bad_diff(package: &[u8], identifier: u64) -> TestResult<Vec<u8>> {
    rewrite_object_metadata(
        package,
        identifier,
        FORMULA_OWNER_MESSAGE_TYPE,
        |object, message_index| {
            object.archive_info.message_infos[message_index].diff_field_path = Some(
                litchi_iwa_core::FieldPath::new(vec![1], litchi_iwa_core::Limits::default())
                    .unwrap(),
            );
            Ok(())
        },
    )
}

fn model_payload_from_package(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    Ok(document_archive(package)?
        .object(table_model(index))
        .ok_or("missing table model")?
        .messages
        .iter()
        .find(|message| message.type_ == TABLE_MODEL_MESSAGE_TYPE)
        .ok_or("missing table-model message")?
        .data
        .clone())
}

fn object_message_payload(package: &[u8], identifier: u64, type_: u32) -> TestResult<Vec<u8>> {
    Ok(document_archive(package)?
        .object(identifier)
        .ok_or_else(|| format!("missing object {identifier}"))?
        .messages
        .iter()
        .find(|message| message.type_ == type_)
        .ok_or_else(|| format!("missing message type {type_} in object {identifier}"))?
        .data
        .clone())
}

fn native_object_message_payload(
    package: &[u8],
    identifier: u64,
    type_: u32,
) -> TestResult<Vec<u8>> {
    let catalog = Catalog::from_bytes(package, Default::default())?;
    let entry = catalog
        .iter()
        .find(|entry| {
            SnappyStream::decompress(entry.data(), Default::default())
                .ok()
                .and_then(|bytes| Archive::parse(bytes.as_bytes(), Default::default()).ok())
                .is_some_and(|archive| archive.object(identifier).is_some())
        })
        .ok_or_else(|| format!("missing native object archive for {identifier}"))?;
    let decompressed = SnappyStream::decompress(entry.data(), Default::default())?.into_bytes();
    let archive = Archive::parse(&decompressed, Default::default())?;
    Ok(archive
        .object(identifier)
        .ok_or_else(|| format!("missing native object {identifier}"))?
        .messages
        .iter()
        .find(|message| message.type_ == type_)
        .ok_or_else(|| format!("missing native message type {type_}"))?
        .data
        .clone())
}

fn contains_field_at_path(source: &[u8], path: &[u32], number: u32) -> TestResult<bool> {
    let fields = raw_wire_fields(source)?;
    if path.is_empty() {
        return Ok(fields.iter().any(|field| field.number() == number));
    }
    let field = fields
        .iter()
        .find(|field| field.number() == path[0] && field.wire_type() == 2);
    field
        .map(|field| contains_field_at_path(field.payload(), &path[1..], number))
        .transpose()
        .map(|value| value.unwrap_or(false))
}

fn raw_fields_at_path(source: &[u8], path: &[u32], numbers: &[u32]) -> TestResult<Vec<Vec<u8>>> {
    if let Some((&head, tail)) = path.split_first() {
        let fields = raw_wire_fields(source)?;
        let field = fields
            .iter()
            .find(|field| field.number() == head && field.wire_type() == 2)
            .ok_or_else(|| format!("missing nested field path {path:?}"))?;
        return raw_fields_at_path(field.payload(), tail, numbers);
    }
    Ok(raw_wire_fields(source)?
        .iter()
        .filter(|field| numbers.contains(&field.number()))
        .map(|field| field.raw().to_vec())
        .collect())
}

fn unselected_object_snapshot(
    package: &[u8],
    index: usize,
) -> TestResult<Vec<(u64, ArchiveObject)>> {
    let selected = [
        table_attachment(index),
        table_drawable(index),
        table_model(index),
        table_uid_map(index),
        table_formula_owner(index),
        table_filter_set(index, true),
        table_filter_set(index, false),
        table_formula_object(index, true),
        table_formula_object(index, false),
    ];
    let mut objects = document_archive(package)?
        .objects
        .into_iter()
        .filter_map(|object| {
            let identifier = object.archive_info.identifier?;
            (!selected.contains(&identifier)).then_some((identifier, object))
        })
        .collect::<Vec<_>>();
    objects.sort_unstable_by_key(|(identifier, _)| *identifier);
    Ok(objects)
}

fn selected_non_target_object_snapshot(
    package: &[u8],
    index: usize,
) -> TestResult<Vec<(u64, ArchiveObject)>> {
    let selected = [
        table_attachment(index),
        table_uid_map(index),
        table_formula_owner(index),
        table_filter_set(index, true),
        table_filter_set(index, false),
        table_formula_object(index, true),
        table_formula_object(index, false),
    ];
    Ok(document_archive(package)?
        .objects
        .into_iter()
        .filter_map(|object| {
            let identifier = object.archive_info.identifier?;
            selected
                .contains(&identifier)
                .then_some((identifier, object))
        })
        .collect())
}

fn archive_object_order(archive: &Archive) -> TestResult<Vec<u64>> {
    archive
        .objects
        .iter()
        .map(|object| {
            object
                .archive_info
                .identifier
                .ok_or_else(|| "archive object is missing its identifier".into())
        })
        .collect()
}

fn info_payload(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    Ok(document_archive(package)?
        .object(table_drawable(index))
        .ok_or("missing table info")?
        .messages
        .iter()
        .find(|message| message.type_ == TABLE_INFO_MESSAGE_TYPE)
        .ok_or("missing table-info message")?
        .data
        .clone())
}

fn hidden_owner_payload_from_package(package: &[u8], index: usize) -> TestResult<Vec<u8>> {
    let payload = model_payload_from_package(package, index)?;
    Ok(
        WireView::parse(&payload, litchi_iwa_common::WireLimits::DEFAULT)?
            .fields()
            .find(|field| field.number() == 70)
            .ok_or("missing hidden-state owner")?
            .payload()
            .to_vec(),
    )
}

fn without_previews(package: &[u8]) -> TestResult<Vec<u8>> {
    without_preview_subset(package, &PREVIEWS)
}

fn without_preview_subset(package: &[u8], previews: &[&str]) -> TestResult<Vec<u8>> {
    Ok(
        Catalog::from_bytes(package, Default::default())?.reassemble_with_deletions_to_bytes(
            &[],
            previews,
            Limits::default(),
        )?,
    )
}

fn assert_rejected_without_mutation(
    package: &Package,
    result: Result<impl std::fmt::Debug, Error>,
    before: &[u8],
    case_index: usize,
) {
    assert!(
        result.is_err(),
        "malformed or unsupported graph was accepted (case {case_index}): {result:?}"
    );
    assert_eq!(package.exact_bytes(), before);
}

#[test]
fn native_profile_mixes_are_rejected_before_graph_admission() -> TestResult {
    let source = normal_package()?;
    let mixed = rewrite_model_metadata(&source, 0, |model, message_index| {
        model.archive_info.message_infos[message_index].versions = vec![3, 2, 10].into();
        Ok(())
    })?;
    let package = Package::from_bytes(&mixed)?;
    let before = package.exact_bytes();
    assert!(matches!(
        package.body_table_hidden_axes(0usize),
        Err(Error::InvalidSource)
    ));
    let mut edit = package.edit_body_table_hidden_axes(0usize)?;
    assert!(matches!(edit.before(), Err(Error::InvalidSource)));
    assert_eq!(package.exact_bytes(), before);
    Ok(())
}

#[test]
fn native_metadata_contradictions_remain_terminal() -> TestResult {
    let source = native_visible_package()?;
    for malformed in [
        native_model_filter_aggregate_duplicate(&source)?,
        native_model_filter_aggregate_missing(&source)?,
        native_model_filter_field_mismatch(&source)?,
        native_model_filter_wrong_path(&source)?,
        native_model_filter_unrelated_data_reference(&source)?,
        native_model_filter_data_alias_at_unrelated_path(&source)?,
        native_formula_owner_version_mismatch(&source)?,
        native_formula_owner_unrelated_metadata(&source)?,
    ] {
        let package = Package::from_bytes(&malformed)?;
        let before = package.exact_bytes();
        assert!(matches!(
            package.body_table_hidden_axes(0usize),
            Err(Error::InvalidSource)
        ));
        let mut edit = package.edit_body_table_hidden_axes(0usize)?;
        assert!(matches!(edit.before(), Err(Error::InvalidSource)));
        assert_eq!(package.exact_bytes(), before);
    }
    Ok(())
}

#[test]
fn native_unsorted_filter_metadata_preserves_qualified_read() -> TestResult {
    let source = native_visible_package()?;
    let unsorted = native_model_filter_metadata_unsorted(&source)?;
    let package = Package::from_bytes(&unsorted)?;
    assert_eq!(package.body_table_hidden_axes(0usize)?, HiddenAxes::empty());
    let noop = package
        .edit_body_table_hidden_axes(0usize)?
        .clear()
        .commit()?;
    assert!(noop.patch().is_noop());
    assert_eq!(noop.package().exact_bytes(), unsorted);
    Ok(())
}

#[test]
fn native_nonempty_hidden_state_is_not_admitted() -> TestResult {
    let source = native_visible_package()?;
    let malformed = native_nonempty_hidden_state(&source)?;
    let package = Package::from_bytes(&malformed)?;
    let before = package.exact_bytes();
    assert!(matches!(
        package.body_table_hidden_axes(0usize),
        Err(Error::InvalidSource)
    ));
    let mut edit = package.edit_body_table_hidden_axes(0usize)?;
    assert!(matches!(edit.before(), Err(Error::InvalidSource)));
    assert_eq!(package.exact_bytes(), before);
    Ok(())
}

#[test]
fn selectors_read_rows_columns_and_absence_without_collapsing_names() -> TestResult {
    let source = normal_package()?;
    let package = Package::from_bytes(&source)?;
    let expected = HiddenAxes::new([AxisIndex::row(1), AxisIndex::column(2)])?;

    // The first table resolves its UID map through TST.TableModelArchive's
    // base-column/row UID reference (field 46), not the optional table-info
    // view map (field 6).  Keep this assertion independent of the focused
    // hidden-axis reader so a fixture typo cannot mask an ownership bug.
    assert!(
        !WireView::parse(
            &info_payload(&source, 0)?,
            litchi_iwa_common::WireLimits::DEFAULT
        )?
        .fields()
        .any(|field| field.number() == 6)
    );
    let model_payload = model_payload_from_package(&source, 0)?;
    let model_wire = WireView::parse(&model_payload, litchi_iwa_common::WireLimits::DEFAULT)?;
    assert!(model_wire.fields().any(|field| field.number() == 46));
    let owner_field = model_wire
        .fields()
        .find(|field| field.number() == 70)
        .ok_or("missing native hidden-state owner")?;
    assert_eq!(owner_field.wire_type(), 2);
    assert_eq!(&owner_field.raw()[..2], &[0xb2, 0x04]);

    assert_eq!(package.body_table_hidden_axes(0usize)?, expected);
    assert_eq!(
        package.body_table_hidden_axes(BodyTableSelector::index(0))?,
        expected
    );
    assert_eq!(
        package.body_table_hidden_axes(BodyTableSelector::name("Revenue"))?,
        expected
    );
    assert_eq!(
        package.body_table_hidden_axes(BodyTableSelector::name("Costs"))?,
        HiddenAxes::empty()
    );
    assert!(matches!(
        package.body_table_hidden_axes(BodyTableSelector::name("Missing")),
        Err(Error::Refused(
            litchi_pages::table::hidden_axes::transaction::Refusal::TableNotFound
        ))
    ));
    assert!(matches!(
        package.body_table_hidden_axes(usize::MAX),
        Err(
            Error::Refused(litchi_pages::table::hidden_axes::transaction::Refusal::TableNotFound)
                | Error::Refused(
                    litchi_pages::table::hidden_axes::transaction::Refusal::AmbiguousSelector
                )
        )
    ));

    let ambiguous_source = synthetic_package(
        [
            TableOptions {
                user_hidden: true,
                ..TableOptions::default()
            },
            TableOptions::default(),
        ],
        ["Revenue", "Revenue"],
    )?;
    let ambiguous = Package::from_bytes(&ambiguous_source)?;
    assert!(matches!(
        ambiguous.body_table_hidden_axes(BodyTableSelector::name("Revenue")),
        Err(Error::Refused(
            litchi_pages::table::hidden_axes::transaction::Refusal::AmbiguousTableName
        ) | Error::Refused(
            litchi_pages::table::hidden_axes::transaction::Refusal::AmbiguousSelector
        ))
    ));
    Ok(())
}

#[test]
fn ownerless_creation_allows_repeated_hidden_owner_uuid_occurrences() -> TestResult {
    let source = synthetic_package(
        [
            TableOptions::default(),
            TableOptions {
                user_hidden: true,
                ..TableOptions::default()
            },
        ],
        ["Revenue", "Costs"],
    )?;
    let owner_payload = hidden_owner_payload_from_package(&source, 1)?;
    let owner = tst::HiddenStatesOwnerArchive::decode_from_slice(owner_payload.as_slice())?;
    let active = owner
        .hidden_states
        .first()
        .ok_or("existing hidden-state owner has no active state")?;
    // These aliases are the native identity relationship, not duplicate
    // records: owner, active state, and row extent intentionally share one
    // UUID while the column extent derives the sibling UUID.
    assert_eq!(owner.owner_uid, active.hidden_states_uid);
    assert_eq!(
        active.row_hidden_state_extent.hidden_state_extent_uid,
        active.hidden_states_uid
    );
    assert_ne!(
        active.column_hidden_state_extent.hidden_state_extent_uid,
        active.hidden_states_uid
    );

    let package = Package::from_bytes(&source)?;
    assert_eq!(package.body_table_hidden_axes(0usize)?, HiddenAxes::empty());
    assert_eq!(
        package.body_table_hidden_axes(1usize)?,
        HiddenAxes::new([AxisIndex::row(1), AxisIndex::column(2)])?
    );
    let requested = HiddenAxes::new([AxisIndex::row(0), AxisIndex::column(3)])?;
    let commit = package
        .edit_body_table_hidden_axes(0usize)?
        .set(requested.clone())
        .commit()?;
    assert_eq!(commit.diagnostics().touched_components(), 1);
    assert_eq!(commit.package().body_table_hidden_axes(0usize)?, requested);
    assert_eq!(
        commit.package().body_table_hidden_axes(1usize)?,
        HiddenAxes::new([AxisIndex::row(1), AxisIndex::column(2)])?
    );
    let restored = commit
        .package()
        .apply_body_table_hidden_axes(&commit.patch().inverse())?;
    assert_eq!(restored.package().exact_bytes(), source);
    Ok(())
}

#[test]
fn ownerless_creation_rejects_active_or_column_extent_uuid_in_unselected_map() -> TestResult {
    let base = synthetic_package(
        [TableOptions::default(), TableOptions::default()],
        ["Revenue", "Costs"],
    )?;
    let requested = HiddenAxes::new([AxisIndex::row(0)])?;
    for (column, label) in [(false, "active"), (true, "column extent")] {
        let source = unselected_uid_map_with_creation_uuid(&base, 1, 0, column)?;
        let package = Package::from_bytes(&source)?;
        // The replacement is a coherent map entry, so the unselected
        // ownerless table remains a valid readable graph before the edit.
        assert_eq!(package.body_table_hidden_axes(1usize)?, HiddenAxes::empty());
        let before = package.exact_bytes();
        let result = package
            .edit_body_table_hidden_axes(0usize)?
            .set(requested.clone())
            .commit();
        assert!(
            matches!(
                &result,
                Err(Error::Refused(
                    litchi_pages::table::hidden_axes::transaction::Refusal::UnsupportedDependency
                ))
            ),
            "{label} UUID collision in an unselected map was accepted: {result:?}"
        );
        assert_eq!(package.exact_bytes(), before);
    }
    Ok(())
}

#[test]
fn malformed_known_unselected_model_and_uid_map_fail_creation_atomically() -> TestResult {
    let base = synthetic_package(
        [TableOptions::default(), TableOptions::default()],
        ["Revenue", "Costs"],
    )?;
    let malformed_sources = [
        ("unselected model", overlong_known_row_count(&base, 1)?),
        ("unselected UID map", wrong_uid_map_lengths(&base, 1)?),
    ];
    let requested = HiddenAxes::new([AxisIndex::row(0)])?;
    for (label, source) in malformed_sources {
        let Ok(package) = Package::from_bytes(&source) else {
            // A package-wide ingress census may reject a malformed
            // unselected payload before the focused edit is opened.  That is
            // still the required fail-closed result.
            continue;
        };
        let before = package.exact_bytes();
        let result = package
            .edit_body_table_hidden_axes(0usize)
            .and_then(|edit| edit.set(requested.clone()).commit());
        assert!(
            matches!(&result, Err(Error::InvalidSource)),
            "malformed {label} payload was ignored during owner creation: {result:?}"
        );
        assert_eq!(package.exact_bytes(), before);
    }
    Ok(())
}

#[test]
fn ownerless_creation_rejects_unknown_or_missing_unselected_rooted_uid_map() -> TestResult {
    let base = synthetic_package(
        [TableOptions::default(), TableOptions::default()],
        ["Revenue", "Costs"],
    )?;
    let malformed_sources = [
        (
            "unknown UID-map message type",
            mismatched_uid_map_header_type(&base, 1)?,
        ),
        (
            "missing rooted UID map",
            remove_object(&base, table_uid_map(1))?,
        ),
    ];
    let requested = HiddenAxes::new([AxisIndex::row(0)])?;
    for (label, source) in malformed_sources {
        let Ok(package) = Package::from_bytes(&source) else {
            // A package-wide ingress census may reject the contradiction
            // before the focused edit is opened.  That is still fail-closed.
            continue;
        };
        let before = package.exact_bytes();
        let result = package
            .edit_body_table_hidden_axes(0usize)
            .and_then(|edit| edit.set(requested.clone()).commit());
        assert!(
            matches!(&result, Err(Error::InvalidSource)),
            "{label} was ignored during owner creation: {result:?}"
        );
        assert_eq!(package.exact_bytes(), before);
    }
    Ok(())
}

#[test]
fn source_built_aggregate_cross_component_owner_round_trips_and_is_local() -> TestResult {
    let base = synthetic_package(
        [
            TableOptions {
                user_hidden: true,
                ..TableOptions::default()
            },
            TableOptions::default(),
        ],
        ["Revenue", "Costs"],
    )?;
    // The source-built route keeps the selected model/info references in the
    // aggregate object lists and puts the kind-1 formula owner in the
    // CalculationEngine component.  This exercises the source-built
    // existing-owner shape while retaining the strict owner-creation gate.
    let aggregate = source_built_aggregate_metadata(&base, 0)?;
    let aggregate = source_built_kind_one_formula_owner(&aggregate, 0)?;
    let source = move_formula_owner_to_calculation_engine(&aggregate, 0)?;
    let package = Package::from_bytes(&source)?;
    assert_eq!(
        package.body_table_hidden_axes(BodyTableSelector::name("Revenue"))?,
        HiddenAxes::new([AxisIndex::row(1), AxisIndex::column(2)])?
    );

    let source_second_model = model_payload_from_package(&source, 1)?;
    let source_second_info = info_payload(&source, 1)?;
    let source_sentinel = member_bytes(&source, "Data/sentinel.bin")?;
    let requested = HiddenAxes::new([AxisIndex::row(0), AxisIndex::column(3)])?;
    let commit = package
        .edit_body_table_hidden_axes(BodyTableSelector::name("Revenue"))?
        .set(requested.clone())
        .commit()?;
    let target = commit.package().exact_bytes();
    assert_aggregate_rewrite_preserves_unselected_source(&source, &target, 0)?;
    assert_eq!(
        Package::from_bytes(&target)?.body_table_hidden_axes(0usize)?,
        requested
    );
    assert_eq!(model_payload_from_package(&target, 1)?, source_second_model);
    assert_eq!(info_payload(&target, 1)?, source_second_info);
    assert_eq!(member_bytes(&target, "Data/sentinel.bin")?, source_sentinel);

    let reopened = Package::from_bytes(&target)?;
    assert_eq!(reopened.body_table_hidden_axes(0usize)?, requested);
    let restored = commit
        .package()
        .apply_body_table_hidden_axes(&commit.patch().inverse())?;
    assert_eq!(restored.package().exact_bytes(), source);
    assert_eq!(
        restored.package().body_table_hidden_axes(0usize)?,
        HiddenAxes::new([AxisIndex::row(1), AxisIndex::column(2)])?
    );
    Ok(())
}

#[test]
fn source_built_aggregate_ownerless_creation_round_trips_and_is_local() -> TestResult {
    let base = synthetic_package(
        [TableOptions::default(), TableOptions::default()],
        ["Revenue", "Costs"],
    )?;
    let aggregate = source_built_aggregate_metadata(&base, 0)?;
    let aggregate = source_built_kind_one_formula_owner(&aggregate, 0)?;
    let source = move_formula_owner_to_calculation_engine(&aggregate, 0)?;
    let source = clear_calculation_engine_formula_owner_metadata(&source, 0)?;
    let package = Package::from_bytes(&source)?;
    assert_eq!(
        package.body_table_hidden_axes(BodyTableSelector::name("Revenue"))?,
        HiddenAxes::empty()
    );

    let source_second_model = model_payload_from_package(&source, 1)?;
    let source_second_info = info_payload(&source, 1)?;
    let source_sentinel = member_bytes(&source, "Data/sentinel.bin")?;
    let requested = HiddenAxes::new([AxisIndex::row(0), AxisIndex::column(3)])?;
    let commit = package
        .edit_body_table_hidden_axes(BodyTableSelector::name("Revenue"))?
        .set(requested.clone())
        .commit()?;
    let target = commit.package().exact_bytes();
    assert_aggregate_rewrite_preserves_unselected_source(&source, &target, 0)?;
    assert_eq!(
        Package::from_bytes(&target)?.body_table_hidden_axes(0usize)?,
        requested
    );
    assert_eq!(model_payload_from_package(&target, 1)?, source_second_model);
    assert_eq!(info_payload(&target, 1)?, source_second_info);
    assert_eq!(member_bytes(&target, "Data/sentinel.bin")?, source_sentinel);

    let reopened = Package::from_bytes(&target)?;
    assert_eq!(reopened.body_table_hidden_axes(0usize)?, requested);
    let restored = commit
        .package()
        .apply_body_table_hidden_axes(&commit.patch().inverse())?;
    assert_eq!(restored.package().exact_bytes(), source);
    assert_eq!(
        restored.package().body_table_hidden_axes(0usize)?,
        HiddenAxes::empty()
    );
    Ok(())
}

#[test]
fn source_built_aggregate_nonempty_dependency_creation_is_refused() -> TestResult {
    let base = synthetic_package(
        [TableOptions::default(), TableOptions::default()],
        ["Revenue", "Costs"],
    )?;
    let aggregate = source_built_aggregate_metadata(&base, 0)?;
    let aggregate = source_built_kind_one_formula_owner_with_nonempty_dependency(&aggregate, 0)?;
    let source = move_formula_owner_to_calculation_engine(&aggregate, 0)?;
    let source = clear_calculation_engine_formula_owner_metadata(&source, 0)?;
    let package = Package::from_bytes(&source)?;
    let before = package.exact_bytes();
    assert_eq!(
        package.body_table_hidden_axes(0usize)?,
        HiddenAxes::empty(),
        "read-only absence remains independent of the mutation owner proof"
    );
    let requested = HiddenAxes::new([AxisIndex::row(0)])?;
    let result = package
        .edit_body_table_hidden_axes(0usize)
        .and_then(|edit| edit.set(requested).commit());
    assert!(
        matches!(
            &result,
            Err(Error::Refused(
                litchi_pages::table::hidden_axes::transaction::Refusal::UnsupportedDependency
            ) | Error::InvalidSource)
        ),
        "non-empty source-built dependency was admitted: {result:?}"
    );
    assert_eq!(package.exact_bytes(), before);
    Ok(())
}

#[test]
fn source_built_aggregate_foreign_engine_edge_is_refused() -> TestResult {
    let base = synthetic_package(
        [TableOptions::default(), TableOptions::default()],
        ["Revenue", "Costs"],
    )?;
    let aggregate = source_built_aggregate_metadata(&base, 0)?;
    let aggregate = source_built_kind_one_formula_owner(&aggregate, 0)?;
    let source = move_formula_owner_to_calculation_engine(&aggregate, 0)?;
    let source = clear_calculation_engine_formula_owner_metadata(&source, 0)?;
    let source = forge_calculation_engine_formula_owner_reference(&source, 0)?;
    let package = Package::from_bytes(&source)?;
    let before = package.exact_bytes();
    assert_eq!(
        package.body_table_hidden_axes(0usize)?,
        HiddenAxes::empty(),
        "read-only absence remains independent of the mutation owner proof"
    );
    let requested = HiddenAxes::new([AxisIndex::row(0)])?;
    let result = package
        .edit_body_table_hidden_axes(0usize)
        .and_then(|edit| edit.set(requested).commit());
    assert!(matches!(
        result,
        Err(Error::Refused(
            litchi_pages::table::hidden_axes::transaction::Refusal::UnsupportedDependency
        ) | Error::InvalidSource)
    ));
    assert_eq!(package.exact_bytes(), before);
    Ok(())
}

#[test]
fn source_built_provenance_variants_fail_closed() -> TestResult {
    let base = synthetic_package(
        [TableOptions::default(), TableOptions::default()],
        ["Revenue", "Costs"],
    )?;
    let aggregate = source_built_aggregate_metadata(&base, 0)?;
    let aggregate = source_built_kind_one_formula_owner(&aggregate, 0)?;
    let source = move_formula_owner_to_calculation_engine(&aggregate, 0)?;
    let source = clear_calculation_engine_formula_owner_metadata(&source, 0)?;
    let requested = HiddenAxes::new([AxisIndex::row(0)])?;
    let mut accepted = Vec::new();

    for (label, malformed) in source_built_provenance_variants(&source, 0)? {
        let Ok(package) = Package::from_bytes(&malformed) else {
            continue;
        };
        let before = package.exact_bytes();
        let result = package
            .edit_body_table_hidden_axes(0usize)
            .and_then(|edit| edit.set(requested.clone()).commit());
        if result.is_ok() {
            accepted.push(label);
        }
        assert_eq!(
            package.exact_bytes(),
            before,
            "malformed provenance mutated source: {label}"
        );
    }
    assert!(
        accepted.is_empty(),
        "accepted malformed provenance: {accepted:?}"
    );
    Ok(())
}

#[test]
fn source_built_aggregate_metadata_conflicts_fail_closed() -> TestResult {
    let base = synthetic_package(
        [
            TableOptions {
                user_hidden: true,
                ..TableOptions::default()
            },
            TableOptions::default(),
        ],
        ["Revenue", "Costs"],
    )?;
    let malformed = source_built_aggregate_metadata_conflict(&base, 0)?;
    let package = Package::from_bytes(&malformed)?;
    let before = package.exact_bytes();
    assert!(matches!(
        package.body_table_hidden_axes(0usize),
        Err(Error::InvalidSource)
    ));
    assert!(matches!(
        package
            .edit_body_table_hidden_axes(0usize)
            .and_then(|edit| edit.set(HiddenAxes::empty()).commit()),
        Err(Error::InvalidSource)
    ));
    assert_eq!(package.exact_bytes(), before);
    Ok(())
}

#[test]
fn metadata_bearing_ownerless_creation_round_trips_rows_columns_and_both() -> TestResult {
    let requests = [
        HiddenAxes::new([AxisIndex::row(1)])?,
        HiddenAxes::new([AxisIndex::column(2)])?,
        HiddenAxes::new([AxisIndex::row(0), AxisIndex::row(3), AxisIndex::column(1)])?,
    ];

    for requested in requests {
        let source = ownerless_metadata_package()?;
        let package = Package::from_bytes(&source)?;
        assert_eq!(package.body_table_hidden_axes(0usize)?, HiddenAxes::empty());
        let source_model = model_payload_from_package(&source, 0)?;
        let source_info = info_payload(&source, 0)?;
        let source_second_model = model_payload_from_package(&source, 1)?;
        let source_second_info = info_payload(&source, 1)?;
        let source_sentinel = member_bytes(&source, "Data/sentinel.bin")?;
        let source_metadata = metadata_from_package(&source)?;
        let source_other_component = source_metadata
            .components
            .iter()
            .find(|component| component.identifier == 2)
            .cloned()
            .ok_or("missing unrelated metadata component")?;
        let source_other_archive = member_bytes(&source, UNRELATED_MEMBER)?;
        let source_object_ids = document_archive(&source)?
            .objects
            .iter()
            .map(|object| {
                object
                    .archive_info
                    .identifier
                    .ok_or("source object has no identifier")
            })
            .collect::<Result<Vec<_>, _>>()?;

        let commit = package
            .edit_body_table_hidden_axes(0usize)?
            .set(requested.clone())
            .commit()?;
        let target = commit.package().exact_bytes();
        assert!(!commit.patch().is_noop());
        assert!(commit.diagnostics().changed());
        assert_eq!(commit.diagnostics().touched_components(), 2);
        assert_eq!(commit.package().body_table_hidden_axes(0usize)?, requested);
        assert_eq!(
            Package::from_bytes(&target)?.body_table_hidden_axes(0usize)?,
            requested
        );

        // The selected model and table-info payloads retain their source
        // owned unknown fields while their native projections gain the
        // hidden-state owner and active UUID.
        for (before, after, fields) in [
            (
                source_model.as_slice(),
                model_payload_from_package(&target, 0)?,
                [UNKNOWN_MODEL_FIELD, UNKNOWN_LENGTH_FIELD],
            ),
            (
                source_info.as_slice(),
                info_payload(&target, 0)?,
                [UNKNOWN_INFO_FIELD, UNKNOWN_LENGTH_FIELD],
            ),
        ] {
            assert_eq!(
                raw_fields_at_path(before, &[], &fields)?,
                raw_fields_at_path(&after, &[], &fields)?
            );
        }
        let target_model_payload = model_payload_from_package(&target, 0)?;
        let model = WireView::parse(
            &target_model_payload,
            litchi_iwa_common::WireLimits::DEFAULT,
        )?;
        let owner_payload = model
            .fields()
            .find(|field| field.number() == 70)
            .ok_or("ownerless creation did not add model hidden-state owner")?
            .payload();
        let owner = tst::HiddenStatesOwnerArchive::decode_from_slice(owner_payload)?;
        assert_eq!(owner.hidden_states.len(), 1);
        let info = tst::TableInfoArchive::decode_from_slice(info_payload(&target, 0)?.as_slice())?;
        assert!(info.hidden_states_uuid.is_some());

        // Existing document objects, the unselected table, unrelated data,
        // and preview-like names stay source authoritative.  Canonical
        // previews are lifecycle-owned and are removed by any changed edit.
        let source_archive = document_archive(&source)?;
        let target_archive = document_archive(&target)?;
        for &identifier in &source_object_ids {
            let before = source_archive
                .object(identifier)
                .ok_or("source object disappeared while checking locality")?;
            let after = target_archive
                .object(identifier)
                .ok_or("existing object disappeared during owner creation")?;
            if identifier != table_model(0) && identifier != table_drawable(0) {
                assert!(before.same_content_ignoring_offsets(after));
            }
        }
        assert_eq!(model_payload_from_package(&target, 1)?, source_second_model);
        assert_eq!(info_payload(&target, 1)?, source_second_info);
        assert_eq!(member_bytes(&target, "Data/sentinel.bin")?, source_sentinel);
        assert_eq!(
            member_bytes(&target, UNRELATED_MEMBER)?,
            source_other_archive
        );
        let target_catalog = Catalog::from_bytes(&target, Default::default())?;
        for preview in PREVIEWS {
            assert!(target_catalog.iter().all(|entry| entry.name() != preview));
        }
        for preview in NONCANONICAL_PREVIEWS {
            assert!(target_catalog.iter().any(|entry| entry.name() == preview));
        }

        let helper_ids = target_archive
            .objects
            .iter()
            .filter(|object| {
                object.messages.iter().any(|message| {
                    message.type_ == HIDDEN_STATE_FORMULA_OWNER_MESSAGE_TYPE
                        || message.type_ == FILTER_SET_MESSAGE_TYPE
                })
            })
            .map(|object| {
                object
                    .archive_info
                    .identifier
                    .ok_or("created helper has no identifier")
            })
            .collect::<Result<Vec<_>, _>>()?;
        assert_eq!(helper_ids.len(), 4);
        assert_eq!(
            helper_ids
                .iter()
                .filter(|identifier| {
                    target_archive.object(**identifier).is_some_and(|object| {
                        object
                            .messages
                            .iter()
                            .any(|message| message.type_ == HIDDEN_STATE_FORMULA_OWNER_MESSAGE_TYPE)
                    })
                })
                .count(),
            2
        );
        let target_metadata = metadata_from_package(&target)?;
        let target_component = target_metadata
            .components
            .iter()
            .find(|component| {
                component
                    .locator
                    .as_deref()
                    .unwrap_or(component.preferred_locator.as_str())
                    == "Document"
            })
            .ok_or("created metadata lost Document component")?;
        let source_component = source_metadata
            .components
            .iter()
            .find(|component| component.identifier == 1)
            .ok_or("source metadata lost Document component")?;
        assert_eq!(
            target_metadata
                .components
                .iter()
                .find(|component| component.identifier == 2)
                .ok_or("created metadata lost unrelated component")?,
            &source_other_component
        );
        for source_binding in &source_component.object_uuid_map_entries {
            let target_binding = target_component
                .object_uuid_map_entries
                .iter()
                .find(|binding| binding.identifier == source_binding.identifier)
                .ok_or("created metadata lost an existing Document UUID binding")?;
            assert_eq!(
                (target_binding.uuid.lower, target_binding.uuid.upper),
                (source_binding.uuid.lower, source_binding.uuid.upper)
            );
        }
        for identifier in &helper_ids {
            assert!(
                target_component
                    .object_uuid_map_entries
                    .iter()
                    .any(|entry| entry.identifier == *identifier)
            );
        }
        let helper_uuids = target_component
            .object_uuid_map_entries
            .iter()
            .filter(|entry| helper_ids.contains(&entry.identifier))
            .map(|entry| (entry.uuid.lower, entry.uuid.upper))
            .collect::<Vec<_>>();
        assert_eq!(helper_uuids.len(), helper_ids.len());
        assert!(
            helper_uuids
                .iter()
                .all(|(lower, upper)| *lower != 0 || *upper != 0)
        );
        let mut sorted_helper_uuids = helper_uuids.clone();
        sorted_helper_uuids.sort_unstable();
        assert!(
            sorted_helper_uuids
                .windows(2)
                .all(|pair| pair[0] != pair[1])
        );
        assert_eq!(
            target_component.object_uuid_map_entries.len(),
            source_object_ids.len() + helper_ids.len()
        );
        for identifier in &source_object_ids {
            assert!(
                target_component
                    .object_uuid_map_entries
                    .iter()
                    .any(|entry| entry.identifier == *identifier)
            );
        }
        assert!(
            !target_component
                .object_uuid_map_entries
                .iter()
                .any(|entry| entry.identifier == METADATA_OBJECT_IDENTIFIER)
        );
        assert!(target_metadata.last_object_identifier > source_metadata.last_object_identifier);
        let highest_helper_id = helper_ids
            .iter()
            .copied()
            .max()
            .ok_or("created helper IDs unexpectedly empty")?;
        assert!(target_metadata.last_object_identifier >= highest_helper_id);
    }
    Ok(())
}

#[test]
fn metadata_bearing_ownerless_creation_inverse_restores_exact_source() -> TestResult {
    let source = ownerless_metadata_package()?;
    let package = Package::from_bytes(&source)?;
    let requested = HiddenAxes::new([AxisIndex::row(0), AxisIndex::column(3)])?;
    let commit = package
        .edit_body_table_hidden_axes(BodyTableSelector::name("Revenue"))?
        .set(requested)
        .commit()?;
    let restored = commit
        .package()
        .apply_body_table_hidden_axes(&commit.patch().inverse())?;
    assert_eq!(restored.package().exact_bytes(), source);
    assert_eq!(
        restored.package().body_table_hidden_axes(0usize)?,
        HiddenAxes::empty()
    );
    assert_eq!(
        metadata_from_package(&restored.package().exact_bytes())?,
        metadata_from_package(&source)?
    );
    Ok(())
}

#[test]
fn hostile_metadata_identity_routes_and_watermarks_fail_closed_atomically() -> TestResult {
    let source = ownerless_metadata_package()?;
    let malformed_sources = [
        metadata_dangling_registry(&source)?,
        metadata_duplicate_registry_identifier(&source)?,
        metadata_duplicate_uuid(&source)?,
        metadata_missing_registry_binding(&source, table_model(0))?,
        metadata_physical_id_collision(&source)?,
        metadata_misrouted_member(&source)?,
        metadata_watermark_near_max(&source)?,
    ];
    let hostile_axes = HiddenAxes::new([AxisIndex::row(1)])?;
    for (case_index, bytes) in malformed_sources.into_iter().enumerate() {
        let Ok(package) = Package::from_bytes(&bytes) else {
            // A physical identity contradiction may be rejected while the
            // package is opened.  That remains a fail-closed result.
            continue;
        };
        let before = package.exact_bytes();
        let result = package
            .edit_body_table_hidden_axes(0usize)
            .and_then(|edit| edit.set(hostile_axes.clone()).commit());
        assert!(
            matches!(
                &result,
                Err(Error::InvalidSource
                    | Error::Refused(litchi_pages::table::hidden_axes::transaction::Refusal::UnsupportedSource)
                    | Error::Refused(litchi_pages::table::hidden_axes::transaction::Refusal::UnsupportedDependency)
                    | Error::Limit { .. })
            ),
            "hostile metadata case {case_index} was accepted: {result:?}"
        );
        assert_eq!(package.exact_bytes(), before);
    }
    Ok(())
}

#[test]
fn unknown_metadata_is_read_and_noop_preserved_but_changed_creation_refused() -> TestResult {
    let source = append_metadata_unknown(&ownerless_metadata_package()?)?;
    let package = Package::from_bytes(&source)?;
    let metadata_before = metadata_payload_from_package(&source)?;
    assert_eq!(package.body_table_hidden_axes(0usize)?, HiddenAxes::empty());

    let noop = package
        .edit_body_table_hidden_axes(0usize)?
        .clear()
        .commit()?;
    assert!(noop.patch().is_noop());
    assert_eq!(noop.package().exact_bytes(), source);
    assert_eq!(
        metadata_payload_from_package(&noop.package().exact_bytes())?,
        metadata_before
    );

    let result = package
        .edit_body_table_hidden_axes(0usize)?
        .set(HiddenAxes::new([AxisIndex::row(1)])?)
        .commit();
    assert!(
        matches!(
            &result,
            Err(Error::InvalidSource
                | Error::Refused(
                    litchi_pages::table::hidden_axes::transaction::Refusal::UnsupportedSource
                )
                | Error::Refused(
                    litchi_pages::table::hidden_axes::transaction::Refusal::UnsupportedDependency
                ))
        ),
        "changed owner creation accepted unknown PackageMetadata fields: {result:?}"
    );
    assert_eq!(package.exact_bytes(), source);
    Ok(())
}

#[test]
fn ownerless_creation_output_limit_is_atomic() -> TestResult {
    // Keep all source previews absent so owner creation cannot shrink the ZIP
    // by deleting preview members while growing the selected component.
    let previews = [
        PREVIEWS[0],
        PREVIEWS[1],
        PREVIEWS[2],
        NONCANONICAL_PREVIEWS[0],
        NONCANONICAL_PREVIEWS[1],
    ];
    let source = without_preview_subset(&ownerless_metadata_package()?, &previews)?;
    let requested = HiddenAxes::new([AxisIndex::row(0), AxisIndex::column(3)])?;
    let unrestricted = Package::from_bytes(&source)?
        .edit_body_table_hidden_axes(0usize)?
        .set(requested.clone())
        .commit()?;
    let target_len = unrestricted.package().exact_bytes().len();
    assert!(target_len > source.len());

    let limits = Limits::new(
        u64::try_from(target_len - 1)?,
        128,
        64 * 1024 * 1024,
        64 * 1024 * 1024,
        64 * 1024 * 1024,
    )?;
    let bounded = Package::from_bytes_with_options(
        &source,
        litchi_pages::OpenOptions::new().__archive_limits(limits),
    )?;
    let before = bounded.exact_bytes();
    let result = bounded
        .edit_body_table_hidden_axes(0usize)?
        .set(requested)
        .commit();
    assert!(
        matches!(&result, Err(Error::Limit { .. })),
        "ownerless creation crossed the output limit without reporting it: {result:?}"
    );
    assert_eq!(bounded.exact_bytes(), before);
    Ok(())
}

#[test]
fn metadata_free_ownerless_creation_round_trips_and_is_reversible() -> TestResult {
    let source = normal_package()?;
    let package = Package::from_bytes(&source)?;
    let requested = HiddenAxes::new([AxisIndex::row(0), AxisIndex::column(3)])?;
    assert_eq!(package.body_table_hidden_axes(1usize)?, HiddenAxes::empty());

    let commit = package
        .edit_body_table_hidden_axes(BodyTableSelector::name("Costs"))?
        .set(requested.clone())
        .commit()?;
    assert_eq!(commit.diagnostics().touched_components(), 1);
    assert_eq!(commit.package().body_table_hidden_axes(1usize)?, requested);
    assert_eq!(
        Package::from_bytes(&commit.package().exact_bytes())?.body_table_hidden_axes(1usize)?,
        requested
    );
    let restored = commit
        .package()
        .apply_body_table_hidden_axes(&commit.patch().inverse())?;
    assert_eq!(restored.package().exact_bytes(), source);

    let absent_noop = package
        .edit_body_table_hidden_axes(1usize)?
        .clear()
        .commit()?;
    assert!(absent_noop.patch().is_noop());
    assert_eq!(absent_noop.package().exact_bytes(), source);
    Ok(())
}

#[test]
fn set_clear_reset_and_noop_preserve_exact_source_and_presence() -> TestResult {
    let source = normal_package()?;
    let package = Package::from_bytes(&source)?;
    let before = package.body_table_hidden_axes(0usize)?;

    let noop = package
        .edit_body_table_hidden_axes(BodyTableSelector::name("Revenue"))?
        .set(before.clone())
        .commit()?;
    assert!(noop.patch().is_noop());
    assert!(!noop.diagnostics().changed());
    assert_eq!(noop.diagnostics().touched_components(), 0);
    assert_eq!(noop.diagnostics().deleted_previews(), 0);
    assert_eq!(noop.package().exact_bytes(), source);
    assert_eq!(
        noop.package()
            .apply_body_table_hidden_axes(noop.patch())?
            .package()
            .exact_bytes(),
        source
    );
    let replay = noop.package().apply_body_table_hidden_axes(noop.patch())?;
    let replay_again = replay
        .package()
        .apply_body_table_hidden_axes(replay.patch())?;
    assert!(replay_again.patch().is_noop());
    assert_eq!(replay_again.package().exact_bytes(), source);

    let tampered_source = Catalog::from_bytes(&source, Default::default())?.reassemble_to_bytes(
        &[EntryEdit::new("Data/sentinel.bin", b"tampered-noop")],
        Limits::default(),
    )?;
    let tampered = Package::from_bytes(&tampered_source)?;
    assert!(matches!(
        tampered.apply_body_table_hidden_axes(noop.patch()),
        Err(Error::PatchConflict)
    ));

    let clear = package
        .edit_body_table_hidden_axes(0usize)?
        .clear()
        .commit()?;
    assert_eq!(
        clear.package().body_table_hidden_axes(0usize)?,
        HiddenAxes::empty()
    );
    assert!(
        WireView::parse(
            &model_payload_from_package(&clear.package().exact_bytes(), 0)?,
            litchi_iwa_common::WireLimits::DEFAULT
        )?
        .fields()
        .any(|field| field.number() == 70),
        "clearing user-hidden axes must retain the native owner presence"
    );
    assert!(
        WireView::parse(
            &info_payload(&clear.package().exact_bytes(), 0)?,
            litchi_iwa_common::WireLimits::DEFAULT
        )?
        .fields()
        .any(|field| field.number() == 8),
        "clearing user-hidden axes must retain the active-state UUID presence"
    );

    let reset = Package::from_bytes(&clear.package().exact_bytes())?
        .edit_body_table_hidden_axes(0usize)?
        .reset()
        .commit()?;
    assert_eq!(
        reset.package().body_table_hidden_axes(0usize)?,
        HiddenAxes::empty()
    );
    assert_eq!(reset.patch().before().clone(), HiddenAxes::empty());
    Ok(())
}

#[test]
fn changed_axes_have_exact_apply_inverse_and_conflict_fences() -> TestResult {
    let source = normal_package()?;
    let package = Package::from_bytes(&source)?;
    let requested = HiddenAxes::new([AxisIndex::row(0), AxisIndex::row(3), AxisIndex::column(1)])?;
    let commit = package
        .edit_body_table_hidden_axes(0usize)?
        .set(requested.clone())
        .commit()?;
    let target = commit.package().exact_bytes();
    assert_eq!(
        commit.patch().before().clone(),
        HiddenAxes::new([AxisIndex::row(1), AxisIndex::column(2)])?
    );
    assert_eq!(commit.patch().after().clone(), requested);
    assert!(!commit.patch().is_noop());
    assert_eq!(
        package
            .apply_body_table_hidden_axes(commit.patch())?
            .package()
            .exact_bytes(),
        target
    );
    let reopened = Package::from_bytes(&target)?;
    assert_eq!(
        reopened.body_table_hidden_axes(0usize)?,
        commit.patch().after().clone()
    );
    let restored = commit
        .package()
        .apply_body_table_hidden_axes(&commit.patch().inverse())?;
    assert_eq!(restored.package().exact_bytes(), source);
    assert_eq!(
        restored.package().body_table_hidden_axes(0usize)?,
        commit.patch().before().clone()
    );

    let tampered_source = Catalog::from_bytes(&source, Default::default())?.reassemble_to_bytes(
        &[EntryEdit::new("Data/sentinel.bin", b"tampered")],
        Limits::default(),
    )?;
    let tampered = Package::from_bytes(&tampered_source)?;
    assert!(matches!(
        tampered.apply_body_table_hidden_axes(commit.patch()),
        Err(Error::PatchConflict)
    ));
    let tampered_target_source = Catalog::from_bytes(&target, Default::default())?
        .reassemble_to_bytes(
            &[EntryEdit::new("Data/sentinel.bin", b"tampered-target")],
            Limits::default(),
        )?;
    let tampered_target = Package::from_bytes(&tampered_target_source)?;
    assert!(matches!(
        tampered_target.apply_body_table_hidden_axes(&commit.patch().inverse()),
        Err(Error::PatchConflict)
    ));
    assert_eq!(tampered_target.exact_bytes(), tampered_target_source);
    let foreign = Package::from_bytes(&synthetic_package(
        [
            TableOptions {
                user_hidden: true,
                ..TableOptions::default()
            },
            TableOptions::default(),
        ],
        ["Other", "Costs"],
    )?)?;
    assert!(matches!(
        foreign.apply_body_table_hidden_axes(commit.patch()),
        Err(Error::PatchConflict)
    ));
    Ok(())
}

#[test]
fn axis_bounds_and_semantic_duplicates_fail_before_publication() -> TestResult {
    assert!(matches!(
        HiddenAxes::new([AxisIndex::row(2), AxisIndex::row(2)]),
        Err(litchi_pages::table::hidden_axes::Error::Duplicate { .. })
    ));
    assert!(matches!(
        HiddenAxes::new([AxisIndex::column(1), AxisIndex::column(1)]),
        Err(litchi_pages::table::hidden_axes::Error::Duplicate { .. })
    ));

    let package = Package::from_bytes(&normal_package()?)?;
    let before = package.exact_bytes();
    let invalid_row = HiddenAxes::new([AxisIndex::row(TABLE_ROWS as usize)])?;
    let invalid_column = HiddenAxes::new([AxisIndex::column(TABLE_COLUMNS as usize)])?;
    assert!(
        package
            .edit_body_table_hidden_axes(0usize)?
            .set(invalid_row)
            .commit()
            .is_err()
    );
    assert!(
        package
            .edit_body_table_hidden_axes(0usize)?
            .set(invalid_column)
            .commit()
            .is_err()
    );
    assert_eq!(package.exact_bytes(), before);
    Ok(())
}

#[test]
fn locked_tables_refuse_changed_axis_publication_but_allow_reads() -> TestResult {
    let source = locked_package()?;
    let package = Package::from_bytes(&source)?;
    let current = package.body_table_hidden_axes(0usize)?;
    assert_eq!(
        current,
        HiddenAxes::new([AxisIndex::row(1), AxisIndex::column(2)])?
    );
    let noop = package
        .edit_body_table_hidden_axes(0usize)?
        .set(current.clone())
        .commit()?;
    assert!(noop.patch().is_noop());
    assert_eq!(noop.package().exact_bytes(), source);
    let before = package.exact_bytes();
    let result = package
        .edit_body_table_hidden_axes(0usize)?
        .set(HiddenAxes::new([AxisIndex::row(0)])?)
        .commit();
    assert!(matches!(
        result,
        Err(Error::Refused(
            litchi_pages::table::hidden_axes::transaction::Refusal::TableLocked
        ))
    ));
    assert_eq!(package.exact_bytes(), before);
    Ok(())
}
