#![allow(
    clippy::cast_possible_truncation,
    clippy::wildcard_enum_match_arm,
    reason = "test fixture uses bounded literal casts, panic-on-failure extraction, exact floating sentinels, or explicit negative fallback solely to state its assertion"
)]

//! Focused workbook facade and package/codec integration tests.

use super::model::Workbook;
use crate::calc::Props;
use crate::external_link::{ExternalLinkLimits, ExternalLinkResource, Kind};
use crate::package::error::Result;
use crate::package::formula::{Compiler, Context, ExternalBook, Parser};
use crate::package::shared_strings::SharedString;
use crate::package::styles_table::StylesTable;
use crate::raw::{Encoder, Kind as RawKind, Records, kind};
use litchi_core::sheet::{Cell, WorkbookTrait, Worksheet};
use litchi_ooxml_common::embedded::{Kind as EmbeddedKind, Target};
use litchi_ooxml_common::web;
use litchi_opc::constants::{content_type, relationship_type};
use litchi_opc::part::Part;
use litchi_opc::{BlobPart, OpcPackage, PackURI};
use std::collections::hash_map::DefaultHasher;
use std::fs::File;
use std::hash::{Hash, Hasher};
use std::io::Cursor;
use std::sync::Arc;

fn wide_string(value: &str) -> Vec<u8> {
    let mut data = Vec::new();
    data.extend_from_slice(&(value.encode_utf16().count() as u32).to_le_bytes());
    for unit in value.encode_utf16() {
        data.extend_from_slice(&unit.to_le_bytes());
    }
    data
}

fn external_link_records(records: &[(RawKind, Vec<u8>)]) -> Vec<u8> {
    let mut data = Vec::new();
    let mut writer = Encoder::new(&mut data, crate::raw::Limits::DEFAULT);
    for (record_type, payload) in records {
        writer.write_record(*record_type, payload).unwrap();
    }
    data
}

fn empty_workbook() -> Workbook {
    Workbook {
        package: OpcPackage::new(),
        #[cfg(feature = "encryption")]
        encryption: Default::default(),
        worksheet_cache: super::cache::WorksheetCache::new(),
        worksheets: Vec::new(),
        worksheet_names: Vec::new(),
        worksheet_positions: Vec::new(),
        worksheet_rel_ids: Vec::new(),
        sheet_tabs: Vec::new(),
        active_catalog_position: None,
        first_catalog_position: None,
        formula_context: Context::default(),
        raw_limits: crate::raw::Limits::DEFAULT,
        external_link_limits: ExternalLinkLimits::default(),
        shared_strings: Vec::new(),
        styles: StylesTable::default(),
        style_details: Default::default(),
        calc: Props::default(),
        is_1904: false,
        pivot_cache_definitions: Vec::new(),
        structured_tables: Vec::new(),
        chart_sheets: Vec::new(),
        sheet_drawings: Vec::new(),
        drawing_load_policy: super::model::DrawingLoadPolicy::Eager,
        connections: None,
        tolerance: crate::leniency::ToleranceReport::default(),
        leniency: crate::leniency::Leniency::Strict,
        semantic_limits: crate::SemanticLimits::new(),
        flags: Default::default(),
    }
}

fn generated_workbook() -> Workbook {
    let mut writer = crate::writer::Builder::new();
    writer.add_worksheet(crate::builder::Worksheet::new("Sheet1"));
    let mut bytes = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut bytes).unwrap();
    Workbook::new(Cursor::new(bytes.into_inner())).unwrap()
}

#[test]
fn drawing_parse_state_is_distinct_from_empty_inventory() {
    let mut workbook = empty_workbook();
    assert!(workbook.sheet_drawings().is_empty());
    assert!(workbook.drawings_parsed());

    workbook.drawing_load_policy = super::model::DrawingLoadPolicy::Skipped;
    assert!(workbook.sheet_drawings().is_empty());
    assert!(!workbook.drawings_parsed());
}

#[test]
fn durable_patch_decode_can_opt_into_skipped_drawing_projection() {
    let workbook = generated_workbook();
    let commit = workbook.to_package().edit().unwrap().commit().unwrap();
    let encoded = commit
        .patch()
        .to_bytes(crate::cell_values::TransferLimits::DEFAULT)
        .unwrap();
    let decoded = crate::cell_values::structure::Patch::from_bytes_without_drawing_parse(
        &encoded,
        crate::cell_values::TransferLimits::DEFAULT,
        workbook.raw_limits_value(),
    )
    .unwrap();
    assert_eq!(decoded.operation_count(), 0);

    let package_bytes = litchi_opc::PackageWriter::to_bytes(workbook.opc_package()).unwrap();
    let mut skipped = Workbook::new_with_options(
        Cursor::new(package_bytes),
        crate::OpenOptions::new().parse_drawings(false),
    )
    .unwrap();
    decoded.apply(&mut skipped).unwrap();
    assert!(!skipped.drawings_parsed());
}

#[test]
fn durable_patch_replays_when_decoded_policy_is_wider_but_content_fits_owner() {
    let workbook = generated_workbook();
    let package = workbook.to_package();
    let mut edit = package.edit().unwrap();
    edit.set_sheet_name(0, "Renamed".to_owned())
        .expect("stage sheet rename")
        .expect("worksheet selector");
    let commit = edit.commit().unwrap();
    let encoded = commit
        .patch()
        .to_bytes(crate::cell_values::TransferLimits::DEFAULT)
        .unwrap();
    let broad_raw = crate::raw::Limits::new(
        crate::raw::Limits::DEFAULT.payload().saturating_add(1),
        crate::raw::Limits::DEFAULT.string_units(),
    );
    let decoded = crate::cell_values::structure::Patch::from_bytes(
        &encoded,
        crate::cell_values::TransferLimits::DEFAULT,
        broad_raw,
    )
    .unwrap();
    let applied = package
        .apply(&decoded)
        .expect("the after image fits the recipient raw policy")
        .into_package();
    assert_eq!(
        applied.to_bytes().expect("applied bytes"),
        commit.package().to_bytes().expect("committed bytes")
    );
}

#[test]
fn durable_patch_rejects_after_image_that_exceeds_recipient_raw_policy() {
    let workbook = generated_workbook();
    let source = workbook.to_package().to_bytes().expect("source bytes");
    let broad = crate::Package::from_bytes_with_options(
        &source,
        crate::OpenOptions::new().raw_limits(crate::raw::Limits::DEFAULT),
    )
    .expect("broad owner");
    // The generated workbook's initial metadata uses seven UTF-16 units. The
    // narrow recipient admits that base but not the eight-unit replacement.
    let narrow_raw = crate::raw::Limits::new(crate::raw::Limits::DEFAULT.payload(), 7);
    let narrow = crate::Package::from_bytes_with_options(
        &source,
        crate::OpenOptions::new().raw_limits(narrow_raw),
    )
    .expect("narrow owner admits the before image");
    let mut edit = broad.edit().unwrap();
    edit.set_sheet_name(0, "Renamed8".to_owned())
        .expect("stage sheet rename")
        .expect("worksheet selector");
    let commit = edit.commit().unwrap();
    let encoded = commit
        .patch()
        .to_bytes(crate::cell_values::TransferLimits::DEFAULT)
        .unwrap();
    let decoded = crate::cell_values::structure::Patch::from_bytes(
        &encoded,
        crate::cell_values::TransferLimits::DEFAULT,
        crate::raw::Limits::DEFAULT,
    )
    .unwrap();
    let error = narrow.apply(&decoded).unwrap_err();
    assert!(matches!(
        error,
        crate::package::PackageError::Wire(crate::raw::Error::StringLimit {
            units: 8,
            limit: 7,
            ..
        })
    ));
}

#[test]
fn workbook_ingress_honors_exact_read_limits() {
    let mut writer = crate::writer::Builder::new();
    writer.add_worksheet(crate::builder::Worksheet::new("Sheet1"));
    let mut output = Cursor::new(Vec::new());
    writer
        .build()
        .unwrap()
        .write_to(&mut output)
        .expect("serialize workbook");
    let bytes = output.into_inner();
    let input_bytes = u64::try_from(bytes.len()).expect("input length fits u64");
    let exact = crate::SourceLimits::builder()
        .max_input_bytes(input_bytes)
        .expect("exact input limit")
        .build()
        .expect("valid exact limit");
    let over = crate::SourceLimits::builder()
        .max_input_bytes(input_bytes - 1)
        .expect("smaller input limit")
        .build()
        .expect("valid smaller limit");

    assert!(Workbook::new(Cursor::new(bytes.clone())).is_ok());
    assert!(
        Workbook::new_with_options(
            Cursor::new(bytes.clone()),
            crate::OpenOptions::new().source_limits(exact)
        )
        .is_ok()
    );
    assert!(
        Workbook::new_with_options(
            Cursor::new(bytes),
            crate::OpenOptions::new().source_limits(over)
        )
        .is_err()
    );
}

#[test]
fn raw_opc_edit_publishes_a_reparsed_candidate() {
    let mut workbook = generated_workbook();
    let marker = PackURI::new("/xl/raw-edit-marker.bin").unwrap();

    let value = workbook
        .edit_opc(|package| {
            package.try_add_part(Box::new(BlobPart::new(
                marker.clone(),
                "application/octet-stream".to_string(),
                b"published".to_vec(),
            )))?;
            Ok::<_, crate::package::error::Error>("published")
        })
        .unwrap();

    assert_eq!(value, "published");
    assert_eq!(
        workbook.opc_package().get_part(&marker).unwrap().blob(),
        b"published"
    );
    assert_eq!(workbook.worksheet_names(), &["Sheet1".to_string()]);
}

#[test]
fn raw_opc_edit_rejects_invalid_workbook_without_publishing() {
    let mut workbook = generated_workbook();
    let workbook_uri = PackURI::new("/xl/workbook.bin").unwrap();
    let original = workbook
        .opc_package()
        .get_part(&workbook_uri)
        .unwrap()
        .blob_arc();

    let error = workbook
        .edit_opc(|candidate| {
            candidate.remove_part(&workbook_uri);
            Ok::<_, crate::package::error::Error>(())
        })
        .expect_err("an XLSB candidate without workbook.bin must be rejected");

    assert!(!error.to_string().is_empty());
    assert!(Arc::ptr_eq(
        &original,
        &workbook
            .opc_package()
            .get_part(&workbook_uri)
            .unwrap()
            .blob_arc()
    ));
    assert_eq!(workbook.worksheet_names(), &["Sheet1".to_string()]);
}

#[test]
fn task_pane_family_round_trips_common_model() {
    let package = crate::Package::new().unwrap();
    let add_in = web::AddIn::new(
        "add-in-1",
        web::Reference::new("ref-1", "1", web::Store::Registry).unwrap(),
    )
    .unwrap();
    let mut panes = web::Panes::new();
    panes.push(web::Pane::new(add_in)).unwrap();

    let mut edit = package
        .edit_task_panes_with_options(
            crate::task_panes::EditOptions::default().conformance(web::Conformance::Transitional),
        )
        .unwrap();
    edit.replace(panes).unwrap();
    let with_panes = edit.commit().unwrap().into_package();
    let loaded = with_panes.task_panes().unwrap().unwrap();
    assert_eq!(loaded.get("add-in-1").unwrap().add_in().id(), "add-in-1");
    assert!(package.task_panes().unwrap().is_none());

    let mut edit = with_panes.edit_task_panes().unwrap();
    assert!(edit.clear().unwrap());
    let cleared = edit.commit().unwrap().into_package();
    assert!(cleared.task_panes().unwrap().is_none());
}

#[test]
fn task_pane_replace_failure_leaves_edit_retryable() {
    let mut builder = crate::builder::Builder::new();
    let mut sheet = crate::builder::Worksheet::new("Sheet1");
    let worksheet_binding = crate::package::web_extension_bindings::Binding::new(
        "required-app-ref",
        crate::package::formula::ParsedFormula {
            rgce: vec![0x3B, 2, 0, 0, 0, 0, 0, 3, 0, 0, 0, 0, 0, 1, 0],
            rgcb: Vec::new(),
        },
        |index| index == 2,
        crate::raw::Limits::DEFAULT,
    )
    .unwrap();
    sheet
        .set_web_extension_bindings(vec![worksheet_binding])
        .unwrap();
    builder.add_worksheet(sheet);
    let package = builder.build().unwrap();

    let binding = web::Binding::new("binding-1", "text", "missing-app-ref").unwrap();
    let add_in = web::AddIn::new(
        "add-in-invalid",
        web::Reference::new("ref-invalid", "1", web::Store::Registry).unwrap(),
    )
    .unwrap()
    .bind(binding)
    .unwrap();
    let mut invalid = web::Panes::new();
    invalid.push(web::Pane::new(add_in)).unwrap();

    let valid_add_in = web::AddIn::new(
        "add-in-valid",
        web::Reference::new("ref-valid", "1", web::Store::Registry).unwrap(),
    )
    .unwrap();
    let valid_binding = web::Binding::new("binding-valid", "text", "required-app-ref").unwrap();
    let valid_add_in = valid_add_in.bind(valid_binding).unwrap();
    let mut valid = web::Panes::new();
    valid.push(web::Pane::new(valid_add_in)).unwrap();

    let mut edit = package.edit_task_panes().unwrap();
    assert!(edit.replace(invalid).is_err());
    assert!(edit.panes().unwrap().is_empty());
    assert!(edit.replace(valid).unwrap());
    assert_eq!(edit.panes().unwrap().len(), 1);
}

fn parse_external_link(records: &[(RawKind, Vec<u8>)]) -> Result<ExternalBook> {
    parse_external_link_with_relationship_type(records, Some(relationship_type::EXTERNAL_LINK_PATH))
}

fn parse_external_link_with_relationship_type(
    records: &[(RawKind, Vec<u8>)],
    target_relationship_type: Option<&str>,
) -> Result<ExternalBook> {
    let uri = PackURI::new("/xl/externalLinks/externalLink1.bin").unwrap();
    let mut part = BlobPart::new(
        uri.clone(),
        "application/vnd.ms-excel.externalLink".to_string(),
        external_link_records(records),
    );
    if let Some(target_relationship_type) = target_relationship_type {
        part.rels_mut().add_relationship(
            target_relationship_type.to_string(),
            "Book.xlsx".to_string(),
            "rIdPath".to_string(),
            true,
        );
    }
    let mut package = OpcPackage::new();
    package.add_part(Box::new(part));
    let workbook = Workbook {
        package,
        #[cfg(feature = "encryption")]
        encryption: Default::default(),
        worksheet_cache: super::cache::WorksheetCache::new(),
        worksheets: Vec::new(),
        worksheet_names: Vec::new(),
        worksheet_positions: Vec::new(),
        worksheet_rel_ids: Vec::new(),
        sheet_tabs: Vec::new(),
        active_catalog_position: None,
        first_catalog_position: None,
        formula_context: Context::default(),
        raw_limits: crate::raw::Limits::DEFAULT,
        external_link_limits: ExternalLinkLimits::default(),
        shared_strings: Vec::new(),
        styles: StylesTable::default(),
        style_details: Default::default(),
        calc: Props::default(),
        is_1904: false,
        pivot_cache_definitions: Vec::new(),
        structured_tables: Vec::new(),
        chart_sheets: Vec::new(),
        sheet_drawings: Vec::new(),
        drawing_load_policy: super::model::DrawingLoadPolicy::Eager,
        connections: None,
        tolerance: crate::leniency::ToleranceReport::default(),
        leniency: crate::leniency::Leniency::Strict,
        semantic_limits: crate::SemanticLimits::new(),
        flags: Default::default(),
    };
    let mut budget = ExternalLinkLimits::default().budget();
    workbook.load_external_book_with_budget(&uri, &mut budget)
}

fn parse_shared_string_records(records: &[(RawKind, Vec<u8>)]) -> Result<Vec<SharedString>> {
    let data = external_link_records(records);
    let mut iter = Records::new(data.as_slice(), crate::raw::Limits::DEFAULT);
    let mut strings = Vec::new();
    Workbook::read_shared_strings(
        &mut iter,
        &mut strings,
        &mut Default::default(),
        crate::raw::Limits::DEFAULT,
    )?;
    Ok(strings)
}

#[test]
fn embedded_facade_accepts_binary_worksheet_sources() {
    let mut bundle_sheet = 0u32.to_le_bytes().to_vec();
    bundle_sheet.extend_from_slice(&1u32.to_le_bytes());
    bundle_sheet.extend_from_slice(&wide_string("rIdSheet1"));
    bundle_sheet.extend_from_slice(&wide_string("Sheet1"));

    let mut workbook_part = BlobPart::new(
        PackURI::new("/xl/workbook.bin").unwrap(),
        "application/vnd.ms-excel.sheet.binary.macroEnabled.main".to_string(),
        external_link_records(&[(kind::BUNDLE_SH, bundle_sheet)]),
    );
    workbook_part.rels_mut().add_relationship(
        relationship_type::WORKSHEET.to_string(),
        "worksheets/sheet1.bin".to_string(),
        "rIdSheet1".to_string(),
        false,
    );

    let sheet_uri = PackURI::new("/xl/worksheets/sheet1.bin").unwrap();
    let mut sheet_part = BlobPart::new(
        sheet_uri.clone(),
        "application/vnd.ms-excel.worksheet".to_string(),
        external_link_records(&[
            (kind::BEGIN_SHEET, Vec::new()),
            (kind::END_SHEET, Vec::new()),
        ]),
    );
    sheet_part.rels_mut().add_relationship(
        relationship_type::OLE_OBJECT.to_string(),
        "../embeddings/oleObject1.bin".to_string(),
        "rIdObject".to_string(),
        false,
    );

    let payload = BlobPart::new(
        PackURI::new("/xl/embeddings/oleObject1.bin").unwrap(),
        content_type::OFC_OLE_OBJECT.to_string(),
        b"opaque XLSB payload".to_vec(),
    );
    let workbook_target = workbook_part
        .partname()
        .as_str()
        .trim_start_matches('/')
        .to_owned();
    let mut package = OpcPackage::new();
    package.rels_mut().add_relationship(
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
            .to_owned(),
        workbook_target,
        "rIdWorkbook".to_owned(),
        false,
    );
    package.add_part(Box::new(workbook_part));
    package.add_part(Box::new(sheet_part));
    package.add_part(Box::new(payload));

    let workbook = Workbook::from_opc_package(package).unwrap();
    let entries = workbook.embedded().unwrap();

    assert_eq!(entries.len(), 1);
    assert_eq!(entries[0].source(), &sheet_uri);
    assert_eq!(entries[0].id(), "rIdObject");
    assert_eq!(entries[0].kind(), EmbeddedKind::Object);
    let Target::Internal(payload) = entries[0].target() else {
        panic!("synthetic XLSB object must be internal")
    };
    assert_eq!(payload.part().as_str(), "/xl/embeddings/oleObject1.bin");
    assert_eq!(payload.content_type(), content_type::OFC_OLE_OBJECT);
    assert_eq!(payload.bytes(), b"opaque XLSB payload");
}

fn external_workbook_records() -> Vec<(RawKind, Vec<u8>)> {
    let mut begin = 0u16.to_le_bytes().to_vec();
    begin.extend_from_slice(&wide_string("rIdPath"));
    begin.extend_from_slice(&u32::MAX.to_le_bytes());
    let mut tabs = 1u32.to_le_bytes().to_vec();
    tabs.extend_from_slice(&wide_string("Data Sheet"));
    vec![
        (kind::BEGIN_SUP_BOOK, begin),
        (kind::SUP_TABS, tabs),
        (kind::SUP_NAME_START, wide_string("Rate")),
        (kind::SUP_NAME_FORMULA, 0u32.to_le_bytes().to_vec()),
        (kind::SUP_NAME_BITS, vec![0; 7]),
        (kind::SUP_NAME_END, Vec::new()),
        (kind::END_SUP_BOOK, Vec::new()),
    ]
}

fn external_data_source_records(
    kind: u16,
    source: &str,
    detail: &str,
    item_name: &str,
) -> Vec<(RawKind, Vec<u8>)> {
    assert!(matches!(kind, 1 | 2));
    let mut begin = kind.to_le_bytes().to_vec();
    begin.extend_from_slice(&wide_string(source));
    begin.extend_from_slice(&wide_string(detail));
    let mut bits = vec![0; 7];
    if kind == 2 {
        bits[0] = 1 << 4;
    }
    bits[6] = 1;
    vec![
        (kind::BEGIN_SUP_BOOK, begin),
        (kind::SUP_NAME_START, wide_string(item_name)),
        (kind::SUP_NAME_BITS, bits),
        (kind::SUP_NAME_END, Vec::new()),
        (kind::END_SUP_BOOK, Vec::new()),
    ]
}

fn external_data_source_records_with_cache(
    external_kind: u16,
    source: &str,
    detail: &str,
    item_name: &str,
    value_kind: RawKind,
    value: Vec<u8>,
) -> Vec<(RawKind, Vec<u8>)> {
    let mut records = external_data_source_records(external_kind, source, detail, item_name);
    let end = records
        .iter()
        .position(|(record_type, _)| *record_type == kind::SUP_NAME_END)
        .unwrap();
    records.splice(
        end..end,
        [
            (
                kind::SUP_NAME_VALUE_START,
                [1u32.to_le_bytes(), 1u32.to_le_bytes()].concat(),
            ),
            (value_kind, value),
            (kind::SUP_NAME_VALUE_END, Vec::new()),
        ],
    );
    records
}

type ExternalLinkRelationship<'a> = (&'a str, &'a str, &'a str);
type ExternalLinkFixture<'a> = (
    &'a str,
    Vec<(RawKind, Vec<u8>)>,
    Option<ExternalLinkRelationship<'a>>,
);

fn package_with_external_links<'a>(links: &[ExternalLinkFixture<'a>]) -> OpcPackage {
    let workbook_uri = PackURI::new("/xl/workbook.bin").unwrap();
    let mut workbook_data = Vec::new();
    {
        let mut writer = Encoder::new(&mut workbook_data, crate::raw::Limits::DEFAULT);
        for (workbook_relationship_id, _, _) in links {
            writer
                .write_record(kind::SUP_BOOK_SRC, &wide_string(workbook_relationship_id))
                .unwrap();
        }
    }
    let mut workbook_part = BlobPart::new(
        workbook_uri,
        "application/vnd.ms-excel.sheet.binary.macroEnabled.main".to_string(),
        workbook_data,
    );

    for (index, (workbook_relationship_id, _, _)) in links.iter().enumerate() {
        let external_target = format!("externalLinks/externalLink{}.bin", index + 1);
        workbook_part.rels_mut().add_relationship(
            relationship_type::EXTERNAL_LINK.to_string(),
            external_target,
            (*workbook_relationship_id).to_string(),
            false,
        );
    }

    let workbook_target = workbook_part
        .partname()
        .as_str()
        .trim_start_matches('/')
        .to_owned();
    let mut package = OpcPackage::new();
    package.rels_mut().add_relationship(
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
            .to_owned(),
        workbook_target,
        "rIdWorkbook".to_owned(),
        false,
    );
    package.add_part(Box::new(workbook_part));

    for (index, (_, records, relationship)) in links.iter().enumerate() {
        let external_uri =
            PackURI::new(format!("/xl/externalLinks/externalLink{}.bin", index + 1)).unwrap();
        let mut external_part = BlobPart::new(
            external_uri,
            "application/vnd.ms-excel.externalLink".to_string(),
            external_link_records(records),
        );
        if let Some((relationship_id, relationship_type, target)) = relationship {
            external_part.rels_mut().add_relationship(
                (*relationship_type).to_string(),
                (*target).to_string(),
                (*relationship_id).to_string(),
                true,
            );
        }
        package.add_part(Box::new(external_part));
    }
    package
}

fn assert_external_link_limit(
    error: crate::package::error::Error,
    resource: ExternalLinkResource,
    actual: usize,
    maximum: usize,
) {
    match error {
        crate::package::error::Error::ExternalLinkLimitExceeded {
            resource: found_resource,
            actual: found_actual,
            maximum: found_maximum,
        } => {
            assert_eq!(found_resource, resource);
            assert_eq!(found_actual, actual);
            assert_eq!(found_maximum, maximum);
        },
        other => panic!("expected external-link limit error, got {other:?}"),
    }
}

#[test]
fn default_external_link_constructors_match_explicit_default_policy() {
    let records = external_workbook_records();
    let links = [(
        "rIdExternal1",
        records,
        Some((
            "rIdPath",
            relationship_type::EXTERNAL_LINK_PATH,
            "Book.xlsx",
        )),
    )];

    let default_workbook = Workbook::from_opc_package(package_with_external_links(&links)).unwrap();
    let explicit_workbook = Workbook::from_opc_package_with_external_link_limits(
        package_with_external_links(&links),
        ExternalLinkLimits::DEFAULT,
        crate::raw::Limits::DEFAULT,
    )
    .unwrap();
    assert_eq!(
        default_workbook.external_link_limits(),
        ExternalLinkLimits::DEFAULT
    );
    assert_eq!(
        default_workbook.external_links(),
        explicit_workbook.external_links()
    );

    let default_package = crate::Package::from_opc(package_with_external_links(&links)).unwrap();
    let explicit_package = crate::Package::from_opc_with_options(
        package_with_external_links(&links),
        crate::OpenOptions::new().external_link_limits(ExternalLinkLimits::DEFAULT),
    )
    .unwrap();
    assert_eq!(
        default_package.external_link_limits(),
        explicit_package.external_link_limits()
    );
    assert_eq!(
        default_package.workbook().unwrap().external_links(),
        explicit_package.workbook().unwrap().external_links()
    );
}

#[test]
fn eager_external_link_part_bytes_are_aggregated_across_parts() {
    let records = external_workbook_records();
    let part_bytes = external_link_records(&records).len();
    let links = [
        (
            "rIdExternal1",
            records.clone(),
            Some((
                "rIdPath",
                relationship_type::EXTERNAL_LINK_PATH,
                "Book1.xlsx",
            )),
        ),
        (
            "rIdExternal2",
            records,
            Some((
                "rIdPath",
                relationship_type::EXTERNAL_LINK_PATH,
                "Book2.xlsx",
            )),
        ),
    ];
    let limits = ExternalLinkLimits::builder()
        .max_part_bytes(part_bytes)
        .max_total_part_bytes(part_bytes)
        .build()
        .unwrap();

    let source_package = package_with_external_links(&links);
    let error = Workbook::from_opc_package_with_external_link_limits(
        source_package.clone(),
        limits,
        crate::raw::Limits::DEFAULT,
    )
    .unwrap_err();
    assert_external_link_limit(
        error,
        ExternalLinkResource::TotalPartBytes,
        part_bytes * 2,
        part_bytes,
    );

    let error = crate::Package::from_opc_with_options(
        source_package.clone(),
        crate::OpenOptions::new().external_link_limits(limits),
    )
    .unwrap_err();
    assert_external_link_limit(
        error,
        ExternalLinkResource::TotalPartBytes,
        part_bytes * 2,
        part_bytes,
    );

    let larger_limits = ExternalLinkLimits::builder()
        .max_part_bytes(part_bytes)
        .max_total_part_bytes(part_bytes * 2)
        .build()
        .unwrap();
    let workbook = Workbook::from_opc_package_with_external_link_limits(
        source_package,
        larger_limits,
        crate::raw::Limits::DEFAULT,
    )
    .unwrap();
    assert_eq!(workbook.external_link_limits(), larger_limits);
    assert_eq!(workbook.external_link_count(), 2);
    assert_eq!(
        workbook
            .external_link_iter()
            .map(|link| link.source())
            .collect::<Vec<_>>(),
        vec!["Book1.xlsx", "Book2.xlsx"]
    );
}

#[test]
fn eager_external_link_limits_are_atomic_and_reconstruct_with_policy() {
    let records = external_workbook_records();
    let links = [
        (
            "rIdExternal1",
            records.clone(),
            Some((
                "rIdPath",
                relationship_type::EXTERNAL_LINK_PATH,
                "Book1.xlsx",
            )),
        ),
        (
            "rIdExternal2",
            records,
            Some((
                "rIdPath",
                relationship_type::EXTERNAL_LINK_PATH,
                "Book2.xlsx",
            )),
        ),
    ];
    let restrictive = ExternalLinkLimits::builder().max_links(1).build().unwrap();

    let source_package = package_with_external_links(&links);
    let error = Workbook::from_opc_package_with_external_link_limits(
        source_package.clone(),
        restrictive,
        crate::raw::Limits::DEFAULT,
    )
    .unwrap_err();
    assert_external_link_limit(error, ExternalLinkResource::Links, 2, 1);

    let error = crate::Package::from_opc_with_options(
        source_package.clone(),
        crate::OpenOptions::new().external_link_limits(restrictive),
    )
    .unwrap_err();
    assert_external_link_limit(error, ExternalLinkResource::Links, 2, 1);

    let permissive = ExternalLinkLimits::builder().max_links(2).build().unwrap();
    let package = crate::Package::from_opc_with_options(
        source_package,
        crate::OpenOptions::new().external_link_limits(permissive),
    )
    .unwrap();
    assert_eq!(package.external_link_limits(), permissive);

    let workbook = package.workbook().unwrap();
    assert_eq!(workbook.external_link_limits(), permissive);
    assert_eq!(
        workbook
            .external_link_iter()
            .map(|link| link.source())
            .collect::<Vec<_>>(),
        vec!["Book1.xlsx", "Book2.xlsx"]
    );

    let reconstructed = package.clone().materialize_workbook().unwrap();
    assert_eq!(reconstructed.external_link_limits(), permissive);
    assert_eq!(
        reconstructed
            .external_link_iter()
            .map(|link| link.source())
            .collect::<Vec<_>>(),
        vec!["Book1.xlsx", "Book2.xlsx"]
    );
}

#[test]
fn custom_external_link_limits_survive_unrelated_opc_reparse() {
    let records = external_workbook_records();
    let links = [
        (
            "rIdExternal1",
            records.clone(),
            Some((
                "rIdPath",
                relationship_type::EXTERNAL_LINK_PATH,
                "Book1.xlsx",
            )),
        ),
        (
            "rIdExternal2",
            records,
            Some((
                "rIdPath",
                relationship_type::EXTERNAL_LINK_PATH,
                "Book2.xlsx",
            )),
        ),
    ];
    let part_bytes = external_link_records(&links[0].1).len();
    let limits = ExternalLinkLimits::builder()
        .max_part_bytes(part_bytes)
        .max_total_part_bytes(part_bytes * 2)
        .max_links(2)
        .build()
        .unwrap();
    let mut workbook = Workbook::from_opc_package_with_external_link_limits(
        package_with_external_links(&links),
        limits,
        crate::raw::Limits::DEFAULT,
    )
    .unwrap();
    let marker = PackURI::new("/xl/raw-edit-marker.bin").unwrap();
    workbook
        .edit_opc(|package| {
            package.try_add_part(Box::new(BlobPart::new(
                marker.clone(),
                "application/octet-stream".to_string(),
                b"unrelated mutation".to_vec(),
            )))?;
            Ok::<_, crate::package::error::Error>(())
        })
        .unwrap();

    assert_eq!(workbook.external_link_limits(), limits);
    assert_eq!(workbook.external_link_count(), 2);
    assert_eq!(
        workbook
            .external_link_iter()
            .map(|link| link.source())
            .collect::<Vec<_>>(),
        vec!["Book1.xlsx", "Book2.xlsx"]
    );
    assert_eq!(
        workbook.opc_package().get_part(&marker).unwrap().blob(),
        b"unrelated mutation"
    );
}

#[test]
fn eager_external_link_item_limits_are_aggregated_across_parts() {
    let links = [
        (
            "rIdExternal1",
            external_data_source_records(1, "Excel", "System", "Item1"),
            None,
        ),
        (
            "rIdExternal2",
            external_data_source_records(1, "Excel", "System", "Item2"),
            None,
        ),
    ];
    let limits = ExternalLinkLimits::builder().max_items(1).build().unwrap();
    let source_package = package_with_external_links(&links);
    let error = Workbook::from_opc_package_with_external_link_limits(
        source_package.clone(),
        limits,
        crate::raw::Limits::DEFAULT,
    )
    .unwrap_err();
    assert_external_link_limit(error, ExternalLinkResource::Items, 2, 1);

    let larger_limits = ExternalLinkLimits::builder().max_items(2).build().unwrap();
    let workbook = Workbook::from_opc_package_with_external_link_limits(
        source_package,
        larger_limits,
        crate::raw::Limits::DEFAULT,
    )
    .unwrap();
    assert_eq!(workbook.external_link_limits(), larger_limits);
    assert_eq!(workbook.external_link_count(), 2);
}

#[test]
fn eager_external_link_cell_limits_are_aggregated_across_parts() {
    let links = [
        (
            "rIdExternal1",
            external_data_source_records_with_cache(
                1,
                "Excel",
                "System",
                "Item1",
                kind::SUP_NAME_NUM,
                1.0f64.to_le_bytes().to_vec(),
            ),
            None,
        ),
        (
            "rIdExternal2",
            external_data_source_records_with_cache(
                1,
                "Excel",
                "System",
                "Item2",
                kind::SUP_NAME_NUM,
                2.0f64.to_le_bytes().to_vec(),
            ),
            None,
        ),
    ];
    let limits = ExternalLinkLimits::builder().max_cells(1).build().unwrap();
    let source_package = package_with_external_links(&links);
    let error = Workbook::from_opc_package_with_external_link_limits(
        source_package.clone(),
        limits,
        crate::raw::Limits::DEFAULT,
    )
    .unwrap_err();
    assert_external_link_limit(error, ExternalLinkResource::Cells, 2, 1);

    let larger_limits = ExternalLinkLimits::builder().max_cells(2).build().unwrap();
    let workbook = Workbook::from_opc_package_with_external_link_limits(
        source_package,
        larger_limits,
        crate::raw::Limits::DEFAULT,
    )
    .unwrap();
    assert_eq!(workbook.external_link_limits(), larger_limits);
    assert_eq!(workbook.external_link_count(), 2);
}

#[test]
fn eager_external_link_aggregate_boundaries_are_inclusive() {
    let links = [
        (
            "rIdExternal1",
            external_data_source_records_with_cache(
                1,
                "Excel",
                "System",
                "Item1",
                kind::SUP_NAME_NUM,
                1.0f64.to_le_bytes().to_vec(),
            ),
            None,
        ),
        (
            "rIdExternal2",
            external_data_source_records_with_cache(
                1,
                "Excel",
                "System",
                "Item2",
                kind::SUP_NAME_NUM,
                2.0f64.to_le_bytes().to_vec(),
            ),
            None,
        ),
    ];
    let part_bytes = external_link_records(&links[0].1).len();
    let limits = ExternalLinkLimits::builder()
        .max_part_bytes(part_bytes)
        .max_total_part_bytes(part_bytes * 2)
        .max_links(2)
        .max_items(2)
        .max_matrices(2)
        .max_cells(2)
        .build()
        .unwrap();
    let workbook = Workbook::from_opc_package_with_external_link_limits(
        package_with_external_links(&links),
        limits,
        crate::raw::Limits::DEFAULT,
    )
    .unwrap();
    assert_eq!(workbook.external_link_count(), 2);
    assert_eq!(workbook.external_link_limits(), limits);
    assert_eq!(
        workbook.external_link(0).unwrap().dde_items()[0].name(),
        "Item1"
    );
    assert_eq!(
        workbook.external_link(1).unwrap().dde_items()[0].name(),
        "Item2"
    );
    assert_eq!(
        workbook.external_link(0).unwrap().dde_items()[0]
            .cached_values()
            .unwrap()
            .values(),
        &[crate::external_link::CachedValue::Number(1.0)]
    );
}

#[test]
fn eager_dde_and_ole_targets_remain_inert() {
    let links = [
        (
            "rIdExternal1",
            external_data_source_records(1, "Excel", "System", "RatesItem"),
            None,
        ),
        (
            "rIdExternal2",
            external_data_source_records(2, "rIdPath", "Acme.Server", "ReportItem"),
            Some(("rIdPath", relationship_type::OLE_OBJECT, "Book.xlsx")),
        ),
    ];
    let limits = ExternalLinkLimits::builder()
        .max_links(2)
        .max_items(2)
        .build()
        .unwrap();
    let workbook = Workbook::from_opc_package_with_external_link_limits(
        package_with_external_links(&links),
        limits,
        crate::raw::Limits::DEFAULT,
    )
    .unwrap();
    let dde = workbook.external_link(0).unwrap();
    assert_eq!(dde.kind(), Kind::Dde);
    assert_eq!(dde.source(), "Excel");
    assert_eq!(dde.dde_topic(), Some("System"));
    assert_eq!(dde.dde_items()[0].name(), "RatesItem");

    let ole = workbook.external_link(1).unwrap();
    assert_eq!(ole.kind(), Kind::Ole);
    assert_eq!(ole.source(), "Book.xlsx");
    assert_eq!(ole.ole_program_id(), Some("Acme.Server"));
    assert_eq!(ole.ole_items()[0].name(), "ReportItem");
}

#[test]
fn reads_formula_records_from_real_workbook_fixture() {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/ooxml/xlsb/universal-content.xlsb"
    );
    let workbook = Workbook::new(File::open(path).unwrap()).unwrap();
    let mut formula_cells = Vec::new();
    for index in 0..workbook.worksheet_names.len() {
        let worksheet = workbook.worksheet(index).unwrap();
        if let Some((min_row, min_col, max_row, max_col)) = worksheet.dimensions() {
            for row in min_row..=max_row {
                for col in min_col..=max_col {
                    let Some(cell) = worksheet.get_cell(row - 1, col - 1) else {
                        continue;
                    };
                    if cell.is_formula() {
                        formula_cells.push((
                            worksheet.name().to_string(),
                            cell.coordinate(),
                            cell.value().clone(),
                            cell.formula_bytes().unwrap().to_vec(),
                            cell.formula_resolution_status(),
                            cell.cached_value().cloned(),
                            cell.raw_formula_bytes().map(|bytes| bytes.to_vec()),
                        ));
                    }
                }
            }
        }
    }
    assert_eq!(formula_cells.len(), 4);
    let formulas: Vec<_> = formula_cells
        .iter()
        .map(|cell| match &cell.2 {
            litchi_core::sheet::CellValue::Formula {
                formula,
                cached_value,
                ..
            } => (cell.1.as_str(), formula.as_str(), cached_value.as_deref()),
            value => panic!("expected decoded formula, found {value:?}"),
        })
        .collect();
    assert_eq!(formulas[0].0, "C1");
    assert_eq!(formulas[0].1, "(2*3)");
    assert_eq!(formulas[1].1, "(2+3)");
    assert_eq!(formulas[2].1, "(2-3)");
    assert_eq!(formulas[3].1, "(C1+C2)");
    assert!(matches!(
        formulas[3].2,
        Some(litchi_core::sheet::CellValue::Float(11.0))
    ));
    assert!(formula_cells.iter().all(|cell| !cell.3.is_empty()));
    assert!(
        formula_cells
            .iter()
            .all(|cell| cell.4 == Some(crate::FormulaResolutionStatus::Resolved))
    );
    for (_, _, value, _, _, cached_value, raw_formula_bytes) in &formula_cells {
        let litchi_core::sheet::CellValue::Formula {
            cached_value: nested_cached_value,
            ..
        } = value
        else {
            panic!("expected decoded formula, found {value:?}");
        };
        assert_eq!(nested_cached_value.as_deref(), cached_value.as_ref());
        assert!(raw_formula_bytes.is_none());
    }
}

#[test]
fn reads_conditional_formatting_from_real_workbook_fixture() {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/ooxml/xlsb/cond_format.xlsb"
    );
    let workbook = Workbook::new(File::open(path).unwrap()).unwrap();
    let worksheet = workbook.worksheet(0).unwrap();
    let formatting = worksheet.conditional_formattings();
    assert_eq!(formatting.len(), 1);
    assert_eq!(formatting[0].ranges, ["E3:E18"]);
    assert!(!formatting[0].pivot_only);
    assert_eq!(formatting[0].rules.len(), 1);
    let rule = &formatting[0].rules[0];
    assert_eq!(
        rule.rule_type,
        crate::conditional_formatting::RuleType::CellIs
    );
    assert_eq!(rule.template, 0);
    assert_eq!(rule.dxf_id, Some(0));
    assert_eq!(rule.priority, 1);
    assert_eq!(rule.parameter, 5);
    assert_eq!(rule.formula_texts, ["5"]);
}

#[test]
fn reads_rich_and_phonetic_shared_strings_from_local_fixtures() {
    let rich_path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/ooxml/xlsb/sample.xlsb"
    );
    let workbook = Workbook::new(File::open(rich_path).unwrap()).unwrap();
    let rich = workbook
        .shared_strings()
        .iter()
        .find(|value| !value.runs.is_empty())
        .expect("sample.xlsb should contain rich shared strings");
    assert_eq!(rich.text, "hello, xssf");
    assert_eq!(rich.runs[0].character_index, 0);
    let mut found_cell_text = false;
    for index in 0..workbook.worksheet_names.len() {
        let worksheet = workbook.worksheet(index).unwrap();
        let Some((min_row, min_col, max_row, max_col)) = worksheet.dimensions() else {
            continue;
        };
        for row in min_row..=max_row {
            for col in min_col..=max_col {
                found_cell_text |= worksheet.get_cell(row - 1, col - 1).is_some_and(|cell| {
                        matches!(cell.value(), litchi_core::sheet::CellValue::String(value) if value == "hello, xssf")
                    });
            }
        }
    }
    assert!(
        found_cell_text,
        "rich SST text should remain the cell value"
    );

    let phonetic_path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/ooxml/xlsb/51519.xlsb"
    );
    let workbook = Workbook::new(File::open(phonetic_path).unwrap()).unwrap();
    let phonetic = workbook
        .shared_strings()
        .iter()
        .find_map(|value| {
            value
                .phonetic
                .as_ref()
                .filter(|value| !value.runs.is_empty())
        })
        .expect("51519.xlsb should contain phonetic shared strings");
    assert_eq!(phonetic.font_id, 1);
    assert_eq!(
        phonetic.phonetic_type,
        crate::package::PhoneticType::FullWidthKatakana
    );
    assert_eq!(phonetic.alignment, crate::package::PhoneticAlignment::Left);
}

#[test]
fn reads_binary_comments_from_real_fixture() {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/ooxml/xlsb/comments.xlsb"
    );
    let workbook = Workbook::new(File::open(path).unwrap()).unwrap();
    let worksheet = workbook.worksheet(0).unwrap();
    assert_eq!(worksheet.comments().len(), 4);
    let first = &worksheet.comments()[0];
    assert_eq!((first.row, first.col), (0, 0));
    assert_eq!(first.author, "Sven Nissel");
    assert!(first.text.contains("comment top row1"));
    assert_eq!(first.runs.len(), 2);
}

#[test]
fn validates_shared_string_stream_structure_and_counts() {
    let mut item = vec![0];
    item.extend_from_slice(&wide_string("value"));
    let valid = vec![
        (
            kind::BEGIN_SST,
            [1u32.to_le_bytes(), 1u32.to_le_bytes()].concat(),
        ),
        (kind::SST_ITEM, item.clone()),
        (kind::END_SST, Vec::new()),
    ];
    let strings = parse_shared_string_records(&valid).unwrap();
    assert_eq!(strings[0].text, "value");

    let invalid_counts = vec![(
        kind::BEGIN_SST,
        [0u32.to_le_bytes(), 1u32.to_le_bytes()].concat(),
    )];
    assert!(matches!(
        parse_shared_string_records(&invalid_counts),
        Err(crate::package::error::Error::Unrecognized { .. })
    ));

    let missing_item = vec![
        (
            kind::BEGIN_SST,
            [2u32.to_le_bytes(), 2u32.to_le_bytes()].concat(),
        ),
        (kind::SST_ITEM, item),
        (kind::END_SST, Vec::new()),
    ];
    assert!(matches!(
        parse_shared_string_records(&missing_item),
        Err(crate::package::error::Error::Unrecognized { .. })
    ));

    let malformed_item = vec![
        (
            kind::BEGIN_SST,
            [1u32.to_le_bytes(), 1u32.to_le_bytes()].concat(),
        ),
        (kind::SST_ITEM, vec![1]),
        (kind::END_SST, Vec::new()),
    ];
    assert!(parse_shared_string_records(&malformed_item).is_err());
}

#[test]
fn resolves_cell_style_references_from_real_fixtures() {
    let mut saw_nondefault_style = false;
    for fixture in [
        "Simple.xlsb",
        "date.xlsb",
        "universal-content.xlsb",
        "cond_format.xlsb",
    ] {
        let path = format!(
            "{}/../../test-data/ooxml/xlsb/{fixture}",
            env!("CARGO_MANIFEST_DIR")
        );
        let workbook = Workbook::new(File::open(path).unwrap())
            .unwrap_or_else(|error| panic!("{fixture}: {error}"));
        assert!(!workbook.styles().cell_xfs.is_empty(), "{fixture}");
        for index in 0..workbook.worksheet_names.len() {
            let worksheet = workbook.worksheet(index).unwrap();
            if let Some((min_row, min_col, max_row, max_col)) = worksheet.dimensions() {
                for row in min_row..=max_row {
                    for col in min_col..=max_col {
                        let Some(cell) = worksheet.get_cell(row - 1, col - 1) else {
                            continue;
                        };
                        saw_nondefault_style |= cell.style_id() != 0;
                        assert!(workbook.style_for_cell(cell).is_some(), "{fixture}");
                    }
                }
            }
        }
    }
    assert!(saw_nondefault_style);
}

#[test]
fn opens_custom_number_fixture() {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/ooxml/xlsb/62815.xlsb"
    );
    let workbook = Workbook::new(File::open(path).unwrap()).unwrap();
    assert!(workbook.styles().num_fmts.keys().any(|id| *id >= 164));
    let worksheet = workbook.worksheet(0).unwrap();
    assert!(worksheet.dimensions().is_some());
}

#[test]
fn reads_external_book_metadata_from_local_fixture() {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/ooxml/xlsb/bug66682.xlsb"
    );

    let package = OpcPackage::open(path, litchi_opc::SourceLimits::default()).unwrap();
    let workbook = Workbook {
        package,
        #[cfg(feature = "encryption")]
        encryption: Default::default(),
        worksheet_cache: super::cache::WorksheetCache::new(),
        worksheets: Vec::new(),
        worksheet_names: Vec::new(),
        worksheet_positions: Vec::new(),
        worksheet_rel_ids: Vec::new(),
        sheet_tabs: Vec::new(),
        active_catalog_position: None,
        first_catalog_position: None,
        formula_context: Context::default(),
        raw_limits: crate::raw::Limits::DEFAULT,
        external_link_limits: ExternalLinkLimits::default(),
        shared_strings: Vec::new(),
        styles: StylesTable::default(),
        style_details: Default::default(),
        calc: Props::default(),
        is_1904: false,
        pivot_cache_definitions: Vec::new(),
        structured_tables: Vec::new(),
        chart_sheets: Vec::new(),
        sheet_drawings: Vec::new(),
        drawing_load_policy: super::model::DrawingLoadPolicy::Eager,
        connections: None,
        tolerance: crate::leniency::ToleranceReport::default(),
        leniency: crate::leniency::Leniency::Strict,
        semantic_limits: crate::SemanticLimits::new(),
        flags: Default::default(),
    };
    let uri = PackURI::new("/xl/externalLinks/externalLink1.bin").unwrap();
    let mut budget = ExternalLinkLimits::default().budget();
    let book = workbook
        .load_external_book_with_budget(&uri, &mut budget)
        .unwrap();
    assert!(book.metadata.is_workbook());
    assert_eq!(book.metadata.source(), "ab");
    assert_eq!(book.metadata.sheet_names(), &["ab"]);
}

#[test]
fn parses_external_workbook_sheet_and_name_metadata() {
    let book = parse_external_link(&external_workbook_records()).unwrap();
    assert!(book.metadata.is_workbook());
    assert_eq!(book.metadata.source(), "Book.xlsx");
    assert_eq!(book.metadata.sheet_names(), &["Data Sheet"]);
    assert_eq!(book.metadata().defined_names()[0].name(), "Rate");

    let link = book.metadata();
    assert_eq!(link.kind(), Kind::Workbook);
    assert!(link.is_workbook());
    assert_eq!(link.source(), "Book.xlsx");
    assert_eq!(link.dde_topic(), None);
    assert_eq!(link.ole_program_id(), None);
    assert_eq!(link.sheet_names(), &["Data Sheet".to_string()]);
    assert_eq!(link.defined_names()[0].name(), "Rate");
}

#[test]
fn exposes_inert_dde_and_ole_link_metadata() {
    let dde_records = external_data_source_records(1, "Excel", "System", "RatesItem");
    let dde = parse_external_link_with_relationship_type(&dde_records, None)
        .unwrap()
        .metadata();
    assert_eq!(dde.kind(), Kind::Dde);
    assert!(!dde.is_workbook());
    assert_eq!(dde.source(), "Excel");
    assert_eq!(dde.dde_topic(), Some("System"));
    assert_eq!(dde.ole_program_id(), None);
    assert!(dde.sheet_names().is_empty());
    assert_eq!(dde.dde_items()[0].name(), "RatesItem");

    let ole_records = external_data_source_records(2, "rIdPath", "Acme.Server", "ReportItem");
    let ole = parse_external_link_with_relationship_type(
        &ole_records,
        Some(relationship_type::OLE_OBJECT),
    )
    .unwrap()
    .metadata();
    assert_eq!(ole.kind(), Kind::Ole);
    assert!(!ole.is_workbook());
    assert_eq!(ole.source(), "Book.xlsx");
    assert_eq!(ole.dde_topic(), None);
    assert_eq!(ole.ole_program_id(), Some("Acme.Server"));
    assert!(ole.sheet_names().is_empty());
    assert_eq!(ole.ole_items()[0].name(), "ReportItem");
}

#[test]
fn rejects_invalid_external_item_flags_and_cache_framing() {
    let mut invalid_dde = external_data_source_records(1, "Excel", "System", "StatusItem");
    invalid_dde
        .iter_mut()
        .find(|(record_type, _)| *record_type == kind::SUP_NAME_BITS)
        .unwrap()
        .1[6] = 0;
    assert!(matches!(
        parse_external_link_with_relationship_type(&invalid_dde, None),
        Err(crate::package::error::Error::InvalidFormula(_))
    ));

    let mut truncated_cache =
        external_data_source_records(2, "rIdPath", "Acme.Server", "ReportItem");
    let end = truncated_cache.len() - 2;
    truncated_cache.splice(
        end..end,
        [
            (
                kind::SUP_NAME_VALUE_START,
                [1u32.to_le_bytes(), 2u32.to_le_bytes()].concat(),
            ),
            (kind::SUP_NAME_NUM, 1.0f64.to_le_bytes().to_vec()),
            (kind::SUP_NAME_VALUE_END, Vec::new()),
        ],
    );
    assert!(matches!(
        parse_external_link_with_relationship_type(
            &truncated_cache,
            Some(relationship_type::OLE_OBJECT),
        ),
        Err(crate::package::error::Error::InvalidFormula(_))
    ));
}

#[test]
fn validates_external_link_relationship_types() {
    assert!(matches!(
        parse_external_link_with_relationship_type(
            &external_workbook_records(),
            Some(relationship_type::OLE_OBJECT),
        ),
        Err(crate::package::error::Error::InvalidFormula(_))
    ));

    let dde_records = external_data_source_records(1, "Excel", "System", "Rates");
    assert!(matches!(
        parse_external_link_with_relationship_type(
            &dde_records,
            Some(relationship_type::EXTERNAL_LINK_PATH),
        ),
        Err(crate::package::error::Error::InvalidFormula(_))
    ));

    let ole_records = external_data_source_records(2, "rIdPath", "Acme.Server", "Report");
    assert!(matches!(
        parse_external_link_with_relationship_type(
            &ole_records,
            Some(relationship_type::EXTERNAL_LINK_PATH),
        ),
        Err(crate::package::error::Error::InvalidFormula(_))
    ));
}

#[test]
fn resolves_external_formula_tokens_from_package_relationships() {
    let workbook_uri = PackURI::new("/xl/workbook.bin").unwrap();
    let mut workbook_data = Vec::new();
    {
        let mut writer = Encoder::new(&mut workbook_data, crate::raw::Limits::DEFAULT);
        writer
            .write_record(kind::SUP_BOOK_SRC, &wide_string("rIdExternal"))
            .unwrap();
        let mut extern_sheet = 1u32.to_le_bytes().to_vec();
        extern_sheet.extend_from_slice(&0u32.to_le_bytes());
        extern_sheet.extend_from_slice(&0u32.to_le_bytes());
        extern_sheet.extend_from_slice(&0u32.to_le_bytes());
        writer
            .write_record(kind::EXTERN_SHEET, &extern_sheet)
            .unwrap();
    }
    let mut workbook_part = BlobPart::new(
        workbook_uri,
        "application/vnd.ms-excel.sheet.binary.macroEnabled.main".to_string(),
        workbook_data,
    );
    workbook_part.rels_mut().add_relationship(
        relationship_type::EXTERNAL_LINK.to_string(),
        "externalLinks/externalLink1.bin".to_string(),
        "rIdExternal".to_string(),
        false,
    );

    let external_uri = PackURI::new("/xl/externalLinks/externalLink1.bin").unwrap();
    let mut external_part = BlobPart::new(
        external_uri,
        "application/vnd.ms-excel.externalLink".to_string(),
        external_link_records(&external_workbook_records()),
    );
    external_part.rels_mut().add_relationship(
        relationship_type::EXTERNAL_LINK_PATH.to_string(),
        "Book.xlsx".to_string(),
        "rIdPath".to_string(),
        true,
    );

    let workbook_target = workbook_part
        .partname()
        .as_str()
        .trim_start_matches('/')
        .to_owned();
    let mut package = OpcPackage::new();
    package.rels_mut().add_relationship(
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
            .to_owned(),
        workbook_target,
        "rIdWorkbook".to_owned(),
        false,
    );
    package.add_part(Box::new(workbook_part));
    package.add_part(Box::new(external_part));
    let workbook = Workbook::from_opc_package(package).unwrap();

    let links = workbook.external_links();
    assert_eq!(links.len(), 1);
    let link = &links[0];
    assert_eq!(link.kind(), Kind::Workbook);
    assert_eq!(link.source(), "Book.xlsx");
    assert_eq!(link.sheet_names(), &["Data Sheet".to_string()]);
    assert_eq!(link.defined_names()[0].name(), "Rate");

    let reference = Parser::new(&[0x5A, 0, 0, 0, 0, 0, 0, 0, 0], crate::raw::Limits::DEFAULT)
        .parse()
        .unwrap();
    assert_eq!(
        Compiler::try_tokens_to_string_with_resolution(&reference, &workbook.formula_context)
            .unwrap(),
        "'[Book.xlsx]Data Sheet'!$A$1"
    );
    let name = Parser::new(&[0x59, 0, 0, 1, 0, 0, 0], crate::raw::Limits::DEFAULT)
        .parse()
        .unwrap();
    assert_eq!(
        Compiler::try_tokens_to_string_with_resolution(&name, &workbook.formula_context).unwrap(),
        "'[Book.xlsx]'!Rate"
    );
}

#[test]
fn rejects_malformed_external_workbook_record_sequences() {
    let mut duplicate_tabs = external_workbook_records();
    duplicate_tabs.insert(2, duplicate_tabs[1].clone());
    assert!(matches!(
        parse_external_link(&duplicate_tabs),
        Err(crate::package::error::Error::InvalidFormula(_))
    ));

    let mut unclosed_name = external_workbook_records();
    unclosed_name.remove(5);
    assert!(matches!(
        parse_external_link(&unclosed_name),
        Err(crate::package::error::Error::InvalidFormula(_))
    ));

    let mut trailing_record = external_workbook_records();
    trailing_record.push((kind::SUP_NAME_END, Vec::new()));
    assert!(matches!(
        parse_external_link(&trailing_record),
        Err(crate::package::error::Error::InvalidFormula(_))
    ));
}

#[test]
fn loads_typed_pivot_cache_definitions_from_package_relationships() {
    // workbook.bin declares one PivotCache (idSx 12) related to a
    // pivotCacheDefinition part.
    let mut cache_id = 12u32.to_le_bytes().to_vec();
    cache_id.extend_from_slice(&wide_string("rIdCache"));
    let workbook_data = external_link_records(&[
        (kind::BEGIN_PIVOT_CACHE_IDS, Vec::new()),
        (kind::BEGIN_PIVOT_CACHE_ID, cache_id),
        (kind::END_PIVOT_CACHE_ID, Vec::new()),
        (kind::END_PIVOT_CACHE_IDS, Vec::new()),
    ]);
    let workbook_uri = PackURI::new("/xl/workbook.bin").unwrap();
    let mut workbook_part = BlobPart::new(
        workbook_uri,
        "application/vnd.ms-excel.sheet.binary.macroEnabled.main".to_string(),
        workbook_data,
    );
    workbook_part.rels_mut().add_relationship(
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition"
            .to_string(),
        "pivotCache/pivotCacheDefinition1.bin".to_string(),
        "rIdCache".to_string(),
        false,
    );

    // Minimal worksheet-range PivotCache definition stream.
    let mut definition = vec![
        3,           // bVerCacheLastRefresh
        0,           // bVerCacheRefreshableMin
        2,           // bVerCacheCreated
        0b0001_0001, // fSaveData | fEnableRefresh
    ];
    definition.extend_from_slice(&(-1i32).to_le_bytes()); // citmGhostMax
    definition.extend_from_slice(&44_000.0f64.to_le_bytes()); // xnumRefreshedDate
    definition.push(0x00); // no optional strings
    definition.extend_from_slice(&5u32.to_le_bytes()); // cRecords
    definition.extend_from_slice(&[0; 4]); // unused (fLoadRefreshedWho = 0)
    let mut source = Vec::new();
    source.extend_from_slice(&0u32.to_le_bytes()); // iSrcType = sheet
    source.extend_from_slice(&0u32.to_le_bytes()); // dwConnID
    let mut range = vec![0x00, 0x00, 0b0000_0010]; // fLoadSheet
    range.extend_from_slice(&wide_string("Data"));
    for value in [0i32, 9, 0, 3] {
        range.extend_from_slice(&value.to_le_bytes());
    }
    let definition_part = BlobPart::new(
        PackURI::new("/xl/pivotCache/pivotCacheDefinition1.bin").unwrap(),
        "application/vnd.ms-excel.pivotCacheDefinition".to_string(),
        external_link_records(&[
            (kind::BEGIN_PIVOT_CACHE_DEF, definition),
            (kind::BEGIN_PCD_SOURCE, source),
            (kind::BEGIN_PCDS_RANGE, range),
            (kind::END_PCDS_RANGE, Vec::new()),
            (kind::END_PCD_SOURCE, Vec::new()),
            (kind::END_PIVOT_CACHE_DEF, Vec::new()),
        ]),
    );

    let workbook_target = workbook_part
        .partname()
        .as_str()
        .trim_start_matches('/')
        .to_owned();
    let mut package = OpcPackage::new();
    package.rels_mut().add_relationship(
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
            .to_owned(),
        workbook_target,
        "rIdWorkbook".to_owned(),
        false,
    );
    package.add_part(Box::new(workbook_part));
    package.add_part(Box::new(definition_part));
    let workbook = Workbook::from_opc_package(package).unwrap();

    let definitions = workbook.pivot_cache_definitions();
    assert_eq!(definitions.len(), 1);
    assert_eq!(definitions[0].0, 12);
    let definition = workbook.pivot_cache_definition(12).unwrap();
    assert!(definition.save_data);
    assert_eq!(definition.record_count, 5);
    let source = definition.source.as_ref().unwrap();
    assert_eq!(
        source.source_type,
        crate::package::pivot::PivotCacheSourceType::Worksheet
    );
    let worksheet = source.worksheet.as_ref().unwrap();
    assert_eq!(worksheet.sheet_name.as_deref(), Some("Data"));
    assert_eq!(
        worksheet.range,
        Some(crate::package::pivot::PivotCacheRange {
            first_row: 0,
            last_row: 9,
            first_column: 0,
            last_column: 3,
        })
    );
    assert!(workbook.pivot_cache_definition(99).is_none());
}

/// Hash every part of an OPC package: its content type, bytes, and declared
/// relationships, in a stable order.
fn package_digest(package: &OpcPackage) -> Vec<String> {
    let mut digests: Vec<String> = package
        .try_iter_parts()
        .map(|part| part.expect("part payload decodes"))
        .map(|part| {
            let mut hasher = DefaultHasher::new();
            part.content_type().hash(&mut hasher);
            part.blob().hash(&mut hasher);
            let mut relationships: Vec<String> = part
                .rels()
                .iter()
                .map(|relationship| {
                    format!(
                        "{}\u{1f}{}\u{1f}{}\u{1f}{}",
                        relationship.r_id(),
                        relationship.reltype(),
                        relationship.target_ref(),
                        relationship.is_external()
                    )
                })
                .collect();
            relationships.sort();
            relationships.hash(&mut hasher);
            format!("{} {:016x}", part.partname().as_str(), hasher.finish())
        })
        .collect();
    digests.sort();
    digests
}

/// Render a styles table with its one hash-ordered field sorted, so two
/// equal tables always project to the same string.
fn styles_projection(styles: &StylesTable) -> String {
    let mut num_fmts: Vec<(u32, &String)> = styles
        .num_fmts
        .iter()
        .map(|(id, format)| (*id, format))
        .collect();
    num_fmts.sort();
    let fonts = &styles.fonts;
    let fills = &styles.fills;
    let borders = &styles.borders;
    let cell_xfs = &styles.cell_xfs;
    let cell_style_xfs = &styles.cell_style_xfs;
    format!(
        "fonts={fonts:?} fills={fills:?} borders={borders:?} num_fmts={num_fmts:?} \
         cell_xfs={cell_xfs:?} cell_style_xfs={cell_style_xfs:?}"
    )
}

/// Project every field of a parsed workbook into one comparable string.
///
/// The destructuring is exhaustive on purpose: a field added to [`Workbook`]
/// later will not compile until this projection covers it too.
fn workbook_projection(workbook: &Workbook) -> String {
    let Workbook {
        package,
        #[cfg(feature = "encryption")]
            encryption: _,
        worksheet_cache: _,
        worksheets,
        worksheet_names,
        worksheet_positions,
        worksheet_rel_ids,
        sheet_tabs,
        active_catalog_position,
        first_catalog_position,
        formula_context,
        raw_limits: _,
        external_link_limits,
        shared_strings,
        styles,
        style_details: _,
        calc,
        is_1904,
        pivot_cache_definitions,
        structured_tables,
        chart_sheets,
        sheet_drawings,
        drawing_load_policy,
        connections,
        tolerance,
        leniency,
        semantic_limits,
        flags,
    } = workbook;
    let package = package_digest(package).join("\n  ");
    let styles = styles_projection(styles);
    let sheet_tabs = sheet_tabs
        .iter()
        .map(|tab| (tab.kind(), tab.state()))
        .collect::<Vec<_>>();
    format!(
        "package=\n  {package}\nworksheets={worksheets:?}\nworksheet_names={worksheet_names:?}\n\
         worksheet_positions={worksheet_positions:?}\nworksheet_rel_ids={worksheet_rel_ids:?}\n\
         sheet_tabs={sheet_tabs:?}\n\
         active_catalog_position={active_catalog_position:?}\n\
         first_catalog_position={first_catalog_position:?}\n\
         formula_context={formula_context:?}\nexternal_link_limits={external_link_limits:?}\n\
         shared_strings={shared_strings:?}\nstyles={styles}\ncalc={calc:?}\nis_1904={is_1904:?}\n\
         pivot_cache_definitions={pivot_cache_definitions:?}\n\
         structured_tables={structured_tables:?}\nchart_sheets={chart_sheets:?}\n\
         sheet_drawings={sheet_drawings:?}\ndrawing_load_policy={drawing_load_policy:?}\n\
         connections={connections:?}\ntolerance={tolerance:?}\nleniency={leniency:?}\n\
         semantic_limits={semantic_limits:?}\nflags={flags:?}"
    )
}

/// Parse the package a workbook currently publishes.
fn reparse_published_package(workbook: &Workbook) -> Workbook {
    Workbook::from_opc_package_with_external_link_limits(
        workbook.opc_package().clone(),
        workbook.external_link_limits(),
        crate::raw::Limits::DEFAULT,
    )
    .unwrap()
}

#[test]
fn exact_noop_cell_value_commit_publishes_nothing() {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/ooxml/xlsb/Simple.xlsb"
    );
    let mut workbook = Workbook::new(File::open(path).unwrap()).unwrap();
    let before = workbook_projection(&workbook);
    let before_bytes = workbook.to_package().to_bytes().unwrap();
    let package = workbook.to_package();
    let name = workbook.worksheet_names()[0].clone();
    let edit = package
        .edit_cell_values(name)
        .unwrap()
        .resolve()
        .unwrap()
        .expect("worksheet selector");
    let commit = edit.commit().unwrap();
    assert!(
        commit.patch().is_noop(),
        "the control commit must change no package bytes"
    );
    let published = commit.into_package();
    assert_eq!(published.to_bytes().unwrap(), before_bytes);
    workbook = published.materialize_workbook().unwrap();
    assert_eq!(workbook_projection(&workbook), before);
    assert_eq!(
        workbook_projection(&workbook),
        workbook_projection(&reparse_published_package(&workbook)),
        "skipping the no-op reparse must leave the workbook a parse of its own package"
    );
}

#[test]
fn cell_value_publication_installs_the_parse_that_validated_it() {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/ooxml/xlsb/Simple.xlsb"
    );
    let mut workbook = Workbook::new(File::open(path).unwrap()).unwrap();
    let before = workbook_projection(&workbook);

    let package = workbook.to_package();
    let name = workbook.worksheet_names()[0].clone();
    let mut edit = package
        .edit_cell_values(name)
        .unwrap()
        .resolve()
        .unwrap()
        .expect("worksheet selector");
    edit.insert(
        crate::cell_values::Reference::new(10_001, 100).unwrap(),
        crate::cell_values::StyleIndex::new(0).unwrap(),
        crate::cell_values::Value::Number(1.0),
    )
    .unwrap();
    let commit = edit.commit().unwrap();
    assert!(!commit.patch().is_noop());

    workbook = commit.into_package().materialize_workbook().unwrap();

    assert_ne!(workbook_projection(&workbook), before);
    assert_eq!(
        workbook_projection(&workbook),
        workbook_projection(&reparse_published_package(&workbook)),
        "the published parse must be what parsing the published bytes produces"
    );
}

#[test]
fn refused_cell_value_publication_leaves_the_workbook_unchanged() {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/ooxml/xlsb/Simple.xlsb"
    );
    let workbook = Workbook::new(File::open(path).unwrap()).unwrap();
    let before = workbook_projection(&workbook);

    let package = workbook.to_package();
    let name = workbook.worksheet_names()[0].clone();
    let mut edit = package
        .edit_cell_values(name)
        .unwrap()
        .resolve()
        .unwrap()
        .expect("worksheet selector");
    edit.insert(
        crate::cell_values::Reference::new(10_001, 100).unwrap(),
        crate::cell_values::StyleIndex::new(0x00FF_FFFF).unwrap(),
        crate::cell_values::Value::Number(1.0),
    )
    .unwrap();
    assert!(edit.commit().is_err());
    assert_eq!(
        workbook_projection(&workbook),
        before,
        "a refused commit must leave the published snapshot exactly as it was"
    );
}
