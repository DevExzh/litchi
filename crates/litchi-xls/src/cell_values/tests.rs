use super::*;
use litchi_cfb::{
    OleFile, OleFileLimits, OleWriter, OutputProgress, OverlaySourceMode, SharedOleFile,
    SharedOleFileLimits,
};
use std::io::Write;
use std::sync::{
    Arc,
    atomic::{AtomicU64, Ordering},
};

fn package() -> Vec<u8> {
    let mut writer = crate::Builder::new();
    let sheet = writer.add_worksheet("Sheet1").unwrap();
    writer.write_number(sheet, 3, 2, 4.5).unwrap();
    writer.write_number(sheet, 4, 0, 1.0).unwrap();
    writer.write_number(sheet, 4, 1, 2.0).unwrap();
    writer.write_string(sheet, 6, 0, "alpha").unwrap();
    writer.write_string(sheet, 6, 1, "beta").unwrap();
    writer.write_string(sheet, 6, 2, "alpha").unwrap();
    writer.write_boolean(sheet, 7, 0, true).unwrap();
    writer.write_formula(sheet, 8, 0, "1+1").unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut output).unwrap();
    let mut package = ObjectPackage::open_with_options(
        output.into_inner(),
        OpenOptions::new()
            .targets(Targets::default())
            .limits(Limits::default()),
    )
    .unwrap()
    .edit()
    .unwrap();
    package
        .add_stream(vec!["Opaque".to_string()], b"untouched".to_vec())
        .unwrap();
    crate::scoped::object_editor_bytes(&package).unwrap()
}

fn protected_package(worksheet: bool) -> Vec<u8> {
    let mut writer = crate::Builder::new();
    let sheet = writer.add_worksheet("Sheet1").unwrap();
    writer.write_number(sheet, 3, 2, 4.5).unwrap();
    if worksheet {
        writer
            .protect_sheet(sheet, Some("sheet"), true, true)
            .unwrap();
    } else {
        writer.protect_workbook(Some("book"), true, false);
    }
    let mut output = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut output).unwrap();
    output.into_inner()
}

fn fixed_numeric_family_package(storage: Storage) -> (Vec<u8>, Reference) {
    let source = package();
    let mut ole = OleFile::open(Cursor::new(source), litchi_cfb::OleFileLimits::default()).unwrap();
    let workbook = ole.open_stream(&["Workbook"]).unwrap();
    let mut records = Vec::new();
    let parsed =
        Records::new(&workbook, litchi_biff::Limits::default()).expect("valid BIFF limits");
    for record in parsed {
        let record = record.unwrap();
        records.push((record.kind().get(), record.payload().to_vec()));
    }

    let number_indices = records
        .iter()
        .enumerate()
        .filter(|(_, (kind, _))| *kind == NUMBER)
        .map(|(index, _)| index)
        .collect::<Vec<_>>();
    let (indices, reference) = match storage {
        Storage::Rk => {
            let index = *number_indices.first().unwrap();
            let payload = &records[index].1;
            (
                vec![index],
                Reference::new(
                    u32::from(u16::from_le_bytes([payload[0], payload[1]])),
                    u32::from(u16::from_le_bytes([payload[2], payload[3]])),
                )
                .unwrap(),
            )
        },
        Storage::MulRk => {
            let pair = number_indices
                .windows(2)
                .find(|pair| {
                    pair[1] == pair[0] + 1
                        && records[pair[0]].1[0..2] == records[pair[1]].1[0..2]
                        && u16::from_le_bytes([records[pair[1]].1[2], records[pair[1]].1[3]])
                            == u16::from_le_bytes([records[pair[0]].1[2], records[pair[0]].1[3]])
                                + 1
                })
                .map(|pair| [pair[0], pair[1]])
                .unwrap();
            let payload = &records[pair[0]].1;
            (
                pair.to_vec(),
                Reference::new(
                    u32::from(u16::from_le_bytes([payload[0], payload[1]])),
                    u32::from(u16::from_le_bytes([payload[2], payload[3]])),
                )
                .unwrap(),
            )
        },
        Storage::Number => panic!("the native package already contains Number records"),
        Storage::BoolErr
        | Storage::Blank
        | Storage::InlineText
        | Storage::LabelSst
        | Storage::Formula => {
            panic!("test fixture requests a nonnumeric storage family")
        },
    };
    let mut transformed = Vec::new();
    for (index, (kind, payload)) in records.iter().enumerate() {
        if storage == Storage::MulRk && index == indices[1] {
            continue;
        }
        let mut payload = payload.clone();
        if index == indices[0] {
            if storage == Storage::Rk {
                payload.truncate(10);
                let rk = encode_rk(f64::from_le_bytes(
                    records[index].1[6..14].try_into().unwrap(),
                ))
                .unwrap();
                payload[6..10].copy_from_slice(&rk.to_le_bytes());
                transformed.push((RK, payload));
                continue;
            }
            let first = &records[indices[0]].1;
            let second = &records[indices[1]].1;
            let mut packed = Vec::with_capacity(18);
            packed.extend_from_slice(&first[0..4]);
            packed.extend_from_slice(&first[4..10]);
            packed.extend_from_slice(&second[4..10]);
            packed.extend_from_slice(&u16::from_le_bytes([second[2], second[3]]).to_le_bytes());
            transformed.push((MUL_RK, packed));
            continue;
        }
        transformed.push((*kind, payload));
    }
    let mut rebuilt = Vec::new();
    for (kind, payload) in transformed {
        rebuilt.extend_from_slice(&kind.to_le_bytes());
        rebuilt.extend_from_slice(&(u16::try_from(payload.len()).unwrap()).to_le_bytes());
        rebuilt.extend_from_slice(&payload);
    }
    let opaque = ole.open_stream(&["Opaque"]).unwrap();
    let mut writer = OleWriter::new();
    writer.create_stream(&["Workbook"], &rebuilt).unwrap();
    writer.create_stream(&["Opaque"], &opaque).unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    (output.into_inner(), reference)
}

fn mul_blank_family_package() -> (Vec<u8>, Reference) {
    let (source, reference) = fixed_numeric_family_package(Storage::MulRk);
    let mut ole = OleFile::open(Cursor::new(source), litchi_cfb::OleFileLimits::default()).unwrap();
    let workbook = ole.open_stream(&["Workbook"]).unwrap();
    let mut rebuilt = Vec::new();
    let mut replaced = false;
    for record in
        Records::new(&workbook, litchi_biff::Limits::default()).expect("valid BIFF limits")
    {
        let record = record.unwrap();
        let mut kind = record.kind().get();
        let mut payload = record.payload().to_vec();
        if kind == MUL_RK {
            assert_eq!(payload.len(), 18);
            let mut blank = Vec::with_capacity(10);
            blank.extend_from_slice(&payload[0..4]);
            blank.extend_from_slice(&payload[4..6]);
            blank.extend_from_slice(&payload[10..12]);
            blank.extend_from_slice(&payload[16..18]);
            kind = MUL_BLANK;
            payload = blank;
            replaced = true;
        }
        rebuilt.extend_from_slice(&kind.to_le_bytes());
        rebuilt.extend_from_slice(&(u16::try_from(payload.len()).unwrap()).to_le_bytes());
        rebuilt.extend_from_slice(&payload);
    }
    assert!(replaced);
    let opaque = ole.open_stream(&["Opaque"]).unwrap();
    let mut writer = OleWriter::new();
    writer.create_stream(&["Workbook"], &rebuilt).unwrap();
    writer.create_stream(&["Opaque"], &opaque).unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    (output.into_inner(), reference)
}

fn raw_rk_family_package(storage: Storage, raw_values: &[u32]) -> (Vec<u8>, Reference) {
    let (source, reference) = fixed_numeric_family_package(storage);
    let mut ole = OleFile::open(Cursor::new(source), litchi_cfb::OleFileLimits::default()).unwrap();
    let workbook = ole.open_stream(&["Workbook"]).unwrap();
    let mut rebuilt = Vec::new();
    let mut replaced = false;
    for record in
        Records::new(&workbook, litchi_biff::Limits::default()).expect("valid BIFF limits")
    {
        let record = record.unwrap();
        let kind = record.kind().get();
        let mut payload = record.payload().to_vec();
        match storage {
            Storage::Rk if kind == RK => {
                assert_eq!(raw_values.len(), 1);
                payload[6..10].copy_from_slice(&raw_values[0].to_le_bytes());
                replaced = true;
            },
            Storage::MulRk if kind == MUL_RK => {
                assert_eq!(raw_values.len(), 2);
                for (index, raw) in raw_values.iter().enumerate() {
                    let offset = 6 + index * 6;
                    payload[offset..offset + 4].copy_from_slice(&raw.to_le_bytes());
                }
                replaced = true;
            },
            _ => {},
        }
        rebuilt.extend_from_slice(&kind.to_le_bytes());
        rebuilt.extend_from_slice(&(u16::try_from(payload.len()).unwrap()).to_le_bytes());
        rebuilt.extend_from_slice(&payload);
    }
    assert!(replaced);
    let opaque = ole.open_stream(&["Opaque"]).unwrap();
    let mut writer = OleWriter::new();
    writer.create_stream(&["Workbook"], &rebuilt).unwrap();
    writer.create_stream(&["Opaque"], &opaque).unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    (output.into_inner(), reference)
}

fn formula_free_package() -> Vec<u8> {
    let mut writer = crate::Builder::new();
    let sheet = writer.add_worksheet("Plain").unwrap();
    writer.write_number(sheet, 1, 0, 1.0).unwrap();
    writer.write_number(sheet, 3, 1, 2.0).unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut output).unwrap();
    output.into_inner()
}

fn formula_package(formula: &str) -> Vec<u8> {
    let mut writer = crate::Builder::new();
    let sheet = writer.add_worksheet("Formula").unwrap();
    writer.write_formula(sheet, 0, 0, formula).unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut output).unwrap();
    output.into_inner()
}

const ANCILLARY_MEMORY_TOKENS: [u8; 18] = [
    0x46, 0x12, 0x34, 0x56, 0x78, 11, 0, 0x24, 0, 0, 0, 0, 0x24, 1, 0, 1, 0, 0x11,
];
const ANCILLARY_MEMORY_EXTRA: [u8; 10] = [1, 0, 0, 0, 1, 0, 0, 0, 1, 0];

fn ancillary_formula_package() -> Vec<u8> {
    let source = formula_package("1+1");
    let mut ole = OleFile::open(Cursor::new(source), litchi_cfb::OleFileLimits::default()).unwrap();
    let workbook = ole.open_stream(&["Workbook"]).unwrap();
    let mut rebuilt = Vec::new();
    let mut patched = false;
    for record in
        Records::new(&workbook, litchi_biff::Limits::default()).expect("valid BIFF limits")
    {
        let record = record.unwrap();
        let kind = record.kind().get();
        let mut payload = record.payload().to_vec();
        if kind == 0x0006 && !patched {
            payload[20..22].copy_from_slice(
                &u16::try_from(ANCILLARY_MEMORY_TOKENS.len())
                    .unwrap()
                    .to_le_bytes(),
            );
            payload.truncate(22);
            payload.extend_from_slice(&ANCILLARY_MEMORY_TOKENS);
            payload.extend_from_slice(&ANCILLARY_MEMORY_EXTRA);
            patched = true;
        }
        rebuilt.extend_from_slice(&kind.to_le_bytes());
        rebuilt.extend_from_slice(&u16::try_from(payload.len()).unwrap().to_le_bytes());
        rebuilt.extend_from_slice(&payload);
    }
    assert!(patched, "seed package has no Formula record");

    let mut writer = OleWriter::new();
    writer.create_stream(&["Workbook"], &rebuilt).unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    output.into_inner()
}

fn positioned_formula_package(formula: &str, row: u32, column: u16) -> Vec<u8> {
    let mut writer = crate::Builder::new();
    let sheet = writer.add_worksheet("Formula").unwrap();
    writer.write_formula(sheet, row, column, formula).unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut output).unwrap();
    output.into_inner()
}

fn signed_package() -> Vec<u8> {
    let mut ole =
        OleFile::open(Cursor::new(package()), litchi_cfb::OleFileLimits::default()).unwrap();
    let workbook = ole.open_stream(&["Workbook"]).unwrap();
    let opaque = ole.open_stream(&["Opaque"]).unwrap();
    let mut writer = OleWriter::new();
    writer.create_stream(&["Workbook"], &workbook).unwrap();
    writer.create_stream(&["Opaque"], &opaque).unwrap();
    writer
        .create_stream(&["DigitalSignature"], b"signature")
        .unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    output.into_inner()
}

fn macro_package() -> Vec<u8> {
    let mut ole =
        OleFile::open(Cursor::new(package()), litchi_cfb::OleFileLimits::default()).unwrap();
    let workbook = ole.open_stream(&["Workbook"]).unwrap();
    let opaque = ole.open_stream(&["Opaque"]).unwrap();
    let mut writer = OleWriter::new();
    writer.create_stream(&["Workbook"], &workbook).unwrap();
    writer.create_stream(&["Opaque"], &opaque).unwrap();
    writer.create_storage(&["_VBA_PROJECT_CUR"]).unwrap();
    writer.create_storage(&["_VBA_PROJECT_CUR", "VBA"]).unwrap();
    writer
        .create_stream(&["_VBA_PROJECT_CUR", "VBA", "_VBA_PROJECT"], b"project")
        .unwrap();
    writer
        .create_stream(&["_VBA_PROJECT_CUR", "VBA", "dir"], b"dir")
        .unwrap();
    writer
        .create_stream(&["_VBA_PROJECT_CUR", "VBA", "Module1"], b"module")
        .unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    output.into_inner()
}

fn empty_macro_storage_package() -> Vec<u8> {
    let mut ole =
        OleFile::open(Cursor::new(package()), litchi_cfb::OleFileLimits::default()).unwrap();
    let workbook = ole.open_stream(&["Workbook"]).unwrap();
    let opaque = ole.open_stream(&["Opaque"]).unwrap();
    let mut writer = OleWriter::new();
    writer.create_stream(&["Workbook"], &workbook).unwrap();
    writer.create_stream(&["Opaque"], &opaque).unwrap();
    writer.create_storage(&["_VBA_PROJECT_CUR"]).unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    output.into_inner()
}

fn topology_with_clsids_package() -> Vec<u8> {
    let mut ole =
        OleFile::open(Cursor::new(package()), litchi_cfb::OleFileLimits::default()).unwrap();
    let workbook = ole.open_stream(&["Workbook"]).unwrap();
    let opaque = ole.open_stream(&["Opaque"]).unwrap();
    let mut writer = OleWriter::new();
    writer.create_stream(&["Workbook"], &workbook).unwrap();
    writer.create_stream(&["Opaque"], &opaque).unwrap();
    writer.create_storage(&["Metadata"]).unwrap();
    writer
        .create_stream(&["Metadata", "Payload"], b"metadata")
        .unwrap();
    writer.set_root_clsid([0x11; 16]);
    writer.set_storage_clsid(&["Metadata"], [0x22; 16]).unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    output.into_inner()
}

fn directory_signature(
    bytes: &[u8],
) -> Vec<(u32, String, u8, String, u32, u32, u32, u32, u64, bool)> {
    let snapshot = Snapshot::from_bytes(bytes.to_vec(), Limits::default()).unwrap();
    let shared = SharedOleFile::open_owned_vec(
        Arc::clone(&snapshot.inner.bytes),
        snapshot.inner.source_version,
        SharedOleFileLimits::default(),
    )
    .unwrap();
    shared
        .directory_entries()
        .map(|entry| {
            (
                entry.sid,
                entry.name.clone(),
                entry.entry_type,
                entry.clsid.clone(),
                entry.sid_left,
                entry.sid_right,
                entry.sid_child,
                entry.start_sector,
                entry.size,
                entry.is_minifat,
            )
        })
        .collect()
}

fn stream(bytes: &[u8], name: &str) -> Vec<u8> {
    OleFile::open(Cursor::new(bytes), litchi_cfb::OleFileLimits::default())
        .unwrap()
        .open_stream(&[name])
        .unwrap()
}

fn retained_edit_limits(bytes: &[u8]) -> (Limits, OleFileLimits) {
    let workbook_bytes = u64::try_from(stream(bytes, "Workbook").len()).unwrap();
    let package_bytes = u64::try_from(bytes.len()).unwrap();
    let limits = Limits {
        max_stream_size: workbook_bytes,
        max_total_size: package_bytes,
        ..Limits::default()
    };
    let cfb_limits = OleFileLimits::new(package_bytes).unwrap();
    (limits, cfb_limits)
}

#[test]
fn edits_only_one_number_field_and_round_trips_patch() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let reference = Reference::new(3, 2).unwrap();
    let worksheet = source.worksheet("Sheet1".into()).unwrap().unwrap();
    assert_eq!(worksheet.position(), 0);
    assert_eq!(worksheet.number(reference).unwrap().unwrap().value(), 4.5);

    let before_workbook = source.workbook_stream().to_vec();
    let mut edit = source.edit();
    edit.set_number(0usize.into(), reference, 9.25).unwrap();
    let commit = edit.commit().unwrap();
    assert!(Arc::ptr_eq(
        &source.inner.shared_strings,
        &commit.package().inner.shared_strings
    ));
    assert!(Arc::ptr_eq(
        &source.inner.shared_string_properties,
        &commit.package().inner.shared_string_properties
    ));
    assert!(Arc::ptr_eq(
        &source.inner.xf_records,
        &commit.package().inner.xf_records
    ));
    assert_eq!(commit.diagnostics().changed_number_fields(), 1);
    assert_eq!(commit.diagnostics().touched_streams(), 1);
    let after_workbook = commit.package().workbook_stream();
    assert_eq!(before_workbook.len(), after_workbook.len());
    assert_eq!(
        before_workbook
            .iter()
            .zip(after_workbook)
            .filter(|(left, right)| left != right)
            .count(),
        2
    );
    assert_eq!(stream(source.bytes(), "Opaque"), b"untouched");
    assert_eq!(stream(commit.package().bytes(), "Opaque"), b"untouched");
    assert_eq!(
        source
            .worksheet("Sheet1".into())
            .unwrap()
            .unwrap()
            .number(reference)
            .unwrap()
            .unwrap()
            .value(),
        4.5
    );

    let applied = commit.patch().apply(&source).unwrap();
    let value = applied
        .worksheet("Sheet1".into())
        .unwrap()
        .unwrap()
        .number(reference)
        .unwrap()
        .unwrap()
        .value();
    assert_eq!(value, 9.25);
    assert!(commit.patch().apply(&applied).is_err());
    assert_eq!(
        commit.patch().inverse().apply(&applied).unwrap().bytes(),
        source.bytes()
    );
}

#[test]
fn retained_limits_survive_noop_changed_and_inverse_publication() {
    let bytes = package();
    let (limits, cfb_limits) = retained_edit_limits(&bytes);
    let source =
        Snapshot::from_bytes_with_cfb(bytes, limits, cfb_limits, crate::ExternalLinkLimits::new())
            .unwrap();

    let noop = source.edit().commit().unwrap();
    assert!(Arc::ptr_eq(
        &source.inner.bytes,
        &noop.package().inner.bytes
    ));
    assert_eq!(noop.package().inner.limits, limits);
    assert_eq!(noop.package().inner.cfb_limits, cfb_limits);

    let reference = Reference::new(3, 2).unwrap();
    let mut edit = source.edit();
    edit.set_number("Sheet1".into(), reference, 9.25).unwrap();
    let commit = edit.commit().unwrap();
    assert_eq!(commit.package().inner.limits, limits);
    assert_eq!(commit.package().inner.cfb_limits, cfb_limits);

    let applied = commit.patch().apply(&source).unwrap();
    assert_eq!(applied.inner.limits, limits);
    assert_eq!(applied.inner.cfb_limits, cfb_limits);
    let reverted = commit.patch().inverse().apply(&applied).unwrap();
    assert_eq!(reverted.bytes(), source.bytes());
    assert_eq!(reverted.inner.limits, limits);
    assert_eq!(reverted.inner.cfb_limits, cfb_limits);
}

#[test]
fn retained_patch_bytes_charge_artifacts_and_semantic_data() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let mut edit = source.edit();
    edit.set_value(
        "Sheet1".into(),
        Reference::new(6, 0).unwrap(),
        Value::Text("retained semantic payload λ".to_owned()),
    )
    .unwrap();
    let commit = edit.commit().unwrap();
    let patch = commit.patch();

    assert!(patch.semantic().retained_bytes() > 0);
    assert!(patch.retained_bytes() >= patch.before().len() + patch.after().len());

    let inverse = patch.inverse();
    assert!(inverse.retained_bytes() >= inverse.before().len() + inverse.after().len());
}

#[test]
fn retained_limits_survive_source_backed_and_plan_publication() {
    let bytes = package();
    let (limits, cfb_limits) = retained_edit_limits(&bytes);
    let source =
        Snapshot::from_bytes_with_cfb(bytes, limits, cfb_limits, crate::ExternalLinkLimits::new())
            .unwrap();
    let reference = Reference::new(3, 2).unwrap();

    let mut edit = source.edit();
    edit.set_number("Sheet1".into(), reference, 9.25).unwrap();
    let commit = edit.commit_source_backed().unwrap();
    assert_eq!(commit.source().inner.limits, limits);
    assert_eq!(commit.package().inner.limits, limits);
    assert_eq!(commit.source().inner.cfb_limits, cfb_limits);
    assert_eq!(commit.package().inner.cfb_limits, cfb_limits);

    let mut plan_edit = source.edit();
    plan_edit
        .set_number("Sheet1".into(), reference, 9.25)
        .unwrap();
    let plan = plan_edit.commit_source_backed_plan().unwrap();
    assert_eq!(plan.source().inner.limits, limits);
    assert_eq!(plan.source().inner.cfb_limits, cfb_limits);
}

#[test]
fn retained_stream_limit_rejects_a_growing_candidate() {
    let bytes = package();
    let (limits, cfb_limits) = retained_edit_limits(&bytes);
    let source =
        Snapshot::from_bytes_with_cfb(bytes, limits, cfb_limits, crate::ExternalLinkLimits::new())
            .unwrap();
    let before = source.bytes().to_vec();

    let mut edit = source.edit();
    edit.rename_sheet("Sheet1".into(), "Renamed").unwrap();
    let error = edit.commit().unwrap_err();
    assert!(matches!(
        error,
        Error::Object(litchi_ole_common::Error::Limit {
            kind: litchi_ole_common::LimitKind::StreamBytes, observed, maximum,
        }) if observed > maximum && maximum == limits.max_stream_size
    ));
    assert_eq!(source.bytes(), before.as_slice());
}

#[test]
fn broad_patch_cannot_widen_a_narrow_same_bytes_destination() {
    let bytes = package();
    let broad = Snapshot::from_bytes(bytes.clone(), Limits::default()).unwrap();
    let (limits, cfb_limits) = retained_edit_limits(&bytes);
    let narrow =
        Snapshot::from_bytes_with_cfb(bytes, limits, cfb_limits, crate::ExternalLinkLimits::new())
            .unwrap();
    let before = narrow.bytes().to_vec();

    let mut edit = broad.edit();
    edit.rename_sheet("Sheet1".into(), "Renamed").unwrap();
    let broad_commit = edit.commit().unwrap();
    let error = broad_commit.patch().apply(&narrow).unwrap_err();
    assert!(matches!(
        error,
        Error::Object(litchi_ole_common::Error::Limit {
            kind: litchi_ole_common::LimitKind::StreamBytes, observed, maximum,
        }) if observed > maximum && maximum == limits.max_stream_size
    ));
    assert_eq!(narrow.bytes(), before.as_slice());
    assert_eq!(narrow.inner.limits, limits);
    assert_eq!(narrow.inner.cfb_limits, cfb_limits);
    let mut history = narrow.history(HistoryLimits::new(2, 1024 * 1024));
    assert!(
        matches!(broad_commit.record_in(&mut history), Err(Error::PatchConflict { reason, .. })
        if reason.contains("source profiles"))
    );
    assert_eq!(history.current().bytes(), narrow.bytes());
    assert_eq!(history.current().inner.limits, limits);
    assert_eq!(history.current().inner.cfb_limits, cfb_limits);
}

#[test]
fn source_backed_number_publication_preserves_the_artifact_contract() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let reference = Reference::new(3, 2).unwrap();
    let mut edit = source.edit();
    edit.set_number("Sheet1".into(), reference, 9.25).unwrap();
    let commit = edit.commit_source_backed().unwrap();

    assert_eq!(commit.diagnostics().changed_cells(), 1);
    assert_eq!(commit.diagnostics().touched_streams(), 1);
    assert_eq!(commit.diagnostics().splice_count(), 1);
    assert_eq!(commit.diagnostics().replacement_bytes(), 8);
    assert!(commit.diagnostics().changed_spans() > 0);
    assert_eq!(
        commit.diagnostics().source_version(),
        source.source_version()
    );
    assert_eq!(
        commit.diagnostics().target_version(),
        commit.package().source_version()
    );
    assert_ne!(
        commit.diagnostics().source_fingerprint(),
        commit.diagnostics().target_fingerprint()
    );

    let mut output = Vec::new();
    let report = commit.write_to(&mut output).unwrap();
    assert_eq!(output, commit.package().bytes());
    assert_eq!(
        report.target_fingerprint(),
        commit.diagnostics().target_fingerprint()
    );
    assert_eq!(stream(&output, "Opaque"), b"untouched");
    assert_eq!(
        commit
            .package()
            .worksheet("Sheet1".into())
            .unwrap()
            .unwrap()
            .number(reference)
            .unwrap()
            .unwrap()
            .value(),
        9.25
    );

    let applied = commit.patch().apply(&source).unwrap();
    assert_eq!(applied.bytes(), commit.package().bytes());
    assert_eq!(
        commit.patch().inverse().apply(&applied).unwrap().bytes(),
        source.bytes()
    );
}

#[test]
fn source_backed_numeric_plan_validates_without_retaining_target_snapshot() {
    let cases = [
        (Storage::Number, Reference::new(3, 2).unwrap(), 9.25),
        (Storage::Rk, Reference::new(3, 2).unwrap(), 8.0),
        (Storage::MulRk, Reference::new(3, 2).unwrap(), 6.0),
    ];
    for (storage, package_reference, replacement) in cases {
        let (bytes, reference) = if storage == Storage::Number {
            (package(), package_reference)
        } else {
            fixed_numeric_family_package(storage)
        };
        let source = Snapshot::from_bytes(bytes, Limits::default()).unwrap();
        let mut edit = source.edit();
        edit.set_numeric("Sheet1".into(), reference, replacement)
            .unwrap();
        let plan = edit.commit_source_backed_plan().unwrap();
        assert_eq!(plan.diagnostics().splice_count(), 1);
        assert_eq!(
            plan.diagnostics().replacement_bytes(),
            if storage == Storage::Number { 8 } else { 4 }
        );
        assert_eq!(
            plan.diagnostics().target_workbook_bytes(),
            plan.diagnostics().source_workbook_bytes()
        );

        let mut output = Vec::new();
        plan.write_to(&mut output).unwrap();
        assert_eq!(stream(&output, "Opaque"), b"untouched");
        let reopened = Snapshot::from_bytes(output, Limits::default()).unwrap();
        let cell = reopened
            .worksheet("Sheet1".into())
            .unwrap()
            .unwrap()
            .cell(reference)
            .unwrap()
            .unwrap();
        assert_eq!(cell.value(), &Value::Number(replacement));
        assert_eq!(cell.storage(), storage);
    }
}

#[test]
fn source_backed_numeric_diagnostics_report_owned_shapes_after_candidate() {
    let reference = Reference::new(3, 2).unwrap();

    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let mut ordinary_edit = source.edit();
    ordinary_edit
        .set_number("Sheet1".into(), reference, 9.25)
        .unwrap();
    let ordinary = ordinary_edit.commit_source_backed().unwrap();
    let ordinary_shape = ordinary.diagnostics().operation_shape();
    assert_eq!(
        ordinary_shape.source_mode,
        OverlaySourceMode::OwnedImmutableArc
    );
    assert_eq!(ordinary_shape.source_bytes, source.bytes().len() as u64);
    assert_eq!(ordinary_shape.planning_fingerprint_scans, 1);
    // Sealed owned bytes: the planning pass computes both digests once;
    // no view preflight re-proves them and no emission re-hashes them.
    assert_eq!(ordinary_shape.composed_source_preflight_scans, 0);
    assert_eq!(ordinary_shape.composed_source_preflight_bytes, 0);
    assert_eq!(ordinary_shape.target_materialization_emission_bytes, 0);
    assert_eq!(ordinary_shape.direct_emission_bytes, 0);
    assert_eq!(ordinary_shape.atomic_save_emission_bytes, 0);
    assert_eq!(
        ordinary_shape.planning_fingerprint_bytes,
        2 * source.bytes().len() as u64
    );
    assert_eq!(ordinary_shape.target_materialization_write_pre_scans, 0);
    assert_eq!(ordinary_shape.target_materialization_emission_scans, 1);
    assert_eq!(ordinary_shape.target_materialization_write_post_scans, 0);
    assert_eq!(ordinary_shape.direct_write_pre_scans, 0);
    assert_eq!(ordinary_shape.direct_emission_scans, 1);
    assert_eq!(ordinary_shape.direct_write_post_scans, 0);
    assert_eq!(ordinary_shape.atomic_save_pre_temp_scans, 0);
    assert_eq!(ordinary_shape.atomic_save_emission_scans, 1);
    assert_eq!(ordinary_shape.atomic_save_pre_rename_scans, 0);

    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let mut plan_edit = source.edit();
    plan_edit
        .set_number("Sheet1".into(), reference, 9.25)
        .unwrap();
    let plan = plan_edit.commit_source_backed_plan().unwrap();
    let plan_shape = plan.diagnostics().operation_shape();
    assert_eq!(plan_shape.source_mode, OverlaySourceMode::OwnedImmutableArc);
    assert_eq!(plan_shape.source_bytes, source.bytes().len() as u64);
    assert_eq!(plan_shape.planning_fingerprint_scans, 1);
    // Sealed owned bytes: the planning pass computes both digests once;
    // no view preflight re-proves them and no emission re-hashes them.
    assert_eq!(plan_shape.composed_source_preflight_scans, 0);
    assert_eq!(plan_shape.composed_source_preflight_bytes, 0);
    assert_eq!(plan_shape.target_materialization_emission_bytes, 0);
    assert_eq!(plan_shape.direct_emission_bytes, 0);
    assert_eq!(plan_shape.atomic_save_emission_bytes, 0);
    assert_eq!(
        plan_shape.planning_fingerprint_bytes,
        2 * source.bytes().len() as u64
    );
    assert_eq!(plan_shape.target_materialization_write_pre_scans, 0);
    assert_eq!(plan_shape.target_materialization_emission_scans, 1);
    assert_eq!(plan_shape.target_materialization_write_post_scans, 0);
    assert_eq!(plan_shape.direct_write_pre_scans, 0);
    assert_eq!(plan_shape.direct_emission_scans, 1);
    assert_eq!(plan_shape.direct_write_post_scans, 0);
    assert_eq!(plan_shape.atomic_save_pre_temp_scans, 0);
    assert_eq!(plan_shape.atomic_save_emission_scans, 1);
    assert_eq!(plan_shape.atomic_save_pre_rename_scans, 0);
}

#[test]
fn source_backed_numeric_plan_preserves_complete_directory_topology_and_clsids() {
    let source = Snapshot::from_bytes(topology_with_clsids_package(), Limits::default()).unwrap();
    let reference = Reference::new(3, 2).unwrap();
    let before = directory_signature(source.bytes());
    let mut edit = source.edit();
    edit.set_number("Sheet1".into(), reference, 9.25).unwrap();
    let plan = edit.commit_source_backed_plan().unwrap();

    let mut output = Vec::new();
    plan.write_to(&mut output).unwrap();
    assert_eq!(directory_signature(&output), before);
    assert_eq!(
        OleFile::open(Cursor::new(&output), litchi_cfb::OleFileLimits::default())
            .unwrap()
            .open_stream(&["Metadata", "Payload"])
            .unwrap(),
        b"metadata"
    );
}

#[test]
fn source_backed_numeric_plan_rejects_stale_and_foreign_change_metadata() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let reference = Reference::new(3, 2).unwrap();

    let mut stale_reference = source.edit();
    stale_reference
        .set_number("Sheet1".into(), reference, 9.25)
        .unwrap();
    stale_reference.changes[0].reference = Reference::new(3, 3).unwrap();
    assert!(stale_reference.commit_source_backed_plan().is_err());

    let foreign_entry = source.inner.sheets[0]
        .entries
        .iter()
        .position(|entry| {
            entry.cell.reference != reference && entry.cell.storage == Storage::Number
        })
        .unwrap();
    let mut stale_entry = source.edit();
    stale_entry
        .set_number("Sheet1".into(), reference, 9.25)
        .unwrap();
    stale_entry.changes[0].entry = foreign_entry;
    assert!(stale_entry.commit_source_backed_plan().is_err());
}

#[test]
fn source_backed_numeric_plan_handles_noncanonical_noop_and_sink_failure() {
    let raw = ((1.0_f64.to_bits() >> 32) as u32) & 0xffff_fffc;
    let (bytes, reference) = raw_rk_family_package(Storage::Rk, &[raw]);
    let source = Snapshot::from_bytes(bytes, Limits::default()).unwrap();
    let mut noop_edit = source.edit();
    noop_edit
        .set_numeric("Sheet1".into(), reference, 1.0)
        .unwrap();
    let noop = noop_edit.commit_source_backed_plan().unwrap();
    assert!(noop.is_noop());
    assert_eq!(noop.diagnostics().splice_count(), 0);
    assert!(std::ptr::eq(
        noop.source().bytes().as_ptr(),
        source.bytes().as_ptr()
    ));
    assert_eq!(
        noop.diagnostics().source_fingerprint(),
        noop.diagnostics().target_fingerprint()
    );
    assert_eq!(
        noop.diagnostics().source_version(),
        noop.diagnostics().target_version()
    );

    let mut edit = source.edit();
    edit.set_numeric("Sheet1".into(), reference, 2.0).unwrap();
    let plan = edit.commit_source_backed_plan().unwrap();
    let mut sink = PrefixFailingSink {
        accepted: Vec::new(),
        limit: 17,
    };
    let error = plan.write_to(&mut sink).unwrap_err();
    assert!(matches!(error, OverlayError::IncompleteOutput { .. }));
    assert_eq!(sink.accepted.len(), sink.limit);
}

#[test]
fn source_backed_numeric_plan_refuses_structural_macro_and_signed_inputs() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let mut structural = source.edit();
    structural.insert_rows("Sheet1".into(), 1, 1).unwrap();
    assert!(structural.commit_source_backed_plan().is_err());

    let source = Snapshot::from_bytes(macro_package(), Limits::default()).unwrap();
    let mut macro_edit = source.edit();
    macro_edit
        .set_number("Sheet1".into(), Reference::new(3, 2).unwrap(), 9.25)
        .unwrap();
    assert!(macro_edit.commit_source_backed_plan().is_err());

    let source = Snapshot::from_bytes(empty_macro_storage_package(), Limits::default()).unwrap();
    let mut empty_macro_edit = source.edit();
    empty_macro_edit
        .set_number("Sheet1".into(), Reference::new(3, 2).unwrap(), 9.25)
        .unwrap();
    assert!(empty_macro_edit.commit_source_backed_plan().is_err());

    let mut empty_macro_eager_edit = source.edit();
    empty_macro_eager_edit
        .set_number("Sheet1".into(), Reference::new(3, 2).unwrap(), 9.25)
        .unwrap();
    assert!(empty_macro_eager_edit.commit_source_backed().is_err());

    // Signed packages are rejected during Snapshot opening, so this also
    // guards the plan path from accepting a marker through a different entry.
    assert!(Snapshot::from_bytes(signed_package(), Limits::default()).is_err());
}

#[test]
fn source_backed_numeric_plan_consumes_cached_source_policy_facts() {
    for fact in 0..3 {
        let mut source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
        assert!(source.inner.source_policy.public_worksheet_coverage);
        assert_eq!(
            source.inner.source_policy.protection,
            SourceProtectionPolicy::Unprotected
        );
        assert!(source.inner.source_policy.macro_free_workbook);
        let inner = Arc::get_mut(&mut source.inner).unwrap();
        match fact {
            0 => inner.source_policy.public_worksheet_coverage = false,
            1 => {
                inner.source_policy.protection = SourceProtectionPolicy::WorkbookOrShared;
            },
            2 => inner.source_policy.macro_free_workbook = false,
            _ => unreachable!(),
        }

        let mut edit = source.edit();
        edit.set_number("Sheet1".into(), Reference::new(3, 2).unwrap(), 9.25)
            .unwrap();
        assert!(edit.commit_source_backed_plan().is_err());
    }
}

#[test]
fn source_backed_numeric_publication_consumes_cached_source_policy_facts() {
    for fact in 0..3 {
        let mut source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
        assert!(source.inner.source_policy.public_worksheet_coverage);
        assert_eq!(
            source.inner.source_policy.protection,
            SourceProtectionPolicy::Unprotected
        );
        assert!(source.inner.source_policy.macro_free_workbook);
        let inner = Arc::get_mut(&mut source.inner).unwrap();
        match fact {
            0 => inner.source_policy.public_worksheet_coverage = false,
            1 => {
                inner.source_policy.protection = SourceProtectionPolicy::WorkbookOrShared;
            },
            2 => inner.source_policy.macro_free_workbook = false,
            _ => unreachable!(),
        }

        let mut edit = source.edit();
        edit.set_number("Sheet1".into(), Reference::new(3, 2).unwrap(), 9.25)
            .unwrap();
        assert!(edit.commit_source_backed().is_err());
    }
}

/// The two source-backed publication entry points read the same source policy,
/// so a refused source must produce the same typed refusal text through both.
#[test]
fn source_backed_numeric_publication_and_plan_refuse_sources_identically() {
    for bytes in [
        protected_package(false),
        protected_package(true),
        macro_package(),
        empty_macro_storage_package(),
    ] {
        let source = Snapshot::from_bytes(bytes, Limits::default()).unwrap();
        let reference = Reference::new(3, 2).unwrap();

        let mut publication = source.edit();
        publication
            .set_number("Sheet1".into(), reference, 9.25)
            .unwrap();
        let publication = publication.commit_source_backed().unwrap_err().to_string();

        let mut plan = source.edit();
        plan.set_number("Sheet1".into(), reference, 9.25).unwrap();
        let plan = plan.commit_source_backed_plan().unwrap_err().to_string();

        assert_eq!(publication, plan);
    }
}

#[test]
fn source_backed_numeric_publication_preserves_protection_refusal_reasons() {
    for (worksheet, expected) in [
        (
            false,
            "edit cells refused (protected): protected or shared workbooks are not eligible for source-backed numeric edits",
        ),
        (
            true,
            "edit cells refused (protected): protected worksheets are not eligible for source-backed numeric edits",
        ),
    ] {
        let source = Snapshot::from_bytes(protected_package(worksheet), Limits::default()).unwrap();
        let mut edit = source.edit();
        edit.set_number("Sheet1".into(), Reference::new(3, 2).unwrap(), 4.5)
            .unwrap();
        assert_eq!(
            edit.commit_source_backed().unwrap_err().to_string(),
            expected
        );
    }
}

#[test]
fn source_backed_numeric_plan_preserves_protection_refusal_reasons() {
    for (worksheet, expected) in [
        (
            false,
            "edit cells refused (protected): protected or shared workbooks are not eligible for source-backed numeric edits",
        ),
        (
            true,
            "edit cells refused (protected): protected worksheets are not eligible for source-backed numeric edits",
        ),
    ] {
        let source = Snapshot::from_bytes(protected_package(worksheet), Limits::default()).unwrap();
        assert_ne!(
            source.inner.source_policy.protection,
            SourceProtectionPolicy::Unprotected
        );
        let mut edit = source.edit();
        edit.set_number("Sheet1".into(), Reference::new(3, 2).unwrap(), 4.5)
            .unwrap();
        assert_eq!(
            edit.commit_source_backed_plan().unwrap_err().to_string(),
            expected
        );
    }
}

#[test]
fn source_backed_numeric_noop_reuses_identity_and_fingerprint() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let reference = Reference::new(3, 2).unwrap();
    let mut edit = source.edit();
    edit.set_number("Sheet1".into(), reference, 4.5).unwrap();
    let commit = edit.commit_source_backed().unwrap();

    assert!(commit.is_noop());
    assert!(commit.patch().is_noop());
    assert!(std::ptr::eq(
        commit.package().bytes().as_ptr(),
        source.bytes().as_ptr()
    ));
    assert_eq!(
        commit.diagnostics().source_fingerprint(),
        commit.diagnostics().target_fingerprint()
    );
    assert_eq!(
        commit.diagnostics().source_version(),
        commit.diagnostics().target_version()
    );
    assert_eq!(commit.diagnostics().splice_count(), 0);
    assert_eq!(commit.diagnostics().replacement_bytes(), 0);
}

#[test]
fn retag_source_version_reuses_unique_inner_and_copies_shared_inner() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let unique_inner = Arc::as_ptr(&source.inner);
    let unique_version = SourceVersion::new(0x554e_4951, 1);
    let retagged = source.retag_source_version(unique_version);
    assert_eq!(Arc::as_ptr(&retagged.inner), unique_inner);
    assert_eq!(retagged.source_version(), unique_version);

    let shared = retagged.clone();
    let shared_inner = Arc::as_ptr(&retagged.inner);
    let copied_version = SourceVersion::new(0x5348_4152, 1);
    let copied = retagged.retag_source_version(copied_version);
    assert_ne!(Arc::as_ptr(&copied.inner), shared_inner);
    assert_eq!(copied.source_version(), copied_version);
    assert_eq!(shared.source_version(), unique_version);
    assert_eq!(copied.bytes(), shared.bytes());
    assert_eq!(copied.inner.limits, shared.inner.limits);
    assert_eq!(copied.inner.cfb_limits, shared.inner.cfb_limits);
}

#[test]
fn source_backed_numeric_refuses_non_numeric_and_structural_operations() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();

    let mut text = source.edit();
    text.set_value(
        "Sheet1".into(),
        Reference::new(6, 0).unwrap(),
        Value::Text("beta".into()),
    )
    .unwrap();
    assert!(text.commit_source_backed().is_err());

    let mut structural = source.edit();
    structural.insert_rows("Sheet1".into(), 1, 1).unwrap();
    assert!(structural.commit_source_backed().is_err());
}

#[test]
fn source_backed_rk_and_mulrk_publication_retain_their_families() {
    for (storage, replacement) in [(Storage::Rk, 8.0), (Storage::MulRk, 6.0)] {
        let (bytes, reference) = fixed_numeric_family_package(storage);
        let source = Snapshot::from_bytes(bytes, Limits::default()).unwrap();
        assert_eq!(
            source
                .worksheet("Sheet1".into())
                .unwrap()
                .unwrap()
                .cell(reference)
                .unwrap()
                .unwrap()
                .storage(),
            storage
        );
        let mut edit = source.edit();
        edit.set_numeric("Sheet1".into(), reference, replacement)
            .unwrap();
        let commit = edit.commit_source_backed().unwrap();
        assert_eq!(commit.diagnostics().replacement_bytes(), 4);
        assert_eq!(commit.diagnostics().splice_count(), 1);
        let cell = commit
            .package()
            .worksheet("Sheet1".into())
            .unwrap()
            .unwrap()
            .cell(reference)
            .unwrap()
            .unwrap();
        assert_eq!(cell.storage(), storage);
        assert_eq!(cell.value(), &Value::Number(replacement));
        assert_eq!(stream(commit.package().bytes(), "Opaque"), b"untouched");
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.package())
                .unwrap()
                .bytes(),
            source.bytes()
        );
    }
}

#[test]
fn source_backed_rk_accepts_signed_integer_boundaries_and_noncanonical_source_bytes() {
    let rk_integer = |value: i32, divide_by_100: bool| {
        (crate::utils::reinterpret_i32_as_u32(value) << 2) | if divide_by_100 { 0x03 } else { 0x02 }
    };
    let maximum = (1_i32 << 29) - 1;
    let minimum = -(1_i32 << 29);
    let cases = [
        (rk_integer(1, false), 1.0, 2.0),
        (rk_integer(-1, false), -1.0, -2.0),
        (
            rk_integer(maximum, false),
            f64::from(maximum),
            f64::from(maximum - 1),
        ),
        (
            rk_integer(minimum, false),
            f64::from(minimum),
            f64::from(minimum + 1),
        ),
        (rk_integer(-123, true), -1.23, -1.24),
        // An IEEE upper-word encoding of an integral value is valid but
        // noncanonical relative to the signed integer form above.
        (((1.0_f64.to_bits() >> 32) as u32) & 0xffff_fffc, 1.0, 2.0),
    ];

    for (raw, source_value, replacement) in cases {
        let (bytes, reference) = raw_rk_family_package(Storage::Rk, &[raw]);
        let source = Snapshot::from_bytes(bytes, Limits::default()).unwrap();
        let sheet = source.worksheet("Sheet1".into()).unwrap().unwrap();
        assert_eq!(
            sheet.cell(reference).unwrap().unwrap().value(),
            &Value::Number(source_value)
        );
        let entry_index = unique_entry_index(&source.inner.sheets[0].entries, reference)
            .unwrap()
            .unwrap();
        let entry = &source.inner.sheets[0].entries[entry_index];
        let start = entry.value_offset.unwrap();
        assert_eq!(
            u32::from_le_bytes(
                source.inner.workbook_stream[start..start + 4]
                    .try_into()
                    .unwrap()
            ),
            raw
        );

        let mut edit = source.edit();
        edit.set_numeric("Sheet1".into(), reference, replacement)
            .unwrap();
        let commit = edit.commit_source_backed().unwrap();
        let target_cell = commit
            .package()
            .worksheet("Sheet1".into())
            .unwrap()
            .unwrap()
            .cell(reference)
            .unwrap()
            .unwrap();
        assert_eq!(target_cell.value(), &Value::Number(replacement));
        let target_entry = &commit.package().inner.sheets[0].entries[entry_index];
        let target_start = target_entry.value_offset.unwrap();
        let expected_replacement = encode_rk(replacement).unwrap();
        assert_eq!(
            u32::from_le_bytes(
                commit.package().inner.workbook_stream[target_start..target_start + 4]
                    .try_into()
                    .unwrap()
            ),
            expected_replacement
        );
        assert_eq!(commit.diagnostics().splice_count(), 1);
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.package())
                .unwrap()
                .bytes(),
            source.bytes()
        );
    }
}

#[test]
fn source_backed_scaled_rk_rounds_only_exact_decodes() {
    let rk_integer = |value: i32, divide_by_100: bool| {
        (crate::utils::reinterpret_i32_as_u32(value) << 2) | if divide_by_100 { 0x03 } else { 0x02 }
    };
    let raw_029 = rk_integer(29, true);
    let raw_negative = rk_integer(-999_997, true);
    assert_eq!(
        encode_rk(0.29),
        Some(raw_029),
        "rounded scaled RK must reproduce 0.29 exactly"
    );
    assert_eq!(
        encode_rk(-9999.97),
        Some(raw_negative),
        "rounded scaled RK must reproduce -9999.97 exactly"
    );

    let maximum = (1_i32 << 29) - 1;
    let minimum = -(1_i32 << 29);
    assert_eq!(
        encode_rk(f64::from(maximum) / 100.0),
        Some(rk_integer(maximum, true))
    );
    assert_eq!(
        encode_rk(f64::from(minimum) / 100.0),
        Some(rk_integer(minimum, true))
    );
    // A nearby value that rounds to 29 must still refuse because its exact
    // f64 bits are not the value decoded from the candidate RK field.
    assert!(encode_rk(0.29000000000000004).is_none());

    let cases = [
        (rk_integer(1, false), 1.0, 0.29),
        (rk_integer(-1, false), -1.0, -9999.97),
        (raw_029, 0.29, 0.3),
        (raw_negative, -9999.97, -9999.96),
    ];
    for (raw, source_value, replacement) in cases {
        let (bytes, reference) = raw_rk_family_package(Storage::Rk, &[raw]);
        let source = Snapshot::from_bytes(bytes, Limits::default()).unwrap();
        assert_eq!(
            source
                .worksheet("Sheet1".into())
                .unwrap()
                .unwrap()
                .cell(reference)
                .unwrap()
                .unwrap()
                .value(),
            &Value::Number(source_value)
        );
        let mut edit = source.edit();
        edit.set_numeric("Sheet1".into(), reference, replacement)
            .unwrap();
        let commit = edit.commit_source_backed().unwrap();
        assert_eq!(
            commit
                .package()
                .worksheet("Sheet1".into())
                .unwrap()
                .unwrap()
                .cell(reference)
                .unwrap()
                .unwrap()
                .value(),
            &Value::Number(replacement)
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.package())
                .unwrap()
                .bytes(),
            source.bytes()
        );
    }
}

#[test]
fn source_backed_mulrk_accepts_signed_integer_fields_and_inverse() {
    let rk_integer = |value: i32| (crate::utils::reinterpret_i32_as_u32(value) << 2) | 0x02;
    let maximum = (1_i32 << 29) - 1;
    let raw_values = [rk_integer(-1), rk_integer(maximum)];
    let (bytes, first_reference) = raw_rk_family_package(Storage::MulRk, &raw_values);
    let second_reference = Reference::new(
        u32::from(first_reference.row()),
        u32::from(first_reference.column()) + 1,
    )
    .unwrap();
    let source = Snapshot::from_bytes(bytes, Limits::default()).unwrap();
    let sheet = source.worksheet("Sheet1".into()).unwrap().unwrap();
    assert_eq!(
        sheet.cell(first_reference).unwrap().unwrap().value(),
        &Value::Number(-1.0)
    );
    assert_eq!(
        sheet.cell(second_reference).unwrap().unwrap().value(),
        &Value::Number(f64::from(maximum))
    );

    let mut edit = source.edit();
    edit.set_numeric("Sheet1".into(), first_reference, -2.0)
        .unwrap();
    edit.set_numeric("Sheet1".into(), second_reference, f64::from(maximum - 1))
        .unwrap();
    let commit = edit.commit_source_backed().unwrap();
    assert_eq!(commit.diagnostics().splice_count(), 2);
    let target = commit
        .package()
        .worksheet("Sheet1".into())
        .unwrap()
        .unwrap();
    assert_eq!(
        target.cell(first_reference).unwrap().unwrap().value(),
        &Value::Number(-2.0)
    );
    assert_eq!(
        target.cell(second_reference).unwrap().unwrap().value(),
        &Value::Number(f64::from(maximum - 1))
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.package())
            .unwrap()
            .bytes(),
        source.bytes()
    );
}

#[test]
fn source_backed_noncanonical_rk_noop_keeps_exact_source_identity() {
    let raw = ((1.0_f64.to_bits() >> 32) as u32) & 0xffff_fffc;
    let (bytes, reference) = raw_rk_family_package(Storage::Rk, &[raw]);
    let source = Snapshot::from_bytes(bytes, Limits::default()).unwrap();
    let mut edit = source.edit();
    edit.set_numeric("Sheet1".into(), reference, 1.0).unwrap();
    let commit = edit.commit_source_backed().unwrap();
    assert!(commit.is_noop());
    assert!(std::ptr::eq(
        commit.package().bytes().as_ptr(),
        source.bytes().as_ptr()
    ));
    assert_eq!(commit.package().bytes(), source.bytes());
    assert_eq!(commit.diagnostics().splice_count(), 0);
}

#[test]
fn source_backed_real_producer_rk_fixture_reopens_and_inverts() {
    let source = Snapshot::from_bytes(
        include_bytes!("../../../../test-data/poi/test-data/spreadsheet/54016.xls").to_vec(),
        Limits::default(),
    )
    .unwrap();
    let (sheet, reference, replacement) = source
        .worksheets()
        .find_map(|sheet| {
            sheet.cells().find_map(|cell| {
                let Value::Number(value) = cell.value() else {
                    return None;
                };
                if !matches!(cell.storage(), Storage::Rk | Storage::MulRk) {
                    return None;
                }
                [*value + 1.0, *value - 1.0]
                    .into_iter()
                    .find(|candidate| {
                        candidate.to_bits() != value.to_bits() && encode_rk(*candidate).is_some()
                    })
                    .map(|candidate| (sheet.position(), cell.reference(), candidate))
            })
        })
        .expect("POI 54016 fixture has an RK/MulRk cell with an RK replacement");
    let mut edit = source.edit();
    edit.set_numeric(
        Selector::Position(Position::new(sheet)),
        reference,
        replacement,
    )
    .unwrap();
    let commit = edit.commit_source_backed().unwrap();
    let reopened =
        Snapshot::from_bytes(commit.package().bytes().to_vec(), Limits::default()).unwrap();
    let cell = reopened
        .worksheets()
        .nth(sheet)
        .unwrap()
        .cell(reference)
        .unwrap()
        .unwrap();
    assert_eq!(cell.value(), &Value::Number(replacement));
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.package())
            .unwrap()
            .bytes(),
        source.bytes()
    );
}

#[test]
fn source_backed_numeric_sink_reports_partial_output() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let mut edit = source.edit();
    edit.set_number("Sheet1".into(), Reference::new(3, 2).unwrap(), 9.25)
        .unwrap();
    let commit = edit.commit_source_backed().unwrap();
    let mut sink = PrefixFailingSink {
        accepted: Vec::new(),
        limit: 17,
    };
    let error = commit.write_to(&mut sink).unwrap_err();
    assert!(matches!(error, OverlayError::IncompleteOutput { .. }));
    assert_eq!(sink.accepted.len(), sink.limit);
}

#[test]
fn source_backed_numeric_owned_plan_preserves_direct_atomic_and_sink_contracts() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let mut edit = source.edit();
    edit.set_number("Sheet1".into(), Reference::new(3, 2).unwrap(), 9.25)
        .unwrap();
    let commit = edit.commit_source_backed().unwrap();
    let expected = commit.package().bytes().to_vec();

    let mut direct = Vec::new();
    let report = commit.write_to(&mut direct).unwrap();
    assert_eq!(direct, expected);
    assert_eq!(
        report.output_bytes(),
        u64::try_from(expected.len()).unwrap()
    );
    assert_eq!(
        report.source_fingerprint(),
        commit.diagnostics().source_fingerprint()
    );
    assert_eq!(
        report.target_fingerprint(),
        commit.diagnostics().target_fingerprint()
    );

    let mut zero = ZeroProgressSink;
    assert!(matches!(
        commit.write_to(&mut zero),
        Err(OverlayError::Io(_))
    ));

    let mut flush = FlushFailingSink { bytes: Vec::new() };
    assert!(matches!(
        commit.write_to(&mut flush),
        Err(OverlayError::IncompleteOutput {
            progress: OutputProgress::CompleteUnflushed { .. },
            ..
        })
    ));
    assert_eq!(flush.bytes, expected);

    static NEXT: AtomicU64 = AtomicU64::new(0);
    let directory = std::env::temp_dir().join(format!(
        "litchi-xls-owned-numeric-{}-{}",
        std::process::id(),
        NEXT.fetch_add(1, Ordering::Relaxed)
    ));
    std::fs::create_dir(&directory).unwrap();
    let destination = directory.join("workbook.xls");
    std::fs::write(&destination, b"old destination").unwrap();
    let saved = commit.save(&destination).unwrap();
    assert_eq!(saved.output_bytes(), u64::try_from(expected.len()).unwrap());
    assert_eq!(std::fs::read(&destination).unwrap(), expected);
    assert_eq!(std::fs::read_dir(&directory).unwrap().count(), 1);
    std::fs::remove_file(destination).unwrap();
    std::fs::remove_dir(directory).unwrap();
}

struct PrefixFailingSink {
    accepted: Vec<u8>,
    limit: usize,
}

struct ZeroProgressSink;

impl Write for ZeroProgressSink {
    fn write(&mut self, _bytes: &[u8]) -> std::io::Result<usize> {
        Ok(0)
    }

    fn flush(&mut self) -> std::io::Result<()> {
        Ok(())
    }
}

struct FlushFailingSink {
    bytes: Vec<u8>,
}

impl Write for FlushFailingSink {
    fn write(&mut self, bytes: &[u8]) -> std::io::Result<usize> {
        self.bytes.extend_from_slice(bytes);
        Ok(bytes.len())
    }

    fn flush(&mut self) -> std::io::Result<()> {
        Err(std::io::Error::other("test flush refusal"))
    }
}

impl Write for PrefixFailingSink {
    fn write(&mut self, bytes: &[u8]) -> std::io::Result<usize> {
        if self.accepted.len() >= self.limit {
            return Err(std::io::Error::other("test sink refusal"));
        }
        let remaining = self.limit - self.accepted.len();
        let count = remaining.min(bytes.len());
        self.accepted.extend_from_slice(&bytes[..count]);
        Ok(count)
    }

    fn flush(&mut self) -> std::io::Result<()> {
        Ok(())
    }
}

#[test]
fn sequential_number_commits_reuse_resources_and_reopen_publicly() {
    use litchi_core::sheet::Cell as _;

    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let first_reference = Reference::new(3, 2).unwrap();
    let second_reference = Reference::new(4, 1).unwrap();
    let mut first = source.edit();
    first
        .set_number("Sheet1".into(), first_reference, 9.25)
        .unwrap();
    let first = first.commit().unwrap();
    let mut second = first.package().edit();
    second
        .set_number("Sheet1".into(), second_reference, 7.5)
        .unwrap();
    let second = second.commit().unwrap();

    assert!(Arc::ptr_eq(
        &source.inner.shared_strings,
        &second.package().inner.shared_strings
    ));
    assert!(Arc::ptr_eq(
        &source.inner.xf_records,
        &second.package().inner.xf_records
    ));
    let workbook = Reader::new(Cursor::new(second.package().bytes())).unwrap();
    let metadata = workbook.sheet(0).unwrap();
    let worksheet = workbook
        .xls_worksheet(metadata.parsed_worksheet_index().unwrap())
        .unwrap();
    assert_eq!(
        worksheet.get_cell(3, 2).unwrap().value().as_float(),
        Some(9.25)
    );
    assert_eq!(
        worksheet.get_cell(4, 1).unwrap().value().as_float(),
        Some(7.5)
    );
    assert_eq!(stream(second.package().bytes(), "Opaque"), b"untouched");
}

#[test]
fn number_commit_shares_untouched_worksheet_inventories() {
    let mut writer = crate::Builder::new();
    let first = writer.add_worksheet("First").unwrap();
    writer.write_number(first, 0, 0, 1.0).unwrap();
    let second = writer.add_worksheet("Second").unwrap();
    writer.write_number(second, 0, 0, 2.0).unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut output).unwrap();
    let source = Snapshot::from_bytes(output.into_inner(), Limits::default()).unwrap();

    let mut edit = source.edit();
    edit.set_number("First".into(), Reference::new(0, 0).unwrap(), 3.0)
        .unwrap();
    let commit = edit.commit().unwrap();

    assert!(!Arc::ptr_eq(
        &source.inner.sheets[0].entries,
        &commit.package().inner.sheets[0].entries
    ));
    assert!(Arc::ptr_eq(
        &source.inner.sheets[1].entries,
        &commit.package().inner.sheets[1].entries
    ));
}

#[test]
fn inventory_carry_refuses_bytes_outside_changed_numeric_field() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let reference = Reference::new(3, 2).unwrap();
    let sheet = source.resolve_sheet("Sheet1".into()).unwrap().unwrap();
    let entry = unique_entry_index(&source.inner.sheets[sheet].entries, reference)
        .unwrap()
        .unwrap();
    let change = Change {
        sheet,
        entry,
        reference,
        storage: Storage::Number,
        value: Value::Number(9.25),
    };
    let mut workbook = source.workbook_stream().to_vec();
    write_cell_value(
        &mut workbook,
        &source.inner.sheets[sheet].entries[entry],
        &change,
        &[],
    )
    .unwrap();
    let kind_offset = source.inner.sheets[sheet].entries[entry].kind_offset;
    workbook[kind_offset] ^= 1;

    let error =
        carry_fixed_numeric_inventory(&source, &workbook, &[change], Vec::new()).unwrap_err();
    assert!(error.to_string().contains("outside its value fields"));
}

#[test]
fn rejected_and_noop_edits_are_failure_atomic() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let reference = Reference::new(3, 2).unwrap();
    let mut edit = source.edit();
    assert!(
        edit.set_number("Sheet1".into(), reference, f64::NAN)
            .is_err()
    );
    assert!(
        edit.set_number("Sheet1".into(), reference, f64::INFINITY)
            .is_err()
    );
    assert!(edit.set_number("Sheet1".into(), reference, -0.0).is_err());
    assert!(
        edit.set_number("Sheet1".into(), reference, f64::MIN_POSITIVE / 2.0)
            .is_err()
    );
    assert!(
        edit.set_number("Sheet1".into(), Reference::new(9, 9).unwrap(), 1.0)
            .is_err()
    );
    edit.set_number("sHeEt1".into(), reference, 0.0).unwrap();
    edit.set_number("Sheet1".into(), reference, 4.5).unwrap();
    let commit = edit.commit().unwrap();
    let diagnostics = commit.diagnostics();
    assert!(!diagnostics.changed());
    let (snapshot, patch) = commit.into_parts();
    assert!(patch.is_noop());
    assert!(patch.semantic().is_noop());
    assert_eq!(snapshot.bytes(), source.bytes());
    assert_eq!(diagnostics, Diagnostics::default());
}

#[test]
fn snapshot_and_patch_share_artifact_vectors() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let mut edit = source.edit();
    edit.set_number("Sheet1".into(), Reference::new(3, 2).unwrap(), 9.25)
        .unwrap();
    let commit = edit.commit().unwrap();
    let (target, patch) = commit.into_parts();

    assert!(Arc::ptr_eq(&source.inner.bytes, &patch.before));
    assert!(Arc::ptr_eq(&target.inner.bytes, &patch.after));
    assert_eq!(patch.before(), source.bytes());
    assert_eq!(patch.after(), target.bytes());
    assert_eq!(patch.inverse().before(), target.bytes());
}

#[test]
fn references_enforce_the_biff8_grid() {
    let reference = Reference::new(u32::from(u16::MAX), u32::from(u8::MAX)).unwrap();
    assert_eq!(reference.row(), u16::MAX);
    assert_eq!(reference.column(), u8::MAX);
    assert!(Reference::new(u32::from(u16::MAX) + 1, 0).is_err());
    assert!(Reference::new(0, u32::from(u8::MAX) + 1).is_err());
}

#[test]
fn signed_packages_are_refused_before_editing() {
    assert!(Snapshot::from_bytes(signed_package(), Limits::default()).is_err());
}

#[test]
fn macro_packages_are_refused_by_source_backed_numeric_publication() {
    let source = Snapshot::from_bytes(macro_package(), Limits::default()).unwrap();
    let mut edit = source.edit();
    edit.set_number("Sheet1".into(), Reference::new(3, 2).unwrap(), 9.25)
        .unwrap();
    assert!(edit.commit_source_backed().is_err());

    let mut eager = source.edit();
    eager
        .set_number("Sheet1".into(), Reference::new(3, 2).unwrap(), 9.25)
        .unwrap();
    assert!(eager.commit().is_ok());
}

#[test]
fn edits_boolean_text_and_formula_cache() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let sheet = source.worksheet("Sheet1".into()).unwrap().unwrap();
    assert_eq!(
        sheet
            .cell(Reference::new(4, 0).unwrap())
            .unwrap()
            .unwrap()
            .storage(),
        Storage::Number
    );
    assert_eq!(
        sheet
            .cell(Reference::new(6, 0).unwrap())
            .unwrap()
            .unwrap()
            .value(),
        &Value::Text("alpha".to_string())
    );
    assert_eq!(
        sheet
            .cell(Reference::new(8, 0).unwrap())
            .unwrap()
            .unwrap()
            .value(),
        &Value::FormulaCache(FormulaCache::Empty)
    );

    let mut edit = source.edit();
    edit.set_value(
        "Sheet1".into(),
        Reference::new(4, 0).unwrap(),
        Value::Number(11.0),
    )
    .unwrap();
    edit.set_value(
        "Sheet1".into(),
        Reference::new(7, 0).unwrap(),
        Value::Boolean(false),
    )
    .unwrap();
    edit.set_value(
        "Sheet1".into(),
        Reference::new(6, 0).unwrap(),
        Value::Text("beta".to_string()),
    )
    .unwrap();
    edit.set_value(
        "Sheet1".into(),
        Reference::new(8, 0).unwrap(),
        Value::FormulaCache(FormulaCache::Error(CellError::new(0x07).unwrap())),
    )
    .unwrap();
    let commit = edit.commit().unwrap();
    assert!(commit.diagnostics().changed());
    assert_eq!(commit.diagnostics().changed_cells(), 4);
    let sheet = commit
        .package()
        .worksheet("Sheet1".into())
        .unwrap()
        .unwrap();
    assert_eq!(
        sheet
            .cell(Reference::new(4, 0).unwrap())
            .unwrap()
            .unwrap()
            .value(),
        &Value::Number(11.0)
    );
    assert_eq!(
        sheet
            .cell(Reference::new(7, 0).unwrap())
            .unwrap()
            .unwrap()
            .value(),
        &Value::Boolean(false)
    );
    assert_eq!(
        sheet
            .cell(Reference::new(6, 0).unwrap())
            .unwrap()
            .unwrap()
            .value(),
        &Value::Text("beta".to_string())
    );
    assert_eq!(
        sheet
            .cell(Reference::new(8, 0).unwrap())
            .unwrap()
            .unwrap()
            .value(),
        &Value::FormulaCache(FormulaCache::Error(CellError::new(0x07).unwrap()))
    );
}

#[test]
fn formula_string_cache_resizes_and_semantically_inverts() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let reference = Reference::new(8, 0).unwrap();
    let mut transaction = source.edit();
    transaction
        .set_value(
            "Sheet1".into(),
            reference,
            Value::FormulaCache(FormulaCache::String("cached λ value".to_string())),
        )
        .unwrap();
    let commit = transaction.commit().unwrap();
    assert_eq!(
        commit
            .package()
            .worksheet("Sheet1".into())
            .unwrap()
            .unwrap()
            .cell(reference)
            .unwrap()
            .unwrap()
            .value(),
        &Value::FormulaCache(FormulaCache::String("cached λ value".to_string()))
    );
    let wire = commit.patch().semantic().to_deterministic_json().unwrap();
    let durable = SemanticPatch::from_deterministic_json(&wire).unwrap();
    let restored = durable.inverse().apply(commit.package()).unwrap();
    assert_eq!(
        restored
            .package()
            .worksheet("Sheet1".into())
            .unwrap()
            .unwrap()
            .cell(reference)
            .unwrap()
            .unwrap()
            .value(),
        &Value::FormulaCache(FormulaCache::Empty)
    );
}

#[test]
fn formula_cache_transfer_requires_identical_tokens() {
    let source = Snapshot::from_bytes(formula_package("1+1"), Limits::default()).unwrap();
    let mut transaction = source.edit();
    transaction
        .set_value(
            "Formula".into(),
            Reference::new(0, 0).unwrap(),
            Value::FormulaCache(FormulaCache::Boolean(true)),
        )
        .unwrap();
    let patch = transaction.commit().unwrap().patch().semantic().clone();
    let divergent = Snapshot::from_bytes(formula_package("2+0"), Limits::default()).unwrap();
    let transfer = patch.plan_transfer(&divergent);
    assert!(!transfer.is_executable());
    assert!(patch.apply(&divergent).is_err());
}

#[test]
fn canonical_formula_resource_matching_refuses_rgb_extra_atomically() {
    let source = Snapshot::from_bytes(ancillary_formula_package(), Limits::default()).unwrap();
    let reference = Reference::new(0, 0).unwrap();
    let entry = unique_entry(&source.inner.sheets[0].entries, reference)
        .unwrap()
        .unwrap();
    let before = source.bytes().to_vec();
    let error = authored_formula_record_matches(
        &source,
        entry,
        reference,
        entry.cell.style,
        &ANCILLARY_MEMORY_TOKENS,
    )
    .expect_err("canonical resource matching must refuse source-bound RgbExtra");
    assert!(matches!(error, Error::Refused(refusal) if refusal.reason().contains("RgbExtra")));
    assert_eq!(source.bytes(), before.as_slice());
}

/// The editor shares the writer's formula encoder, which once cut a string
/// constant to 255 UTF-16 code units; one unit more is now refused before
/// anything is staged.
#[test]
fn authored_formula_string_constants_are_refused_past_255_units_not_truncated() {
    let source = Snapshot::from_bytes(formula_free_package(), Limits::default()).unwrap();
    let reference = Reference::new(1, 1).unwrap();
    let mut transaction = source.edit();
    for literal in ["a".repeat(256), format!("{}😀", "a".repeat(254))] {
        let error = transaction
            .insert_formula("Plain".into(), reference, &format!("\"{literal}\""))
            .expect_err("a 256-unit string constant must be refused");
        assert!(
            matches!(
                error,
                Error::StringTooLong {
                    field: "formula string literal",
                    utf16_units: 256,
                    limit: 255,
                }
            ),
            "{error:?}"
        );
    }
    // Nothing was staged: the cell is still free, and 255 units fit whole.
    let literal = format!("{}😀", "a".repeat(253));
    transaction
        .insert_formula("Plain".into(), reference, &format!("\"{literal}\""))
        .unwrap();
    let commit = transaction.commit().unwrap();
    let workbook = Reader::new(Cursor::new(commit.package().bytes())).unwrap();
    let tokens = workbook
        .xls_worksheet(0)
        .unwrap()
        .get_cell(1, 1)
        .unwrap()
        .formula_bytes()
        .unwrap()
        .to_vec();
    let expected: Vec<u8> = [0x17, 255, 1]
        .into_iter()
        .chain(literal.encode_utf16().flat_map(u16::to_le_bytes))
        .collect();
    assert_eq!(tokens, expected);
}

#[test]
fn authored_formulas_join_reopen_and_durably_invert() {
    let source = Snapshot::from_bytes(formula_free_package(), Limits::default()).unwrap();
    let first = Reference::new(1, 1).unwrap();
    let second = Reference::new(3, 2).unwrap();
    let mut left = source.edit();
    left.insert_formula("Plain".into(), first, "A2+1").unwrap();
    let mut right = source.edit();
    right
        .insert_formula("Plain".into(), second, "B4*2")
        .unwrap();
    left.join(right).unwrap();
    let commit = left.commit().unwrap();
    for reference in [first, second] {
        assert_eq!(
            commit
                .package()
                .worksheet("Plain".into())
                .unwrap()
                .unwrap()
                .cell(reference)
                .unwrap()
                .unwrap()
                .value(),
            &Value::FormulaCache(FormulaCache::Empty)
        );
    }
    Reader::new(Cursor::new(commit.package().bytes())).unwrap();
    let wire = commit.patch().semantic().to_deterministic_json().unwrap();
    let durable = SemanticPatch::from_deterministic_json(&wire).unwrap();
    let replay = durable.apply(&source).unwrap();
    assert_eq!(replay.package().bytes(), commit.package().bytes());
    let restored = durable.inverse().apply(commit.package()).unwrap();
    assert_eq!(restored.package().bytes(), source.bytes());
}

#[test]
fn new_sst_and_xf_resources_round_trip_with_cells() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let base_style = source
        .worksheet("Sheet1".into())
        .unwrap()
        .unwrap()
        .cell(Reference::new(3, 2).unwrap())
        .unwrap()
        .unwrap()
        .style();
    let mut transaction = source.edit();
    let mut xf_payload = source.inner.xf_records[usize::from(base_style.get())].clone();
    xf_payload[6] ^= 0x08;
    let authored_style = transaction.author_style(&xf_payload).unwrap();
    let text_reference = Reference::new(3, 3).unwrap();
    let style_reference = Reference::new(4, 3).unwrap();
    let continued_text = "λ".repeat(5_000);
    transaction
        .insert_cell(
            "Sheet1".into(),
            text_reference,
            Value::Text(continued_text.clone()),
        )
        .unwrap();
    transaction
        .insert_cell_with_style(
            "Sheet1".into(),
            style_reference,
            Value::Number(33.0),
            authored_style,
        )
        .unwrap();
    let commit = transaction.commit().unwrap();
    let sheet = commit
        .package()
        .worksheet("Sheet1".into())
        .unwrap()
        .unwrap();
    assert_eq!(
        sheet.cell(text_reference).unwrap().unwrap().value(),
        &Value::Text(continued_text)
    );
    assert_eq!(
        sheet.cell(style_reference).unwrap().unwrap().style(),
        authored_style
    );
    let restored = commit
        .patch()
        .semantic()
        .inverse()
        .apply(commit.package())
        .unwrap();
    let restored = restored
        .package()
        .worksheet("Sheet1".into())
        .unwrap()
        .unwrap();
    assert!(restored.cell(text_reference).unwrap().is_none());
    assert!(restored.cell(style_reference).unwrap().is_none());
}

#[test]
fn semantic_inverse_reuses_the_removed_cells_retained_text() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let reference = Reference::new(6, 1).unwrap();
    let mut transaction = source.edit();
    transaction.remove_cell("Sheet1".into(), reference).unwrap();
    let commit = transaction.commit().unwrap();
    assert!(
        commit
            .package()
            .worksheet("Sheet1".into())
            .unwrap()
            .unwrap()
            .cell(reference)
            .unwrap()
            .is_none()
    );
    assert!(
        commit
            .package()
            .inner
            .shared_strings
            .iter()
            .any(|text| text == "beta")
    );

    let restored = commit
        .patch()
        .semantic()
        .inverse()
        .apply(commit.package())
        .unwrap();
    let cell = restored
        .package()
        .worksheet("Sheet1".into())
        .unwrap()
        .unwrap()
        .cell(reference)
        .unwrap()
        .unwrap();
    assert_eq!(cell.value(), &Value::Text("beta".to_string()));
}

#[test]
fn rich_sst_resource_round_trips_and_semantically_inverts() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let font_index = binary::read_u16_le_at(&source.inner.xf_records[0], 0).unwrap();
    let runs = vec![crate::records::SharedStringFormatRun {
        character_index: 0,
        font_index,
    }];
    let reference = Reference::new(6, 3).unwrap();
    let reused_reference = Reference::new(7, 3).unwrap();
    let text = "λ".repeat(5_000);
    let mut transaction = source.edit();
    transaction
        .insert_rich_text_cell("Sheet1".into(), reference, text.clone(), runs.clone())
        .unwrap();
    transaction
        .insert_rich_text_cell(
            "Sheet1".into(),
            reused_reference,
            text.clone(),
            runs.clone(),
        )
        .unwrap();
    let commit = transaction.commit().unwrap();
    assert_eq!(
        commit
            .package()
            .worksheet("Sheet1".into())
            .unwrap()
            .unwrap()
            .cell(reference)
            .unwrap()
            .unwrap()
            .value(),
        &Value::Text(text.clone())
    );
    assert_eq!(
        commit
            .package()
            .worksheet("Sheet1".into())
            .unwrap()
            .unwrap()
            .cell(reused_reference)
            .unwrap()
            .unwrap()
            .value(),
        &Value::Text(text.clone())
    );
    assert_eq!(
        commit
            .package()
            .inner
            .shared_strings
            .iter()
            .filter(|candidate| candidate.as_str() == text.as_str())
            .count(),
        1
    );
    let index = commit
        .package()
        .inner
        .shared_strings
        .iter()
        .position(|candidate| candidate == &text)
        .unwrap();
    assert_eq!(
        commit.package().inner.shared_string_properties[index]
            .as_deref()
            .unwrap()
            .formatting_runs,
        runs
    );
    let restored = commit
        .patch()
        .semantic()
        .inverse()
        .apply(commit.package())
        .unwrap();
    let restored_bytes = restored.package().bytes();
    let source_bytes = source.bytes();
    assert_eq!(restored_bytes.len(), source_bytes.len());
    let first_difference = restored_bytes
        .iter()
        .zip(source_bytes)
        .position(|(restored, source)| restored != source);
    assert_eq!(first_difference, None);
}

#[test]
fn converts_fixed_width_labelsst_and_rk_with_sst_accounting() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let reference = Reference::new(6, 0).unwrap();
    let mut to_number = source.edit();
    to_number
        .set_value("Sheet1".into(), reference, Value::Number(42.0))
        .unwrap();
    let number = to_number.commit().unwrap();
    let cell = number
        .package()
        .worksheet("Sheet1".into())
        .unwrap()
        .unwrap()
        .cell(reference)
        .unwrap()
        .unwrap();
    assert_eq!(cell.storage(), Storage::Rk);
    assert_eq!(cell.value(), &Value::Number(42.0));

    let mut to_text = number.package().edit();
    to_text
        .set_value("Sheet1".into(), reference, Value::Text("beta".to_string()))
        .unwrap();
    let text = to_text.commit().unwrap();
    let cell = text
        .package()
        .worksheet("Sheet1".into())
        .unwrap()
        .unwrap()
        .cell(reference)
        .unwrap()
        .unwrap();
    assert_eq!(cell.storage(), Storage::LabelSst);
    assert_eq!(cell.value(), &Value::Text("beta".to_string()));
}

#[test]
fn structural_scalar_replacements_keep_style_and_inverse() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let reference = Reference::new(4, 0).unwrap();
    let style = source
        .worksheet("Sheet1".into())
        .unwrap()
        .unwrap()
        .cell(reference)
        .unwrap()
        .unwrap()
        .style();
    let cases = [
        (
            Value::Text("structural text".to_string()),
            Value::Text("structural text".to_string()),
        ),
        (Value::Boolean(false), Value::Boolean(false)),
        (Value::Blank, Value::Blank),
    ];

    for (replacement, expected) in cases {
        let mut edit = source.edit();
        edit.set_value("Sheet1".into(), reference, replacement)
            .unwrap();
        let commit = edit.commit().unwrap();
        let cell = commit
            .package()
            .worksheet("Sheet1".into())
            .unwrap()
            .unwrap()
            .cell(reference)
            .unwrap()
            .unwrap();
        assert_eq!(cell.style(), style);
        assert_eq!(cell.value(), &expected);
        let restored = commit.patch().inverse().apply(commit.package()).unwrap();
        assert_eq!(restored.bytes(), source.bytes());
        let restored_semantic = commit
            .patch()
            .semantic()
            .inverse()
            .apply(commit.package())
            .unwrap();
        let restored_cell = restored_semantic
            .package()
            .worksheet("Sheet1".into())
            .unwrap()
            .unwrap()
            .cell(reference)
            .unwrap()
            .unwrap();
        assert_eq!(restored_cell.style(), style);
        assert_eq!(restored_cell.value(), &Value::Number(1.0));
    }
}

#[test]
fn structural_scalar_replacement_splits_packed_numeric_cells() {
    let (bytes, reference) = fixed_numeric_family_package(Storage::MulRk);
    let source = Snapshot::from_bytes(bytes, Limits::default()).unwrap();
    let neighbor = Reference::new(
        u32::from(reference.row()),
        u32::from(reference.column()).saturating_add(1),
    )
    .unwrap();
    let mut edit = source.edit();
    edit.set_value(
        "Sheet1".into(),
        reference,
        Value::Text("packed replacement".to_string()),
    )
    .unwrap();
    let commit = edit.commit().unwrap();
    let sheet = commit
        .package()
        .worksheet("Sheet1".into())
        .unwrap()
        .unwrap();
    let replaced = sheet.cell(reference).unwrap().unwrap();
    assert_eq!(replaced.storage(), Storage::LabelSst);
    assert_eq!(
        replaced.value(),
        &Value::Text("packed replacement".to_string())
    );
    let remaining = sheet.cell(neighbor).unwrap().unwrap();
    assert_eq!(remaining.storage(), Storage::Rk);
    assert!(matches!(remaining.value(), Value::Number(_)));
    let restored = commit.patch().inverse().apply(commit.package()).unwrap();
    assert_eq!(restored.bytes(), source.bytes());
    let semantic = commit
        .patch()
        .semantic()
        .inverse()
        .apply(commit.package())
        .unwrap();
    let original = source.worksheet("Sheet1".into()).unwrap().unwrap();
    let result = semantic
        .package()
        .worksheet("Sheet1".into())
        .unwrap()
        .unwrap();
    for cell in [reference, neighbor] {
        assert_eq!(result.cell(cell).unwrap(), original.cell(cell).unwrap());
    }
}

#[test]
fn packed_removal_supports_multiple_members_and_semantic_inverse() {
    let (bytes, first) = fixed_numeric_family_package(Storage::MulRk);
    let second = Reference::new(
        u32::from(first.row()),
        u32::from(first.column()).saturating_add(1),
    )
    .unwrap();
    let source = Snapshot::from_bytes(bytes, Limits::default()).unwrap();
    let mut edit = source.edit();
    edit.remove_cell("Sheet1".into(), first).unwrap();
    edit.remove_cell("Sheet1".into(), second).unwrap();
    let commit = edit.commit().unwrap();
    let sheet = commit
        .package()
        .worksheet("Sheet1".into())
        .unwrap()
        .unwrap();
    assert!(sheet.cell(first).unwrap().is_none());
    assert!(sheet.cell(second).unwrap().is_none());
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.package())
            .unwrap()
            .bytes(),
        source.bytes()
    );
    let semantic = commit
        .patch()
        .semantic()
        .inverse()
        .apply(commit.package())
        .unwrap();
    let restored = semantic
        .package()
        .worksheet("Sheet1".into())
        .unwrap()
        .unwrap();
    assert!(matches!(
        restored.cell(first).unwrap().unwrap().value(),
        Value::Number(_)
    ));
    assert!(matches!(
        restored.cell(second).unwrap().unwrap().value(),
        Value::Number(_)
    ));
}

#[test]
fn mulblank_members_are_indexed_and_removed_without_dropping_neighbors() {
    let (bytes, first) = mul_blank_family_package();
    let second = Reference::new(
        u32::from(first.row()),
        u32::from(first.column()).saturating_add(1),
    )
    .unwrap();
    let source = Snapshot::from_bytes(bytes, Limits::default()).unwrap();
    let source_sheet = source.worksheet("Sheet1".into()).unwrap().unwrap();
    assert_eq!(
        source_sheet.cell(first).unwrap().unwrap().storage(),
        Storage::Blank
    );
    assert_eq!(
        source_sheet.cell(second).unwrap().unwrap().storage(),
        Storage::Blank
    );
    let first_style = source_sheet.cell(first).unwrap().unwrap().style();
    let second_style = source_sheet.cell(second).unwrap().unwrap().style();

    let mut edit = source.edit();
    edit.remove_cell("Sheet1".into(), first).unwrap();
    let commit = edit.commit().unwrap();
    let remaining = commit
        .package()
        .worksheet("Sheet1".into())
        .unwrap()
        .unwrap()
        .cell(second)
        .unwrap()
        .unwrap();
    assert!(
        commit
            .package()
            .worksheet("Sheet1".into())
            .unwrap()
            .unwrap()
            .cell(first)
            .unwrap()
            .is_none()
    );
    assert_eq!(remaining.storage(), Storage::Blank);
    assert_eq!(remaining.style(), second_style);
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.package())
            .unwrap()
            .bytes(),
        source.bytes()
    );
    let restored = commit
        .patch()
        .semantic()
        .inverse()
        .apply(commit.package())
        .unwrap();
    let restored_sheet = restored
        .package()
        .worksheet("Sheet1".into())
        .unwrap()
        .unwrap();
    assert_eq!(
        restored_sheet.cell(first).unwrap().unwrap().style(),
        first_style
    );
    assert_eq!(
        restored_sheet.cell(second).unwrap().unwrap().style(),
        second_style
    );
}

#[test]
fn failed_scalar_replacement_does_not_retain_a_staged_sst_resource() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let reference = Reference::new(4, 0).unwrap();
    let style = source
        .worksheet("Sheet1".into())
        .unwrap()
        .unwrap()
        .cell(reference)
        .unwrap()
        .unwrap()
        .style();
    let mut edit = source.edit();
    edit.set_style("Sheet1".into(), reference, style).unwrap();
    assert!(
        edit.set_value(
            "Sheet1".into(),
            reference,
            Value::Text("staged-only".to_string()),
        )
        .is_err()
    );
    assert!(edit.resource_changes.is_empty());
    assert_eq!(edit.structural_changes.len(), 1);

    let mut expected = source.edit();
    expected
        .set_style("Sheet1".into(), reference, style)
        .unwrap();
    let expected = expected.commit().unwrap();
    let actual = edit.commit().unwrap();
    assert_eq!(actual.package().bytes(), expected.package().bytes());
}

#[test]
fn durable_semantic_patch_round_trips_and_checks_preconditions() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let reference = Reference::new(7, 0).unwrap();
    let mut edit = source.edit();
    edit.set_value("Sheet1".into(), reference, Value::Boolean(false))
        .unwrap();
    let commit = edit.commit().unwrap();
    let json = commit.patch().semantic().to_deterministic_json().unwrap();
    let parsed = SemanticPatch::from_deterministic_json(&json).unwrap();
    assert_eq!(parsed.to_deterministic_json().unwrap(), json);
    let replay = parsed.apply(&source).unwrap();
    assert_eq!(replay.package().bytes(), commit.package().bytes());
    assert!(parsed.apply(commit.package()).is_err());
    let restored = parsed.inverse().apply(commit.package()).unwrap();
    assert_eq!(
        restored
            .package()
            .worksheet("Sheet1".into())
            .unwrap()
            .unwrap()
            .cell(reference)
            .unwrap()
            .unwrap()
            .value(),
        &Value::Boolean(true)
    );
}

#[test]
fn joins_disjoint_work_and_reports_cell_conflicts() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let mut left = source.edit();
    left.set_value(
        "Sheet1".into(),
        Reference::new(7, 0).unwrap(),
        Value::Boolean(false),
    )
    .unwrap();
    let mut right = source.edit();
    right
        .set_value(
            "Sheet1".into(),
            Reference::new(6, 0).unwrap(),
            Value::Text("beta".to_string()),
        )
        .unwrap();
    left.join(right).unwrap();
    assert_eq!(left.commit().unwrap().diagnostics().changed_cells(), 2);

    let mut left = source.edit();
    left.set_value(
        "Sheet1".into(),
        Reference::new(7, 0).unwrap(),
        Value::Boolean(false),
    )
    .unwrap();
    let mut right = source.edit();
    right
        .set_value(
            "Sheet1".into(),
            Reference::new(7, 0).unwrap(),
            Value::Error(CellError::new(0x07).unwrap()),
        )
        .unwrap();
    let error = left.join(right).unwrap_err();
    let JoinError::Conflicts(conflicts) = error else {
        panic!("expected structured cell conflict")
    };
    assert_eq!(conflicts.len(), 1);
    assert_eq!(conflicts[0].reference(), Reference::new(7, 0).unwrap());
    assert_eq!(left.commit().unwrap().diagnostics().changed_cells(), 1);
}

#[test]
fn joins_refuse_equal_bytes_with_different_retained_limits_in_both_orders() {
    let bytes = package();
    let broad = Snapshot::from_bytes(bytes.clone(), Limits::default()).unwrap();
    let (limits, cfb_limits) = retained_edit_limits(&bytes);
    let narrow =
        Snapshot::from_bytes_with_cfb(bytes, limits, cfb_limits, crate::ExternalLinkLimits::new())
            .unwrap();
    let reference = Reference::new(3, 2).unwrap();

    let mut left = broad.edit();
    left.set_number("Sheet1".into(), reference, 9.25).unwrap();
    let mut incoming = narrow.edit();
    incoming
        .set_number("Sheet1".into(), reference, 10.25)
        .unwrap();
    assert!(matches!(
        left.join(incoming),
        Err(JoinError::DifferentLimits)
    ));
    let unchanged_after_failed_join = left.commit().unwrap();
    assert_eq!(unchanged_after_failed_join.diagnostics().changed_cells(), 1);

    let mut unchanged_left = narrow.edit();
    let mut broad_incoming = broad.edit();
    broad_incoming
        .set_number("Sheet1".into(), reference, 11.25)
        .unwrap();
    assert!(matches!(
        unchanged_left.join(broad_incoming),
        Err(JoinError::DifferentLimits)
    ));
    let unchanged_commit = unchanged_left.commit().unwrap();
    assert!(!unchanged_commit.diagnostics().changed());
    assert!(unchanged_commit.patch().is_noop());
    assert_eq!(unchanged_commit.package().inner.limits, limits);
    assert_eq!(unchanged_commit.package().inner.cfb_limits, cfb_limits);
}

#[test]
fn bounded_history_undoes_and_redoes_immutable_snapshots() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let mut history = source.history(HistoryLimits::new(2, u64::MAX));
    let mut edit = source.edit();
    edit.set_number("Sheet1".into(), Reference::new(3, 2).unwrap(), 99.0)
        .unwrap();
    edit.commit().unwrap().record_in(&mut history).unwrap();
    assert!(history.can_undo());
    assert!(history.undo());
    assert_eq!(history.current().bytes(), source.bytes());
    assert!(history.redo());
    assert_eq!(
        history
            .current()
            .worksheet("Sheet1".into())
            .unwrap()
            .unwrap()
            .number(Reference::new(3, 2).unwrap())
            .unwrap()
            .unwrap()
            .value(),
        99.0
    );
}

#[test]
fn structural_cell_style_and_sheet_name_round_trip_semantically() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let reference = Reference::new(3, 3).unwrap();
    let style = source
        .worksheet("Sheet1".into())
        .unwrap()
        .unwrap()
        .cell(Reference::new(3, 2).unwrap())
        .unwrap()
        .unwrap()
        .style();
    let mut transaction = source.edit();
    transaction
        .insert_cell_with_style("Sheet1".into(), reference, Value::Number(27.5), style)
        .unwrap();
    transaction
        .rename_sheet("Sheet1".into(), "Renamed")
        .unwrap();
    let commit = transaction.commit().unwrap();
    assert!(commit.diagnostics().changed());
    let cell = commit
        .package()
        .worksheet("Renamed".into())
        .unwrap()
        .unwrap()
        .cell(reference)
        .unwrap()
        .unwrap();
    assert_eq!(cell.value(), &Value::Number(27.5));
    assert_eq!(cell.style(), style);

    let json = commit.patch().semantic().to_deterministic_json().unwrap();
    let durable = SemanticPatch::from_deterministic_json(&json).unwrap();
    let replay = durable.apply(&source).unwrap();
    assert_eq!(replay.package().bytes(), commit.package().bytes());
    let restored = durable.inverse().apply(commit.package()).unwrap();
    let restored_sheet = restored
        .package()
        .worksheet("Sheet1".into())
        .unwrap()
        .unwrap();
    assert!(restored_sheet.cell(reference).unwrap().is_none());
}

#[test]
fn structural_join_three_way_and_transfer_are_deterministic() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let mut left = source.edit();
    left.insert_cell(
        "Sheet1".into(),
        Reference::new(3, 3).unwrap(),
        Value::Number(10.0),
    )
    .unwrap();
    let mut right = source.edit();
    right
        .insert_cell(
            "Sheet1".into(),
            Reference::new(4, 3).unwrap(),
            Value::Boolean(true),
        )
        .unwrap();
    left.join(right).unwrap();
    assert_eq!(left.commit().unwrap().diagnostics().changed_cells(), 2);

    let mut left = source.edit();
    left.set_value(
        "Sheet1".into(),
        Reference::new(7, 0).unwrap(),
        Value::Boolean(false),
    )
    .unwrap();
    let left = left.commit().unwrap().patch().semantic().clone();
    let mut right = source.edit();
    right
        .set_value(
            "Sheet1".into(),
            Reference::new(6, 0).unwrap(),
            Value::Text("beta".to_string()),
        )
        .unwrap();
    let right = right.commit().unwrap().patch().semantic().clone();
    let plan = SemanticPatch::plan_three_way(&source, &left, &right).unwrap();
    assert!(plan.conflicts().is_empty());
    let merged = plan.merged().unwrap();
    assert_eq!(merged.len(), 2);
    let transfer = merged.plan_transfer(&source);
    assert!(transfer.is_executable());
    transfer.execute(&source).unwrap();
}

#[test]
fn dependency_safe_row_insertion_reopens_and_inverts() {
    let source = Snapshot::from_bytes(formula_free_package(), Limits::default()).unwrap();
    let mut transaction = source.edit();
    transaction.insert_rows("Plain".into(), 2, 2).unwrap();
    let commit = transaction.commit().unwrap();
    let moved = commit
        .package()
        .worksheet("Plain".into())
        .unwrap()
        .unwrap()
        .cell(Reference::new(5, 1).unwrap())
        .unwrap()
        .unwrap();
    assert_eq!(moved.value(), &Value::Number(2.0));
    let inverse = commit.patch().semantic().inverse();
    let restored = inverse.apply(commit.package()).unwrap();
    assert_eq!(
        restored
            .package()
            .worksheet("Plain".into())
            .unwrap()
            .unwrap()
            .cell(Reference::new(3, 1).unwrap())
            .unwrap()
            .unwrap()
            .value(),
        &Value::Number(2.0)
    );
}

#[test]
fn reference_free_formula_shifts_reopen_and_invert_exactly() {
    let source = Snapshot::from_bytes(formula_package("1+1"), Limits::default()).unwrap();
    let mut transaction = source.edit();
    transaction.insert_rows("Formula".into(), 0, 2).unwrap();
    let commit = transaction.commit().unwrap();
    assert_eq!(
        commit
            .package()
            .worksheet("Formula".into())
            .unwrap()
            .unwrap()
            .cell(Reference::new(2, 0).unwrap())
            .unwrap()
            .unwrap()
            .value(),
        &Value::FormulaCache(FormulaCache::Empty)
    );
    Reader::new(Cursor::new(commit.package().bytes())).unwrap();
    let wire = commit.patch().semantic().to_deterministic_json().unwrap();
    let durable = SemanticPatch::from_deterministic_json(&wire).unwrap();
    assert!(durable.plan_transfer(&source).is_executable());
    let replay = durable.apply(&source).unwrap();
    assert_eq!(replay.package().bytes(), commit.package().bytes());
    let restored = commit
        .patch()
        .semantic()
        .inverse()
        .apply(commit.package())
        .unwrap();
    assert_eq!(restored.package().bytes(), source.bytes());

    let column_source = Snapshot::from_bytes(formula_package("1+1"), Limits::default()).unwrap();
    let mut columns = column_source.edit();
    columns.insert_columns("Formula".into(), 0, 2).unwrap();
    let column_commit = columns.commit().unwrap();
    assert_eq!(
        column_commit
            .package()
            .worksheet("Formula".into())
            .unwrap()
            .unwrap()
            .cell(Reference::new(0, 2).unwrap())
            .unwrap()
            .unwrap()
            .value(),
        &Value::FormulaCache(FormulaCache::Empty)
    );
    let column_restored = column_commit
        .patch()
        .semantic()
        .inverse()
        .apply(column_commit.package())
        .unwrap();
    assert_eq!(column_restored.package().bytes(), column_source.bytes());
}

#[test]
fn reference_formula_shifts_are_durable_mergeable_and_history_safe() {
    let source = Snapshot::from_bytes(
        positioned_formula_package("A1+$B$2+C1:C3", 4, 4),
        Limits::default(),
    )
    .unwrap();
    let mut transaction = source.edit();
    transaction.insert_rows("Formula".into(), 1, 2).unwrap();
    let commit = transaction.commit().unwrap();

    let reopened = Reader::new(Cursor::new(commit.package().bytes())).unwrap();
    assert_eq!(
        reopened
            .xls_worksheet(0)
            .unwrap()
            .get_cell(6, 4)
            .unwrap()
            .formula(),
        Some("=((A1+$B$4)+C1:C5)")
    );

    let wire = commit.patch().semantic().to_deterministic_json().unwrap();
    let durable = SemanticPatch::from_deterministic_json(&wire).unwrap();
    let transfer = durable.plan_transfer(&source);
    assert!(transfer.is_executable());
    let replay = transfer.execute(&source).unwrap();
    assert_eq!(replay.package().bytes(), commit.package().bytes());
    let restored = durable.inverse().apply(commit.package()).unwrap();
    assert_eq!(restored.package().bytes(), source.bytes());

    let mut history = source.history(HistoryLimits::new(2, u64::MAX));
    commit.clone().record_in(&mut history).unwrap();
    assert!(history.undo());
    assert_eq!(history.current().bytes(), source.bytes());
    assert!(history.redo());
    assert_eq!(history.current().bytes(), commit.package().bytes());

    let mut rename = source.edit();
    rename.rename_sheet("Formula".into(), "Shifted").unwrap();
    let rename = rename.commit().unwrap().patch().semantic().clone();
    let plan = SemanticPatch::plan_three_way(&source, &durable, &rename).unwrap();
    let merged = plan.merged().unwrap();
    let merged_commit = merged.apply(&source).unwrap();
    let merged_reopen = Reader::new(Cursor::new(merged_commit.package().bytes())).unwrap();
    assert_eq!(merged_reopen.sheets()[0].name(), "Shifted");
    assert_eq!(
        merged_reopen
            .xls_worksheet(0)
            .unwrap()
            .get_cell(6, 4)
            .unwrap()
            .formula(),
        Some("=((A1+$B$4)+C1:C5)")
    );

    let column_source = Snapshot::from_bytes(
        positioned_formula_package("A1+$B$2+C1:C3", 4, 4),
        Limits::default(),
    )
    .unwrap();
    let mut columns = column_source.edit();
    columns.insert_columns("Formula".into(), 1, 2).unwrap();
    let column_commit = columns.commit().unwrap();
    let column_reopen = Reader::new(Cursor::new(column_commit.package().bytes())).unwrap();
    assert_eq!(
        column_reopen
            .xls_worksheet(0)
            .unwrap()
            .get_cell(4, 6)
            .unwrap()
            .formula(),
        Some("=((A1+$D$2)+E1:E3)")
    );
    assert_eq!(
        column_commit
            .patch()
            .semantic()
            .inverse()
            .apply(column_commit.package())
            .unwrap()
            .package()
            .bytes(),
        column_source.bytes()
    );

    let dependent =
        Snapshot::from_bytes(positioned_formula_package("A2", 4, 4), Limits::default()).unwrap();
    assert!(
        dependent
            .edit()
            .delete_rows("Formula".into(), 1, 1)
            .is_err()
    );
}

// ---------------------------------------------------------------------------
// The two framing passes of `Snapshot::from_bytes`, and the one complete
// target parse a source-backed numeric commit now verifies on.
// ---------------------------------------------------------------------------

type MatrixRecord = (u16, Vec<u8>);

fn matrix_records(package: &[u8]) -> Vec<MatrixRecord> {
    let mut ole = OleFile::open(
        Cursor::new(package.to_vec()),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    let stream = ole.open_stream(&["Workbook"]).unwrap();
    Records::new(&stream, litchi_biff::Limits::default())
        .expect("valid BIFF limits")
        .map(|record| {
            let record = record.unwrap();
            (record.kind().get(), record.payload().to_vec())
        })
        .collect()
}

fn matrix_encode(records: &[MatrixRecord]) -> Vec<u8> {
    let mut bytes = Vec::new();
    for (kind, payload) in records {
        bytes.extend_from_slice(&kind.to_le_bytes());
        bytes.extend_from_slice(&u16::try_from(payload.len()).unwrap().to_le_bytes());
        bytes.extend_from_slice(payload);
    }
    bytes
}

/// Rebuilds a package around a rewritten Workbook stream, repointing every
/// `BoundSheet8` at its worksheet substream so an inserted or removed record
/// does not turn every case into the same offset refusal.
fn matrix_repackage(records: &[MatrixRecord], retarget: bool) -> Vec<u8> {
    let mut records = records.to_vec();
    if retarget {
        let mut offset = 0_usize;
        let mut starts = Vec::new();
        let mut in_globals = true;
        for (kind, payload) in &records {
            if *kind == BOF && !in_globals {
                starts.push(offset);
            }
            if *kind == EOF && in_globals {
                in_globals = false;
            }
            offset += 4 + payload.len();
        }
        let mut next = 0;
        for (kind, payload) in &mut records {
            if *kind == BOUND_SHEET
                && payload.len() >= 4
                && let Some(start) = starts.get(next)
            {
                payload[0..4].copy_from_slice(&u32::try_from(*start).unwrap().to_le_bytes());
                next += 1;
            }
        }
    }
    let mut writer = OleWriter::new();
    writer
        .create_stream(&["Workbook"], &matrix_encode(&records))
        .unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    output.into_inner()
}

fn matrix_globals_index(records: &[MatrixRecord], kind: u16) -> usize {
    let end = records.iter().position(|(k, _)| *k == EOF).unwrap();
    records[..end].iter().position(|(k, _)| *k == kind).unwrap()
}

fn matrix_worksheet_index(records: &[MatrixRecord], kind: u16) -> usize {
    let end = records.iter().position(|(k, _)| *k == EOF).unwrap();
    records[end + 1..]
        .iter()
        .position(|(k, _)| *k == kind)
        .unwrap()
        + end
        + 1
}

fn matrix_outcome(bytes: Vec<u8>) -> String {
    match Snapshot::from_bytes(bytes, Limits::default()) {
        Ok(snapshot) => format!("ok:{}", snapshot.worksheet_count()),
        Err(error) => error.to_string(),
    }
}

/// A first-error matrix over the two framing passes of
/// `Snapshot::from_bytes`.
///
/// The private offset inventory (`parse_workbook_stream`) frames the Workbook
/// stream before the complete eager `Reader::new` does, and
/// `resolve_shared_strings` runs after both. Every row below is a stream that
/// one of those three owners refuses, and the refusal text says which owner
/// won. Fusing the two framing passes — deriving the inventory from the eager
/// parse's walk, or feeding the inventory's frames to it — moves these rows,
/// which is why that design was frozen instead of implemented. This test is
/// the oracle any future attempt has to reproduce.
#[test]
fn snapshot_open_first_error_matrix_is_frozen() {
    let base = package();
    let records = matrix_records(&base);
    let mut rows: Vec<(String, String)> = Vec::new();
    let mut case =
        |name: &str, bytes: Vec<u8>| rows.push((name.to_string(), matrix_outcome(bytes)));

    case("control-unmodified", base.clone());
    case("control-repackaged", matrix_repackage(&records, false));

    // Globals, refused by the offset inventory before the eager parse runs.
    {
        let mut damaged = records.clone();
        damaged[0].1[2..4].copy_from_slice(&0x0006_u16.to_le_bytes());
        case("globals-bof-substream", matrix_repackage(&damaged, false));
    }
    {
        let mut damaged = records.clone();
        let insert = matrix_globals_index(&damaged, BOUND_SHEET);
        damaged.insert(insert, (FILE_PASS, vec![1, 0, 1, 0]));
        case("globals-file-pass", matrix_repackage(&damaged, true));
    }
    {
        let mut damaged = records.clone();
        let sst = matrix_globals_index(&damaged, SST);
        let payload = damaged[sst].1.clone();
        damaged.insert(sst, (SST, payload));
        case("globals-duplicate-sst", matrix_repackage(&damaged, true));
    }
    {
        let mut damaged = records.clone();
        damaged.retain(|(kind, _)| *kind != XF);
        case("globals-no-xf", matrix_repackage(&damaged, true));
    }
    {
        let mut damaged = records.clone();
        let bound = matrix_globals_index(&damaged, BOUND_SHEET);
        let length = matrix_encode(&damaged).len();
        damaged[bound].1[0..4].copy_from_slice(&u32::try_from(length + 64).unwrap().to_le_bytes());
        case("boundsheet-past-end", matrix_repackage(&damaged, false));
    }

    // Cell records, refused by the offset inventory. `cell-xf-past-end`
    // matters most: the eager reader repairs the same index through
    // `Formatting::check_cell_xf` (the Excel-compatible default-XF
    // substitution), so only the editing owner's stricter referential-integrity
    // inventory refuses it — editing rewrites the file, reading does not.
    {
        let mut damaged = records.clone();
        let number = matrix_worksheet_index(&damaged, NUMBER);
        damaged[number].1.truncate(10);
        case("number-truncated", matrix_repackage(&damaged, true));
    }
    {
        let mut damaged = records.clone();
        let number = matrix_worksheet_index(&damaged, NUMBER);
        damaged[number].1[6..14].copy_from_slice(&f64::NAN.to_le_bytes());
        case("number-nan", matrix_repackage(&damaged, true));
    }
    {
        let mut damaged = records.clone();
        let number = matrix_worksheet_index(&damaged, NUMBER);
        damaged[number].1[4..6].copy_from_slice(&0x0fff_u16.to_le_bytes());
        case("cell-xf-past-end", matrix_repackage(&damaged, true));
    }
    {
        let mut damaged = records.clone();
        let boolerr = matrix_worksheet_index(&damaged, BOOL_ERR);
        damaged[boolerr].1[7] = 9;
        case("boolerr-bad-flag", matrix_repackage(&damaged, true));
    }
    {
        let mut damaged = records.clone();
        let formula = matrix_worksheet_index(&damaged, FORMULA);
        damaged[formula].1[6..14].copy_from_slice(&[0, 0, 0, 0, 0, 0, 0xff, 0xff]);
        case(
            "formula-string-cache-orphan",
            matrix_repackage(&damaged, true),
        );
    }

    // Worksheet failures propagate from the eager reader instead of being
    // replaced by a later generic incomplete-catalog refusal.
    {
        let mut damaged = records.clone();
        let end = damaged.iter().position(|(k, _)| *k == EOF).unwrap();
        damaged[end + 1].0 = 0x003c;
        case("worksheet-bof-missing", matrix_repackage(&damaged, true));
    }
    {
        let mut damaged = records.clone();
        let formula = matrix_worksheet_index(&damaged, FORMULA);
        damaged.insert(formula + 1, (STRING, vec![1, 0, 0, b'a']));
        case(
            "stray-string-after-formula",
            matrix_repackage(&damaged, true),
        );
    }

    // Refused after both passes, by `resolve_shared_strings`.
    {
        let mut damaged = records.clone();
        let label = matrix_worksheet_index(&damaged, LABEL_SST);
        damaged[label].1[6..10].copy_from_slice(&0x0000_7fff_u32.to_le_bytes());
        case("labelsst-past-sst", matrix_repackage(&damaged, true));
    }

    assert_eq!(
        rows,
        vec![
            ("control-unmodified".to_string(), "ok:1".to_string()),
            ("control-repackaged".to_string(), "ok:1".to_string()),
            (
                "globals-bof-substream".to_string(),
                "Invalid record 0x0809: expected BIFF8 substream 0x0005, found version 0x0600 and substream 0x0006".to_string()
            ),
            (
                "globals-file-pass".to_string(),
                "Workbook password is required".to_string()
            ),
            (
                "globals-duplicate-sst".to_string(),
                "Invalid record 0x00FC: SST header is truncated or duplicated".to_string()
            ),
            (
                "globals-no-xf".to_string(),
                "edit cells refused (unsupported_content): opened-workbook transaction requires at least one XF resource"
                    .to_string()
            ),
            (
                "boundsheet-past-end".to_string(),
                "Invalid record 0x0085: BoundSheet8 points outside the Workbook stream".to_string()
            ),
            (
                "number-truncated".to_string(),
                "Invalid length: expected 14, found 10".to_string()
            ),
            (
                "number-nan".to_string(),
                "Invalid record 0x0203: Number contains an Xnum forbidden by MS-XLS 2.5.342"
                    .to_string()
            ),
            (
                "cell-xf-past-end".to_string(),
                "Invalid record 0x0203: cell XF index 4095 is outside 21 workbook resources"
                    .to_string()
            ),
            (
                "boolerr-bad-flag".to_string(),
                "Invalid record 0x0205: BoolErr has an invalid Boolean value or error flag"
                    .to_string()
            ),
            (
                "formula-string-cache-orphan".to_string(),
                "Invalid record 0x00D7: string-valued Formula is not followed by its String record"
                    .to_string()
            ),
            (
                "worksheet-bof-missing".to_string(),
                "Unexpected record type: expected 0x0809, found 0x003C"
                    .to_string()
            ),
            (
                "stray-string-after-formula".to_string(),
                "Invalid record 0x0207: String record has no pending string-valued Formula"
                    .to_string()
            ),
            (
                "labelsst-past-sst".to_string(),
                "Invalid record 0x00FD: LabelSst index 32767 is outside the SST".to_string()
            ),
        ]
    );
}

/// The snapshot keeps the shared-string property table the complete open
/// already built instead of cloning it entry by entry. The retained table has
/// to be the same value the clone produced, for every index.
#[test]
fn snapshot_retains_the_open_shared_string_property_table() {
    for bytes in [
        package(),
        formula_free_package(),
        two_sheet_matrix_package(),
    ] {
        let snapshot = Snapshot::from_bytes(bytes.clone(), Limits::default()).unwrap();
        let workbook = Reader::new(Cursor::new(bytes.as_slice())).unwrap();
        let strings = workbook.shared_strings_shared();
        assert_eq!(snapshot.inner.shared_strings.len(), strings.len());
        assert_eq!(snapshot.inner.shared_string_properties.len(), strings.len());
        for index in 0..strings.len() {
            assert_eq!(
                snapshot.inner.shared_string_properties[index].as_deref(),
                workbook.shared_string_properties(u32::try_from(index).unwrap()),
                "shared-string property {index} diverged from the complete open"
            );
        }
    }
}

fn two_sheet_matrix_package() -> Vec<u8> {
    let mut writer = crate::Builder::new();
    let first = writer.add_worksheet("Sheet1").unwrap();
    writer.write_number(first, 3, 2, 4.5).unwrap();
    writer.write_string(first, 6, 0, "alpha").unwrap();
    let second = writer.add_worksheet("Sheet2").unwrap();
    writer.write_number(second, 1, 1, 8.5).unwrap();
    writer.write_string(second, 2, 0, "beta").unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut output).unwrap();
    output.into_inner()
}

/// The source-backed numeric commit verifies its materialized target on the
/// complete parse its own reopen performs, instead of parsing the same bytes a
/// second time. An independent parse of the published artifact must answer
/// every one of those checks the same way, which is the property that made the
/// second parse redundant.
#[test]
fn source_backed_numeric_target_verification_agrees_with_an_independent_parse() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    let reference = Reference::new(3, 2).unwrap();
    let mut edit = source.edit();
    edit.set_number("Sheet1".into(), reference, 9.25).unwrap();
    let commit = edit.commit_source_backed().unwrap();
    let published = commit.package().bytes().to_vec();

    // The complete reader's validation-only mode is the owner that answers
    // these checks at publication; the complete open further down is the
    // oracle its kept cell has to agree with.
    let validated = Reader::validation_only(
        Cursor::new(published.as_slice()),
        KeptCells::from_cells([(0, 3, 2)]).unwrap(),
    )
    .unwrap();
    require_public_worksheet_coverage(&validated, &source.inner.sheets).unwrap();
    require_unprotected_workbook(&validated).unwrap();
    require_macro_free_workbook(&validated).unwrap();
    let carried = carry_fixed_numeric_inventory(
        &source,
        &commit.package().inner.workbook_stream,
        &[Change {
            sheet: 0,
            entry: source.inner.sheets[0]
                .entries
                .iter()
                .position(|entry| entry.cell.reference == reference)
                .unwrap(),
            reference,
            storage: Storage::Number,
            value: Value::Number(9.25),
        }],
        Vec::new(),
    )
    .unwrap();
    assert_eq!(carried.len(), source.inner.sheets.len());

    // The target snapshot's own recorded verdicts come from the same parse.
    assert!(
        commit
            .package()
            .inner
            .source_policy
            .public_worksheet_coverage
    );
    assert_eq!(
        commit.package().inner.source_policy.protection,
        SourceProtectionPolicy::Unprotected
    );
    assert!(commit.package().inner.source_policy.macro_free_workbook);

    let independent = Reader::new(Cursor::new(published.as_slice())).unwrap();
    let complete = independent
        .xls_worksheet(0)
        .unwrap()
        .get_cell(3, 2)
        .unwrap();
    let readback = complete.value().clone();
    assert!(matches!(readback, CellValue::Float(value) if value.to_bits() == 9.25_f64.to_bits()));
    let kept = validated.kept_cell(0, 3, 2).unwrap().unwrap();
    assert_eq!(format!("{kept:?}"), format!("{complete:?}"));
    assert!(matches!(
        validated.kept_cell(0, 3, 3),
        Err(Error::Internal(reason)) if reason.contains("not asked to keep")
    ));
}

/// Renders `workbook_stream` into `source` the way the generic commit did
/// before it adopted the validated rendering: publish the stream through a
/// fresh package editor, then finish (render) the editor a second time.
pub(super) fn rerendered_artifact(source: &Snapshot, workbook_stream: &[u8]) -> Vec<u8> {
    let mut package = ObjectPackage::open_with_options(
        source.bytes().to_vec(),
        OpenOptions::new()
            .targets(Targets::default())
            .limits(Limits::default()),
    )
    .unwrap()
    .edit()
    .unwrap();
    package
        .put_stream_shared(&source.inner.workbook_path, Arc::from(workbook_stream))
        .unwrap();
    crate::scoped::object_editor_bytes(&package).unwrap()
}

/// The generic commit publishes the rendering its package publication
/// already validated instead of rendering the editor again. That artifact must
/// be byte-identical to the second render the commit used to publish, for the
/// fixed-numeric route and the structural/resource route alike; this test
/// holds in release builds, where the commit's own debug re-derivation is
/// compiled out.
#[test]
fn generic_commit_publishes_the_artifact_a_second_render_would_produce() {
    let fixture = |relative: &str| {
        std::fs::read(
            std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
                .join("../../test-data")
                .join(relative),
        )
        .unwrap()
    };
    let mut checked = 0;
    for bytes in [
        package(),
        formula_free_package(),
        two_sheet_matrix_package(),
        fixture("poi/test-data/spreadsheet/54016.xls"),
        fixture("ole/xls/WithCustomViews.xls"),
    ] {
        let source = Snapshot::from_bytes(bytes, Limits::default()).unwrap();
        let (sheet, reference, value) = source
            .worksheets()
            .find_map(|worksheet| {
                worksheet.cells().find_map(|cell| match cell.value() {
                    Value::Number(value)
                        if matches!(
                            cell.storage(),
                            Storage::Number | Storage::Rk | Storage::MulRk
                        ) =>
                    {
                        Some((worksheet.position(), cell.reference(), *value))
                    },
                    _ => None,
                })
            })
            .unwrap();

        // Fixed-numeric route.
        let mut numeric = source.edit();
        numeric
            .set_numeric(
                Selector::Position(Position::new(sheet)),
                reference,
                value + 1.0,
            )
            .unwrap();
        let numeric = numeric.commit().unwrap();
        assert_eq!(
            numeric.package().bytes(),
            rerendered_artifact(&source, numeric.package().workbook_stream()).as_slice()
        );
        checked += 1;

        // Structural route: a new cell regenerates the row-block closure.
        let free = (0..=255_u32)
            .map(|column| Reference::new(1_000, column).unwrap())
            .find(|candidate| {
                source
                    .worksheet(Selector::Position(Position::new(sheet)))
                    .unwrap()
                    .unwrap()
                    .cell(*candidate)
                    .unwrap()
                    .is_none()
            })
            .unwrap();
        let mut structural = source.edit();
        structural
            .insert_cell(
                Selector::Position(Position::new(sheet)),
                free,
                Value::Number(42.0),
            )
            .unwrap();
        let structural = structural.commit().unwrap();
        assert_eq!(
            structural.package().bytes(),
            rerendered_artifact(&source, structural.package().workbook_stream()).as_slice()
        );
        checked += 1;
    }
    assert_eq!(checked, 10);
}

/// The editor renames with the rule the reader enforces ([MS-XLS] 2.4.28):
/// it once let U+0003 through, and the reader then refused the committed
/// workbook.
#[test]
fn rename_refuses_every_worksheet_name_the_reader_refuses() {
    let source = Snapshot::from_bytes(package(), Limits::default()).unwrap();
    for name in [
        "", "a\u{3}b", "a\0b", "a:b", "a\\b", "a/b", "a?b", "a*b", "a[b", "a]b", "'a", "a'",
    ] {
        let mut transaction = source.edit();
        assert!(
            matches!(
                transaction.rename_sheet("Sheet1".into(), name),
                Err(Error::InvalidData(_))
            ),
            "{name:?}"
        );
    }
    let long = format!("{}\u{1F600}", "a".repeat(30));
    let mut transaction = source.edit();
    assert!(transaction.rename_sheet("Sheet1".into(), &long).is_err());

    let astral = format!("{}\u{1F600}", "a".repeat(29));
    let mut transaction = source.edit();
    transaction.rename_sheet("Sheet1".into(), &astral).unwrap();
    let commit = transaction.commit().unwrap();
    let reopened = Reader::new(Cursor::new(commit.package().bytes().to_vec())).unwrap();
    assert_eq!(reopened.sheets()[0].name(), astral);
}

#[test]
fn shared_ole_file_editor_matches_an_owned_byte_open() {
    let bytes = package();
    let owned = Snapshot::from_bytes(bytes.clone(), Limits::default()).unwrap();
    let shared = SharedOleFile::open(
        Arc::new(litchi_core::OwnedSource::new(bytes.clone())),
        SharedOleFileLimits::default(),
    )
    .unwrap();
    let adopted = Snapshot::from_shared_ole_file(
        &shared,
        Limits::default(),
        OleFileLimits::default(),
        crate::ExternalLinkLimits::new(),
    )
    .unwrap();
    assert_eq!(adopted.bytes(), owned.bytes());
    assert_eq!(adopted.worksheet_count(), owned.worksheet_count());
    assert_eq!(adopted.workbook_stream(), owned.workbook_stream());

    let length = u64::try_from(bytes.len()).unwrap();
    let tight = OleFileLimits::new(length - 1).unwrap();
    assert!(matches!(
        Snapshot::from_shared_ole_file(&shared, Limits::default(), tight, crate::ExternalLinkLimits::new()),
        Err(Error::Cfb(litchi_cfb::OleError::LimitExceeded { observed, .. })) if observed == length
    ));
}

#[test]
fn eager_workbook_exposes_its_exact_source_bytes() {
    let bytes = package();
    let workbook = Reader::new(Cursor::new(bytes.clone())).unwrap();
    assert_eq!(workbook.get_ref().get_ref(), &bytes);
}

const fn assert_send_sync<T: Send + Sync>() {}
// The unified `Xls` handle retains these owners behind an `Arc`, so they must
// stay thread-safe.
const _: () = {
    assert_send_sync::<Snapshot>();
    assert_send_sync::<crate::SourceBackedWorkbook>();
    assert_send_sync::<Reader<Cursor<Vec<u8>>>>();
};

/// The worksheet records of `package()` with its Formula turned into the
/// recalculation placeholder producers write (cached 0.0, option flags
/// 0x0002) and followed by a String "a".
fn placeholder_formula_with_string() -> Vec<(u16, Vec<u8>)> {
    let mut records = matrix_records(&package());
    let formula = matrix_worksheet_index(&records, FORMULA);
    records[formula].1[6..14].copy_from_slice(&[0; 8]);
    records[formula].1[14..16].copy_from_slice(&0x0002u16.to_le_bytes());
    records.insert(formula + 1, (STRING, vec![1, 0, 0, b'a']));
    records
}

/// The editing snapshot reads a recalculation placeholder's String as its
/// cached result, as the worksheet reader does; a String after any other
/// numeric Formula stays refused.
#[test]
fn a_placeholder_formula_reads_its_string_in_the_editing_snapshot() {
    let records = placeholder_formula_with_string();
    let source = Snapshot::from_bytes(matrix_repackage(&records, true), Limits::default())
        .expect("the placeholder's String is its result");
    let worksheet = source.worksheet("Sheet1".into()).unwrap().unwrap();
    let cell = worksheet
        .cell(Reference::new(8, 0).unwrap())
        .unwrap()
        .unwrap();
    assert_eq!(
        cell.value(),
        &Value::FormulaCache(FormulaCache::String("a".to_owned()))
    );

    let mut edit = source.edit();
    let reference = Reference::new(8, 0).unwrap();
    edit.set_value("Sheet1".into(), reference, Value::Text("replaced".into()))
        .unwrap();
    let replaced = edit.commit().unwrap();
    let inverse = replaced
        .patch()
        .semantic()
        .inverse()
        .apply(replaced.package())
        .unwrap();
    assert_eq!(
        inverse
            .package()
            .worksheet("Sheet1".into())
            .unwrap()
            .unwrap()
            .cell(reference)
            .unwrap(),
        Some(cell)
    );
    let mut edit = source.edit();
    edit.set_number(0usize.into(), Reference::new(3, 2).unwrap(), 9.25)
        .unwrap();
    let commit = edit.commit().unwrap();
    let reopened = Reader::new(Cursor::new(commit.package().bytes().to_vec())).unwrap();
    assert_eq!(
        reopened
            .xls_worksheet(0)
            .unwrap()
            .get_cell(8, 0)
            .unwrap()
            .value(),
        &CellValue::String("a".to_owned())
    );

    let mut records = matrix_records(&package());
    let formula = matrix_worksheet_index(&records, FORMULA);
    records[formula].1[6..14].copy_from_slice(&7.0f64.to_le_bytes());
    records.insert(formula + 1, (STRING, vec![1, 0, 0, b'a']));
    assert!(Snapshot::from_bytes(matrix_repackage(&records, true), Limits::default()).is_err());
}

/// A column edit over 11-byte ColInfo records (older producers write one
/// byte of the trailing unused field) keeps the untouched ranges' bytes and
/// writes the changed ranges as full 12-byte records.
#[test]
fn column_edits_accept_eleven_byte_col_info_records() {
    const COL_INFO: u16 = 0x007d;
    let mut builder = crate::Builder::new();
    let sheet = builder.add_worksheet("Sheet1").unwrap();
    builder.write_number(sheet, 0, 0, 1.0).unwrap();
    for column in [1, 3] {
        builder
            .set_column_width(sheet, crate::writer::Column::new(column).unwrap(), 20.0)
            .unwrap();
    }
    let mut records = matrix_records(&builder.build().unwrap().to_bytes().unwrap());
    let mut shortened = 0;
    for (kind, payload) in &mut records {
        if *kind == COL_INFO {
            assert_eq!(payload.len(), 12);
            payload.truncate(11);
            shortened += 1;
        }
    }
    assert_eq!(shortened, 2);
    let source = Snapshot::from_bytes(matrix_repackage(&records, true), Limits::default())
        .expect("11-byte ColInfo records open");
    let mut edit = source.edit();
    edit.set_column_width(Selector::Position(Position::new(0)), 3, 3_000)
        .unwrap();
    let target = edit.commit().unwrap().into_parts().0;
    let col_infos = matrix_records(target.bytes())
        .into_iter()
        .filter(|(kind, _)| *kind == COL_INFO)
        .map(|(_, payload)| payload)
        .collect::<Vec<_>>();
    assert_eq!(
        col_infos.iter().map(Vec::len).collect::<Vec<_>>(),
        [11, 12],
        "the untouched range keeps its bytes, the changed one is complete"
    );
    let reopened = Reader::new(Cursor::new(target.bytes().to_vec())).unwrap();
    let worksheet = reopened.xls_worksheet(0).unwrap();
    assert_eq!(worksheet.column_layout(3).unwrap().width_256ths(), 3_000);
    assert!(worksheet.column_layout(1).is_some());
}

/// Compound-file names compare case-insensitively: a workbook whose stream
/// is stored as `WORKBOOK` is edited as it is read.
#[test]
fn an_uppercase_workbook_stream_is_edited() {
    let mut bytes = package();
    let stored: Vec<u8> = "Workbook"
        .encode_utf16()
        .flat_map(u16::to_le_bytes)
        .collect();
    let upper: Vec<u8> = "WORKBOOK"
        .encode_utf16()
        .flat_map(u16::to_le_bytes)
        .collect();
    let at = bytes
        .windows(stored.len())
        .position(|window| window == stored.as_slice())
        .expect("the Workbook directory entry");
    bytes[at..at + upper.len()].copy_from_slice(&upper);
    assert!(crate::Package::from_bytes(&bytes).is_ok());

    let source = Snapshot::from_bytes(bytes, Limits::default()).unwrap();
    let reference = Reference::new(3, 2).unwrap();
    let mut edit = source.edit();
    edit.set_number(0usize.into(), reference, 9.25).unwrap();
    let commit = edit.commit().unwrap();
    let reopened =
        Snapshot::from_bytes(commit.package().bytes().to_vec(), Limits::default()).unwrap();
    let worksheet = reopened.worksheet("Sheet1".into()).unwrap().unwrap();
    assert_eq!(worksheet.number(reference).unwrap().unwrap().value(), 9.25);
}

#[test]
fn replacing_a_long_continued_formula_cache_preserves_its_semantic_inverse() {
    let mut records = placeholder_formula_with_string();
    let formula = matrix_worksheet_index(&records, FORMULA);
    let text = "x".repeat(32_767);
    let mut parts = vec![(STRING, vec![0xff, 0x7f, 0])];
    for &byte in text.as_bytes() {
        if parts.last().unwrap().1.len() == 8_224 {
            parts.push((CONTINUE, vec![0]));
        }
        parts.last_mut().unwrap().1.push(byte);
    }
    records.splice(formula + 1..formula + 2, parts);
    let source = Snapshot::from_bytes(matrix_repackage(&records, true), Limits::default()).unwrap();
    let mut edit = source.edit();
    let reference = Reference::new(8, 0).unwrap();
    edit.set_value("Sheet1".into(), reference, Value::Number(2.0))
        .unwrap();
    let changed = edit.commit().unwrap();
    let restored = changed
        .patch()
        .semantic()
        .inverse()
        .apply(changed.package())
        .unwrap();
    let entry = restored
        .package()
        .worksheet("Sheet1".into())
        .unwrap()
        .unwrap()
        .cell(reference)
        .unwrap()
        .unwrap();
    assert_eq!(
        entry.value(),
        &Value::FormulaCache(FormulaCache::String(text))
    );
}
