//! Parts deleted with a sheet or retained by another owner.

use super::{BlobPart, PackURI, Package, TargetMode, sheet_part, worksheets};

#[test]
fn shared_printer_settings_survive_until_the_last_owner_is_removed() {
    let source = worksheets(&["A", "B", "C"]);
    let uri = PackURI::new("/xl/printerSettings/printerSettings1.bin").unwrap();
    let mut opc = source.opc_package().clone();
    opc.try_add_part(Box::new(BlobPart::new(
        uri.clone(),
        "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings".into(),
        b"shared settings".to_vec(),
    )))
    .unwrap();
    for name in ["A", "B"] {
        let sheet = sheet_part(&source, name);
        opc.get_part_mut(&sheet).unwrap().rels_mut().try_add_relationship(
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings".into(),
            uri.relative_ref(sheet.base_uri()),
            "rIdPrinter".into(),
            TargetMode::Internal,
        ).unwrap();
    }
    let source = Package::from_opc(opc).unwrap();
    let mut edit = source.edit().unwrap();
    edit.remove_sheet("A").unwrap();
    let first = edit.commit().unwrap();
    assert_eq!(
        first.package().opc_package().get_part(&uri).unwrap().blob(),
        b"shared settings"
    );
    let mut edit = first.package().edit().unwrap();
    edit.remove_sheet("B").unwrap();
    let last = edit.commit().unwrap();
    assert!(last.package().opc_package().part_metadata(&uri).is_none());
    let undo = last.package().apply(&last.patch().inverse()).unwrap();
    let undo = undo.package().apply(&first.patch().inverse()).unwrap();
    assert_eq!(
        undo.package().to_bytes().unwrap(),
        source.to_bytes().unwrap()
    );
}

#[test]
fn connections_without_sheet_parameters_stay_byte_identical() {
    let source = super::package_with_connections();
    let uri = PackURI::new("/xl/connections.bin").unwrap();
    let mut edit = source.edit().unwrap();
    edit.remove_sheet("B").unwrap();
    let commit = edit.commit().unwrap();
    assert_eq!(
        commit
            .package()
            .opc_package()
            .get_part(&uri)
            .unwrap()
            .blob(),
        source.opc_package().get_part(&uri).unwrap().blob()
    );
    let undo = commit.package().apply(&commit.patch().inverse()).unwrap();
    assert_eq!(
        undo.package().to_bytes().unwrap(),
        source.to_bytes().unwrap()
    );
}

#[test]
fn utf16_xml_still_blocks_deleting_a_referenced_sheet() {
    use soapberry_zip::office::{ArchiveReader, StreamingArchiveWriter};
    // The package writer accepts only UTF-8 for authored XML. Exercise a
    // source member, as in Excel's native DataMashup.
    let source = super::package_with_retained_xml_reference()
        .to_bytes()
        .unwrap();
    let archive = ArchiveReader::new(&source, Default::default()).unwrap();
    for little_endian in [true, false] {
        let mut writer = StreamingArchiveWriter::new(Default::default());
        for name in archive.file_names() {
            let mut bytes = archive.read(name).unwrap();
            if name == "custom/retained.xml" {
                let xml = std::str::from_utf8(&bytes).unwrap();
                bytes = std::iter::once(0xfeff)
                    .chain(xml.encode_utf16())
                    .flat_map(if little_endian {
                        u16::to_le_bytes
                    } else {
                        u16::to_be_bytes
                    })
                    .collect();
            }
            writer.write_stored(name, &bytes).unwrap();
        }
        let source = Package::from_bytes(&writer.finish_to_bytes().unwrap()).unwrap();
        let mut edit = source.edit().unwrap();
        let result = edit.remove_sheet("A");
        assert!(
            matches!(result, Err(super::PackageError::Refused(_))),
            "{little_endian} {result:?}"
        );
        assert!(edit.commit().unwrap().patch().is_noop());
    }
}

#[test]
fn a_surviving_extended_validation_tracks_a_deleted_sheet_without_changing_its_record() {
    use super::{kind, rewrite_records};
    let source = worksheets(&["Keep", "Data"]);
    let uri = sheet_part(&source, "Keep");
    let mut opc = source.into_opc();
    let bytes = rewrite_records(opc.get_part(&uri).unwrap().blob(), |k, data, out| {
        if k == kind::END_SHEET {
            // B1:B3 must be less than Data!$A$1.
            let mut rule: Vec<_> = [6u32, 1, 2, 1, 0, 2, 1, 1, 1, 2, 9, 0]
                .into_iter()
                .flat_map(u32::to_le_bytes)
                .collect();
            rule.extend([0x5a, 3, 0, 0, 0, 0, 0, 0, 0]);
            rule.extend(0x0150_0101u32.to_le_bytes());
            rule.extend([0xff; 16]);
            out.write_record(kind::FRT_BEGIN, &[2, 14, 0, 0]).unwrap();
            out.write_record(
                kind::BEGIN_D_VALS14,
                &[vec![0; 18], 1u32.to_le_bytes().to_vec()].concat(),
            )
            .unwrap();
            out.write_record(kind::D_VAL14, &rule).unwrap();
            out.write_record(kind::END_D_VALS14, &[]).unwrap();
            out.write_record(kind::FRT_END, &[]).unwrap();
        }
        out.write_record(k, data).unwrap();
    });
    opc.replace_part_payloads(vec![(uri.clone(), bytes.clone())])
        .unwrap();
    let p = Package::from_opc(opc).unwrap();
    let mut edit = p.edit().unwrap();
    edit.remove_sheet("Data").unwrap();
    let commit = edit.commit().unwrap();
    assert_eq!(
        super::extern_sheet_entries(commit.package())[3],
        (0, -1, -1)
    );
    assert_eq!(
        commit
            .package()
            .opc_package()
            .get_part(&uri)
            .unwrap()
            .blob(),
        bytes
    );
    assert_eq!(
        commit
            .package()
            .apply(&commit.patch().inverse())
            .unwrap()
            .package()
            .to_bytes()
            .unwrap(),
        p.to_bytes().unwrap()
    );
}

#[test]
fn refusal_identifies_the_worksheet_and_formula_kind() {
    for (source, remove, expected) in [
        (
            &include_bytes!(
                "../../../../test-data/microsoft-office/excel/excel-values-formulas-chart.xlsb"
            )[..],
            2usize,
            "calculated column on /sheet[2]",
        ),
        (
            &include_bytes!("../../../../test-data/ooxml/xlsb/line-edit-formulas.xlsb")[..],
            1,
            "table on /sheet[2]",
        ),
        (
            &include_bytes!(
                "../../../../test-data/microsoft-office/excel/excel-formula-owners.xlsb"
            )[..],
            1,
            "array formula on /sheet[1]",
        ),
    ] {
        let p = Package::from_bytes(source).unwrap();
        let mut edit = p.edit().unwrap();
        let err = edit.remove_sheet(remove).unwrap_err().to_string();
        assert!(err.contains(expected), "{err}");
        assert!(edit.commit().unwrap().patch().is_noop());
    }
}

#[test]
fn multiple_blocking_formulas_report_the_same_worksheet_on_reopen() {
    use litchi_xlsb::builder::{Builder, Worksheet};
    let native = Package::from_bytes(include_bytes!(
        "../../../../test-data/microsoft-office/excel/excel-values-formulas-chart.xlsb"
    ))
    .unwrap();
    let table = &native.workbook().unwrap().structured_tables()[0].1;
    for calculated in [true, false] {
        let mut builder = Builder::new();
        for id in 1..=3 {
            let mut sheet = Worksheet::new(format!("Source{id}"));
            if calculated {
                let mut table = table.clone();
                table.id = id;
                table.name = Some(format!("Sales_{id}"));
                table.display_name = table.name.clone();
                sheet.add_table(table).unwrap();
            } else {
                sheet.set_shared_formula(0, 0, 1, 0, "1").unwrap();
            }
            builder.add_worksheet(sheet);
        }
        builder.add_worksheet(Worksheet::new("Drop"));
        let bytes = builder.build().unwrap().to_bytes().unwrap();
        for _ in 0..8 {
            let book = Package::from_bytes(&bytes).unwrap();
            let mut edit = book.edit().unwrap();
            let message = edit.remove_sheet("Drop").unwrap_err().to_string();
            assert!(message.contains("/sheet[1]"), "{message}");
        }
    }
}
