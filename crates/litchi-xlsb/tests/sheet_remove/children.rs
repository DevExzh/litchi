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
fn surviving_table_formulas_follow_the_sheet_and_name_indexes() {
    use litchi_xlsb::package::table::{Column, Formula, Range, Table, TotalsRowFunction};
    let mut builder = super::Builder::new();
    builder.add_worksheet(super::builder::Worksheet::new("Old"));
    let mut keep = super::builder::Worksheet::new("Keep");
    let formula = |tokens| Formula {
        tokens,
        ..Formula::default()
    };
    // A reference to Old!$A$1 and a reference to the second defined name.
    let address = vec![0x5a, 2, 0, 0, 0, 0, 0, 0, 0];
    keep.add_table(Table {
        id: 1,
        display_name: Some("Sales".into()),
        range: Range {
            last_row: 2,
            ..Range::default()
        },
        header_row_count: 1,
        totals_row_count: 1,
        columns: vec![Column {
            id: 1,
            caption: Some("Total".into()),
            calculated_column_formula: Some(formula(address.clone())),
            totals_row_function: TotalsRowFunction::Custom,
            totals_row_formula: Some(formula(vec![0x43, 2, 0, 0, 0])),
            ..Column::default()
        }],
        ..Table::default()
    })
    .unwrap();
    builder.add_worksheet(keep);
    for (name, scope) in [("Unused", Some(0)), ("Rate", None)] {
        builder.add_named_range(
            super::NamedRange::new(name.into(), scope).with_formula(vec![0x1e, 24, 0]),
        );
    }
    let source = builder.build().unwrap();
    let mut opaque = source.opc_package().clone();
    let table = opaque
        .get_part_mut(&PackURI::new("/xl/tables/table1.bin").unwrap())
        .unwrap();
    let mut raw = table.blob().to_vec();
    let at = raw
        .windows(address.len())
        .position(|w| w == address)
        .unwrap();
    raw[at] = 0x7f;
    table.set_blob(raw);
    let opaque = Package::from_opc(opaque).unwrap();
    let mut edit = opaque.edit().unwrap();
    assert!(matches!(
        edit.remove_sheet("Old"),
        Err(super::PackageError::Refused(_))
    ));
    assert!(edit.commit().unwrap().patch().is_noop());

    let mut edit = source.edit().unwrap();
    edit.remove_sheet("Old").unwrap();
    let commit = edit.commit().unwrap();
    let book = commit.package().workbook().unwrap();
    let column = &book.structured_tables()[0].1.columns[0];
    assert_eq!(
        column.calculated_column_formula.as_ref().unwrap().tokens,
        address
    );
    assert_eq!(
        column.totals_row_formula.as_ref().unwrap().tokens,
        [0x43, 1, 0, 0, 0]
    );
    let part = commit.package().opc_package().main_document_part().unwrap();
    let xti = super::Records::new(part.blob(), Default::default())
        .map(Result::unwrap)
        .find(|r| r.kind() == super::kind::EXTERN_SHEET)
        .unwrap();
    assert_eq!(&xti.payload()[32..40], &[0xff; 8]);
    let undo = commit.package().apply(&commit.patch().inverse()).unwrap();
    assert_eq!(
        undo.package().to_bytes().unwrap(),
        source.to_bytes().unwrap()
    );
}

pub(super) fn check_broken_chart(package: &Package) {
    let uri = PackURI::new("/xl/charts/chart1.xml").unwrap();
    let chart = package.opc_package().get_part(&uri).unwrap();
    let xml = std::str::from_utf8(chart.blob()).unwrap();
    assert!(
        xml.contains("<c:strRef><c:f>#REF!</c:f></c:strRef>"),
        "{xml}"
    );
    assert!(xml.contains(r#"<c:numRef><c:f>#REF!</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef>"#));
    assert!(!xml.contains("North"));
}
