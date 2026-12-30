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
