//! Excel shows its own theme if the workbook names a default theme version.

use super::{prop, props, reopen};
use litchi_ops::{File, Key, open_bytes};
use litchi_xlsb::raw::{Limits, Records, kind};

fn version(file: &File) -> u32 {
    let package = litchi_opc::OpcPackage::from_vec(
        file.to_bytes().unwrap(),
        litchi_opc::SourceLimits::default(),
    )
    .unwrap();
    let uri = litchi_opc::PackURI::new("/xl/workbook.bin").unwrap();
    let record = Records::new(package.get_part(&uri).unwrap().blob(), Limits::DEFAULT)
        .map(|record| record.unwrap())
        .find(|record| record.kind() == kind::WORKBOOK_PROP)
        .unwrap();
    u32::from_le_bytes(record.payload()[4..8].try_into().unwrap())
}

#[test]
fn a_changed_theme_replaces_the_default_theme() {
    let root = concat!(env!("CARGO_MANIFEST_DIR"), "/../../test-data/");
    for (name, stored) in [
        ("ooxml/xlsb/62815.xlsb", 0),
        ("ooxml/xlsb/sample.xlsb", 124_226),
        ("ooxml/xlsb/date.xlsb", 164_011),
        ("ooxml/xlsb/cond_format.xlsb", 166_925),
        ("microsoft-office/excel/excel-metadata.xlsb", 202_300),
    ] {
        let source = open_bytes(std::fs::read(format!("{root}{name}")).unwrap()).unwrap();
        for eager in [true, false] {
            let file = reopen(&source, eager);
            assert_eq!(version(&file), stored, "{name}");
            for (key, value) in [
                ("theme.color.accent1", "#1177AA"),
                ("theme.font.minor.latin", "Georgia"),
            ] {
                let old = prop(&file, "/", key).unwrap();
                let same = file.set("/", props! {Key::wire(key) => old}).unwrap();
                assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap(), "{name}");
                let edit = file
                    .edit(|tx| tx.set("/", props! {Key::wire(key) => value}))
                    .unwrap();
                assert_eq!(version(edit.file()), 0, "{name}");
                assert_eq!(prop(edit.file(), "/", key).as_deref(), Some(value));
                let undone = edit.patch().inverse().apply(edit.file()).unwrap();
                assert_eq!(undone.to_bytes().unwrap(), file.to_bytes().unwrap());
            }
            let locked = file
                .set("/", props! {Key::wire("workbook.lockStructure") => true})
                .unwrap();
            assert_eq!(version(&locked), stored, "{name}");
        }
    }
}
