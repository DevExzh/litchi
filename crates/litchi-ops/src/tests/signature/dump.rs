//! A signed file dumps as the file it wraps.

use super::{read, signed_opc};
use crate::File;

#[test]
fn a_signed_xlsb_dump_warns_once_about_the_project() {
    let plain = read("microsoft-office/excel/excel-recorded-macro.xlsb");
    let signed = crate::open_bytes(signed_opc(&plain)).unwrap();
    assert!(matches!(signed, File::Signed(_)));
    let dump = signed.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|warning| warning.message().contains("VBA project"))
            .count(),
        1
    );
}

#[test]
fn a_signed_docx_dump_carries_the_same_pictures() {
    let plain =
        read("Open-XML-SDK/test/DocumentFormat.OpenXml.Tests.Assets/assets/TestFiles/svg.docx");
    let signed = crate::open_bytes(signed_opc(&plain)).unwrap();
    assert!(matches!(signed, File::Signed(_)));
    let messages = |file: &File| {
        file.dump()
            .unwrap()
            .warnings()
            .iter()
            .map(|w| w.message().to_owned())
            .collect::<Vec<_>>()
    };
    let expected = messages(&crate::open_bytes(plain).unwrap());
    assert!(!expected.iter().any(|m| m.contains("skipped pictures")));
    let dump = signed.dump().unwrap();
    let pictures = dump.items().last().unwrap().props.as_ref().unwrap();
    assert_eq!(
        pictures
            .iter()
            .filter(|(key, _)| key.as_str().starts_with("media/"))
            .count(),
        2
    );
    assert_eq!(messages(&signed), expected);
}
