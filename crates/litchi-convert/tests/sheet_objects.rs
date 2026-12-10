//! SpreadsheetML object parts and relationships converted from BIFF.
#![cfg(feature = "sheet")]

use litchi_convert::{Category, FileFormat, Options, Reason, convert};
use litchi_opc::{OpcPackage, PackURI};
use std::{
    io::Cursor,
    path::{Path, PathBuf},
};

fn fixture(name: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data")
        .join(name)
}

fn part<'a>(package: &'a OpcPackage, name: &str) -> &'a [u8] {
    package
        .get_part(&PackURI::new(name).unwrap())
        .unwrap()
        .blob()
}

fn xml<'a>(package: &'a OpcPackage, name: &str) -> &'a str {
    std::str::from_utf8(part(package, name)).unwrap()
}

fn open(bytes: &[u8]) -> OpcPackage {
    litchi_xlsx::Package::from_bytes(bytes)
        .unwrap()
        .into_plain_opc()
}

#[test]
fn xlsm_paths_and_bytes_keep_the_vba_streams() {
    let path = fixture("microsoft-office/excel/excel-recorded-macro.xls");
    let input = std::fs::read(&path).unwrap();
    let plain = convert(&input, FileFormat::Xlsx, &Options::new()).unwrap();
    assert!(
        plain
            .report
            .findings()
            .iter()
            .any(|f| f.category == Category::Macros && f.reason == Reason::RequiresXlsm)
    );
    assert!(
        open(&plain.output)
            .get_part(&PackURI::new("/xl/vbaProject.bin").unwrap())
            .is_err()
    );
    let target = tempfile::tempdir().unwrap();
    let xlsm = target.path().join("macros.XLSM");
    litchi_convert::convert_file(&path, &xlsm, &Options::new()).unwrap();
    let file_bytes = std::fs::read(xlsm).unwrap();
    let converted = convert(&input, FileFormat::Xlsx, &Options::new().xlsm(true)).unwrap();
    assert_eq!(file_bytes, converted.output);
    let output = open(&converted.output);
    let workbook = output
        .get_part(&PackURI::new("/xl/workbook.xml").unwrap())
        .unwrap();
    assert_eq!(
        workbook.content_type(),
        litchi_opc::constants::content_type::SML_SHEET_MACRO_MAIN
    );
    assert!(
        workbook
            .rels()
            .iter()
            .any(|rel| rel.reltype() == litchi_opc::constants::relationship_type::VBA_PROJECT)
    );
    let mut source = litchi_cfb::OleFile::open(Cursor::new(&input), Default::default()).unwrap();
    let mut project = litchi_cfb::OleFile::open(
        Cursor::new(part(&output, "/xl/vbaProject.bin")),
        Default::default(),
    )
    .unwrap();
    let paths = project.list_streams();
    assert!(paths.iter().any(|p| p == &["VBA", "dir"]));
    for path in paths {
        let relative: Vec<_> = path.iter().map(String::as_str).collect();
        let mut original = vec!["_VBA_PROJECT_CUR"];
        original.extend_from_slice(&relative);
        assert_eq!(
            project.open_stream(&relative).unwrap(),
            source.open_stream(&original).unwrap()
        );
    }
}

#[test]
fn visual_formats_keep_ranges_thresholds_and_colors() {
    let input = std::fs::read(fixture(
        "microsoft-office/excel/excel-conditional-drawings.xls",
    ))
    .unwrap();
    let converted = convert(&input, FileFormat::Xlsx, &Options::new()).unwrap();
    let output = open(&converted.output);
    let sheet = xml(&output, "/xl/worksheets/sheet1.xml");
    for kind in ["dataBar", "iconSet", "colorScale"] {
        assert!(sheet.contains(&format!("type=\"{kind}\"")), "{kind}");
    }
    assert!(sheet.contains("<x14:conditionalFormattings"));
    let formats =
        litchi_xlsx::conditional_formatting::parse_conditional_formattings(sheet.as_bytes(), 4096)
            .unwrap();
    assert!(!formats.is_empty());
}
