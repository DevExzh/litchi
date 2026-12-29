//! Number formats on the column and its cells.
use super::{FileFormat, Key, create, prop, props};

#[test]
fn declared_general_is_also_an_unformatted_column() {
    let file = create(FileFormat::Xlsx)
        .unwrap()
        .set(
            "/Sheet1/col[B]",
            props! {Key::wire("width")=>12,Key::wire("numberformat")=>"0.00000"},
        )
        .unwrap();
    let mut pkg =
        litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let part = pkg
        .get_part_mut(&litchi_opc::PackURI::new("/xl/styles.xml").unwrap())
        .unwrap();
    let xml = std::str::from_utf8(part.blob())
        .unwrap()
        .replace("0.00000", "General");
    assert!(xml.contains("General"));
    part.set_blob(xml.into_bytes());
    let file = litchi_ops::open_bytes(litchi_opc::PackageWriter::to_bytes(&pkg).unwrap()).unwrap();
    assert_eq!(prop(&file, "/Sheet1/col[B]", "numberformat"), None);
}
