//! What new DOCX documents and objects hold so that Word shows them right.
#![cfg(feature = "docx")]
use litchi_core::FileFormat;
use litchi_ops::File;

fn part(file: &File, name: &str) -> String {
    let bytes = file.to_bytes().unwrap();
    let package = litchi_docx::Package::from_bytes(&bytes).unwrap();
    let uri = litchi_opc::packuri::PackURI::new(name).unwrap();
    let part = package.opc_package().get_part(&uri).unwrap();
    String::from_utf8(part.blob().to_vec()).unwrap()
}

#[test]
fn document_defaults_reach_ordinary_text() {
    let blank = litchi_ops::create(FileFormat::Docx).unwrap();
    let styles = part(&blank, "/word/styles.xml");
    let normal = styles.split("w:styleId=\"Normal\"").nth(1).unwrap();
    let normal = normal.split("</w:style>").next().unwrap();
    assert!(
        !normal.contains("rFonts") && !normal.contains("w:sz"),
        "{normal}"
    );
    let defaults = styles.split("</w:docDefaults>").next().unwrap();
    assert!(
        defaults.contains(r#"w:ascii="Calibri""#) && defaults.contains(r#"<w:sz w:val="22"/>"#)
    );
}
