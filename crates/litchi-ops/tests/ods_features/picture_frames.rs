use super::{File, Must, NewNode, PNG, props, workbook};
use litchi_ops::Key;

fn picture() -> NewNode<'static> {
    NewNode::wire("picture").prop(Key::wire("src"), PNG)
}

fn anchored() -> File {
    workbook()
        .add("/Sheet1", picture().prop(Key::wire("anchor"), "C3:E6"))
        .must()
        .file
}

fn modify(file: &File, update: impl FnOnce(&str) -> String) -> File {
    use std::io::{Cursor, Read as _, Write as _};
    let mut zip = zip::ZipArchive::new(Cursor::new(file.to_bytes().must())).unwrap();
    let mut dest = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let mut update = Some(update);
    for i in 0..zip.len() {
        let mut entry = zip.by_index(i).unwrap();
        if entry.name().unwrap() != "content.xml" {
            dest.raw_copy_file(entry).unwrap();
            continue;
        }
        let mut raw = String::new();
        entry.read_to_string(&mut raw).unwrap();
        dest.start_file("content.xml", zip::write::SimpleFileOptions::default())
            .unwrap();
        dest.write_all(update.take().unwrap()(&raw).as_bytes())
            .unwrap();
    }
    litchi_ops::open_bytes(dest.finish().unwrap().into_inner()).must()
}

#[test]
fn previews_are_never_pictures() {
    let file = litchi_ops::open(format!(
        "{}/../../test-data/odf/charts/shared-axis.ods",
        env!("CARGO_MANIFEST_DIR")
    ))
    .must();
    assert_eq!(file.query("chart").must().count(), 1);
    assert_eq!(file.query("picture").must().count(), 0);
    let path = "/sheet[1]/picture[1]";
    assert!(file.get(path).is_err());
    assert!(file.remove(path).is_err());
    assert!(file.set(path, props! {Key::wire("src")=>PNG}).is_err());
    for owner in [
        "object",
        "object-ole",
        "control",
        "text-box",
        "plugin",
        "applet",
        "floating-frame",
    ] {
        let other = modify(&anchored(), |x| {
            x.replace("<draw:frame ",r#"<draw:g xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"><draw:frame "#)
            .replace("</draw:frame>",&format!("<draw:{owner}/></draw:frame></draw:g>"))
        });
        assert_eq!(other.query("picture").must().count(), 0, "{owner}");
        assert!(other.remove("/Sheet1/picture[1]").is_err());
        assert!(
            other
                .dump()
                .must()
                .items()
                .iter()
                .all(|i| i.kind.as_deref() != Some("picture"))
        );
    }
}
