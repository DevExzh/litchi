use super::{Key, doc_xml, open, props, put, reopened, values};
use crate::{BatchMode, Code, File, NewNode};
use litchi_core::FileFormat;

const PATH: &str = "/watermark";
const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAYAAAB/qH1jAAAAEklEQVR4nGP4z8DwHxkzoAsAAA8hD/EEN8afAAAAAElFTkSuQmCC";

fn replay(file: &File) -> File {
    let dump = file.dump().unwrap();
    let blank = crate::create(FileFormat::Docx).unwrap();
    let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    let restored = replay.patch().inverse().apply(replay.file()).unwrap();
    assert_eq!(restored.to_bytes().unwrap(), blank.to_bytes().unwrap());
    reopened(replay.file())
}

#[test]
fn watermark_headers_inherit_without_changing_page_settings() {
    for eager in [false, true] {
        let source = open(
            "<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>Body</w:t></w:r></w:p><w:p/><w:sectPr/>",
            eager,
        );
        let added = source
            .add(
                "/body",
                NewNode::wire("watermark")
                    .prop(Key::wire("text"), "DRAFT & <1>")
                    .prop(Key::wire("color"), "#11223344")
                    .prop(Key::wire("opacity"), ".25")
                    .prop(Key::wire("font"), "Calibri")
                    .prop(Key::wire("rotation"), -45)
                    .prop(Key::wire("size"), "72pt")
                    .prop(Key::wire("width"), "2in")
                    .prop(Key::wire("height"), "45pt"),
            )
            .unwrap();
        assert_eq!(added.path.to_string(), PATH);
        let file = reopened(&added.into_file());
        assert_eq!(file.text().unwrap(), source.text().unwrap());
        let xml = doc_xml(&file);
        assert_eq!(xml.matches("headerReference").count(), 3);
        assert!(xml.contains("<w:p/><w:sectPr/>"));
        assert!(!xml.contains("titlePg"));
        let props = values(&file, PATH);
        assert_eq!(props["color"], "#112233");
        assert_eq!(props["rotation"], "315");
        assert_eq!(props["width"], "2in");
        assert_eq!(props["text"], "DRAFT & <1>");
        let same = file
            .set(
                PATH,
                props
                    .iter()
                    .map(|(k, v)| (Key::wire(k.as_str()), v.as_str()))
                    .collect::<Vec<_>>(),
            )
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
        assert_eq!(values(&replay(&file), PATH), props);
        let changed = put(&file, PATH, "rotation", "87");
        assert_eq!(values(&reopened(&changed), PATH)["rotation"], "87");
        assert!(reopened(&changed.remove(PATH).unwrap()).get(PATH).is_err());
    }
}

#[test]
fn picture_watermark_replays_once_and_releases_the_media() {
    let source = open("<w:p/>", false);
    let file = source
        .add(
            "/",
            NewNode::wire("watermark")
                .prop(Key::wire("src"), PNG)
                .prop(Key::wire("width"), "60pt"),
        )
        .unwrap()
        .into_file();
    let file = replay(&file);
    let list = |f: &File| {
        let zip = zip::ZipArchive::new(std::io::Cursor::new(f.to_bytes().unwrap())).unwrap();
        zip.file_names()
            .filter(|s| s.as_ref().is_ok_and(|n| n.starts_with("word/media/")))
            .count()
    };
    assert_eq!(list(&file), 1);
    assert_eq!(values(&file, PATH)["width"], "60pt");
    let same = put(&file, PATH, "path", PNG);
    assert_eq!(file.to_bytes().unwrap(), same.to_bytes().unwrap());
    assert_eq!(list(&file.remove(PATH).unwrap()), 0);
    let error = file
        .set(
            PATH,
            props! {Key::wire("FoNT")=>"Calibri", Key::wire("width")=>"25pt"},
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("FoNT"));
}

#[test]
fn word_watermark_changes_only_the_requested_attributes() {
    let before=crate::open_bytes(include_bytes!("../../../../../../test-data/libreoffice-core/sw/qa/extras/ooxmlexport/data/textWatermark.docx").to_vec()).unwrap();
    let after = put(&before, PATH, "text", "Review");
    let header = |file: &File, n: usize| {
        use std::io::Read as _;
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(file.to_bytes().unwrap())).unwrap();
        let mut text = String::new();
        zip.by_name(&format!("word/header{n}.xml"))
            .unwrap()
            .read_to_string(&mut text)
            .unwrap();
        text
    };
    for n in 1..=3 {
        assert_eq!(
            header(&after, n),
            header(&before, n).replace("Airplane", "Review")
        );
    }
    for bad in ["-1", "1.1", "nan"] {
        assert_eq!(
            before
                .set(PATH, props! {Key::wire("Opacity")=>bad})
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
    }
}
