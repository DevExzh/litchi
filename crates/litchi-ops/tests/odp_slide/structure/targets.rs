//! Internal navigation targets.
use super::{BatchItem, FLAT, exercise, presentations, xml};
use litchi_ops::Props;
const SHAPE: &str = "/slide[1]/shape[1]";

#[test]
fn a_drawing_name_cannot_steal_a_slide_link() {
    let source = FLAT
        .replace(
            "<d:frame p:class=\"title\"",
            r#"<d:frame d:name="Two" p:class="title""#,
        )
        .replace("Body", r##"<text:a xlink:href="#Two">jump</text:a>"##);
    for file in presentations(&source) {
        for command in ["remove", "set"] {
            let mut item = BatchItem::new(command);
            item.path = Some(SHAPE.into());
            if command == "set" {
                item.props = Some(Props::from_wire([("name", "Renamed")]));
            }
            let after = exercise(&file, &[item]);
            assert!(xml(&after).contains("xlink:href=\"#Two\""));
        }
    }
}

#[test]
fn last_slide_removal_reports_the_lost_custom_show() {
    let source=FLAT.replace("</office:presentation>",r#"<p:settings p:show="Solo"><p:show p:name="Solo" p:pages="Two"/></p:settings></office:presentation>"#);
    for file in presentations(&source) {
        let mut item = BatchItem::new("remove");
        item.path = Some("/slide[2]".into());
        let after = file.apply(&item).unwrap();
        assert!(
            after
                .value()
                .warnings
                .iter()
                .any(|w| w.message().contains("empty custom show"))
        );
        assert!(!xml(after.file()).contains("Solo"));
    }
}

#[test]
fn mixed_target_errors_describe_supported_kinds() {
    for file in presentations(FLAT) {
        let err = file.swap(SHAPE, "/slide[1]").unwrap_err();
        assert!(err.message().contains("paragraph") && err.message().contains("cell"));
    }
}

#[test]
fn links_follow_a_renamed_slide_behind_a_byte_order_mark() {
    use std::io::{Cursor, Read, Write};
    let source = FLAT.replace("Body", r##"é<text:a xlink:href="#Two">jump</text:a>"##);
    let [package, _] = presentations(&source);
    let mut archive = zip::ZipArchive::new(Cursor::new(package.to_bytes().unwrap())).unwrap();
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options =
        zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    for index in 0..archive.len() {
        let mut part = archive.by_index(index).unwrap();
        let mut bytes = Vec::new();
        part.read_to_end(&mut bytes).unwrap();
        let name = part.name().unwrap().into_owned();
        if name == "content.xml" {
            bytes.splice(0..0, *b"\xef\xbb\xbf");
        }
        writer.start_file(name, options).unwrap();
        writer.write_all(&bytes).unwrap();
    }
    let file = litchi_ops::open_bytes(writer.finish().unwrap().into_inner()).unwrap();
    let mut rename = BatchItem::new("set");
    rename.path = Some("/slide[2]".into());
    rename.props = Some(Props::from_wire([("name", "New")]));
    let raw = xml(&exercise(&file, &[rename]));
    assert!(raw.contains("xlink:href=\"#New\"") && !raw.contains("\"Two\""));
}
