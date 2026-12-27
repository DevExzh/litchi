use super::{File, Must, NewNode, PNG, part, prop, workbook};
use litchi_ops::{BatchMode, Key};

fn replay(source: &File) -> File {
    let dump = source.dump().must();
    litchi_ops::create(litchi_core::FileFormat::Ods)
        .must()
        .batch(dump.items(), BatchMode::Atomic)
        .must()
        .into_file()
}

#[test]
fn picture_dump_shares_one_payload_across_sheets() {
    let mut file = workbook()
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Other"))
        .must()
        .file;
    for (sheet, name) in [
        ("/Sheet1", "Page"),
        ("/Sheet1", "Cell"),
        ("/Other", "Again"),
    ] {
        let mut node = NewNode::wire("picture")
            .prop(Key::wire("src"), PNG)
            .prop(Key::wire("name"), name)
            .prop(Key::wire("alt"), "Alt")
            .prop(Key::wire("title"), "Title")
            .prop(Key::wire("contrast"), 15)
            .prop(Key::wire("cropLeft"), if name == "Cell" { 40 } else { 20 });
        if name == "Page" {
            node = node.prop(Key::wire("x"), "359999emu");
        } else {
            node = node.prop(Key::wire("rotation"), 45);
        }
        if name == "Cell" {
            node = node.prop(Key::wire("anchor"), "C2:F7");
        }
        file = file.add(sheet, node).must().file;
    }
    let dump = file.dump().must();
    assert_eq!(
        prop(&file, "/Sheet1/picture[1]", "x").as_deref(),
        Some("359999emu")
    );
    for (path, expected) in [("/Sheet1/picture[1]", "20"), ("/Sheet1/picture[2]", "40")] {
        assert_eq!(prop(&file, path, "cropLeft").as_deref(), Some(expected));
    }
    let json = serde_json::to_string(dump.items()).unwrap();
    assert_eq!(json.matches("base64,").count(), 1, "{json}");
    assert_eq!(json.matches("cid:").count(), 2, "{json}");
    assert!(
        !dump
            .warnings()
            .iter()
            .any(|w| w.to_string().contains("drawings"))
    );
    let other = replay(&file);
    assert_eq!(
        part(&other, "META-INF/manifest.xml")
            .matches("image/png")
            .count(),
        1
    );
    for path in [
        "/Sheet1/picture[1]",
        "/Sheet1/picture[2]",
        "/Other/picture[1]",
    ] {
        for key in [
            "name",
            "alt",
            "title",
            "x",
            "y",
            "width",
            "height",
            "anchorMode",
            "contrast",
            "rotation",
            "crop",
        ] {
            assert_eq!(
                prop(&file, path, key),
                prop(&other, path, key),
                "{path} {key}"
            );
        }
    }
    assert_eq!(dump.items(), other.dump().must().items());
}

#[test]
fn missing_picture_data_is_omitted_without_hiding_the_next_image() {
    let file=super::structure::input("","",r#"<table:shapes><draw:frame xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" draw:name="Broken"><draw:image/></draw:frame></table:shapes>"#,"","")
    .add("/S",NewNode::wire("picture").prop(Key::wire("src"),PNG).prop(Key::wire("name"),"Good")).must().file;
    assert_eq!(
        file.dump()
            .must()
            .warnings()
            .iter()
            .filter(|w| w.to_string().contains("pictures"))
            .count(),
        1
    );
    assert_eq!(
        prop(&replay(&file), "/S/picture[1]", "name").as_deref(),
        Some("Good")
    );
}

#[test]
fn excel_media_directory_is_shared_and_cleaned_up() {
    let xml = r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" office:version="1.3"><office:body><office:spreadsheet><table:table table:name="S"><table:shapes><draw:frame draw:name="Original"><draw:image xlink:href="media/image1.png"/></draw:frame></table:shapes></table:table></office:spreadsheet></office:body></office:document-content>"#;
    let mut writer = litchi_odf_common::core::PackageWriter::new(Default::default());
    writer
        .set_mimetype("application/vnd.oasis.opendocument.spreadsheet")
        .unwrap();
    writer.add_file("content.xml", xml.as_bytes()).unwrap();
    use base64::Engine;
    let image = base64::engine::general_purpose::STANDARD
        .decode(PNG.split_once(',').unwrap().1)
        .unwrap();
    writer
        .add_file_with_media_type("media/image1.png", &image, "image/png")
        .unwrap();
    // Excel writes a newline after the XML declaration in its manifest.
    use std::io::{Cursor, Read as _, Write as _};
    let mut source = zip::ZipArchive::new(Cursor::new(writer.finish_to_bytes().unwrap())).unwrap();
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..source.len() {
        let mut part = source.by_index(i).unwrap();
        if part.name().unwrap() != "META-INF/manifest.xml" {
            zip.raw_copy_file(part).unwrap();
            continue;
        }
        let mut xml = String::new();
        part.read_to_string(&mut xml).unwrap();
        let root = xml.split_once("?>").map_or(xml.as_str(), |(_, root)| root);
        zip.start_file(
            "META-INF/manifest.xml",
            zip::write::SimpleFileOptions::default(),
        )
        .unwrap();
        write!(zip, "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\r\n{root}").unwrap();
    }
    let file = litchi_ops::open_bytes(zip.finish().unwrap().into_inner()).must();
    assert!(
        !part(
            &file.remove("/S/picture[1]").must(),
            "META-INF/manifest.xml"
        )
        .contains("media/image1.png")
    );
    let added = file
        .add("/S", NewNode::wire("picture").prop(Key::wire("src"), PNG))
        .must()
        .file;
    assert_eq!(
        prop(&added, "/S/picture[2]", "src").as_deref(),
        Some("media/image1.png")
    );
    let kept = added.remove("/S/picture[1]").must();
    assert!(part(&kept, "META-INF/manifest.xml").contains("media/image1.png"));
    let removed = kept.remove("/S/picture[1]").must();
    assert!(!part(&removed, "META-INF/manifest.xml").contains("media/image1.png"));
}

#[test]
fn chart_previews_do_not_trigger_picture_replay() {
    let file = litchi_ops::open(format!(
        "{}/../../test-data/odf/charts/shared-axis.ods",
        env!("CARGO_MANIFEST_DIR")
    ))
    .must();
    let dump = file.dump().must();
    assert!(
        !dump
            .warnings()
            .iter()
            .any(|e| e.to_string().contains("ODS pictures"))
    );
    assert!(
        !dump
            .items()
            .iter()
            .any(|item| item.kind.as_deref() == Some("picture"))
    );
}

#[test]
fn an_overfull_grid_and_its_pictures_share_the_replay_limit() {
    let row = r#"<table:table-row><table:table-cell office:value-type="string"><text:p xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">hello</text:p></table:table-cell></table:table-row>"#;
    let limit = litchi_ops::transaction::SemanticLimits::default().max_operations();
    let source = super::structure::input("", "", &row.repeat(limit + 1), "", "");
    let book = source
        .add("/S", NewNode::wire("picture").prop(Key::wire("src"), PNG))
        .must()
        .file;
    let dump = book.dump().must();
    assert_eq!(dump.items().len(), limit);
    assert!(
        dump.warnings().iter().any(
            |e| e.to_string().contains("replay limit") && e.to_string().contains("/sheet[1]/A")
        )
    );
    assert!(
        dump.items()
            .iter()
            .all(|item| item.kind.as_deref() != Some("picture"))
    );
    let blank = litchi_ops::create(litchi_core::FileFormat::Ods).must();
    let replay = blank
        .batch(dump.items(), BatchMode::Atomic)
        .must()
        .into_file();
    assert_eq!(prop(&replay, "/S/A1", "value").as_deref(), Some("hello"));
}

#[test]
fn expensive_styled_cells_keep_their_values_at_the_picture_history_limit() {
    let styles = r#"<style:style xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" style:name="Fancy" style:family="table-cell"><style:text-properties fo:font-family="Arial"/></style:style>"#;
    let row = r#"<table:table-row><table:table-cell table:style-name="Fancy" office:value-type="string"><text:p xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">hello</text:p></table:table-cell></table:table-row>"#;
    for (count, style) in [(2, true), (2000, false)] {
        let book = super::structure::input(styles, "", &row.repeat(count), "", "")
            .add("/S", NewNode::wire("picture").prop(Key::wire("src"), PNG))
            .must()
            .file;
        let dump = book.dump().must();
        let first = dump
            .items()
            .iter()
            .find(|i| i.path.as_deref() == Some("/sheet[1]/A1"))
            .unwrap();
        assert_eq!(
            first
                .props
                .as_ref()
                .unwrap()
                .get(Key::wire("font.name"))
                .is_some(),
            style
        );
        assert_eq!(
            dump.warnings()
                .iter()
                .any(|e| e.to_string().contains("cell formatting")
                    && e.to_string().contains("replay limit")),
            !style
        );
        let blank = litchi_ops::create(litchi_core::FileFormat::Ods).must();
        let replay = blank
            .batch(dump.items(), BatchMode::Atomic)
            .must()
            .into_file();
        assert_eq!(
            prop(&replay, &format!("/S/A{count}"), "value").as_deref(),
            Some("hello")
        );
    }
}
