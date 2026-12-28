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
fn missing_picture_data_cannot_renumber_the_next_image() {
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
    for (index, name) in [(1, "Broken"), (2, "Good")] {
        assert_eq!(
            file.dump()
                .must()
                .warnings()
                .iter()
                .map(ToString::to_string)
                .filter(|w| w.contains(&format!("{name:?}"))
                    && w.contains(&format!("/sheet[1]/picture[{index}]")))
                .count(),
            1
        );
    }
    assert_eq!(replay(&file).query("picture").must().count(), 0);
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
fn picture_budget_never_changes_existing_grid_commands() {
    let styles = r#"<style:style xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" style:name="Fancy" style:family="table-cell"><style:text-properties fo:font-weight="bold"/></style:style>"#;
    let row = format!(
        r#"<table:table-row><table:table-cell table:style-name="Fancy" office:value-type="string"><text:p xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">{}</text:p></table:table-cell></table:table-row>"#,
        "X".repeat(25000)
    );
    let grid = super::structure::input(styles, "", &row.repeat(75), "", "");
    let original = grid.dump().must();
    let book = grid
        .add(
            "/S",
            NewNode::wire("picture")
                .prop(Key::wire("src"), PNG)
                .prop(Key::wire("cropLeft"), 20),
        )
        .must()
        .file;
    let dump = book.dump().must();
    assert_eq!(dump.items().len(), original.items().len() + 1);
    assert_eq!(&dump.items()[..original.items().len()], original.items());
    let blank = litchi_ops::create(litchi_core::FileFormat::Ods).must();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let after = blank.batch(dump.items(), mode).must().into_file();
        assert_eq!(prop(&after, "/S/A75", "font.bold").as_deref(), Some("true"));
        assert_eq!(
            prop(&after, "/S/picture[1]", "cropLeft").as_deref(),
            Some("20")
        );
    }
}

#[test]
fn pictures_beyond_the_grid_budget_are_counted() {
    let row = r#"<table:table-row><table:table-cell office:value-type="string"><text:p xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">hello</text:p></table:table-cell></table:table-row>"#;
    let styles = r#"<style:style xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" style:name="Bold" style:family="table-cell"><style:text-properties fo:font-weight="bold"/></style:style>"#;
    let styled = row.replace(
        "office:value-type=",
        r#"table:style-name="Bold" office:value-type="#,
    );
    for rows in [row.repeat(9997), styled.repeat(700)] {
        let grid = super::structure::input(styles, "", &rows, "", "");
        let main = grid.dump().must();
        assert!(matches!(main.items().len(), 703 | 10000));
        let mut book = grid;
        for name in ["First", "Second"] {
            book = book
                .add(
                    "/S",
                    NewNode::wire("picture")
                        .prop(Key::wire("src"), PNG)
                        .prop(Key::wire("name"), name),
                )
                .must()
                .file;
        }
        let dump = book.dump().must();
        assert_eq!(dump.items(), main.items());
        assert!(
            dump.warnings()
                .iter()
                .any(|w| w.to_string().contains("2 ODS pictures")
                    && w.to_string().contains("First")
                    && w.to_string().contains("/sheet[1]/picture[1]")),
            "{:?}",
            dump.warnings()
        );
    }
}
