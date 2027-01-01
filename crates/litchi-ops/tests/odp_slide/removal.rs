//! Drawing removal drops only the last owner's package resources.
use super::{FIRST, SECOND, pictures::PNG, structure::exercise};
use litchi_odf_common::core::package::Package;
use litchi_ops::{BatchItem, File, Key, NewNode};

fn remove(file: &File, path: &str) -> File {
    let mut item = BatchItem::new("remove");
    item.path = Some(path.into());
    exercise(file, &[item])
}

fn assert_parts(file: &File, prefix: &str, expected: bool) {
    let bytes = file.to_bytes().unwrap();
    let package = Package::new(&bytes).unwrap();
    assert_eq!(
        package
            .files()
            .unwrap()
            .iter()
            .any(|p| p.starts_with(prefix)),
        expected,
        "archive: {prefix}"
    );
    assert_eq!(
        package.manifest().paths().any(|p| p.starts_with(prefix)),
        expected,
        "manifest: {prefix}"
    );
}

#[test]
fn shared_picture_survives_the_first_removal() {
    let blank = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    let edit = blank
        .edit(|tx| {
            tx.add("/", NewNode::wire("slide"))?;
            for slide in [FIRST, SECOND] {
                tx.add(slide, NewNode::wire("picture").prop(Key::wire("src"), PNG))?;
            }
            Ok(())
        })
        .unwrap();
    let first = remove(edit.file(), FIRST);
    assert_parts(&first, "Pictures/image1.png", true);
    let last = remove(&first, "/slide[1]/picture[1]");
    assert_parts(&last, "Pictures/image1.png", false);
}

#[test]
fn impress_subdocuments_and_replacement_images_go_with_the_frame() {
    for (fixture, kind) in [
        ("odf/corpus/impress-embedded-spreadsheet.odp", "ole"),
        (
            "libreoffice-core/chart2/qa/extras/data/odp/tdf121189.odp",
            "chart",
        ),
        ("libreoffice-core/sd/qa/unit/data/odp/ole_icon.odp", "ole"),
    ] {
        let bytes = std::fs::read(format!(
            "{}/../../test-data/{fixture}",
            env!("CARGO_MANIFEST_DIR")
        ))
        .unwrap();
        let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
        let result = remove(&file, &format!("/slide[1]/{kind}[1]"));
        assert_parts(&result, "Object 1/", false);
        assert_parts(&result, "ObjectReplacements/Object 1", false);
        let out = result.to_bytes().unwrap();
        let before = Package::new(&bytes).unwrap();
        let after = Package::new(&out).unwrap();
        for name in before.files().unwrap() {
            if !matches!(name.as_str(), "content.xml" | "META-INF/manifest.xml")
                && !name.starts_with("Object")
                && !name.ends_with('/')
            {
                assert_eq!(
                    before.get_file(&name).unwrap(),
                    after.get_file(&name).unwrap(),
                    "{name}"
                );
            }
        }
    }
}

#[test]
fn deleting_one_plugin_keeps_the_other_media_and_objects() {
    let deck = litchi_ops::open_bytes(
        include_bytes!("../../../../test-data/unified-ops/acceptance-fixtures/parts.odp").to_vec(),
    )
    .unwrap();
    let result = remove(&deck, "/slide[1]/video[1]");
    assert_parts(&result, "Media/clip.mp4", false);
    assert_parts(&result, "Media/tone.wav", true);
    assert_parts(&result, "Object 2/", true);
}

#[test]
fn shared_object_preview_and_unknown_members_have_independent_owners() {
    use litchi_odf_common::core::{PackageWriter, StreamingArchiveLimits};
    let frame = r#"<d:frame><d:object xlink:href="./Object%201"/><d:image xlink:href="ObjectReplacements/Object 1"/></d:frame>"#;
    let foreign = r#"<v:image xmlns:v="urn:foreign" xlink:href="Pictures/vendor.png"/>"#;
    let content = format!(
        r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:d="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"><office:body><office:presentation><d:page d:name="First">{frame}{foreign}</d:page><d:page d:name="Last"/></office:presentation></office:body></office:document-content>"#
    );
    for (link, object, preview) in [
        ("./Object%201/content.xml#sheet", true, false),
        ("ObjectReplacements/Object%201", false, true),
        ("Object 10/", false, false),
        ("vendor", true, true),
        ("relationship", true, false),
    ] {
        let mut writer = PackageWriter::new(StreamingArchiveLimits::default());
        writer
            .set_mimetype(litchi_odf_common::constants::ODF_PRESENTATION)
            .unwrap();
        writer.add_file("content.xml", content.as_bytes()).unwrap();
        let styles = format!(
            r#"<office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"><office:styles xlink:href="{link}"/></office:document-styles>"#
        );
        writer.add_file("styles.xml", styles.as_bytes()).unwrap();
        if link == "relationship" {
            writer.add_file_with_media_type(
                "word/_rels/document.xml.rels",
                br#"<Relationships><Relationship Target="../Object%201/content.xml"/></Relationships>"#,
                "application/vnd.openxmlformats-package.relationships+xml",
            ).unwrap();
        }
        if link == "vendor" {
            let opaque = br#"<links><ref>Object&#32;1</ref><ref><![CDATA[ObjectReplacements/Object 1]]></ref></links>"#;
            writer
                .add_file_with_media_type("Vendor/links.xml", opaque, "application/xml")
                .unwrap();
        }
        writer
            .add_manifest_directory("Object 1/", litchi_odf_common::constants::ODF_SPREADSHEET)
            .unwrap();
        for (path, data, media) in [
            (
                "Object 1/content.xml",
                r#"<doc href="Pictures/data.png"/>"#,
                "text/xml",
            ),
            ("Object 1/Pictures/data.png", "data", "image/png"),
            ("ObjectReplacements/Object 1", "preview", "image/png"),
            ("Object 10/extra.bin", "unrelated", "application/x-vendor"),
            ("Pictures/vendor.png", "unknown", "image/png"),
        ] {
            writer
                .add_file_with_media_type(path, data.as_bytes(), media)
                .unwrap();
        }
        let deck = litchi_ops::open_bytes(writer.finish_to_bytes().unwrap()).unwrap();
        let result = remove(&deck, FIRST);
        assert_parts(&result, "Object 1/", object);
        assert_parts(&result, "ObjectReplacements/Object 1", preview);
        assert_parts(&result, "Object 10/extra.bin", true);
        assert_parts(&result, "Pictures/vendor.png", true);
    }
}

#[test]
fn a_binary_object_is_selected_by_its_own_link_not_its_preview() {
    let deck = litchi_ops::open_bytes(
        include_bytes!("../../../../test-data/odf/odp/tdf169979.odp").to_vec(),
    )
    .unwrap();
    assert_parts(&deck, "OleobjectM2230000", true);
    let result = remove(&deck, "/slide[2]/ole[1]");
    assert_parts(&result, "OleobjectM2230000", false);
}
