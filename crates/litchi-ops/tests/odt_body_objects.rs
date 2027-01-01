//! Packaged Writer objects keep their payload and their frame identities separate.
#![cfg(feature = "odt")]

use litchi_odf_common::core::OwnedPackage;
use litchi_ops::{
    BatchItem, BatchMode, File, Overwrite,
    batch::{Options, Unsupported},
    open_bytes,
};
use soapberry_zip::office::{StreamingArchiveLimits, StreamingArchiveWriter};

const CHARTS: &[u8] = include_bytes!(
    "../../../test-data/libreoffice-core/sw/qa/uibase/shells/data/ole-save-preview-update.odt"
);

fn property(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap()
        .to_string()
}

fn remove(file: &File, path: &str) -> File {
    let bytes = file.to_bytes().unwrap();
    let direct = file.remove(path).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let mut item = BatchItem::new("remove");
        item.path = Some(path.to_owned().into());
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let batch = file.batch_with([&item], &options).unwrap();
        assert_eq!(batch.file().to_bytes().unwrap(), direct.to_bytes().unwrap());
        assert_eq!(
            batch
                .patch()
                .inverse()
                .apply(batch.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
    open_bytes(direct.to_bytes().unwrap()).unwrap()
}

#[test]
fn writer_charts_are_independently_addressable() {
    let doc = open_bytes(CHARTS).unwrap();
    assert_eq!(doc.query("chart").unwrap().count(), 2);
    assert_eq!(doc.query("ole").unwrap().count(), 0);
    let path = "/body/chart[1]";
    assert_eq!(property(&doc, path, "name"), "Object1");
    assert_eq!(property(&doc, path, "seriesCount"), "3");
    assert_eq!(property(&doc, path, "chartType"), "column");
    assert_eq!(property(&doc, path, "legend"), "right");
    let dir = tempfile::tempdir().unwrap();
    let out = dir.path().join("copy.odc");
    doc.extract(path, &out, Overwrite::Refuse).unwrap();
    let original = OwnedPackage::from_bytes(CHARTS.to_vec()).unwrap();
    let saved = OwnedPackage::from_bytes(std::fs::read(out).unwrap()).unwrap();
    let after = remove(&doc, path);
    assert_eq!(property(&after, path, "name"), "Object2");
    let result = OwnedPackage::from_bytes(after.to_bytes().unwrap()).unwrap();
    for part in ["content.xml", "meta.xml", "styles.xml"] {
        let first = format!("Object 1/{part}");
        let second = format!("Object 2/{part}");
        assert_eq!(
            original.get_file(&first).unwrap(),
            saved.get_file(part).unwrap()
        );
        assert!(!result.has_file(&first).unwrap());
        assert_eq!(
            original.get_file(&second).unwrap(),
            result.get_file(&second).unwrap()
        );
    }
    assert!(
        !result
            .package()
            .unwrap()
            .manifest()
            .entries
            .contains_key("Object 1/")
    );
    assert_eq!(doc.text().unwrap(), after.text().unwrap());
}

/// The chart document with other content in its two charts.
fn charts(edit: impl Fn(&str, Vec<u8>) -> Vec<u8>) -> File {
    let source = OwnedPackage::from_bytes(CHARTS.to_vec()).unwrap();
    let mut archive = StreamingArchiveWriter::new(StreamingArchiveLimits::default());
    for path in source.package().unwrap().files().unwrap() {
        let bytes = edit(&path, source.get_file(&path).unwrap());
        archive.write_stored(&path, &bytes).unwrap();
    }
    open_bytes(archive.finish_to_bytes().unwrap()).unwrap()
}

#[test]
fn a_paragraph_edit_preserves_the_embedded_documents() {
    use litchi_ops::{NewNode, Props};

    let doc = charts(|path, bytes| match path {
        "META-INF/manifest.xml" => String::from_utf8(bytes)
            .unwrap()
            .replace(
                r#"manifest:full-path="Object 1/""#,
                r#"manifest:full-path="Object 1/" manifest:version="1.3""#,
            )
            .into_bytes(),
        _ => bytes,
    });
    let before = doc.to_bytes().unwrap();
    let original = OwnedPackage::from_bytes(before.clone()).unwrap();
    let props = Props::from_wire([("text", "After the objects")]);
    let saved = doc
        .add(
            "/body",
            NewNode::wire("paragraph")
                .with_props(props.clone())
                .unwrap(),
        )
        .unwrap()
        .file;
    assert!(saved.text().unwrap().contains("After the objects"));
    let after = OwnedPackage::from_bytes(saved.to_bytes().unwrap()).unwrap();
    for part in original
        .files()
        .unwrap()
        .into_iter()
        .filter(|p| p.starts_with("Object"))
    {
        assert_eq!(
            after.get_file(&part).unwrap(),
            original.get_file(&part).unwrap(),
            "{part}"
        );
    }
    let manifest = String::from_utf8(after.get_file("META-INF/manifest.xml").unwrap()).unwrap();
    assert!(manifest.contains(r#"manifest:full-path="Object 1/" manifest:version="1.3""#));

    let mut item = BatchItem::new("add");
    item.parent = Some("/body".into());
    item.kind = Some("paragraph".into());
    item.props = Some(props);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let batch = doc.batch_with([&item], &options).unwrap();
        assert_eq!(batch.file().to_bytes().unwrap(), after.as_bytes());
        let undone = batch.patch().inverse().apply(batch.file()).unwrap();
        assert_eq!(undone.to_bytes().unwrap(), before);
    }
}

#[test]
fn bars_follow_the_plot_style_only() {
    let doc = charts(|path, bytes| match path {
        "Object 1/content.xml" | "Object 2/content.xml" => {
            let swap = if path.starts_with("Object 1/") {
                r#" xmlns:c="urn:oasis:names:tc:opendocument:xmlns:chart:1.0" c:vertical="true""#
            } else {
                ""
            };
            let plot = r#"<style:style style:name="ch3" style:family="chart""#;
            let extra: String = (0..260).map(|n| format!(r#" v:a{n}="0""#)).collect();
            let parent = format!(
                r#"<style:style xmlns:v="urn:vendor" style:name="parent" style:family="chart"{extra}><style:chart-properties chart:vertical="true"/></style:style>"#
            );
            String::from_utf8(bytes).unwrap()
                .replace(&format!("{plot}><style:chart-properties "), &format!(r#"{parent}{plot} style:parent-style-name="parent"><style:chart-properties{swap} "#))
                .into_bytes()
        },
        _ => bytes,
    });
    assert_eq!(property(&doc, "/body/chart[1]", "chartType"), "bar");
    assert_eq!(property(&doc, "/body/chart[2]", "chartType"), "column");
    assert_eq!(doc.query("chart[chartType=column]").unwrap().count(), 1);
}

#[test]
fn a_damaged_chart_does_not_stop_the_listing() {
    let doc = charts(|path, bytes| match path {
        "Object 1/content.xml" => b"<broken".to_vec(),
        _ => bytes,
    });
    assert!(doc.query("*").unwrap().all(|node| node.is_ok()));
    assert_eq!(property(&doc, "/body/chart[1]", "name"), "Object1");
    assert_eq!(property(&doc, "/body/chart[2]", "seriesCount"), "3");
}

/// `LibreOffice` refuses a package whose manifest names another version than
/// its content.
#[test]
fn a_saved_chart_states_the_version_of_its_content() {
    let dir = tempfile::tempdir().unwrap();
    for version in ["1.2", "1.3", "1.4"] {
        let stated = format!("office:version=\"{version}\"");
        let doc = charts(|path, bytes| match path {
            "Object 1/content.xml" => String::from_utf8(bytes)
                .unwrap()
                .replace("office:version=\"1.3\"", &stated)
                .into_bytes(),
            _ => bytes,
        });
        let out = dir.path().join(version);
        doc.extract("/body/chart[1]", &out, Overwrite::Refuse)
            .unwrap();
        let saved = OwnedPackage::from_bytes(std::fs::read(out).unwrap()).unwrap();
        let text = |part| String::from_utf8(saved.get_file(part).unwrap()).unwrap();
        assert!(text("content.xml").contains(&stated));
        let manifest = text("META-INF/manifest.xml");
        assert!(manifest.contains(&format!("manifest:version=\"{version}\"")));
    }
}

fn ole(extra: &str) -> File {
    example(extra, "ObjectReplacements/Obj100", "")
}

fn example(extra: &str, preview: &str, media: &str) -> File {
    let frame = format!(
        r#"<draw:frame draw:name="Sheet" svg:width="4cm" svg:height="3cm" text:anchor-type="as-char"><draw:object-ole xlink:href="./Obj100"/><draw:image xlink:href="./{preview}"/></draw:frame>"#
    );
    let content = format!(
        r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"><office:body><office:text><text:p>a{frame}b{extra}c</text:p></office:text></office:body></office:document-content>"#
    );
    let mime = "application/vnd.oasis.opendocument.text";
    let manifest = format!(
        r#"<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="/" manifest:media-type="{mime}"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="Obj100" manifest:media-type="application/vnd.sun.star.oleobject"/><manifest:file-entry manifest:full-path="{preview}" manifest:media-type="{media}"/></manifest:manifest>"#
    );
    let mut archive = StreamingArchiveWriter::new(StreamingArchiveLimits::default());
    let settings = br#"<office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" office:version="1.4"/>"#;
    for (name, bytes) in [
        ("mimetype", mime.as_bytes()),
        (
            "content.xml",
            content.replace("DUPLICATE", &frame).as_bytes(),
        ),
        ("META-INF/manifest.xml", manifest.as_bytes()),
        ("settings.xml", settings.as_slice()),
        ("Obj100", b"payload"),
        (
            preview,
            if media == "image/png" {
                include_bytes!("../../../test-data/equations/x-squared.png").as_slice()
            } else {
                b"preview"
            },
        ),
        ("opaque", b"other"),
    ] {
        archive.write_stored(name, bytes).unwrap();
    }
    open_bytes(archive.finish_to_bytes().unwrap()).unwrap()
}

#[test]
fn remove_only_the_last_reference_to_each_resource() {
    let doc = ole("DUPLICATE");
    let path = "/body/ole[1]";
    assert_eq!(property(&doc, path, "fileSize"), "7");
    assert_eq!(
        property(&doc, path, "contentType"),
        "application/vnd.sun.star.oleobject"
    );
    let one = remove(&doc, path);
    let dir = tempfile::tempdir().unwrap();
    let out = dir.path().join("copy.bin");
    one.extract(path, &out, Overwrite::Refuse).unwrap();
    assert_eq!(std::fs::read(out).unwrap(), b"payload");
    let last = remove(&one, path);
    let present = OwnedPackage::from_bytes(one.to_bytes().unwrap()).unwrap();
    let gone = OwnedPackage::from_bytes(last.to_bytes().unwrap()).unwrap();
    for part in ["Obj100", "ObjectReplacements/Obj100"] {
        assert!(present.has_file(part).unwrap());
        assert!(!gone.has_file(part).unwrap());
        assert!(
            !gone
                .package()
                .unwrap()
                .manifest()
                .entries
                .contains_key(part)
        );
    }
    assert_eq!(gone.get_file("opaque").unwrap(), b"other");
    assert_eq!(last.text().unwrap().trim(), "abc");
}

#[test]
fn math_frames_stay_equations() {
    let doc = open_bytes(
        include_bytes!("../../../test-data/unified-ops/acceptance-fixtures/parts.odt").as_slice(),
    )
    .unwrap();
    for (kind, n) in [("ole", 0), ("chart", 0), ("equation", 2)] {
        assert_eq!(doc.query(kind).unwrap().count(), n);
    }
}

#[test]
fn preview_can_outlive_the_object() {
    let doc =
        ole(r#"<draw:frame><draw:image xlink:href="./ObjectReplacements/Obj100"/></draw:frame>"#);
    let file = remove(&doc, "/body/ole[1]");
    let archive = OwnedPackage::from_bytes(file.to_bytes().unwrap()).unwrap();
    assert_eq!(
        archive.get_file("ObjectReplacements/Obj100").unwrap(),
        b"preview"
    );
    assert!(!archive.has_file("Obj100").unwrap());
}

#[test]
fn pictures_preview_is_pruned_and_ambiguous_frame_is_kept() {
    let path = "/body/ole[1]";
    let picture = "Pictures/preview.png";
    let file = example("", picture, "image/png");
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("embedded ODT object"))
    );
    assert!(
        dump.items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("picture"))
    );
    let removed = remove(&file, path);
    let archive = OwnedPackage::from_bytes(removed.to_bytes().unwrap()).unwrap();
    assert!(!archive.has_file(picture).unwrap());
    let mixed = ole(
        r#"<draw:frame><draw:object-ole xlink:href="./Obj100"/><draw:text-box><text:p>keep</text:p></draw:text-box></draw:frame>"#,
    );
    assert!(mixed.remove("/body/ole[2]").is_err());
    assert_eq!(mixed.query("ole").unwrap().count(), 2);
}

#[test]
fn object_directory_preserves_nested_members_and_their_declarations() {
    let original = OwnedPackage::from_bytes(ole("").to_bytes().unwrap()).unwrap();
    let mut archive = StreamingArchiveWriter::new(StreamingArchiveLimits::default());
    for name in [
        "mimetype",
        "content.xml",
        "META-INF/manifest.xml",
        "ObjectReplacements/Obj100",
    ] {
        let bytes = original.get_file(name).unwrap();
        if name == "META-INF/manifest.xml" {
            let xml=String::from_utf8(bytes).unwrap().replace(r#"full-path="Obj100" manifest:media-type="application/vnd.sun.star.oleobject"/>"#,r#"full-path="Obj100/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/><manifest:file-entry manifest:full-path="Obj100/content.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="Obj100/Chart/" manifest:media-type="application/vnd.oasis.opendocument.chart"/><manifest:file-entry manifest:full-path="Obj100/Chart/content.xml" manifest:media-type="text/xml"/>"#);
            archive.write_stored(name, xml.as_bytes()).unwrap();
        } else {
            archive.write_stored(name, &bytes).unwrap();
        }
    }
    archive.write_stored("Obj100/content.xml",br#"<sheet xmlns:xlink="http://www.w3.org/1999/xlink" xlink:href="./ObjectReplacements/Obj100"/>"#).unwrap();
    archive
        .write_stored("Obj100/Chart/content.xml", b"<chart/>")
        .unwrap();
    let file = open_bytes(archive.finish_to_bytes().unwrap()).unwrap();
    let dir = tempfile::tempdir().unwrap();
    let report = file.extract("ole", dir.path(), Overwrite::Refuse).unwrap();
    let saved = OwnedPackage::from_bytes(std::fs::read(&report.saved[0].path).unwrap()).unwrap();
    assert_eq!(saved.get_file("Chart/content.xml").unwrap(), b"<chart/>");
    assert!(
        saved
            .package()
            .unwrap()
            .manifest()
            .entries
            .contains_key("Chart/")
    );
    let remaining = remove(&file, "/body/ole[1]");
    assert!(
        !OwnedPackage::from_bytes(remaining.to_bytes().unwrap())
            .unwrap()
            .has_file("Obj100/Chart/content.xml")
            .unwrap()
    );
}

#[test]
fn reviewing_changes_and_editing_objects_preserves_both_publications() {
    use litchi_ops::Props;
    let doc = charts(|name, bytes| {
        if name != "content.xml" {
            return bytes;
        }
        let mut xml = String::from_utf8(bytes).unwrap();
        let start = xml.find("<office:text ").unwrap();
        let at = start + xml[start..].find('>').unwrap() + 1;
        xml.insert_str(at,r#"<text:tracked-changes><text:changed-region text:id="edit"><text:insertion><office:change-info/></text:insertion></text:changed-region></text:tracked-changes><text:p><text:change-start text:change-id="edit"/>new<text:change-end text:change-id="edit"/></text:p>"#);
        xml.into_bytes()
    });
    assert_eq!(property(&doc, "/body/chart[1]", "name"), "Object1");
    assert_eq!(property(&doc, "/revision[1]", "id"), "edit");
    let mut review = BatchItem::new("set");
    review.path = Some("/revision".into());
    review.props = Some(Props::from_wire([("action", "accept")]));
    let mut remove = BatchItem::new("remove");
    remove.path = Some("/body/chart[1]".into());
    let mut picture = BatchItem::new("add");
    picture.kind = Some("picture".into());
    picture.parent = Some("/body/p[1]".into());
    picture.props = Some(Props::from_wire([(
        "src",
        "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAYAAAB/qH1jAAAAEklEQVR4nGP4z8DwHxkzoAsAAA8hD/EEN8afAAAAAElFTkSuQmCC",
    )]));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        for items in [[&review, &remove, &picture], [&picture, &remove, &review]] {
            let batch = doc.batch(items, mode).unwrap();
            let result = open_bytes(batch.file().to_bytes().unwrap()).unwrap();
            assert_eq!(result.query("revision").unwrap().count(), 0);
            assert_eq!(result.query("chart").unwrap().count(), 1);
            assert_eq!(property(&result, "/body/chart[1]", "name"), "Object2");
            assert!(result.get("/body/p[1]/frame[1]/picture[1]").is_ok());
            assert_eq!(
                batch
                    .patch()
                    .inverse()
                    .apply(batch.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                doc.to_bytes().unwrap()
            );
        }
    }
}
