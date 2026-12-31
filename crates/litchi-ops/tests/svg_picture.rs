//! An Office picture may use two image relationships for one visible source.
#![cfg(all(feature = "xlsx", feature = "xlsb", feature = "pptx", feature = "docx"))]

use base64::{Engine as _, engine::general_purpose::STANDARD};
use litchi_core::FileFormat;
use litchi_ops::{BatchItem, BatchMode, File, Key, NewNode, Overwrite, create, open_bytes, props};

const SVG: &[u8] = br#"<svg xmlns="http://www.w3.org/2000/svg" width="32" height="32"><circle cx="16" cy="16" r="12"/></svg>"#;
const PNG: &[u8] = b"\x89PNG\r\n\x1a\nreplacement";
const SHEET: &str = "/sheet[8]/picture[1]";

fn src(data: &[u8]) -> String {
    let kind = if data.starts_with(b"<") {
        "svg+xml"
    } else {
        "png"
    };
    format!("data:image/{kind};base64,{}", STANDARD.encode(data))
}

fn image(file: &File, path: &str) -> Vec<u8> {
    let dir = tempfile::tempdir().unwrap();
    let output = file.extract(path, dir.path(), Overwrite::Refuse).unwrap();
    std::fs::read(&output.saved[0].path).unwrap()
}

fn sample(name: &str) -> File {
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
    open_bytes(std::fs::read(root.join(name)).unwrap()).unwrap()
}

fn set(path: &str, data: &[u8]) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.to_owned().into());
    item.props = Some(litchi_ops::Props::from_wire([("src", src(data))]));
    item
}

#[test]
fn replace_the_visible_source_and_release_unused_media() {
    for (name, path) in [
        ("microsoft-office/excel/excel-chart-families.xlsx", SHEET),
        ("microsoft-office/excel/excel-chart-families.xlsb", SHEET),
        (
            "microsoft-office/word/word-vector-diagram.docx",
            "/body/p[3]/picture[1]",
        ),
        (
            "microsoft-office/powerpoint/powerpoint-modern-media.pptx",
            "/slide[5]/picture[1]",
        ),
        (
            "libreoffice-core/sd/qa/unit/data/pptx/tdf163852.pptx",
            "/slide[1]/picture[1]",
        ),
    ] {
        let file = sample(name);
        let bytes = file.to_bytes().unwrap();
        let old = image(&file, path);
        assert!(old.windows(4).any(|w| w == b"<svg"), "{name}");
        let unchanged = file
            .set(path, props! {Key::wire("src")=>src(&old)})
            .unwrap();
        assert!(unchanged.to_bytes().unwrap() == bytes, "{name}");
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = file
                .batch([set(path, &old), set(path, &old)], mode)
                .unwrap();
            assert!(batch.file().to_bytes().unwrap() == bytes, "{name} {mode:?}");
        }
        for data in [PNG, SVG] {
            let changed = file
                .set(path, props! {Key::wire("src") => src(data)})
                .unwrap();
            let after = changed.to_bytes().unwrap();
            let package = litchi_opc::OpcPackage::from_bytes(&after, Default::default()).unwrap();
            assert!(
                !package
                    .iter_parts()
                    .any(|p| package.get_part(p.partname()).unwrap().blob() == old),
                "{name}"
            );
            let reopened = open_bytes(after.clone()).unwrap();
            assert_eq!(image(&reopened, path), data, "{name}");
            let same = reopened
                .set(path, props! {Key::wire("src") => src(data)})
                .unwrap();
            assert_eq!(same.to_bytes().unwrap(), after, "{name}");
        }
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let changes = [set(path, PNG), set(path, SVG), set(path, PNG)];
            let batch = file.batch(&changes, mode).unwrap();
            assert_eq!(image(batch.file(), path), PNG, "{name}");
            let undo = batch.patch().inverse().apply(batch.file()).unwrap();
            assert_eq!(undo.to_bytes().unwrap(), bytes, "{name}");
        }
    }
}

#[test]
fn replacement_splits_both_shared_relationships() {
    let file = sample("libreoffice-core/sc/qa/unit/data/xlsx/tdf169496_hidden_graphic.xlsx");
    let first = "/sheet[1]/picture[1]";
    let second = "/sheet[1]/picture[2]";
    let old = image(&file, second);
    for data in [PNG, SVG] {
        let replaced = file
            .set(first, props! {Key::wire("src") => src(data)})
            .unwrap();
        assert_eq!(image(&replaced, first), data);
        assert_eq!(image(&replaced, second), old);
    }
}

#[test]
fn dump_replays_the_vector_not_its_transparent_preview() {
    for (format, parent) in [
        (FileFormat::Xlsx, "/sheet[1]"),
        (FileFormat::Pptx, "/slide[1]"),
        (FileFormat::Docx, "/body/p[1]"),
    ] {
        let blank = create(format).unwrap();
        let file = if format == FileFormat::Pptx {
            blank.add("/", NewNode::wire("slide")).unwrap().into_file()
        } else if format == FileFormat::Docx {
            blank
                .add(
                    "/body",
                    NewNode::wire("paragraph").prop(Key::wire("text"), "Example"),
                )
                .unwrap()
                .into_file()
        } else {
            create(format).unwrap()
        };
        let picture = NewNode::wire("picture")
            .prop(Key::wire("src"), src(SVG))
            .prop(Key::wire("alt"), "Keep");
        let file = file.add(parent, picture).unwrap().into_file();
        let dump = file.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = blank.batch(dump.items(), mode).unwrap();
            assert_eq!(image(replay.file(), &format!("{parent}/picture[1]")), SVG);
        }
    }
}

fn member(file: &File, name: &str) -> String {
    let bytes = file.to_bytes().unwrap();
    let package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let member = package
        .get_part(&litchi_opc::PackURI::new(name).unwrap())
        .unwrap();
    String::from_utf8(member.blob().to_vec()).unwrap()
}

#[test]
fn replacing_the_fallback_itself_also_removes_the_vector() {
    let file = create(FileFormat::Pptx)
        .unwrap()
        .add("/", NewNode::wire("slide"))
        .unwrap()
        .into_file()
        .add(
            "/slide[1]",
            NewNode::wire("shape")
                .prop(Key::wire("width"), "3cm")
                .prop(Key::wire("height"), "2cm"),
        )
        .unwrap()
        .into_file();
    let file = file
        .add(
            "/slide[1]",
            NewNode::wire("table")
                .prop(Key::wire("rows"), 2)
                .prop(Key::wire("cols"), 2),
        )
        .unwrap()
        .into_file();
    let preview = litchi_ooxml_common::picture::TRANSPARENT_PNG;
    for (path, key, prefix) in [
        ("/slide[1]/shape[1]", "image", ""),
        ("/slide[1]/table[1]/tr[1]/tc[1]", "image", ""),
        ("/slide[1]", "background", "image:"),
    ] {
        let paint = |file: &File, data: &[u8]| {
            file.set(
                path,
                props! {Key::wire(key)=>format!("{prefix}{}",src(data))},
            )
            .unwrap()
        };
        let vector = paint(&file, SVG);
        let slide = "/ppt/slides/slide1.xml";
        assert!(member(&vector, slide).contains("svgBlip"));
        let original = vector.to_bytes().unwrap();
        let same = paint(&vector, SVG);
        assert_eq!(same.to_bytes().unwrap(), original);
        let package = litchi_opc::OpcPackage::from_bytes(&original, Default::default()).unwrap();
        let png = package
            .iter_parts()
            .find(|p| {
                p.content_type() == "image/png"
                    && package.get_part(p.partname()).unwrap().blob() == preview
            })
            .unwrap();
        let produced = with_part(&vector, png.partname().as_str(), PNG.to_vec());
        assert!(
            paint(&produced, SVG).to_bytes().unwrap() == produced.to_bytes().unwrap(),
            "{path}"
        );
        let raster = paint(&vector, preview);
        assert!(!member(&raster, slide).contains("svgBlip"));
        let bytes = raster.to_bytes().unwrap();
        assert!(
            paint(&raster, preview).to_bytes().unwrap() == bytes,
            "{path}"
        );
        let package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
        assert!(
            !package
                .iter_parts()
                .any(|p| p.content_type() == "image/svg+xml")
        );
    }
}

#[test]
fn source_and_caption_in_either_order_preserve_crop_and_click_target() {
    for format in [FileFormat::Xlsx, FileFormat::Xlsb] {
        let picture = NewNode::wire("picture")
            .prop(Key::wire("src"), src(SVG))
            .prop(Key::wire("width"), 4)
            .prop(Key::wire("height"), 3)
            .prop(Key::wire("crop"), "10")
            .prop(Key::wire("hyperlink"), "https://example.org/logo");
        let added = create(format)
            .unwrap()
            .add("/sheet[1]", picture)
            .unwrap()
            .into_file();
        let path = "/sheet[1]/picture[1]";
        assert_eq!(image(&added, path), SVG);
        let attributes = |file: &File| {
            file.get(path)
                .unwrap()
                .view()
                .format()
                .unwrap()
                .filter(|p| matches!(p.key(), "crop" | "width" | "height" | "hyperlink"))
                .map(|p| (p.key().to_owned(), p.value().to_string()))
                .collect::<Vec<_>>()
        };
        let before = attributes(&added);
        assert_eq!(before.len(), 4);
        let png = src(PNG);
        let keys = [("src", png.as_str()), ("alt", "New")];
        for order in [keys, [keys[1], keys[0]]] {
            let edit = added
                .set(path, litchi_ops::Props::from_wire(order))
                .unwrap();
            let reopened = open_bytes(edit.to_bytes().unwrap()).unwrap();
            assert_eq!(image(&reopened, path), PNG);
            assert_eq!(attributes(&reopened), before);
            assert!(
                reopened
                    .get(path)
                    .unwrap()
                    .view()
                    .format()
                    .unwrap()
                    .any(|p| p.key() == "alt" && p.value().to_string() == "New")
            );
        }
    }
}

#[test]
fn word_uses_the_last_source_for_add_and_set() {
    let blank = create(FileFormat::Docx)
        .unwrap()
        .add(
            "/body",
            NewNode::wire("paragraph").prop(Key::wire("text"), "Example"),
        )
        .unwrap()
        .into_file();
    let path = "/body/p[1]/picture[1]";
    for [first, last] in [[SVG, PNG], [PNG, SVG]] {
        let pic = NewNode::wire("picture")
            .prop(Key::wire("src"), src(first))
            .prop(Key::wire("src"), src(last));
        let added = blank.add("/body/p[1]", pic).unwrap().into_file();
        assert_eq!(image(&added, path), last);
        let changed = added
            .set(
                path,
                props! {Key::wire("src") => src(last), Key::wire("src") => src(first)},
            )
            .unwrap();
        assert_eq!(image(&changed, path), first);
    }
}

#[path = "svg_picture/dump.rs"]
mod dump;

#[path = "svg_picture/input.rs"]
mod input;

#[test]
fn worksheet_replacement_resolves_encoded_preview_ids() {
    for format in [FileFormat::Xlsb, FileFormat::Xlsx] {
        let mut file = create(format).unwrap();
        for data in [PNG, SVG] {
            file = file
                .add(
                    "/sheet[1]",
                    NewNode::wire("picture").prop(Key::wire("src"), src(data)),
                )
                .unwrap()
                .into_file();
        }
        let name = "/xl/drawings/drawing1.xml";
        let xml = member(&file, name);
        let (before, second) = xml.rsplit_once("<xdr:pic>").unwrap();
        let changed = second.replacen("r:embed=\"rId", "r:embed=\"rI&#100;", 1);
        assert_ne!(changed, second);
        let original = with_part(
            &file,
            name,
            format!("{before}<xdr:pic>{changed}").into_bytes(),
        );
        let replaced = original
            .set("/sheet[1]/picture[2]", props! {Key::wire("src")=>src(PNG)})
            .unwrap();
        assert_eq!(image(&replaced, "/sheet[1]/picture[2]"), PNG);
        assert!(member(&replaced, name).starts_with(before));
    }
}

fn with_part(file: &File, name: &str, data: Vec<u8>) -> File {
    let bytes = file.to_bytes().unwrap();
    let mut package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let path = litchi_opc::PackURI::new(name).unwrap();
    package.replace_part_payloads(vec![(path, data)]).unwrap();
    let mut bytes = Vec::new();
    package.write_to(&mut bytes).unwrap();
    open_bytes(bytes).unwrap()
}

#[test]
fn removing_one_shared_picture_keeps_the_survivors_decoded_references() {
    let fixture = sample("libreoffice-core/sc/qa/unit/data/xlsx/tdf169496_hidden_graphic.xlsx");
    let first = "/sheet[1]/picture[1]";
    let expected = image(&fixture, "/sheet[1]/picture[2]");
    let mut remove = BatchItem::new("remove");
    remove.path = Some(first.into());
    let mut caption = BatchItem::new("set");
    caption.path = Some(first.into());
    caption.props = Some(litchi_ops::Props::from_wire([("alt", "keep")]));
    for quote in ["'", "\""] {
        let part = "/xl/drawings/drawing1.xml";
        let xml = member(&fixture, part);
        let (before, second) = xml.rsplit_once("<xdr:pic>").unwrap();
        let changed = second
            .replace(
                "r:embed=\"rId1\"",
                &format!("r:embed={quote}rI&#100;1{quote}"),
            )
            .replace(
                "r:embed=\"rId2\"",
                &format!("r:embed={quote}rI&#x64;2{quote}"),
            );
        assert_ne!(second, changed);
        let file = with_part(
            &fixture,
            part,
            format!("{before}<xdr:pic>{changed}").into_bytes(),
        );
        let single = file.remove(first).unwrap();
        assert_eq!(image(&single, first), expected);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = file.batch([&remove, &caption], mode).unwrap();
            let saved = open_bytes(batch.file().to_bytes().unwrap()).unwrap();
            assert_eq!(image(&saved, first), expected);
            let original = batch.patch().inverse().apply(batch.file()).unwrap();
            assert!(file.to_bytes().unwrap() == original.to_bytes().unwrap());
        }
    }
}

#[test]
fn word_releases_a_shared_svg_only_after_the_last_copy_goes() {
    let file = create(FileFormat::Docx)
        .unwrap()
        .add(
            "/body",
            NewNode::wire("paragraph").prop(Key::wire("text"), "Logo"),
        )
        .unwrap()
        .into_file()
        .add(
            "/body/p[1]",
            NewNode::wire("picture").prop(Key::wire("src"), src(SVG)),
        )
        .unwrap()
        .into_file();
    // Word can reuse both image relationships when copying a paragraph.
    let name = "/word/document.xml";
    let xml = member(&file, name);
    let (before, after) = xml.split_once("</w:p>").unwrap();
    let (_, paragraph) = before.rsplit_once("<w:p>").unwrap();
    let copy = paragraph.replace("wp:docPr id=\"1\"", "wp:docPr id=\"2\"");
    let xml = format!("{before}</w:p><w:p>{copy}</w:p>{after}");
    let file = with_part(&file, name, xml.into_bytes());
    let paths = ["/body/p[1]/picture[1]", "/body/p[2]/picture[1]"];
    for index in [0, 1] {
        let changed = file
            .set(paths[index], props! {Key::wire("src")=>src(PNG)})
            .unwrap();
        assert_eq!(image(&changed, paths[index]), PNG);
        assert_eq!(image(&changed, paths[1 - index]), SVG);
        let reopened = open_bytes(changed.to_bytes().unwrap()).unwrap();
        let removed = reopened.remove(paths[1 - index]).unwrap();
        assert_eq!(image(&removed, paths[index]), PNG);
        let bytes = removed.to_bytes().unwrap();
        let package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
        assert_eq!(
            package
                .iter_parts()
                .filter(|part| part.content_type().starts_with("image/"))
                .count(),
            1
        );
    }
}
