//! Writer frame transactions, structural text and replay.

#![cfg(feature = "odt")]

use litchi_core::FileFormat;
use litchi_ops::{
    BatchItem, BatchMode, Code, File, ItemResult, Key, NewNode, Props,
    batch::{Options, Unsupported},
    create, open_bytes,
};
use soapberry_zip::office::{StreamingArchiveLimits, StreamingArchiveWriter};

const NS: &str = r#"xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:version="1.3""#;
const MIME: &str = "application/vnd.oasis.opendocument.text";
const BOX: &str = "/body/p[1]/frame[1]/textbox[1]";
const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAYAAAB/qH1jAAAAEklEQVR4nGP4z8DwHxkzoAsAAA8hD/EEN8afAAAAAElFTkSuQmCC";

fn frame(inner: &str) -> String {
    format!(
        r#"<text:p>caption<draw:frame draw:style-name="G" text:anchor-type="paragraph" svg:width="3cm" svg:height="2cm" svg:y="1cm"><draw:text-box>{inner}</draw:text-box></draw:frame></text:p>"#
    )
}
/// `PARENT` in `style` gives the style of the frame the parent "Frame".
fn package(style: &str, body: &str) -> File {
    let (style, parent) = match style.replace("PARENT", "") {
        own if own != style => (own, r#" style:parent-style-name="Frame""#),
        own => (own, ""),
    };
    let content = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?>
<office:document-content {NS}>
  <office:automatic-styles><style:style style:name="G" style:family="graphic"{parent}><style:graphic-properties {style}/></style:style></office:automatic-styles>
  <office:body><office:text>{body}</office:text></office:body>
</office:document-content>"#
    );
    let manifest = format!(
        r#"<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="/" manifest:media-type="{MIME}"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>"#
    );
    let mut archive = StreamingArchiveWriter::new(StreamingArchiveLimits::default());
    archive
        .write_stored("content.xml", content.as_bytes())
        .unwrap();
    archive
        .write_stored("META-INF/manifest.xml", manifest.as_bytes())
        .unwrap();
    // A producer may have repacked the archive with the MIME member last.
    archive.write_stored("mimetype", MIME.as_bytes()).unwrap();
    open_bytes(archive.finish_to_bytes().unwrap()).unwrap()
}
fn value(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|v| v.key() == key)
        .unwrap()
        .to_string()
}
fn set(path: impl Into<String>, props: &[(&str, &str)]) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into().into());
    let mut args = Props::new();
    for &(k, v) in props {
        args.push(Key::wire(k.to_owned()), v.to_owned());
    }
    item.props = Some(args);
    item
}
fn check_lines(file: &File, lines: &[&str]) {
    let view = file.get(BOX).unwrap();
    assert_eq!(view.view().text().unwrap().unwrap(), lines.join("\n"));
    assert_eq!(
        view.as_odt().unwrap().leaf().unwrap().children().count(),
        lines.len()
    );
}
#[test]
fn add_set_and_replay_box_paragraphs() {
    let file = create(FileFormat::Odt)
        .unwrap()
        .add("/body", NewNode::wire("p"))
        .unwrap()
        .file;
    let mut item = BatchItem::new("add");
    item.kind = Some("textbox".into());
    item.parent = Some("/body/p[1]".into());
    item.props = Some(Props::from_wire([("text", "a\r\nb\u{b}c")]));
    let added = file.batch([&item], BatchMode::Atomic).unwrap();
    check_lines(added.file(), &["a", "b", "c"]);
    let changed = added
        .file()
        .apply(set(BOX, &[("text", "first\nsecond")]))
        .unwrap();
    check_lines(changed.file(), &["first", "second"]);
    let source = package("", &frame("<text:p>x<text:line-break/>y</text:p>"));
    for (doc, lines) in [(changed.file(), ["first", "second"]), (&source, ["x", "y"])] {
        let dump = doc.dump().unwrap();
        let replay = create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        check_lines(replay.file(), &lines);
    }
}
#[test]
fn repacked_xml_and_private_graphic_styles_survive_edits() {
    let src = package(
        r#"style:wrap="parallel""#,
        &frame("<text:p>old</text:p>").repeat(2),
    );
    let edited = src
        .set(
            BOX,
            Props::from_wire([("text", "a\nb"), ("wrap", "none"), ("hPosition", "2pt")]),
        )
        .unwrap();
    let edited = open_bytes(edited.to_bytes().unwrap()).unwrap();
    check_lines(&edited, &["a", "b"]);
    assert_eq!(value(&edited, BOX, "wrap"), "none");
    assert_eq!(
        value(&edited, "/body/p[2]/frame[1]/textbox[1]", "wrap"),
        "square"
    );
    let added = src
        .add(
            "/body/p[1]",
            NewNode::wire("picture").prop(Key::wire("src"), PNG),
        )
        .unwrap();
    let image = "/body/p[1]/frame[2]/picture[1]";
    let path = value(&added.file, image, "src");
    let removed = added.file.remove("/body/p[1]").unwrap();
    let package =
        litchi_odf_common::core::OwnedPackage::from_bytes(removed.to_bytes().unwrap()).unwrap();
    assert!(!package.has_file(&path).unwrap());
}
#[test]
fn independent_boxes_share_one_publication_and_undo() {
    let file = package(
        r#"style:wrap="parallel""#,
        &frame("<text:p>sample</text:p>").repeat(2000),
    );
    for props in [
        vec![("text", "changed")],
        vec![("width", "4cm"), ("wrap", "none"), ("alt", "label")],
    ] {
        let items: Vec<_> = (1..=2000)
            .map(|i| set(format!("/body/p[{i}]/frame[1]/textbox[1]"), &props))
            .collect();
        let batch = file.batch(&items, BatchMode::Atomic).unwrap();
        assert_eq!(batch.diagnostics().commits(), 1);
        let restored = batch.patch().inverse().apply(batch.file()).unwrap();
        assert_eq!(restored.to_bytes().unwrap(), file.to_bytes().unwrap());
    }
}
#[test]
fn protected_box_text_is_writable_and_equal_geometry_is_unchanged() {
    let src = package(
        r#"style:protect="content size position" style:wrap="parallel""#,
        &frame("<text:p>old</text:p>"),
    );
    let same = src
        .set(
            BOX,
            Props::from_wire([
                ("text", "old"),
                ("width", "3cm"),
                ("anchor", "true"),
                ("wrap", "square"),
            ]),
        )
        .unwrap();
    assert_eq!(src.to_bytes().unwrap(), same.to_bytes().unwrap());
    let edited = src.set(BOX, Props::from_wire([("text", "new")])).unwrap();
    check_lines(&edited, &["new"]);
}
#[test]
fn rich_text_refusal_can_skip_only_the_named_assignment() {
    for inner in [
        "<table:table/>",
        "<text:p><text:page-number>1</text:page-number></text:p>",
        "<text:section><text:p>a</text:p></text:section>",
    ] {
        let file = package("", &frame(inner));
        for props in [
            [("TeXt", "updated"), ("width", "5cm")],
            [("width", "5cm"), ("TeXt", "updated")],
        ] {
            let item = set(BOX, &props);
            let err = file.apply(&item).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedCapability);
            assert_eq!(err.property_wire(), Some("TeXt"));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
                let result = file.batch_with([&item], &options).unwrap();
                let ItemResult::Applied(item) = &result.value()[0] else {
                    panic!("expected a partial edit")
                };
                assert_eq!(item.warnings[0].property_wire(), Some("TeXt"));
                assert_eq!(item.warnings[0].code(), Code::UnsupportedProperty);
                assert_eq!(value(result.file(), BOX, "width"), "5cm");
                assert!(
                    result
                        .file()
                        .get(BOX)
                        .unwrap()
                        .as_odt()
                        .unwrap()
                        .leaf()
                        .unwrap()
                        .xml()
                        .contains(inner)
                );
            }
        }
    }
}
#[test]
fn dump_warns_instead_of_flattening_frames() {
    let plain = frame("<text:p>old</text:p>");
    for (style, body) in [
        ("", frame("<table:table/>")),
        ("", frame("<text:list/>")),
        (
            "",
            frame("<text:p><text:span text:style-name=\"B\">rich</text:span></text:p>"),
        ),
        (
            "",
            plain
                .replace("svg:height=\"2cm\"", "")
                .replace("<draw:text-box>", "<draw:text-box fo:min-height=\"1cm\">"),
        ),
        (
            "",
            plain
                .replace(
                    "<draw:frame ",
                    "<draw:a xlink:href=\"https://example.org\"><draw:frame ",
                )
                .replace("</draw:frame>", "</draw:frame></draw:a>"),
        ),
        ("style:wrap=\"left\"", plain.clone()),
        ("style:horizontal-rel=\"page-start-margin\"", plain.clone()),
        (
            "",
            plain.replace("anchor-type=\"paragraph\"", "anchor-type=\"page\""),
        ),
    ] {
        let dump = package(style, &body).dump().unwrap();
        assert!(
            dump.warnings()
                .iter()
                .any(|w| w.message().contains("frame")),
            "{style} {body}"
        );
        assert!(
            !dump
                .items()
                .iter()
                .any(|i| i.kind.as_deref() == Some("textbox"))
        );
    }
}
#[test]
fn dump_keeps_exact_placement_and_names_lost_formatting_once() {
    let text = frame("<text:p>old</text:p>");
    let picture = text.replace(
        "<draw:text-box><text:p>old</text:p></draw:text-box>",
        &format!(
            "<draw:image><office:binary-data>{}</office:binary-data></draw:image>",
            PNG.split_once(',').unwrap().1
        ),
    );
    let inline = picture.replace("\"paragraph\"", "\"as-char\"");
    let character = picture.replace("\"paragraph\"", "\"char\"");
    let neutral = r#"style:wrap="none" style:horizontal-rel="paragraph" fo:border="none" fo:clip="rect(0cm, 0cm, 0cm, 0cm)" fo:margin-left="0cm" style:mirror="none" draw:gamma="100%""#;
    let with = |extra: &str| format!("style:wrap=\"none\" {extra}");
    for (style, body, warned) in [
        (neutral.to_owned(), picture.clone(), false),
        (
            with("fo:clip=\"rect(1cm,0cm,0cm,0cm)\""),
            picture.clone(),
            true,
        ),
        (
            with("fo:border=\"1pt solid #123456\""),
            picture.repeat(2),
            true,
        ),
        (with("style:protect=\"size\""), picture.clone(), true),
        (with("draw:image-opacity=\"0%\""), picture.clone(), true),
        (with(""), character, true),
        (
            r#"style:vertical-pos="top" style:vertical-rel="baseline""#.to_owned(),
            inline.clone(),
            false,
        ),
        (
            r#"style:vertical-pos="middle" style:vertical-rel="line""#.to_owned(),
            inline.clone(),
            true,
        ),
        // A new text box has the border and padding of the style "Frame".
        (with(""), text.clone(), true),
        (with("fo:border=\"none\""), text.clone(), true),
        (with("PARENT"), text.clone(), false),
        (with("PARENT fo:border=\"none\""), text.clone(), true),
        (
            with("PARENT style:horizontal-rel=\"paragraph\""),
            text.clone(),
            true,
        ),
    ] {
        let source = package(&style, &body);
        let dump = source.dump().unwrap();
        assert_eq!(
            dump.warnings().iter().map(|w| w.code()).collect::<Vec<_>>(),
            vec![Code::UnsupportedProperty; usize::from(warned)],
            "{style} {body}"
        );
        let file = create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        let file = file.file();
        let path = if body == text {
            BOX
        } else {
            "/body/p[1]/frame[1]/picture[1]"
        };
        assert_eq!(value(file, path, "width"), "3cm");
        if body == inline {
            assert_eq!(value(file, path, "anchor"), "false");
        } else {
            assert_eq!(value(file, path, "wrap"), "topAndBottom");
            assert_eq!(
                value(file, path, "vPosition"),
                value(&source, path, "vPosition")
            );
        }
    }
}

#[test]
fn aliases_and_inline_baseline() {
    let file = package("", &frame("<text:p>a</text:p>"));
    for (alias, wrap, behind) in [
        ("behind", "none", "true"),
        ("front", "none", "false"),
        ("infront", "none", "false"),
        ("topbottom", "topAndBottom", "false"),
    ] {
        let edited = file.set(BOX, Props::from_wire([("wrap", alias)])).unwrap();
        assert_eq!(value(&edited, BOX, "wrap"), wrap);
        assert_eq!(value(&edited, BOX, "behindText"), behind);
    }
    let inline = file
        .set(BOX, Props::from_wire([("anchor", "false")]))
        .unwrap();
    assert!(
        !inline
            .get("/body/p[1]/frame[1]")
            .unwrap()
            .as_odt()
            .unwrap()
            .leaf()
            .unwrap()
            .xml()
            .contains("svg:y=")
    );
}
#[test]
fn replay_flat_writer_frames() {
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../..");
    for path in [
        "test-data/libreoffice-core/sw/qa/core/doc/data/tdf171549.fodt",
        "test-data/libreoffice-core/sw/qa/core/text/data/footnote-connect.fodt",
        "test-data/libreoffice-core/sw/qa/extras/layout/data/toc-inline-heading-order.fodt",
        "test-data/libreoffice-core/sw/qa/extras/odfimport/data/draw-image-embedded.fodt",
        "test-data/libreoffice-core/sw/qa/extras/odfimport/data/draw-image-link.fodt",
        "test-data/libreoffice-core/sw/qa/extras/odfimport/data/draw-object-link.fodt",
        "test-data/libreoffice-core/sw/qa/extras/pagelinespacing/data/frameWithColumns.fodt",
        "test-data/libreoffice-core/sw/qa/extras/uiwriter/data/text-with-formula.fodt",
        "test-data/libreoffice-core/vcl/qa/cppunit/pdfexport/data/image-hyperlink-alttext.fodt",
        "test-data/libreoffice-core/xmloff/qa/unit/data/floattable-wrap-all-pages2.fodt",
        "test-data/libreoffice-core/xmloff/qa/unit/data/scale-width-redline.fodt",
        "test-data/odf/odt/frame-content.fodt",
        "test-data/odf/odt/libreoffice-linked-object-compact.fodt",
        "test-data/odf/odt/nested-frame-paragraphs.fodt",
        "test-data/odf/odt/note-hyperlink-host.fodt",
        "test-data/odfdo/tests/samples/images.fodt",
    ] {
        let file = open_bytes(std::fs::read(root.join(path)).unwrap()).unwrap();
        let dump = file.dump().unwrap_or_else(|e| panic!("{path} {e}"));
        create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap_or_else(|e| panic!("{path} {e}"));
    }
}

#[test]
fn missing_flat_style_container_names_the_refused_key() {
    let body = frame("<text:p>old</text:p>").replace(r#" draw:style-name="G""#, "");
    let raw = format!(
        r#"<office:document {NS} office:mimetype="{MIME}"><office:body><office:text>{body}</office:text></office:body></office:document>"#
    );
    let file = open_bytes(raw.into_bytes()).unwrap();
    for (k, v) in [("WrAp", "none"), ("hPosition", "2cm"), ("VAlign", "bottom")] {
        let item = set(BOX, &[(k, v), ("width", "5cm")]);
        let edited = file
            .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
            .unwrap();
        assert_eq!(edited.value().warnings[0].property_wire(), Some(k));
        assert_eq!(value(edited.file(), BOX, "width"), "5cm");
    }
}

#[test]
fn nested_picture_cleanup_and_unreadable_references() {
    let nested = r#"<text:p><draw:frame text:anchor-type="as-char"><draw:image xlink:href="Pictures/a.png"/></draw:frame></text:p>"#;
    let doc = package("", &frame(nested));
    let original =
        litchi_odf_common::core::OwnedPackage::from_bytes(doc.to_bytes().unwrap()).unwrap();
    let content = original.get_file("content.xml").unwrap();
    for damaged in [false, true] {
        let mut builder = StreamingArchiveWriter::new(StreamingArchiveLimits::default());
        builder.write_stored("mimetype", MIME.as_bytes()).unwrap();
        builder.write_stored("content.xml", &content).unwrap();
        builder.write_stored("Pictures/a.png", b"png").unwrap();
        let mut entries = String::from(
            r#"<manifest:file-entry manifest:full-path="Pictures/a.png" manifest:media-type="image/png"/>"#,
        );
        if damaged {
            builder
                .write_stored(
                    "Object 1/content.xml",
                    br#"<a xmlns:xlink="http://www.w3.org/1999/xlink" xlink:href="&bogus;"/>"#,
                )
                .unwrap();
            entries.push_str(r#"<manifest:file-entry manifest:full-path="Object 1/content.xml" manifest:media-type="text/xml"/>"#);
        }
        let manifest = String::from_utf8(original.get_file("META-INF/manifest.xml").unwrap())
            .unwrap()
            .replace(
                "</manifest:manifest>",
                &format!("{entries}</manifest:manifest>"),
            );
        builder
            .write_stored("META-INF/manifest.xml", manifest.as_bytes())
            .unwrap();
        let bytes = builder.finish_to_bytes().unwrap();
        let doc = open_bytes(bytes).unwrap();
        let edited = doc.remove(BOX).unwrap();
        let out =
            litchi_odf_common::core::OwnedPackage::from_bytes(edited.to_bytes().unwrap()).unwrap();
        assert_eq!(out.has_file("Pictures/a.png").unwrap(), damaged);
    }
}

#[test]
fn contradicting_placement_keys_skip_one_and_apply_the_rest() {
    let file = package("style:wrap=\"parallel\"", &frame("<text:p>a</text:p>"));
    for (first, second, skipped) in [
        (("hAlign", "left"), ("HPosition", "1cm"), "HPosition"),
        (("VPosition", "1cm"), ("vAlign", "top"), "VPosition"),
        (("anchor", "false"), ("wRap", "none"), "wRap"),
        (("behindText", "true"), ("wrap", "square"), "behindText"),
        (("wRap", "behind"), ("behindText", "false"), "wRap"),
    ] {
        for props in [
            [first, second, ("width", "5cm")],
            [("width", "5cm"), second, first],
        ] {
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
                let result = file.batch_with([&set(BOX, &props)], &options).unwrap();
                let ItemResult::Applied(item) = &result.value()[0] else {
                    panic!("{props:?}")
                };
                assert_eq!(item.warnings[0].property_wire(), Some(skipped));
                assert_eq!(value(result.file(), BOX, "width"), "5cm");
            }
        }
    }
}

#[test]
fn a_batch_can_return_every_value_to_the_present_one() {
    let file = package("style:wrap=\"parallel\"", &frame("<text:p>old</text:p>"));
    for (key, other, held) in [
        ("text", "x\ny", "old"),
        ("width", "9cm", "3cm"),
        ("height", "9cm", "2cm"),
        ("wrap", "none", "square"),
        ("anchor", "false", "true"),
        ("relativeHeight", "7", "1"),
        ("alt", "label", "old label"),
    ] {
        let start = file.set(BOX, Props::from_wire([(key, held)])).unwrap();
        for extra in [None, Some(("text", "old")), Some(("width", "3cm"))] {
            let item = |v| {
                let mut props = vec![(key, v)];
                props.extend(extra.filter(|(k, _)| *k != key));
                set(BOX, &props)
            };
            let result = start
                .batch(&[item(other), item(held)], BatchMode::Atomic)
                .unwrap();
            if key == "text" {
                check_lines(result.file(), &[held]);
            } else {
                assert_eq!(value(result.file(), BOX, key), held, "{key} {extra:?}");
            }
        }
    }
}

#[test]
fn a_picture_dropped_from_a_section_is_not_reused_by_a_heading() {
    let source = package(
        "",
        &format!(
            r#"<text:section text:name="Long">{}</text:section><text:h text:outline-level="1">Heading</text:h>"#,
            "<text:p>Sample</text:p>".repeat(2000)
        ),
    );
    let first = source
        .add(
            "/body/section[1]/p[1]",
            NewNode::wire("picture").prop(Key::wire("src"), PNG),
        )
        .unwrap();
    let member = value(
        &first.file,
        "/body/section[1]/p[1]/frame[1]/picture[1]",
        "src",
    );
    let next = first
        .file
        .add(
            "/body/h[1]",
            NewNode::wire("picture").prop(Key::wire("src"), format!("odf:{member}")),
        )
        .unwrap();
    let dump = next.file.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let copy = create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        copy.file().get("/body/h[1]/frame[1]/picture[1]").unwrap();
    }
}
