//! Keep optional document settings only when the complete dump replays.
use super::{File, FileFormat, create, open_bytes};
use litchi_ops::Props;
use soapberry_zip::office::{StreamingArchiveLimits, StreamingArchiveWriter};
use std::{fmt::Write, io::Read};

fn document(body: &str, image: &[u8]) -> File {
    let blank = litchi_odt::Package::new().unwrap().document().unwrap();
    let xml = |name| String::from_utf8(blank.get_file(name).unwrap()).unwrap();
    let content = xml("content.xml")
        .replace(
            "<office:automatic-styles/>",
            r#"<office:automatic-styles><style:style style:family="text" style:name="Inline"><style:text-properties fo:font-weight="bold"/></style:style></office:automatic-styles>"#,
        )
        .replace("</office:text>", &format!("{body}</office:text>"));
    let styles = xml("styles.xml").replace(
        "<office:styles>",
        r#"<office:styles><style:default-style style:family="paragraph"><style:text-properties fo:font-size="12pt"/></style:default-style>"#,
    );
    let mut manifest = xml("META-INF/manifest.xml");
    let mut zip = StreamingArchiveWriter::new(StreamingArchiveLimits::default());
    zip.write_stored("mimetype", &blank.get_file("mimetype").unwrap())
        .unwrap();
    if !image.is_empty() {
        zip.write_stored("Pictures/cover.jpeg", image).unwrap();
        manifest = manifest.replace("</manifest:manifest>", r#"<manifest:file-entry manifest:full-path="Pictures/cover.jpeg" manifest:media-type="image/jpeg"/></manifest:manifest>"#);
    }
    for (name, part) in [
        ("META-INF/manifest.xml", manifest),
        ("content.xml", content),
        ("styles.xml", styles),
    ] {
        zip.write_deflated_fast(name, part.as_bytes()).unwrap();
    }
    open_bytes(zip.finish_to_bytes().unwrap()).unwrap()
}

fn check(file: File, base: usize, keep: bool) {
    let dump = file.dump().unwrap();
    assert_eq!(dump.items().len(), base + usize::from(keep));
    assert_eq!(dump.items().last().unwrap().command == "set", keep);
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.property_wire() == Some("docDefaults"))
            .count(),
        usize::from(!keep)
    );
}

fn illustrated() -> File {
    let source = std::fs::File::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/powerpoint/powerpoint-master-motion.pptx"
    ))
    .unwrap();
    let mut image = Vec::new();
    zip::ZipArchive::new(source)
        .unwrap()
        .by_name("ppt/media/image1.jpeg")
        .unwrap()
        .read_to_end(&mut image)
        .unwrap();
    with_cover(&image)
}

fn with_cover(image: &[u8]) -> File {
    let mut body = String::new();
    // Six runs before the picture and 476 after it. The body fits in both
    // modes, but best effort has less than one package of history left.
    for (paragraphs, runs) in [(4, 6), (49, 476)] {
        if !body.is_empty() {
            body.push_str(r#"<text:p><draw:frame draw:name="Cover" text:anchor-type="as-char" svg:width="12cm" svg:height="9cm"><draw:image xlink:href="Pictures/cover.jpeg" xlink:type="simple"/></draw:frame></text:p>"#);
        }
        for p in 0..paragraphs {
            body.push_str("<text:p>");
            for i in (p..runs).step_by(paragraphs) {
                write!(
                    body,
                    r#"<text:span text:style-name="Inline">Sample {i}</text:span>"#
                )
                .unwrap();
            }
            body.push_str("</text:p>");
        }
    }
    document(&body, image)
}

#[test]
fn a_picture_is_retained_in_every_following_snapshot() {
    check(illustrated(), 538, false);
}

#[test]
fn local_gutter_does_not_force_an_extra_width_command() {
    let file = illustrated()
        .set(
            "/",
            Props::from_wire([("pageWidth", "21cm"), ("marginGutter", "12pt")]),
        )
        .unwrap();
    assert_eq!(super::property(&file, "pageWidth").as_deref(), Some("21cm"));
    check(file, 538, false);
}

fn local_layout_at_limit(empty: usize, stories: &str) -> Vec<litchi_ops::BatchItem<'static>> {
    let body = format!(
        r#"{}<t:list t:style-name="N"><t:list-item><t:p>Last</t:p></t:list-item></t:list>"#,
        "<t:p/>".repeat(empty)
    );
    let styles = format!(
        r#"<o:styles>
      <t:list-style s:name="N"><t:list-level-style-number t:level="1" s:num-format="1" s:num-suffix="."/></t:list-style>
      <s:default-style s:family="paragraph"><s:text-properties f:font-size="14pt"/></s:default-style>
    </o:styles>
    <o:automatic-styles><s:page-layout s:name="P" s:page-usage="mirrored"><s:page-layout-properties xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" loext:margin-gutter="12pt" f:page-width="21cm"/></s:page-layout></o:automatic-styles>
    <o:master-styles><s:master-page s:name="M" s:page-layout-name="P">{stories}</s:master-page></o:master-styles>"#
    );
    let xml = format!(
        r#"<o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:s="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" o:mimetype="application/vnd.oasis.opendocument.text" o:version="1.3">{styles}<o:body><o:text>{body}</o:text></o:body></o:document>"#
    );
    let file = open_bytes(xml.into_bytes()).unwrap();
    assert_eq!(super::property(&file, "pageWidth").as_deref(), Some("21cm"));
    file.dump().unwrap().items().to_vec()
}

#[test]
fn local_geometry_preserves_both_page_regions_at_the_limit() {
    let items = local_layout_at_limit(
        9996,
        "<s:header><t:p>Top</t:p></s:header><s:footer><t:p>Bottom</t:p></s:footer>",
    );
    assert_eq!(items.len(), 10000);
    for (item, kind) in items[9998..].iter().zip(["header", "footer"]) {
        assert_eq!(item.kind.as_deref(), Some(kind));
    }
}

#[test]
fn local_geometry_preserves_numbering_at_the_limit() {
    let items = local_layout_at_limit(9995, "");
    assert_eq!(items[1].kind.as_deref(), Some("abstractNum"));
}

#[test]
fn best_effort_history_keeps_the_default_only_when_it_fits() {
    use base64::{Engine, engine::general_purpose::STANDARD};
    // Distinct, poorly compressible runs make the snapshot boundary stable.
    let mut state = 7u32;
    let mut body = String::from("<text:p>");
    for i in 1..=27 {
        let bytes: Vec<u8> = (0..675_000)
            .map(|_| {
                state = state.wrapping_mul(1664525).wrapping_add(1013904223);
                (state >> 24) as u8
            })
            .collect();
        body.push_str(r#"<text:span text:style-name="Inline">"#);
        STANDARD.encode_string(bytes, &mut body);
        body.push_str("</text:span>");
        if i >= 26 {
            check(document(&format!("{body}</text:p>"), &[]), i + 2, i == 26);
        }
    }
}

#[test]
fn ordinary_settings_still_share_the_document_command() {
    let file = create(FileFormat::Odt)
        .unwrap()
        .set(
            "/",
            Props::from_wire([
                ("title", "Guide"),
                ("pageNumFmt", "upperRoman"),
                ("mirrorMargins", "true"),
                ("docDefaults.fontSize", "12pt"),
            ]),
        )
        .unwrap();
    let dump = file.dump().unwrap();
    assert_eq!(dump.items().len(), 2);
    let item = &dump.items()[1];
    assert_eq!(item.path.as_deref(), Some("/"));
    let props = item.props.as_ref().unwrap();
    for key in [
        "title",
        "pageNumFmt",
        "mirrorMargins",
        "docDefaults.fontSize",
    ] {
        assert!(props.get(litchi_ops::Key::wire(key)).is_some(), "{key}");
    }
}

fn check_guide(file: File) {
    let titled = file
        .set("/", Props::from_wire([("title", "Guide")]))
        .unwrap();
    let dump = titled.dump().unwrap();
    let mut roots = dump
        .items()
        .iter()
        .filter(|row| row.path.as_deref() == Some("/"));
    let props = roots.next().unwrap().props.as_ref().unwrap();
    assert!(roots.next().is_none(), "the document settings were split");
    for key in ["title", "docDefaults.fontSize"] {
        assert!(props.get(litchi_ops::Key::wire(key)).is_some(), "{key}");
    }
}

#[test]
fn short_formatted_runs_keep_one_document_assignment() {
    let mut body = String::new();
    for p in 0..136 {
        body.push_str("<text:p>");
        for n in (p..1274).step_by(136) {
            write!(body,r#"<text:span text:style-name="Inline">Section {n} of the presentation guide.</text:span>"#).unwrap();
        }
        body.push_str("</text:p>");
    }
    check_guide(document(&body, &[]));
}

#[test]
fn illustrated_guide_keeps_one_document_assignment() {
    let picture = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/images/jpg/abstract3.jpg"
    ))
    .unwrap();
    check_guide(with_cover(&picture));
}
