//! A set request is one unit even when some of its fields match the source.
#![cfg(feature = "pptx")]

use litchi_ops::{
    BatchItem, BatchMode, Code, EditOptions, File, Key, OpenOptions, Props, SourceMode,
    open_bytes_with, props, transaction::SemanticLimits,
};
use std::io::{Cursor, Read, Write};

const SHAPE: &str = "/slide[1]/shape[1]";
const RUN: &str = "/slide[1]/shape[1]/paragraph[1]/run[1]";
const CELL: &str = "/slide[1]/table[1]/tr[1]/tc[1]";
const PICTURE: &str = "/slide[1]/picture[1]";

fn fixture(name: &str) -> Vec<u8> {
    std::fs::read(
        std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(name),
    )
    .unwrap()
}

fn rewrite(source: &[u8], mut edit: impl FnMut(&str, &str) -> Option<String>) -> Vec<u8> {
    let mut input = zip::ZipArchive::new(Cursor::new(source)).unwrap();
    let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..input.len() {
        let mut part = input.by_index(index).unwrap();
        let name = part.name().unwrap().into_owned();
        let mut bytes = Vec::new();
        part.read_to_end(&mut bytes).unwrap();
        if let Ok(xml) = std::str::from_utf8(&bytes)
            && let Some(s) = edit(&name, xml)
        {
            bytes = s.into_bytes();
        }
        out.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        out.write_all(&bytes).unwrap();
    }
    out.finish().unwrap().into_inner()
}

fn owners(bytes: &[u8]) -> impl Iterator<Item = File> + '_ {
    [SourceMode::Auto, SourceMode::Eager]
        .into_iter()
        .map(|mode| open_bytes_with(bytes.to_vec(), &OpenOptions::new().source_mode(mode)).unwrap())
}

fn reported(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap_or_else(|| panic!("missing {path}.{key}"))
        .to_string()
}

#[test]
fn unused_bad_namespace_bindings_leave_ordinary_reads_available() {
    let mut inputs = vec![
        (
            "ooxml/pptx/shapes.pptx",
            vec![
                "[Content_Types].xml",
                "_rels/.rels",
                "ppt/presentation.xml",
                "ppt/slides/slide1.xml",
                "ppt/slides/_rels/slide1.xml.rels",
            ],
        ),
        (
            "poi/test-data/slideshow/45545_Comment.pptx",
            vec!["ppt/notesSlides/notesSlide1.xml"],
        ),
    ];
    if cfg!(feature = "docx") {
        inputs.push(("ooxml/docx/Hyperlink.docx", vec!["[Content_Types].xml"]));
    }
    if cfg!(feature = "xlsx") {
        inputs.push(("ooxml/xlsx/sample.xlsx", vec!["[Content_Types].xml"]));
    }
    for (name, parts) in inputs {
        let bytes = fixture(name);
        for part in parts {
            let modified = rewrite(&bytes, |key, s| {
                if key != part {
                    return None;
                }
                let mut s = s.to_owned();
                let start = s.find("?>").map_or(0, |i| i + 2);
                let offset = start + s[start..].find('>').unwrap();
                s.insert_str(offset, r#" xmlns:unused="urn:&missing;""#);
                Some(s)
            });
            assert_ne!(bytes.len(), modified.len());
            for (plain, changed) in owners(&bytes).zip(owners(&modified)) {
                if part == "ppt/slides/slide1.xml" {
                    // The text exporter validates every slide attribute.
                    // Shape and grid projections use namespace identity only.
                    assert_eq!(
                        reported(&changed, SHAPE, "name"),
                        reported(&plain, SHAPE, "name")
                    );
                    assert_eq!(
                        reported(&changed, "/slide[1]/table[1]", "colWidths"),
                        reported(&plain, "/slide[1]/table[1]", "colWidths")
                    );
                    assert_eq!(changed.text().unwrap_err().code(), Code::CorruptFile);
                    continue;
                }
                assert_eq!(
                    changed
                        .text()
                        .unwrap_or_else(|e| panic!("{name}: {part}: {e}")),
                    plain.text().unwrap(),
                    "{part}"
                );
                #[cfg(feature = "markdown")]
                {
                    use litchi_ops::markdown::ToMarkdown;
                    assert_eq!(
                        changed.to_markdown().unwrap(),
                        plain.to_markdown().unwrap(),
                        "{part}"
                    );
                }
                if name.ends_with("shapes.pptx") {
                    assert_eq!(
                        reported(&changed, SHAPE, "name"),
                        reported(&plain, SHAPE, "name")
                    );
                }
            }
        }
    }
}

#[test]
fn a_reported_value_still_conflicts_with_an_overlapping_assignment() {
    for file in owners(&fixture("ooxml/pptx/shapes.pptx")) {
        for (path, key, seed, other, value) in [
            (RUN, "font.ea", "Previous", "font", "NewFont"),
            (RUN, "font.latin", "Previous", "font", "NewFont"),
            (RUN, "font.cs", "Previous", "font", "NewFont"),
            (CELL, "padding.left", "2pt", "padding", "4pt"),
            (
                CELL,
                "border.left",
                "2pt solid FF0000",
                "border.all",
                "3pt solid 0000FF",
            ),
            (PICTURE, "cropLeft", "10", "crop", "20,0,0,0"),
            (SHAPE, "lineWidth", "2pt", "line", "FF0000:3pt"),
            (SHAPE, "fontScale", "80%", "autoFit", "none"),
            (SHAPE, "lnSpcReduction", "20%", "autoFit", "none"),
            (SHAPE, "miterLimit", "100", "lineJoin", "round"),
        ] {
            let seeded = file
                .set(path, props! {Key::wire(key)=>seed})
                .unwrap_or_else(|e| panic!("{key}: {e}"));
            let original = seeded.to_bytes().unwrap();
            let existing = reported(&seeded, path, key);
            for reverse in [false, true] {
                let mut request = Props::new();
                let mut fields = [(key, existing.as_str()), (other, value)];
                if reverse {
                    fields.reverse();
                }
                for (k, v) in fields {
                    request = request.with(Key::wire(k), v);
                }
                let result = seeded.set(path, request.clone());
                assert!(
                    matches!(result,Err(ref e) if matches!(e.code(),Code::InvalidArgument|Code::InvalidValue)),
                    "{path} {fields:?}"
                );
                let mut item = BatchItem::new("set");
                item.path = Some(path.into());
                item.props = Some(request);
                assert!(
                    seeded.batch([item], BatchMode::Atomic).is_err(),
                    "{fields:?}"
                );
                assert!(seeded.to_bytes().unwrap() == original);
            }
        }
    }
}

#[test]
fn unchanged_properties_do_not_validate_unrelated_notes_links() {
    let bytes = fixture("poi/test-data/slideshow/45545_Comment.pptx");
    let bytes = rewrite(&bytes, |name, xml| {
        match name{
        "ppt/notesSlides/notesSlide1.xml"=>Some(xml.replacen(r#"<a:rPr lang="en-US"/>"#,r#"<a:rPr lang="en-US"><a:hlinkClick r:id="rId3"/></a:rPr>"#,1)),
        "ppt/notesSlides/_rels/notesSlide1.xml.rels"=>Some(xml.replace("</Relationships>",r#"<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.org/" TargetMode="External"/></Relationships>"#)),
        _=>None,
    }
    });
    let native = litchi_pptx::Package::from_bytes(&bytes).unwrap();
    let limits = litchi_pptx::opened::Limits::default();
    assert!(litchi_pptx::opened::Patch::identity(&native, limits).is_err());
    assert!(litchi_pptx::opened::Patch::identity_retained_bytes(&native, limits).unwrap() > 0);
    for file in owners(&bytes) {
        for (p, k) in [("/", "author"), ("/slide[8]/shape[1]", "height")] {
            let v = reported(&file, p, k);
            let set = || props! {Key::wire(k)=>v.as_str()};
            assert!(file.set(p, set()).unwrap().to_bytes().unwrap() == bytes);
            let edit = |limit| {
                file.edit_with_options(
                    EditOptions::new().semantic_limits(
                        SemanticLimits::builder()
                            .max_snapshot_bytes(limit)
                            .unwrap()
                            .build()
                            .unwrap(),
                    ),
                    |tx| {
                        tx.set(p, set())?;
                        Ok(())
                    },
                )
            };
            let commit = edit(1_000_000).unwrap();
            assert!(!commit.diagnostics().changed());
            assert!(commit.file().to_bytes().unwrap() == bytes);
            let size = commit.diagnostics().snapshot_bytes();
            assert!(size > 1);
            assert!(edit(size - 1).is_err());
            assert!(edit(size).is_ok());
        }
    }
}

#[test]
fn unchanged_and_changed_typefaces_obey_the_same_combined_limit() {
    for file in owners(&fixture("ooxml/pptx/shapes.pptx")) {
        let seeded = file
            .set(RUN, props! {Key::wire("font.ea")=>"A".repeat(128)})
            .unwrap();
        for face in ["A", "B"] {
            for reverse in [false, true] {
                for n in [128, 191, 192, 193] {
                    let opts = EditOptions::new().semantic_limits(
                        SemanticLimits::builder()
                            .max_staged_bytes(n)
                            .unwrap()
                            .build()
                            .unwrap(),
                    );
                    let mut fields = [("font.ea", face.repeat(128)), ("bold", "true".to_owned())];
                    if reverse {
                        fields.reverse();
                    }
                    let mut properties = Props::new();
                    for (k, v) in fields {
                        properties = properties.with(Key::wire(k), v);
                    }
                    let result = seeded.edit_with_options(opts, |tx| {
                        tx.set(RUN, properties)?;
                        Ok(())
                    });
                    assert_eq!(result.is_ok(), n >= 192, "face {face}, limit {n}");
                    if let Ok(commit) = result {
                        assert_eq!(reported(commit.file(), RUN, "bold"), "true");
                    }
                }
            }
        }
    }
}

#[test]
fn established_shape_and_frame_reports_are_stable_and_reapply_losslessly() {
    for (deck, path, keys) in [
        (
            "poi/test-data/slideshow/45545_Comment.pptx",
            "/slide[1]/shape[3]",
            vec![("font", "Times New Roman")],
        ),
        (
            "poi/test-data/slideshow/45545_Comment.pptx",
            "/slide[9]/shape[2]",
            vec![("align", "center"), ("list", "none"), ("size", "48pt")],
        ),
        (
            "ooxml/pptx/SmartArt.pptx",
            "/slide[1]/smartart[1]",
            vec![("y", "2cm")],
        ),
    ] {
        let bytes = fixture(deck);
        for f in owners(&bytes) {
            for &(key, expected) in &keys {
                assert_eq!(reported(&f, path, key), expected);
                assert!(
                    f.set(path, props! {Key::wire(key)=>expected})
                        .unwrap()
                        .to_bytes()
                        .unwrap()
                        == bytes
                );
            }
        }
    }
}

#[test]
fn a_cell_with_luminance_modifiers_reports_the_original_scheme() {
    let bytes = fixture("ooxml/pptx/shapes.pptx");
    let path = "/slide[4]/table[1]/tr[1]/tc[1]";
    for file in owners(&bytes) {
        let fill = reported(&file, path, "fill");
        assert_eq!(fill, "accent1");
        assert!(
            file.set(path, props! {Key::wire("fill")=>fill})
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes
        );
    }
}

fn declaration(input: &[u8], part: &str, binding: &str) -> Vec<u8> {
    rewrite(input, |name, xml| {
        if name != part {
            return None;
        }
        let start = xml.find("?>").map_or(0, |p| p + 2);
        let root = start + xml[start..].find('<').unwrap();
        let at = root + xml[root..].find([' ', '>', '\n', '\r']).unwrap();
        let mut out = xml.to_owned();
        out.insert_str(at, &format!(" {binding}"));
        Some(out)
    })
}

#[test]
fn standalone_xml_keeps_the_original_namespace_escaping() {
    use litchi_core::OwnedSource;
    use std::sync::Arc;
    for escaped in ["&amp;", "&#x26;"] {
        let binding = format!(r#"xmlns:u="urn:{escaped}identity;""#);
        let bytes = declaration(
            &fixture("ooxml/pptx/shapes.pptx"),
            "ppt/slides/slide1.xml",
            &binding,
        );
        let pres =
            litchi_pptx::SourceBackedPresentation::from_read_at(Arc::new(OwnedSource::new(bytes)))
                .unwrap();
        let slide = pres.slides().next().unwrap();
        let scene = slide.scene().unwrap();
        let xml = scene.views().next().unwrap().self_contained_xml().unwrap();
        assert!(std::str::from_utf8(&xml).unwrap().contains(&binding));
        let mut reader = quick_xml::Reader::from_reader(xml.as_ref());
        let quick_xml::events::Event::Start(root) = reader.read_event().unwrap() else {
            panic!()
        };
        assert_eq!(
            root.try_get_attribute("xmlns:u")
                .unwrap()
                .unwrap()
                .decoded_and_normalized_value(quick_xml::XmlVersion::Implicit1_0, root.decoder())
                .unwrap(),
            "urn:&identity;"
        );
    }
}

#[test]
fn namespace_spelling_does_not_change_document_attribute_validation() {
    let bytes = fixture("ooxml/pptx/shapes.pptx");
    let encoded = rewrite(&bytes, |name, xml| {
        (name.starts_with("ppt/slides/slide") && name.ends_with(".xml"))
            .then(|| xml.replace("drawingml/2006/main", "drawingml/2006/ma&#x69;n"))
    });
    for file in owners(&encoded) {
        assert!(file.text().unwrap().trim().is_empty());
    }
    for part in ["ppt/presentation.xml", "[Content_Types].xml"] {
        for binding in [
            r#"xmlns:t="urn:1" xmlns:t="urn:2""#,
            r#"xmlns:t="urn:1" xmlns:t="urn:&#50;""#,
        ] {
            for file in owners(&declaration(&bytes, part, binding)) {
                assert_eq!(reported(&file, SHAPE, "name"), "TextBox 3");
            }
        }
    }
}

#[test]
fn ink_snapshot_retains_the_opc_overlay_error_on_an_unusable_declaration() {
    let bytes = declaration(
        &fixture("ooxml/pptx/shapes.pptx"),
        "[Content_Types].xml",
        r#"xmlns:unused="urn:&missing;""#,
    );
    let package = litchi_pptx::Package::from_bytes(&bytes).unwrap();
    let presentation = package.presentation().unwrap();
    for result in [package.ink_actions(), presentation.ink_actions()] {
        assert!(
            matches!(
                result,
                Err(litchi_pptx::Error::Opc(
                    litchi_opc::OpcError::SourceBackedOverlayUnavailable { .. }
                ))
            ),
            "{result:?}"
        );
    }
}

#[test]
fn public_theme_errors_are_preserved_in_both_readers() {
    for name in [
        "ooxml/pptx/sample.pptx",
        "poi/test-data/slideshow/45545_Comment.pptx",
    ] {
        let bytes = fixture(name);
        let package = litchi_pptx::Package::from_bytes(&bytes).unwrap();
        assert!(package.theme().is_err());
        let src = litchi_pptx::SourceBackedPresentation::from_read_at(std::sync::Arc::new(
            litchi_core::OwnedSource::new(bytes.clone()),
        ))
        .unwrap();
        assert!(src.theme().is_err());
        for f in owners(&bytes) {
            assert_eq!(f.get("/theme").err().unwrap().code(), Code::InvalidValue);
        }
    }
}

#[test]
fn public_colors_keep_their_original_projection_and_preserve_native_paint() {
    let source = fixture("ooxml/pptx/shapes.pptx");
    for transform in [
        r#"<a:alpha val="100000"/>"#,
        r#"<a:alphaMod val="50000"/>"#,
        r#"<a:alphaOff val="-1000"/>"#,
    ] {
        let paint = format!(
            r#"<a:solidFill><a:srgbClr val="FF0000">{transform}</a:srgbClr></a:solidFill>"#
        );
        let bytes = rewrite(&source, |part, xml| {
            (part == "ppt/slides/slide1.xml").then(|| {
                xml.replacen("<a:noFill/>", &format!("{paint}<a:ln>{paint}</a:ln>"), 1)
                    .replacen(
                        r#"<a:rPr lang="en-US" dirty="0" smtClean="0"/>"#,
                        &format!("<a:rPr>{paint}</a:rPr>"),
                        1,
                    )
            })
        });
        for file in owners(&bytes) {
            for (path, key) in [
                (SHAPE, "fill"),
                (SHAPE, "line"),
                (SHAPE, "color"),
                (RUN, "color"),
            ] {
                let color = reported(&file, path, key);
                assert_eq!(color, "#FF0000");
                let edited = file.set(path, props! {Key::wire(key)=>color}).unwrap();
                assert!(edited.to_bytes().unwrap() == bytes);
            }
        }
    }
}

fn pair<'a>(fields: [(&'a str, &'a str); 2], reverse: bool) -> Props<'a> {
    let mut entries = fields;
    if reverse {
        entries.reverse();
    }
    let mut props = Props::new();
    for (key, value) in entries {
        props = props.with(Key::wire(key), value);
    }
    props
}

#[test]
fn link_changes_retain_an_explicitly_repeated_tooltip() {
    for (name, path) in [
        ("ooxml/pptx/shapes.pptx", SHAPE),
        ("ooxml/pptx/shapes.pptx", RUN),
        ("ooxml/pptx/shapes.pptx", PICTURE),
        (
            "poi/test-data/slideshow/45545_Comment.pptx",
            "/slide[1]/placeholder[1]",
        ),
        (
            "microsoft-office/powerpoint/powerpoint-visual-objects.pptx",
            "/slide[5]/group[1]",
        ),
    ] {
        for (mode, file) in [SourceMode::Auto, SourceMode::Eager]
            .into_iter()
            .zip(owners(&fixture(name)))
        {
            let seeded = file
                .set(
                    path,
                    pair(
                        [("link", "https://example.org/old"), ("tooltip", "Keep")],
                        false,
                    ),
                )
                .unwrap();
            let source = seeded.to_bytes().unwrap();
            let file = open_bytes_with(source, &OpenOptions::new().source_mode(mode)).unwrap();
            for reverse in [false, true] {
                let props = pair(
                    [("link", "https://example.org/new"), ("tooltip", "Keep")],
                    reverse,
                );
                let direct = file.set(path, props.clone()).unwrap();
                let mut item = BatchItem::new("set");
                item.path = Some(path.into());
                item.props = Some(props);
                let batch = file.batch([item], BatchMode::Atomic).unwrap();
                for output in [&direct, batch.file()] {
                    let saved = open_bytes_with(
                        output.to_bytes().unwrap(),
                        &OpenOptions::new().source_mode(mode),
                    )
                    .unwrap();
                    assert_eq!(reported(&saved, path, "link"), "https://example.org/new");
                    assert_eq!(reported(&saved, path, "tooltip"), "Keep");
                }
            }
        }
    }
}

fn check_conflict(file: &File, path: &str, fields: [(&str, &str); 2], code: Code) {
    let original = file.to_bytes().unwrap();
    for reverse in [false, true] {
        let props = pair(fields, reverse);
        assert_eq!(file.set(path, props.clone()).err().unwrap().code(), code);
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(props);
        assert_eq!(
            file.batch([item], BatchMode::Atomic).err().unwrap().code(),
            code
        );
        assert!(file.to_bytes().unwrap() == original);
    }
}

#[test]
fn notes_cannot_replace_a_slide_property_assignment() {
    for file in owners(&fixture("poi/test-data/slideshow/45545_Comment.pptx")) {
        let file = file
            .set("/slide[1]", props! {Key::wire("name")=>"Review"})
            .unwrap();
        check_conflict(
            &file,
            "/slide[1]",
            [("name", "Review"), ("notes", "Changed")],
            Code::UnsupportedProperty,
        );
    }
}

#[cfg(feature = "equation")]
#[test]
fn equation_sources_remain_exclusive_on_reapplication() {
    let path = "/slide[2]/equation[1]";
    for f in owners(&fixture(
        "microsoft-office/powerpoint/powerpoint-fonts-math-handout.pptx",
    )) {
        let omml = reported(&f, path, "omml");
        check_conflict(
            &f,
            path,
            [("omml", &omml), ("latex", "x+y")],
            Code::InvalidArgument,
        );
        check_conflict(
            &f,
            path,
            [("omml", &omml), ("mtef", "AAAA")],
            Code::InvalidArgument,
        );
    }
}

#[test]
fn hyperlink_enumeration_retains_both_destinations() {
    let bytes = fixture("microsoft-office/powerpoint/powerpoint-navigation-review.pptx");
    for _ in 0..8 {
        let package = litchi_pptx::Package::from_bytes(&bytes).unwrap();
        let links = package.presentation().unwrap().hyperlinks().unwrap();
        let mut urls: Vec<_> = links
            .iter()
            .filter(|(slide, _)| *slide == 1)
            .map(|(_, link)| link.target())
            .collect();
        urls.sort_unstable();
        assert!(urls[0].starts_with("https://example.com/"));
        assert!(urls[1].starts_with("mailto:fixture@example.com"));
    }
}

fn edit_at_limit(file: &File, path: &str, props: Props<'_>, n: usize) -> litchi_ops::Result<()> {
    let limits = SemanticLimits::builder().max_staged_bytes(n)?.build()?;
    file.edit_with_options(EditOptions::new().semantic_limits(limits), |tx| {
        tx.set(path, props)?;
        Ok(())
    })
    .map(|_| ())
}

fn exact_boundary(file: &File, path: &str, fields: [(&str, &str); 2], cost: usize) {
    for reverse in [false, true] {
        let below = edit_at_limit(file, path, pair(fields, reverse), cost - 1);
        assert_eq!(
            below.err().map(|e| e.code()),
            Some(Code::LimitExceeded),
            "{path} {} {} below {cost}",
            fields[0].0,
            fields[1].0
        );
        edit_at_limit(file, path, pair(fields, reverse), cost)
            .unwrap_or_else(|e| panic!("{path} {} {} at {cost}: {e}", fields[0].0, fields[1].0));
    }
}

#[test]
fn all_writers_share_one_staging_budget_in_both_property_orders() {
    let a = "A".repeat(128);
    let b = "B".repeat(128);
    let frame = size_of::<(usize, litchi_core::Position, Option<(i64, i64, i64, i64)>)>();
    let shape = 2 * size_of::<usize>();
    let table = "/slide[1]/table[1]";
    let url = "https://example.org/new";
    for file in owners(&fixture("ooxml/pptx/shapes.pptx")) {
        for (p, key, second, cost) in [
            (SHAPE, "name", "alt", frame + 256),
            (SHAPE, "font.latin", "text", shape + 64 + 256),
            (SHAPE, "alt", "font.cs", frame + shape + 64 + 256),
            (RUN, "font.ea", "font.cs", 64 + 256),
            (CELL, "font", "text", 64 + 256),
            ("/theme", "headingFont", "bodyFont", 256),
        ] {
            exact_boundary(&file, p, [(key, &a), (second, &b)], cost);
            let same = file.set(p, props! {Key::wire(key)=>a.as_str()}).unwrap();
            exact_boundary(&same, p, [(key, &a), (second, &b)], cost);
        }
        exact_boundary(
            &file,
            table,
            [("name", &a), ("colWidths", "1in,1in,1in")],
            128 + 3 * size_of::<i64>(),
        );
        exact_boundary(
            &file,
            table,
            [("alt", &a), ("style", "medium2-accent1")],
            frame + 128 + "medium2-accent1".len(),
        );
        exact_boundary(
            &file,
            SHAPE,
            [("link", url), ("tooltip", &a)],
            url.len() + 128,
        );
        exact_boundary(
            &file,
            SHAPE,
            [("link", url), ("font.latin", &a)],
            url.len() + 128 + 64 + shape,
        );
        // Calibrate the platform-sized metadata descriptor on a single
        // property. A second owner must charge its full independent payload.
        let mut low = 1;
        let mut high = 1024;
        while low < high {
            let mid = (low + high) / 2;
            if edit_at_limit(
                &file,
                "/",
                Props::new().with(Key::wire("title"), a.as_str()),
                mid,
            )
            .is_ok()
            {
                high = mid;
            } else {
                low = mid + 1;
            }
        }
        assert!((128..1024).contains(&low));
        exact_boundary(&file, "/", [("title", &a), ("subject", &b)], low + 128);
        exact_boundary(
            &file,
            "/",
            [("title", &a), ("theme.font.major.latin", &b)],
            low + 128,
        );
    }
}

#[test]
fn a_referenced_row_namespace_cannot_publish_a_different_table() {
    let binding = r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n""#;
    let bytes = rewrite(&fixture("ooxml/pptx/shapes.pptx"), |part, xml| {
        (part == "ppt/slides/slide1.xml")
            .then(|| xml.replacen("<a:tr ", &format!("<a:tr {binding} "), 1))
    });
    for file in owners(&bytes) {
        // A row invisible to navigation is refused before compaction.
        let err = file
            .set("/slide[1]/table[1]", props! {Key::wire("rowHeight")=>"1in"})
            .unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert!(file.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn a_malformed_theme_preserves_root_metadata_and_the_theme_error() {
    let bytes = fixture("ooxml/pptx/shapes.pptx");
    for declaration_text in [
        r#"xmlns:t="urn:1" xmlns:t="urn:&#50;""#,
        r#"xmlns:u="urn:&#49;" custom="a" custom="b""#,
    ] {
        let changed = declaration(&bytes, "ppt/theme/theme1.xml", declaration_text);
        for (a, b) in owners(&bytes).zip(owners(&changed)) {
            assert_eq!(b.get("/theme").err().unwrap().code(), Code::CorruptFile);
            for key in ["author", "slideWidth", "slideHeight"] {
                assert_eq!(reported(&a, "/", key), reported(&b, "/", key));
            }
        }
    }
}

fn addressed_siblings(tag: &str, uri: &str, last: bool) -> Vec<u8> {
    let declaration =
        format!(r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/{uri}""#);
    rewrite(&fixture("ooxml/pptx/shapes.pptx"), |name, xml| {
        if name != "ppt/slides/slide1.xml" {
            return None;
        }
        let opening = format!("<a:{tag}");
        let pos = xml
            .find(&format!(
                "{opening}{}",
                if matches!(tag, "tr" | "gridCol") {
                    " "
                } else {
                    ">"
                }
            ))
            .unwrap();
        let mut result = xml.to_owned();
        if matches!(tag, "p" | "r") {
            let run = r#"<a:r><a:rPr lang="de-DE"/><a:t>First</a:t></a:r>"#;
            let extra = if tag == "p" {
                format!("<a:p>{run}</a:p>")
            } else {
                run.to_owned()
            };
            let end = format!("</a:{tag}>");
            let at = if last {
                pos + xml[pos..].find(&end).unwrap() + end.len()
            } else {
                pos
            };
            result.insert_str(
                at,
                &extra.replacen(&opening, &format!("{opening} {declaration}"), 1),
            );
        } else {
            let offset = if last {
                let suffix = &xml[pos + opening.len()..];
                pos + opening.len()
                    + suffix
                        .find(&format!("{opening}{}", if tag == "tc" { ">" } else { " " }))
                        .unwrap()
            } else {
                pos
            };
            result.insert_str(offset + opening.len(), &format!(" {declaration}"));
        }
        // Exercise both a redeclared conventional prefix and a locally
        // introduced alias. Descendants keep their own inherited bindings.
        if uri == "ma&#105;n" {
            let from = format!("{opening} {declaration}");
            let start = result.find(&from).unwrap();
            result.replace_range(
                start..start + from.len(),
                &from.replace("a:", "q:").replace("xmlns:a=", "xmlns:q="),
            );
            if tag != "gridCol" {
                let end_tag = format!("</a:{tag}>");
                let end = start + result[start..].find(&end_tag).unwrap();
                result.replace_range(end..end + end_tag.len(), &format!("</q:{tag}>"));
            }
        }
        Some(result)
    })
}

fn refuses_position(file: &File, path: &str, props: Option<Props<'_>>) {
    let before = file.to_bytes().unwrap();
    let result = match &props {
        Some(props) => file.set(path, props.clone()),
        None => file.remove(path),
    };
    assert_eq!(
        result.err().map(|e| e.code()),
        Some(Code::UnsupportedCapability),
        "{path}"
    );
    let mut item = BatchItem::new(if props.is_some() { "set" } else { "remove" });
    item.path = Some(path.into());
    item.props = props;
    assert_eq!(
        file.batch([item], BatchMode::Atomic)
            .err()
            .map(|e| e.code()),
        Some(Code::UnsupportedCapability),
        "{path}"
    );
    assert!(before == file.to_bytes().unwrap());
}

#[test]
fn table_positions_require_the_entire_physical_list_to_agree() {
    for uri in ["ma&#x69;n", "ma&#105;n"] {
        for last in [false, true] {
            for tag in ["tr", "tc", "gridCol"] {
                let bytes = addressed_siblings(tag, uri, last);
                for file in owners(&bytes) {
                    let row = "/slide[1]/table[1]/tr[1]";
                    let col = "/slide[1]/table[1]/col[1]";
                    if tag != "gridCol" {
                        for (key, value) in [
                            ("text", "Updated"),
                            ("fill", "0088FF"),
                            ("border.left", "3pt solid 00FF00"),
                            ("padding.left", "4pt"),
                        ] {
                            refuses_position(
                                &file,
                                CELL,
                                Some(Props::new().with(Key::wire(key), value)),
                            );
                        }
                    }
                    if tag == "tr" {
                        refuses_position(
                            &file,
                            row,
                            Some(Props::new().with(Key::wire("height"), "21pt")),
                        );
                        refuses_position(&file, row, None);
                    } else {
                        refuses_position(
                            &file,
                            col,
                            Some(Props::new().with(Key::wire("width"), "21pt")),
                        );
                        refuses_position(&file, col, None);
                    }
                }
            }
        }
    }
}

#[test]
fn text_edits_count_siblings_bound_through_a_reference() {
    const KEPT: &str = r#"rPr lang="en-US" dirty="0" smtClean="0"/><a:t>Learning PPTX</a:t>"#;
    let paragraph = "/slide[1]/shape[1]/paragraph[1]";
    for tag in ["p", "r"] {
        for uri in ["ma&#x69;n", "ma&#105;n"] {
            for last in [false, true] {
                let bytes = addressed_siblings(tag, uri, last);
                for file in owners(&bytes) {
                    assert_eq!(reported(&file, RUN, "lang"), "en-US");
                    if !last {
                        // A paragraph or run bound through the reference
                        // comes first for a reader that decodes it, as
                        // main's writer counts it: the edit reaches it.
                        for (key, value, written) in [
                            ("text", "Updated", r#"rPr lang="de-DE"/><a:t>Updated</a:t>"#),
                            (
                                "bold",
                                "true",
                                r#"rPr lang="de-DE" b="1"/><a:t>First</a:t>"#,
                            ),
                            ("lang", "fr-CA", r#"rPr lang="fr-CA"/><a:t>First</a:t>"#),
                        ] {
                            let edited = file
                                .set(RUN, Props::new().with(Key::wire(key), value))
                                .unwrap();
                            let xml = property_guards::slide_xml(&edited.to_bytes().unwrap());
                            assert!(xml.contains(written), "{key} {xml}");
                            assert!(xml.contains(KEPT), "{key} {xml}");
                            assert!(xml.contains(uri), "{key} {xml}");
                        }
                    }
                    let linked = [("text", "Updated"), ("link", "https://example.org/r")];
                    if !last {
                        check_conflict(&file, RUN, linked, Code::UnsupportedCapability);
                    } else {
                        // Compaction keeps the later sibling's binding as
                        // spelled, so it stays outside the edit.
                        for reverse in [false, true] {
                            let edited = file.set(RUN, pair(linked, reverse)).unwrap();
                            let mut zip =
                                zip::ZipArchive::new(Cursor::new(edited.to_bytes().unwrap()))
                                    .unwrap();
                            let mut xml = String::new();
                            zip.by_name("ppt/slides/slide1.xml")
                                .unwrap()
                                .read_to_string(&mut xml)
                                .unwrap();
                            let (first, later) = xml.split_once("</a:r>").unwrap();
                            assert!(first.contains("Updated") && first.contains("hlinkClick"));
                            assert!(later.contains(uri), "{later}");
                            assert!(
                                later.contains(r#"lang="de-DE"/><a:t>First</a:t>"#),
                                "{later}"
                            );
                        }
                    }
                    refuses_position(&file, RUN, None);
                    if tag == "p" {
                        if !last {
                            let edited = file
                                .set(paragraph, Props::new().with(Key::wire("align"), "center"))
                                .unwrap();
                            let xml = property_guards::slide_xml(&edited.to_bytes().unwrap());
                            assert!(
                                xml.contains(r#"pPr algn="ctr"/><a:r><a:rPr lang="de-DE"/>"#),
                                "{xml}"
                            );
                        }
                        refuses_position(&file, paragraph, None);
                    }
                }
            }
        }
    }
}

#[test]
fn a_mixed_run_change_shares_one_physical_range() {
    let bytes = addressed_siblings("r", "main", false);
    for file in owners(&bytes) {
        for reverse in [false, true] {
            let props = pair(
                [("text", "Updated"), ("link", "https://example.org/r")],
                reverse,
            );
            let mut item = BatchItem::new("set");
            item.path = Some(RUN.into());
            item.props = Some(props.clone());
            let direct = file.set(RUN, props).unwrap();
            let batch = file.batch([item], BatchMode::Atomic).unwrap();
            for saved in [&direct, batch.file()] {
                let raw = saved.to_bytes().unwrap();
                let mut zip = zip::ZipArchive::new(Cursor::new(raw)).unwrap();
                let mut xml = String::new();
                zip.by_name("ppt/slides/slide1.xml")
                    .unwrap()
                    .read_to_string(&mut xml)
                    .unwrap();
                let mut runs = xml.split("</a:r>");
                let changed = runs.next().unwrap();
                assert!(
                    changed.contains("Updated")
                        && changed.contains("hlinkClick")
                        && changed.contains("de-DE")
                );
                let unchanged = runs.next().unwrap();
                assert!(unchanged.contains("Learning PPTX") && !unchanged.contains("hlinkClick"));
            }
        }
    }
}

#[test]
fn insertions_reserve_one_budget_for_all_fields_and_decoded_bytes() {
    use base64::Engine as _;
    use litchi_ops::NewNode;
    let a = "A".repeat(128);
    let b = "B".repeat(128);
    let alt = "C".repeat(4096);
    let mut image = Vec::new();
    zip::ZipArchive::new(Cursor::new(fixture("ooxml/pptx/shapes.pptx")))
        .unwrap()
        .by_name("ppt/media/image1.jpg")
        .unwrap()
        .read_to_end(&mut image)
        .unwrap();
    assert_eq!(image.len(), 11_988);
    let src = format!(
        "data:image/jpeg;base64,{}",
        base64::engine::general_purpose::STANDARD.encode(&image)
    );
    let url = "https://example.org/r";
    let para = "/slide[1]/shape[1]/paragraph[1]";
    let slide = "/slide[1]";
    for file in owners(&fixture("ooxml/pptx/shapes.pptx")) {
        let original = file.to_bytes().unwrap();
        for (path, kind, fields, cost) in [
            (
                para,
                "run",
                vec![("text", a.as_str()), ("font.ea", b.as_str())],
                128 + 128 + 64,
            ),
            (
                SHAPE,
                "paragraph",
                vec![("text", &a), ("font", &b)],
                128 + 128 + 64,
            ),
            (
                slide,
                "shape",
                vec![
                    ("width", "2in"),
                    ("height", "1in"),
                    ("text", &a),
                    ("font.ea", &a),
                    ("font.cs", &b),
                ],
                32 + 384 + 64,
            ),
            (
                slide,
                "shape",
                vec![
                    ("width", "2in"),
                    ("height", "1in"),
                    ("text", &a),
                    ("link", url),
                    ("tooltip", &b),
                ],
                32 + 256 + url.len(),
            ),
            (
                slide,
                "picture",
                vec![("src", &src), ("alt", &alt), ("cropLeft", "10")],
                image.len() + 32 + 4096 + 64,
            ),
            (
                slide,
                "picture",
                vec![("src", &src), ("name", &a), ("alt", &b), ("link", url)],
                image.len() + 32 + 256 + url.len(),
            ),
        ] {
            for reverse in [false, true] {
                let mut ordered = fields.clone();
                if reverse {
                    ordered.reverse();
                }
                for limit in [cost - 1, cost] {
                    let node = ordered.iter().fold(NewNode::wire(kind), |n, &(key, v)| {
                        n.prop(Key::wire(key), v)
                    });
                    let options = EditOptions::new().semantic_limits(
                        SemanticLimits::builder()
                            .max_staged_bytes(limit)
                            .unwrap()
                            .build()
                            .unwrap(),
                    );
                    let added = file.edit_with_options(options, |tx| tx.add(path, node));
                    if limit < cost {
                        assert_eq!(
                            added.err().map(|e| e.code()),
                            Some(Code::LimitExceeded),
                            "{kind} at {limit}"
                        );
                    } else {
                        let committed = added.unwrap_or_else(|e| panic!("{kind} at {limit}: {e}"));
                        assert!(committed.diagnostics().changed());
                        assert!(
                            committed
                                .file()
                                .get(committed.value().to_string().as_str())
                                .is_ok()
                        );
                    }
                    assert!(file.to_bytes().unwrap() == original);
                }
            }
        }
    }
}

fn add_request<'a>(
    kind: &'a str,
    fields: &[(&'a str, &'a str)],
    parent: &'a str,
) -> (litchi_ops::NewNode<'a>, BatchItem<'a>) {
    let mut properties = Props::new();
    for &(name, value) in fields {
        properties = properties.with(Key::wire(name), value);
    }
    let mut item = BatchItem::new("add");
    item.parent = Some(parent.into());
    item.kind = Some(kind.into());
    item.props = Some(properties.clone());
    (
        litchi_ops::NewNode::wire(kind)
            .with_props(properties)
            .unwrap(),
        item,
    )
}

const PICTURE_DATA: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAYAAAB/qH1jAAAAEklEQVR4nGP4z8DwHxkzoAsAAA8hD/EEN8afAAAAAElFTkSuQmCC";

#[test]
fn drawing_additions_keep_their_own_identity_at_the_shape_tree_boundary() {
    let mut kinds = vec![
        (
            "picture",
            vec![
                ("src", PICTURE_DATA),
                ("alt", "Inserted"),
                ("cropLeft", "10"),
            ],
        ),
        (
            "table",
            vec![
                ("data", "A,B;C,D"),
                ("name", "Inserted"),
                ("style", "medium2-accent2"),
            ],
        ),
        (
            "shape",
            vec![
                ("text", "Inserted"),
                ("width", "2in"),
                ("height", "1in"),
                ("lang", "fr-CA"),
                ("rotation", "25"),
            ],
        ),
        (
            "shape",
            vec![
                ("text", "Inserted"),
                ("width", "2in"),
                ("height", "1in"),
                ("rotation", "25"),
            ],
        ),
        (
            "placeholder",
            vec![("phType", "body"), ("text", "Inserted")],
        ),
        ("smartart", vec![("text", "Plan\nBuild\nShip")]),
        (
            "chart",
            vec![
                ("chartType", "column"),
                ("categories", "Q1,Q2"),
                ("data", "Sales:1,2"),
            ],
        ),
        (
            "video",
            vec![
                (
                    "src",
                    "data:video/mp4;base64,AAAAGGZ0eXBtcDQyAAAAAG1wNDJpc29t",
                ),
                ("poster", PICTURE_DATA),
            ],
        ),
        (
            "audio",
            vec![
                ("src", "data:audio/mpeg;base64,SUQzAwAAAAAAAA=="),
                ("poster", PICTURE_DATA),
            ],
        ),
    ];
    if cfg!(feature = "equation") {
        kinds.push(("equation", vec![("latex", "x+y")]));
    }
    for ext in [
        r#"<p:extLst/>"#,
        r#"<q:extLst xmlns:q="http://schemas.openxmlformats.org/presentationml/2006/ma&#x69;n"/>"#,
    ] {
        for early in [true, false] {
            let bytes = rewrite(&fixture("ooxml/pptx/shapes.pptx"), |part, xml| {
                if part != "ppt/slides/slide1.xml" {
                    return None;
                }
                let before = if early { "<p:sp>" } else { "</p:spTree>" };
                Some(xml.replacen(before, &format!("{ext}{before}"), 1))
            });
            for file in owners(&bytes) {
                for (kind, fields) in &kinds {
                    let (node, item) = add_request(kind, fields, "/slide[1]");
                    let direct = file.add("/slide[1]", node);
                    let batch = file.batch([item], BatchMode::Atomic);
                    if early && direct.is_err() {
                        for result in [direct.err(), batch.err()] {
                            let e = result.expect("direct and atomic insertion disagree");
                            assert!(
                                matches!(e.code(), Code::UnsupportedCapability | Code::CorruptFile),
                                "{kind}: {e}"
                            );
                        }
                    } else {
                        let added = direct.unwrap_or_else(|e| panic!("{kind} {ext}: {e}"));
                        let path = added.path.to_string();
                        let batch = batch.unwrap_or_else(|e| panic!("atomic {kind} {ext}: {e}"));
                        for result in [&added.file, batch.file()] {
                            let saved = litchi_ops::open_bytes(result.to_bytes().unwrap()).unwrap();
                            let _ = saved
                                .get(path.as_str())
                                .unwrap_or_else(|e| panic!("{path}: {e}"));
                            let key = match *kind {
                                "picture" => Some(("alt", "Inserted")),
                                "table" => Some(("name", "Inserted")),
                                "shape" => Some(("rotation", "25")),
                                _ => None,
                            };
                            if let Some((key, value)) = key {
                                assert_eq!(reported(&saved, path.as_str(), key), value);
                            }
                            for (original, name) in [("shape", "TextBox 3"), ("table", "Table 2")] {
                                let first = format!("/slide[1]/{original}[1]");
                                let old = if path == first
                                    || (early && *kind == "equation" && original == "shape")
                                {
                                    format!("/slide[1]/{original}[2]")
                                } else {
                                    first
                                };
                                assert_eq!(reported(&saved, &old, "name"), name, "{kind} {path}");
                            }
                        }
                    }
                    assert!(file.to_bytes().unwrap() == bytes);
                }
            }
        }
    }
}

#[test]
fn table_insertion_never_renames_the_previous_table() {
    for ext in [
        r#"<p:extLst/>"#,
        r#"<q:extLst xmlns:q="http://schemas.openxmlformats.org/presentationml/2006/ma&#105;n"/>"#,
    ] {
        let bytes = rewrite(&fixture("ooxml/pptx/shapes.pptx"), |part, xml| {
            (part == "ppt/slides/slide4.xml")
                .then(|| xml.replacen("<p:graphicFrame>", &format!("{ext}<p:graphicFrame>"), 1))
        });
        for file in owners(&bytes) {
            let (node, item) = add_request(
                "table",
                &[
                    ("data", "A,B;C,D"),
                    ("name", "Inserted"),
                    ("style", "medium2-accent2"),
                ],
                "/slide[4]",
            );
            let added = file.add("/slide[4]", node).unwrap();
            let batch = file.batch([item], BatchMode::Atomic).unwrap();
            assert_eq!(added.path.to_string(), "/slide[4]/table[1]");
            let original = reported(&file, "/slide[4]/table[1]", "name");
            for result in [&added.file, batch.file()] {
                let saved = litchi_ops::open_bytes(result.to_bytes().unwrap()).unwrap();
                assert_eq!(reported(&saved, "/slide[4]/table[1]", "name"), "Inserted");
                assert_eq!(reported(&saved, "/slide[4]/table[2]", "name"), original);
            }
            assert!(file.to_bytes().unwrap() == bytes);
        }
    }
}

#[test]
fn child_additions_reject_ambiguous_slots_and_preserve_the_original() {
    for (tag, kind, parent) in [
        ("p", "paragraph", SHAPE),
        ("r", "run", "/slide[1]/shape[1]/paragraph[1]"),
        ("tr", "tr", "/slide[1]/table[1]"),
        ("gridCol", "col", "/slide[1]/table[1]"),
    ] {
        for spelling in ["ma&#105;n", "ma&#x69;n"] {
            let rebound = addressed_siblings(tag, spelling, false);
            let early = rewrite(&fixture("ooxml/pptx/shapes.pptx"), |part, xml| {
                let start = format!(
                    "<a:{tag}{}",
                    if matches!(tag, "tr" | "gridCol") {
                        " "
                    } else {
                        ">"
                    }
                );
                (part=="ppt/slides/slide1.xml").then(||xml.replacen(&start,&format!(r#"<q:extLst xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/{spelling}"/>{start}"#),1))
            });
            for bytes in [rebound, early] {
                for file in owners(&bytes) {
                    let (node, item) = add_request(kind, &[], parent);
                    let direct = file.add(parent, node);
                    let batch = file.batch([item], BatchMode::Atomic);
                    assert!(direct.is_err() && batch.is_err(), "{kind} {spelling}");
                    assert!(file.to_bytes().unwrap() == bytes);
                }
            }
        }
    }
}

#[test]
fn insertions_account_for_frame_and_payload_before_publication() {
    use base64::Engine as _;
    let name = "N".repeat(128);
    let data = "D".repeat(128);
    let style = "medium2-accent2";
    let audio = "data:audio/mpeg;base64,SUQzAwAAAAAAAA==";
    let payload = |src: &str| {
        base64::engine::general_purpose::STANDARD
            .decode(src.split_once(',').unwrap().1)
            .unwrap()
            .len()
    };
    let slide = "/slide[1]";
    let table = "/slide[1]/table[1]";
    let frame = size_of::<[i64; 4]>();
    let bytes = fixture("ooxml/pptx/shapes.pptx");
    for file in owners(&bytes) {
        for (parent, kind, fields, expected) in [
            (
                slide,
                "table",
                vec![
                    ("width", "2in"),
                    ("height", "1in"),
                    ("style", style),
                    ("name", name.as_str()),
                ],
                frame + name.len() + style.len(),
            ),
            (
                slide,
                "table",
                vec![
                    ("data", data.as_str()),
                    ("name", &name),
                    ("style", style),
                    ("w", "2in"),
                    ("h", "1in"),
                ],
                frame + name.len() + data.len() + style.len(),
            ),
            (
                slide,
                "smartart",
                vec![("text", "A\nB"), ("name", &name)],
                frame + 3 + name.len(),
            ),
            (
                slide,
                "chart",
                vec![
                    ("chartType", "column"),
                    ("name", &name),
                    ("categories", "Q1,Q2"),
                    ("data", "Sales:1,2"),
                ],
                frame + 6 + name.len() + 5 + 9,
            ),
            (
                slide,
                "audio",
                vec![("src", audio), ("poster", PICTURE_DATA), ("name", &name)],
                frame + payload(audio) + payload(PICTURE_DATA) + name.len(),
            ),
            (
                table,
                "tr",
                vec![("height", "12pt"), ("c1", "one"), ("c2", "two")],
                size_of::<i64>() + 6,
            ),
            (
                table,
                "col",
                vec![("width", "1in"), ("text", "abc")],
                size_of::<i64>() + 6,
            ),
        ] {
            for reverse in [false, true] {
                let mut fields = fields.clone();
                if reverse {
                    fields.reverse();
                }
                for n in [1, expected - 1, expected] {
                    let options = EditOptions::new().semantic_limits(
                        SemanticLimits::builder()
                            .max_staged_bytes(n)
                            .unwrap()
                            .build()
                            .unwrap(),
                    );
                    let (node, _) = add_request(kind, &fields, parent);
                    let result = file.edit_with_options(options, |tx| tx.add(parent, node));
                    if n < expected {
                        assert_eq!(
                            result.err().map(|e| e.code()),
                            Some(Code::LimitExceeded),
                            "{kind} at {n}"
                        );
                    } else {
                        let added = result.unwrap_or_else(|e| panic!("{kind} at {n}: {e}"));
                        assert!(added.file().get(added.value().to_string().as_str()).is_ok());
                    }
                    assert!(file.to_bytes().unwrap() == bytes);
                }
            }
        }
    }
}

#[test]
fn extension_rows_and_cells_are_readable_but_cannot_redirect_an_edit() {
    for tag in ["tr", "tc"] {
        for wrap in ["<a:extLst><a:ext uri=\"urn:vendor\">", ""] {
            let bytes = rewrite(&fixture("ooxml/pptx/shapes.pptx"), |part, xml| {
                if part != "ppt/slides/slide1.xml" {
                    return None;
                }
                let open = format!("<a:{tag}");
                let start = xml.find(&open).unwrap();
                let close = format!("</a:{tag}>");
                let end = start + xml[start..].find(&close).unwrap() + close.len();
                let mut result = xml.to_owned();
                let wrapped = format!(
                    r#"{wrap}<v:payload xmlns:v="urn:vendor" xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/main">{}</v:payload>{}"#,
                    xml[start..end]
                        .replacen(&open, &format!("<q:{tag}"), 1)
                        .replace(&close, &format!("</q:{tag}>")),
                    if wrap.is_empty() {
                        ""
                    } else {
                        "</a:ext></a:extLst>"
                    }
                );
                result.replace_range(start..end, &wrapped);
                Some(result)
            });
            for file in owners(&bytes) {
                assert_eq!(
                    file.get(CELL).unwrap().view().text().unwrap().as_deref(),
                    Some("Column1")
                );
                for (name, value) in [
                    ("border.left", "3pt solid FF2200"),
                    ("text", "New"),
                    ("fill", "123456"),
                ] {
                    refuses_position(&file, CELL, Some(Props::new().with(Key::wire(name), value)));
                }
                if tag == "tr" {
                    let row = "/slide[1]/table[1]/tr[1]";
                    refuses_position(
                        &file,
                        row,
                        Some(Props::new().with(Key::wire("height"), "57pt")),
                    );
                    refuses_position(&file, row, None);
                }
                for kind in ["tr", "col"] {
                    let parent = "/slide[1]/table[1]";
                    let (node, item) = add_request(kind, &[], parent);
                    assert!(file.add(parent, node).is_err());
                    assert!(file.batch([item], BatchMode::Atomic).is_err());
                }
                assert!(file.to_bytes().unwrap() == bytes);
            }
        }
    }
}

#[test]
fn retained_typed_values_reserve_their_registry_spelling() {
    use base64::Engine as _;
    use litchi_ops::{NewNode, PropValue, tokens};
    let image = base64::engine::general_purpose::STANDARD
        .decode(PICTURE_DATA.split_once(',').unwrap().1)
        .unwrap()
        .len();
    let slide = "/slide[1]";
    let paragraph = "/slide[1]/shape[1]/paragraph[1]";
    let bytes = fixture("ooxml/pptx/shapes.pptx");
    for file in owners(&bytes) {
        for (kind, field, path, fixed, other) in [
            ("table", "name", slide, 32, vec![]),
            ("table", "data", slide, 32, vec![]),
            ("table", "name", slide, 35, vec![("data", "A,B")]),
            (
                "chart",
                "title",
                slide,
                52,
                vec![
                    ("chartType", "column"),
                    ("categories", "Q1,Q2"),
                    ("data", "Sales:1,2"),
                ],
            ),
            (
                "picture",
                "alt",
                slide,
                32 + image,
                vec![("src", PICTURE_DATA)],
            ),
            (
                "shape",
                "text",
                slide,
                32,
                vec![("width", "2in"), ("height", "1in")],
            ),
            ("placeholder", "text", slide, 36, vec![("phType", "body")]),
            ("smartart", "text", slide, 32, vec![]),
            ("run", "text", paragraph, 64, vec![]),
            ("paragraph", "text", SHAPE, 64, vec![]),
            ("paragraph", "font", SHAPE, 68, vec![("text", "Test")]),
            ("tr", "c1", "/slide[1]/table[1]", 8, vec![]),
            ("comment", "text", slide, 17, vec![("author", "R")]),
            (
                "media",
                "name",
                slide,
                42 + image,
                vec![
                    ("poster", PICTURE_DATA),
                    ("src", "data:audio/mpeg;base64,SUQzAwAAAAAAAA=="),
                ],
            ),
        ] {
            let typed = PropValue::from(1_234_567_890_123_456_789_i64);
            let spelling = typed.to_string();
            for value in [typed, PropValue::from(spelling.as_str())] {
                for n in [fixed, fixed + spelling.len() - 1, fixed + spelling.len()] {
                    let options = EditOptions::new().semantic_limits(
                        SemanticLimits::builder()
                            .max_staged_bytes(n)
                            .unwrap()
                            .build()
                            .unwrap(),
                    );
                    let mut node = NewNode::wire(kind);
                    for &(key, v) in &other {
                        node = node.prop(Key::wire(key), v);
                    }
                    let node = node.prop(Key::wire(field), value.clone());
                    let result = file.edit_with_options(options, |tx| tx.add(path, node));
                    if n == fixed + spelling.len() {
                        let commit =
                            result.unwrap_or_else(|e| panic!("{kind}.{field} at {n}: {e}"));
                        assert!(
                            commit
                                .file()
                                .get(commit.value().to_string().as_str())
                                .is_ok()
                        );
                    } else {
                        assert_eq!(
                            result.err().map(|e| e.code()),
                            Some(Code::LimitExceeded),
                            "{kind}.{field} at {n}"
                        );
                    }
                }
            }
        }
        for value in [
            PropValue::from(true),
            PropValue::from(15.25_f64),
            PropValue::from(tokens::Align::Center),
            PropValue::from(1_234_567_890_123_456_789_i64),
        ] {
            let wire = value.to_string();
            for field in [value, PropValue::from(wire.as_str())] {
                for n in [32 + wire.len() - 1, 32 + wire.len()] {
                    let limits = SemanticLimits::builder()
                        .max_staged_bytes(n)
                        .unwrap()
                        .build()
                        .unwrap();
                    let node = NewNode::wire("table").prop(Key::wire("name"), field.clone());
                    let added = file
                        .edit_with_options(EditOptions::new().semantic_limits(limits), |tx| {
                            tx.add(slide, node)
                        });
                    if n < 32 + wire.len() {
                        assert_eq!(added.err().map(|e| e.code()), Some(Code::LimitExceeded));
                    } else {
                        let commit = added.unwrap();
                        assert_eq!(
                            reported(commit.file(), &commit.value().to_string(), "name"),
                            wire
                        );
                    }
                }
                let url = "https://example.org/";
                let cost = url.len() + wire.len();
                for n in [cost - 1, cost] {
                    let fields = Props::new()
                        .with(Key::wire("link"), url)
                        .with(Key::wire("tooltip"), field.clone());
                    let result = edit_at_limit(&file, SHAPE, fields, n);
                    if n < cost {
                        assert_eq!(result.err().map(|e| e.code()), Some(Code::LimitExceeded));
                    } else {
                        result.unwrap();
                    }
                }
            }
        }
        assert!(file.to_bytes().unwrap() == bytes);
    }
}

fn frame_additions(use_encoded_drawing_uri: bool) {
    let slide = "/slide[2]";
    let base = litchi_ops::open_bytes(fixture("ooxml/pptx/shapes.pptx")).unwrap();
    for (kind, fields, child, expected) in [
        (
            "chart",
            vec![
                ("chartType", "column"),
                ("categories", "Q1,Q2"),
                ("data", "Sales:1,2"),
            ],
            "series[1]",
            "Sales",
        ),
        (
            "smartart",
            vec![("text", "First\nSecond")],
            "node[2]",
            "Second",
        ),
    ] {
        let (seed, _) = add_request(kind, &fields, slide);
        let seed = base
            .add(slide, seed.prop(Key::wire("name"), "Existing"))
            .unwrap()
            .file
            .to_bytes()
            .unwrap();
        for uri in ["literal", "encoded", "foreign"] {
            let bytes = rewrite(&seed, |name, xml| {
                if name != "ppt/slides/slide2.xml" {
                    return None;
                }
                let (prefix, base_uri) = if use_encoded_drawing_uri {
                    ("a", "http://schemas.openxmlformats.org/drawingml/2006/main")
                } else {
                    (
                        "r",
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
                    )
                };
                let binding = match uri {
                    "literal" => base_uri.to_string(),
                    "encoded" => base_uri
                        .replace("main", "ma&#x69;n")
                        .replace("relationships", "relat&#105;onships"),
                    _ => "urn:other".to_owned(),
                };
                // Give existing roots explicit bindings while changing the
                // namespace inherited by a newly generated sibling.
                let mut input = xml.replace(
                    "<p:spTree>",
                    &format!(r#"<p:spTree xmlns:{prefix}="{binding}">"#),
                );
                for tag in ["graphicFrame", "sp", "grpSpPr"] {
                    input = input.replace(
                        &format!("<p:{tag}>"),
                        &format!(r#"<p:{tag} xmlns:{prefix}="{base_uri}">"#),
                    );
                }
                assert!(input.contains(&binding));
                Some(input)
            });
            for file in owners(&bytes) {
                let mut props = fields.clone();
                props.push(("name", "Inserted"));
                let (node, item) = add_request(kind, &props, slide);
                let direct = file.add(slide, node).unwrap();
                let batch = file.batch([item], BatchMode::Atomic).unwrap();
                let litchi_ops::ItemResult::Applied(applied) = &batch.value()[0] else {
                    panic!("atomic insertion failed")
                };
                let path = format!("{slide}/{kind}[2]");
                assert_eq!(direct.path.to_string(), path);
                assert_eq!(applied.path.as_ref().unwrap().to_string(), path);
                for output in [&direct.file, batch.file()] {
                    let saved = litchi_ops::open_bytes(output.to_bytes().unwrap()).unwrap();
                    assert_eq!(reported(&saved, &path, "name"), "Inserted");
                    let nested = format!("{path}/{child}");
                    if kind == "chart" {
                        assert_eq!(reported(&saved, &nested, "name"), expected);
                    } else {
                        assert_eq!(
                            saved
                                .get(nested.as_str())
                                .unwrap()
                                .view()
                                .text()
                                .unwrap()
                                .as_deref(),
                            Some(expected)
                        );
                    }
                    let changed = saved
                        .set(path.as_str(), props! {Key::wire("name")=>"After"})
                        .unwrap();
                    assert_eq!(
                        reported(&changed, &format!("{slide}/{kind}[1]"), "name"),
                        "Existing"
                    );
                    assert_eq!(reported(&changed, &path, "name"), "After");
                }
                assert!(file.to_bytes().unwrap() == bytes);
            }
        }
    }
}

#[test]
fn frame_additions_keep_the_requested_kind_and_identity_in_a_rebound_drawing_scope() {
    frame_additions(true);
}

#[test]
fn frame_additions_expose_children_in_a_rebound_relationship_scope() {
    frame_additions(false);
}

#[test]
fn optional_theme_limits_do_not_hide_root_metadata() {
    let original = fixture("ooxml/pptx/shapes.pptx");
    for (case, payload) in [
        (
            "depth",
            format!("{}{}", "<v:a>".repeat(130), "</v:a>".repeat(130)),
        ),
        ("nodes", "<v:a/>".repeat(100_001)),
        (
            "attribute",
            format!(r#"<v:a val="{}"/>"#, "Y".repeat(1_048_577)),
        ),
    ] {
        let bytes = rewrite(&original, |part, xml| {
            if !part.starts_with("ppt/theme/theme") || !part.ends_with(".xml") {
                return None;
            }
            let ext = format!(
                r#"<a:ext uri="{{40CEEC86-5BF2-4721-BD9E-B9EE48614735}}"><v:root xmlns:v="urn:vendor">{payload}</v:root></a:ext>"#
            );
            Some(if xml.contains("</a:extLst></a:theme>") {
                xml.replace(
                    "</a:extLst></a:theme>",
                    &format!("{ext}</a:extLst></a:theme>"),
                )
            } else {
                xml.replace(
                    "</a:theme>",
                    &format!("<a:extLst>{ext}</a:extLst></a:theme>"),
                )
            })
        });
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let opts = OpenOptions::new().source_mode(mode);
            let file = open_bytes_with(bytes.clone(), &opts).unwrap();
            for (key, expected) in [
                ("author", "yegor"),
                ("title", "PowerPoint Presentation"),
                ("slideWidth", "720pt"),
                ("slideHeight", "540pt"),
            ] {
                assert_eq!(reported(&file, "/", key), expected, "{case} {mode:?}");
            }
            if case == "attribute" && mode == SourceMode::Eager {
                assert_eq!(reported(&file, "/theme", "accent1"), "#4F81BD");
            } else {
                assert_eq!(
                    file.get("/theme").err().unwrap().code(),
                    Code::LimitExceeded,
                    "{case} {mode:?}"
                );
            }
            assert_eq!(reported(&file, "/", "author"), "yegor");
        }
    }
}

fn insertion_boundary(kind: &str, fields: &[(&str, &str)], cost: usize) {
    let source = fixture("ooxml/pptx/shapes.pptx");
    for file in owners(&source) {
        for reverse in [false, true] {
            let mut ordered = fields.to_vec();
            if reverse {
                ordered.reverse();
            }
            for limit in [cost - 1, cost] {
                let (node, _) = add_request(kind, &ordered, "/slide[1]");
                let limits = SemanticLimits::builder()
                    .max_staged_bytes(limit)
                    .unwrap()
                    .build()
                    .unwrap();
                let result = file
                    .edit_with_options(EditOptions::new().semantic_limits(limits), |tx| {
                        tx.add("/slide[1]", node)
                    });
                if limit == cost {
                    let commit = result.unwrap_or_else(|e| panic!("{kind} at {limit}: {e}"));
                    let saved = litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap();
                    let path = commit.value().to_string();
                    for &(key, value) in fields {
                        match key {
                            "progId" => assert_eq!(reported(&saved, &path, key), "Equation.DSMT4"),
                            "rows" | "cols" => assert_eq!(
                                reported(&saved, &path, key),
                                value.parse::<usize>().unwrap().to_string()
                            ),
                            _ => {},
                        }
                    }
                } else {
                    assert_eq!(
                        result.err().map(|e| e.code()),
                        Some(Code::LimitExceeded),
                        "{kind} at {limit}"
                    );
                }
                assert!(file.to_bytes().unwrap() == source);
            }
        }
    }
}

#[test]
#[cfg(feature = "equation")]
fn equation_insertion_reserves_the_explicit_canonical_program_id() {
    for id in ["Equation.DSMT4", "  equation.dsmt4 "] {
        insertion_boundary(
            "equation",
            &[
                ("x", "1in"),
                ("y", "1in"),
                ("size", "24pt"),
                ("latex", "x+y"),
                ("progId", id),
            ],
            24 + 3 + "Equation.DSMT4".len(),
        );
    }
}

#[test]
fn explicit_table_dimensions_consume_their_canonical_digit_counts() {
    for dimensions in [
        vec![("rows", "10"), ("cols", "10")],
        vec![("cols", "0010")],
        vec![("rows", "010")],
    ] {
        let mut fields = vec![
            ("x", "1in"),
            ("y", "1in"),
            ("width", "3in"),
            ("height", "3in"),
            ("name", "H"),
        ];
        let cost = 32 + 1 + 2 * dimensions.len();
        fields.extend(dimensions);
        insertion_boundary("table", &fields, cost);
    }
}

#[test]
fn hyperlink_companions_cannot_enable_an_unsupported_vendor_edit() {
    let original = fixture("ooxml/pptx/shapes.pptx");
    let link = r#"<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=nextslide"><a:extLst><a:ext uri="urn:custom"><v:content xmlns:v="urn:vendor"><a:t>KEEPME</a:t></v:content></a:ext></a:extLst></a:hlinkClick>"#;
    for target in [SHAPE, RUN] {
        let bytes = rewrite(&original, |name, xml| {
            (name == "ppt/slides/slide1.xml").then(|| {
                if target == SHAPE {
                    xml.replacen(
                        r#"name="TextBox 3"/>"#,
                        &format!(r#"name="TextBox 3">{link}</p:cNvPr>"#),
                        1,
                    )
                } else {
                    xml.replacen(
                        r#"<a:rPr lang="en-US" dirty="0" smtClean="0"/>"#,
                        &format!(r#"<a:rPr lang="en-US" dirty="0" smtClean="0">{link}</a:rPr>"#),
                        1,
                    )
                }
            })
        });
        for file in owners(&bytes) {
            check_conflict(
                &file,
                SHAPE,
                [("text", "EDIT"), ("font.ea", "AR PL UMing CN")],
                Code::UnsupportedProperty,
            );
            for action in [("link", "https://example.org/"), ("tooltip", "Changed")] {
                for companion in [("font.ea", "AR PL UMing CN"), ("lang", "de-DE")] {
                    check_conflict(
                        &file,
                        target,
                        [action, companion],
                        Code::UnsupportedProperty,
                    );
                }
                if target == SHAPE {
                    check_conflict(&file, target, [action, ("text", "EDIT")], Code::CorruptFile);
                }
            }
        }
    }
}

#[test]
fn unsupported_paragraph_typefaces_leave_foreign_run_children_untouched() {
    for child in ["t", "rPr"] {
        let bytes = rewrite(&fixture("ooxml/pptx/shapes.pptx"), |part, xml| {
            (part == "ppt/slides/slide1.xml").then(|| {
                xml.replacen(
                    "<a:t>Learning PPTX",
                    &format!(
                        r#"<v:{child} xmlns:v="urn:vendor">KEEPME</v:{child}><a:t>Learning PPTX"#
                    ),
                    1,
                )
            })
        });
        for file in owners(&bytes) {
            for text in ["Updated", ""] {
                for key in ["font.ea", "font.latin"] {
                    check_conflict(
                        &file,
                        "/slide[1]/shape[1]/paragraph[1]",
                        [("text", text), (key, "Liberation Serif")],
                        Code::UnsupportedProperty,
                    );
                }
            }
        }
    }
}

#[test]
fn referenced_text_namespaces_cannot_introduce_another_edit_slot() {
    for uri in [
        "http://schemas.openxmlformats.org/drawingml/2006/ma&#105;n",
        "urn:irrelevant",
    ] {
        for placement in ["run", "direct", "text"] {
            let bytes = rewrite(&fixture("ooxml/pptx/shapes.pptx"), |name, xml| {
                if name != "ppt/slides/slide1.xml" {
                    return None;
                }
                let text = format!(r#"<s:t xmlns:s="{uri}">RETAIN</s:t>"#);
                Some(match placement {
                    "run" => xml.replacen(
                        "</a:p>",
                        &format!(r#"<a:r xmlns:a="{uri}"><a:t>RETAIN</a:t></a:r></a:p>"#),
                        1,
                    ),
                    "direct" => xml.replacen("</a:r>", &format!("{text}</a:r>"), 1),
                    _ => xml.replacen("</a:r>", &format!("</a:r><a:r>{text}</a:r>"), 1),
                })
            });
            for file in owners(&bytes) {
                let props = Props::new().with(Key::wire("text"), "MODIFIED");
                let mut item = BatchItem::new("set");
                item.path = Some(SHAPE.into());
                item.props = Some(props.clone());
                assert!(file.set(SHAPE, props).is_err(), "{placement} {uri}");
                assert!(file.batch([item], BatchMode::Atomic).is_err());
                assert!(file.to_bytes().unwrap() == bytes);
            }
        }
    }
}

#[test]
fn competing_text_siblings_keep_the_original_owner_specific_result() {
    for declaration in ["local", "inherited"] {
        let bytes = rewrite(&fixture("ooxml/pptx/shapes.pptx"), |name, xml| {
            if name != "ppt/slides/slide1.xml" {
                return None;
            }
            let binding = r#"xmlns:h="http://schemas.openxmlformats.org/drawingml/2006/ma&#105;n""#;
            let (xml, hidden) = if declaration == "local" {
                (xml.to_owned(), format!("<h:t {binding}>HIDDEN</h:t>"))
            } else {
                (
                    xml.replacen("<p:sld ", &format!("<p:sld {binding} "), 1),
                    "<h:t>HIDDEN</h:t>".into(),
                )
            };
            Some(xml.replacen(
                "<a:t>Learning PPTX",
                &format!("{hidden}<a:t>Learning PPTX"),
                1,
            ))
        });
        for (mode, file) in [SourceMode::Auto, SourceMode::Eager]
            .into_iter()
            .zip(owners(&bytes))
        {
            let props = Props::new().with(Key::wire("text"), "Visible");
            let mut item = BatchItem::new("set");
            item.path = Some(RUN.into());
            item.props = Some(props.clone());
            let direct = file.set(RUN, props);
            let batch = file.batch([item], BatchMode::Atomic);
            // The invisible text element competes with the visible one, so
            // neither can be chosen as the replaced text.
            for outcome in [direct.as_ref(), batch.as_ref().map(|commit| commit.file())] {
                let code = outcome.err().map(|e| e.code());
                assert_eq!(
                    code,
                    Some(Code::UnsupportedProperty),
                    "{declaration} {mode:?}"
                );
            }
        }
    }
}

#[test]
fn run_formatting_refuses_foreign_text_path_components() {
    let pristine = fixture("ooxml/pptx/shapes.pptx");
    for (tag, prefix) in [("txBody", "p"), ("p", "a"), ("r", "a")] {
        for alias in ["v", prefix, "q"] {
            let bytes = rewrite(&pristine, |part, xml| {
                if part != "ppt/slides/slide1.xml" {
                    return None;
                }
                let start = format!("<{prefix}:{tag}>");
                let end = format!("</{prefix}:{tag}>");
                let node = xml
                    .split_once(&start)
                    .unwrap()
                    .1
                    .split_once(&end)
                    .unwrap()
                    .0;
                let decoy = node.replace("Learning PPTX", "DECOY");
                let binding = format!(r#"xmlns:{alias}="urn:vendor""#);
                let mut result = xml.replacen(
                    &start,
                    &format!("<{alias}:{tag} {binding}>{decoy}</{alias}:{tag}>{start}"),
                    1,
                );
                if alias == "q" {
                    result = result
                        .replace(&binding, "")
                        .replace("<p:sld ", &format!("<p:sld {binding} "));
                }
                Some(result)
            });
            for file in owners(&bytes) {
                assert_eq!(
                    file.get(RUN).unwrap().view().text().unwrap().as_deref(),
                    Some("Learning PPTX")
                );
                for (key, value) in [("font.ea", "NewFace"), ("highlight", "A82131")] {
                    let props = Props::new().with(Key::wire(key), value);
                    let before = file.to_bytes().unwrap();
                    let mut item = BatchItem::new("set");
                    item.path = Some(RUN.into());
                    item.props = Some(props.clone());
                    for error in [
                        file.set(RUN, props.clone()).err(),
                        file.batch([item], BatchMode::Atomic).err(),
                        file.edit(|tx| tx.set(RUN, props.clone())).err(),
                    ] {
                        assert_eq!(
                            error.map(|e| e.code()),
                            Some(Code::UnsupportedProperty),
                            "{tag} {alias} {key}"
                        );
                    }
                    assert!(before == file.to_bytes().unwrap());
                }
            }
        }
    }
}

#[test]
fn warning_mode_never_retries_a_group_hyperlink_without_its_geometry_or_name() {
    use litchi_ops::batch::{Options, Unsupported};
    let warn = Options::new()
        .unsupported(Unsupported::Warn)
        .mode(BatchMode::Atomic);
    let bytes = rewrite(&fixture("ooxml/pptx/shapes.pptx"), |part, xml| {
        (part == "ppt/slides/slide3.xml").then(|| xml.replacen(
            r#"name="Group 4"/>"#,
            r#"name="Group 4"><a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=nextslide"><a:extLst><a:ext uri="urn:audit"><v:content xmlns:v="urn:vendor">KEEPME</v:content></a:ext></a:extLst></a:hlinkClick></p:cNvPr>"#,
            1))
    });
    for file in owners(&bytes) {
        let original = file.to_bytes().unwrap();
        for field in [
            ("name", "GroupName"),
            ("x", "1in"),
            ("y", "1in"),
            ("width", "2in"),
            ("height", "2in"),
        ] {
            for action in [("link", "https://example.org/link"), ("tooltip", "Changed")] {
                for reverse in [false, true] {
                    let mut item = BatchItem::new("set");
                    item.path = Some("/slide[3]/group[1]".into());
                    item.props = Some(pair([field, action], reverse));
                    for error in [
                        file.apply_with(&item, &warn).err(),
                        file.batch_with([&item], &warn).err(),
                    ] {
                        assert_eq!(
                            error.map(|e| e.code()),
                            Some(Code::UnsupportedCapability),
                            "{field:?} {action:?}"
                        );
                    }
                    assert!(file.to_bytes().unwrap() == original);
                }
            }
        }
    }
}

#[test]
fn list_replacement_and_border_clearing_preserve_opaque_content() {
    use litchi_ops::PropValue;
    let pristine = fixture("ooxml/pptx/shapes.pptx");
    for payload in [
        r#"<a:extLst><a:ext uri="urn:audit"><v:content xmlns:v="urn:vendor">KEEPME</v:content></a:ext></a:extLst>"#,
        r#"<v:solidFill xmlns:v="urn:vendor">KEEPME</v:solidFill>"#,
        "<a:unknown>KEEPME</a:unknown>",
    ] {
        let bytes = rewrite(&pristine, |part, xml| {
            (part == "ppt/slides/slide1.xml").then(||xml.replacen(
                "<a:p><a:r>",
                &format!(r#"<a:p><a:pPr><a:buBlip><a:blip r:embed="rId2">{payload}</a:blip></a:buBlip></a:pPr><a:r>"#),1))
        });
        for file in owners(&bytes) {
            for value in ["numbered", "bullet", "none"] {
                refuses_position(
                    &file,
                    SHAPE,
                    Some(Props::new().with(Key::wire("list"), value)),
                );
            }
        }
        for (tag, edge) in [
            ("lnL", "left"),
            ("lnR", "right"),
            ("lnT", "top"),
            ("lnB", "bottom"),
        ] {
            let bytes = rewrite(&pristine, |part, xml| {
                (part == "ppt/slides/slide1.xml").then(||xml.replacen(
                    "<a:tcPr/>",
                    &format!(r#"<a:tcPr><a:{tag} w="12700"><a:solidFill><a:srgbClr val="778899"/></a:solidFill>{payload}</a:{tag}></a:tcPr>"#),1))
            });
            // A second fill conflicts before the outgoing value is checked.
            let code = if payload.starts_with("<v:solidFill") {
                Code::UnsupportedProperty
            } else {
                Code::UnsupportedCapability
            };
            for key in [format!("border.{edge}"), "border.all".to_owned()] {
                property_guards::refused(
                    &bytes,
                    CELL,
                    Props::new().with(Key::wire(key.as_str()), PropValue::Null),
                    code,
                );
            }
        }
    }
}

#[test]
fn later_encoded_text_siblings_leave_the_first_run_editable() {
    for tag in ["p", "r"] {
        for spelling in ["ma&#x69;n", "ma&#105;n"] {
            let bytes = addressed_siblings(tag, spelling, true);
            let file =
                open_bytes_with(bytes, &OpenOptions::new().source_mode(SourceMode::Auto)).unwrap();
            for (key, value) in [
                ("text", "Updated"),
                ("bold", "true"),
                ("font.latin", "Liberation Serif"),
                ("font.ea", "NewFace"),
            ] {
                let edited = file.set(RUN, props! {Key::wire(key)=>value}).unwrap();
                let mut zip =
                    zip::ZipArchive::new(Cursor::new(edited.to_bytes().unwrap())).unwrap();
                let mut xml = String::new();
                zip.by_name("ppt/slides/slide1.xml")
                    .unwrap()
                    .read_to_string(&mut xml)
                    .unwrap();
                let (first, later) = xml.split_once("</a:r>").unwrap();
                assert!(first.contains(if key == "bold" { r#"b="1""# } else { value }));
                assert!(later.contains(r#"lang="de-DE"/><a:t>First</a:t>"#));
            }
        }
    }
}

#[test]
fn cell_text_warnings_keep_the_callers_spelling_and_order() {
    use litchi_ops::batch::{Options, Unsupported};
    let warn = Options::new().unsupported(Unsupported::Warn);
    for file in owners(&fixture("ooxml/pptx/shapes.pptx")) {
        let mut item = BatchItem::new("set");
        item.path = Some(CELL.into());
        item.props = Some(Props::from_wire([
            ("text", "Changed"),
            ("bevel", "circle"),
            ("border.right", "2pt solid E63946"),
            ("linespacing", "1.5x"),
            ("spacebefore", "4pt"),
            ("spaceafter", "4pt"),
            ("textdirection", "vertical270"),
        ]));
        let saved = file.apply_with(&item, &warn).unwrap();
        let keys: Vec<_> = saved
            .value()
            .warnings
            .iter()
            .map(|w| w.property_wire().unwrap())
            .collect();
        assert_eq!(
            keys,
            [
                "bevel",
                "border.right",
                "linespacing",
                "spacebefore",
                "spaceafter",
                "textdirection"
            ]
        );
    }
}

#[path = "pptx_set_admission/property_guards.rs"]
mod property_guards;
