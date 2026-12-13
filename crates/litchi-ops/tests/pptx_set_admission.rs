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
