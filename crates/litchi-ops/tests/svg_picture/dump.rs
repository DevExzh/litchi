//! Preserve the fallback of an SVG outside the replay limits.
use super::{BatchMode, FileFormat, Key, NewNode, PNG, SVG, create, image, open_bytes, src};
use std::io::{Cursor, Read, Write};

fn stored(format: FileFormat, svg: &[u8], preview: &[u8]) -> Vec<u8> {
    let file = create(format).unwrap();
    let (file, parent) = if format == FileFormat::Pptx {
        (
            file.add("/", NewNode::wire("slide")).unwrap().into_file(),
            "/slide[1]",
        )
    } else {
        (file, "/sheet[1]")
    };
    let file = file
        .add(
            parent,
            NewNode::wire("picture").prop(Key::wire("src"), src(SVG)),
        )
        .unwrap()
        .into_file();
    // Use producer bytes directly. Some SVG inputs cannot be authored.
    let mut input = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..input.len() {
        let mut part = input.by_index(i).unwrap();
        let mut bytes = Vec::new();
        part.read_to_end(&mut bytes).unwrap();
        out.start_file(
            part.name().unwrap(),
            zip::write::SimpleFileOptions::default(),
        )
        .unwrap();
        out.write_all(if bytes == SVG {
            svg
        } else if bytes == litchi_ooxml_common::picture::TRANSPARENT_PNG {
            preview
        } else {
            &bytes
        })
        .unwrap();
    }
    out.finish().unwrap().into_inner()
}

fn check(svg: &[u8], preview: &[u8], expected: &[u8], loss: Option<&str>) {
    for (format, path) in [
        (FileFormat::Xlsx, "/sheet[1]/picture[1]"),
        (FileFormat::Pptx, "/slide[1]/picture[1]"),
    ] {
        let file = open_bytes(stored(format, svg, preview)).unwrap();
        let dump = file.dump().unwrap();
        let warnings: Vec<_> = dump
            .warnings()
            .iter()
            .filter(|e| e.message().contains("SVG"))
            .map(|e| e.message().to_owned())
            .collect();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = create(format).unwrap().batch(dump.items(), mode).unwrap();
            assert!(
                replay.file().get(path).is_ok(),
                "{format:?} {mode:?} lost picture: {warnings:?}"
            );
            assert!(
                image(replay.file(), path) == expected,
                "{format:?} {mode:?} replayed wrong image"
            );
        }
        assert_eq!(
            warnings.len(),
            usize::from(loss.is_some()),
            "{format:?} {warnings:?}"
        );
        if let Some(reason) = loss {
            assert!(warnings[0].contains(reason), "{format:?} {warnings:?}");
            assert!(
                warnings[0].ends_with(&format!(", first at {path}")),
                "{format:?} {warnings:?}"
            );
        }
    }
}

#[test]
fn unsupported_vectors_keep_the_preview_in_both_modes() {
    let deep = format!(
        r#"<svg xmlns="http://www.w3.org/2000/svg">{}{}</svg>"#,
        "<g>".repeat(300),
        "</g>".repeat(300)
    );
    let dtd = [b"<!DOCTYPE svg>".as_slice(), SVG].concat();
    for svg in [&dtd[..], b"<svg/>", deep.as_bytes()] {
        check(svg, PNG, PNG, Some("SVG source"));
    }
}

#[test]
fn oversized_vectors_do_not_displace_the_preview() {
    let svg = format!(
        r#"<svg xmlns="http://www.w3.org/2000/svg"><path d="M0 0{}"/></svg>"#,
        " L1 1".repeat(850_000)
    );
    check(svg.as_bytes(), PNG, PNG, Some("SVG source"));
}

#[test]
fn only_a_replaced_preview_needs_a_warning() {
    check(SVG, PNG, SVG, Some("SVG raster fallback"));
    check(
        SVG,
        litchi_ooxml_common::picture::TRANSPARENT_PNG,
        SVG,
        None,
    );
}

#[test]
fn a_long_path_can_replay_as_a_vector() {
    let svg = format!(
        r#"<svg xmlns="http://www.w3.org/2000/svg"><path d="M0 0{}"/></svg>"#,
        " L1 1".repeat(16_384)
    );
    check(
        svg.as_bytes(),
        PNG,
        svg.as_bytes(),
        Some("SVG raster fallback"),
    );
}
