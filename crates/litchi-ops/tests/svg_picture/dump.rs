//! Preserve the fallback of an SVG outside the replay limits.
use super::{BatchMode, FileFormat, Key, NewNode, PNG, SVG, create, image, open_bytes, src};
use std::io::{Cursor, Read, Write};

fn stored(format: FileFormat, svg: &[u8], preview: &[u8]) -> Vec<u8> {
    stored_pictures(format, &[SVG], svg, preview, PNG).0
}

fn stored_pictures(
    format: FileFormat,
    order: &[&[u8]],
    svg: &[u8],
    preview: &[u8],
    photo: &[u8],
) -> (Vec<u8>, &'static str) {
    let file = create(format).unwrap();
    let (mut file, parent) = if format == FileFormat::Pptx {
        (
            file.add("/", NewNode::wire("slide")).unwrap().into_file(),
            "/slide[1]",
        )
    } else {
        (file, "/sheet[1]")
    };
    for data in order {
        file = file
            .add(
                parent,
                NewNode::wire("picture").prop(Key::wire("src"), src(data)),
            )
            .unwrap()
            .into_file();
    }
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
        } else if bytes == PNG {
            photo
        } else if bytes == litchi_ooxml_common::picture::TRANSPARENT_PNG {
            preview
        } else {
            &bytes
        })
        .unwrap();
    }
    (out.finish().unwrap().into_inner(), parent)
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

#[test]
fn vector_upgrades_do_not_displace_raster_pictures() {
    let large = format!(
        r#"<svg xmlns="http://www.w3.org/2000/svg"><path d="M0 0{}"/></svg>"#,
        " L1 1".repeat(560_000)
    );
    let mut photo = PNG.to_vec();
    photo.resize(1_460_943, 5);
    for fmt in [FileFormat::Xlsx, FileFormat::Pptx] {
        for order in [[SVG, PNG], [PNG, SVG]] {
            let (raw, parent) = stored_pictures(fmt, &order, large.as_bytes(), PNG, &photo);
            let file = open_bytes(raw).unwrap();
            let dump = file.dump().unwrap();
            let expected = order.map(|bytes| if bytes == SVG { PNG } else { photo.as_slice() });
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let replay = create(fmt).unwrap().batch(dump.items(), mode).unwrap();
                for (index, want) in expected.iter().enumerate() {
                    let path = format!("{parent}/picture[{}]", index + 1);
                    assert!(
                        replay.file().get(&path).is_ok(),
                        "{fmt:?} {mode:?} lost {path}"
                    );
                    assert!(
                        image(replay.file(), &path) == *want,
                        "{fmt:?} {mode:?} {path}"
                    );
                }
            }
            assert_eq!(
                dump.warnings()
                    .iter()
                    .filter(|err| err.message().contains("SVG source"))
                    .count(),
                1
            );
        }
    }
    // Without a readable fallback the first shape may have to be left
    // out altogether. It must not take the photograph's place.
    for fmt in [FileFormat::Xlsx, FileFormat::Pptx] {
        let (raw, parent) = stored_pictures(fmt, &[SVG, PNG], large.as_bytes(), b"broken", &photo);
        let dump = open_bytes(raw).unwrap().dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = create(fmt).unwrap().batch(dump.items(), mode).unwrap();
            assert!(
                image(replay.file(), &format!("{parent}/picture[1]")) == photo,
                "{fmt:?}"
            );
        }
    }
}

#[test]
fn shared_preview_keeps_its_own_source_after_a_vector_upgrade() {
    let (raw, parent) = stored_pictures(FileFormat::Pptx, &[SVG, PNG, SVG, PNG], SVG, PNG, PNG);
    let file = open_bytes(raw).unwrap();
    let dump = file.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = create(FileFormat::Pptx)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        for (i, want) in [SVG, PNG, SVG, PNG].into_iter().enumerate() {
            assert_eq!(
                image(replay.file(), &format!("{parent}/picture[{}]", i + 1)),
                want
            );
        }
    }
}

#[test]
fn an_upgraded_worksheet_picture_releases_its_preview_for_a_later_picture() {
    let (raw, _) = stored_pictures(FileFormat::Xlsx, &[SVG, PNG], SVG, PNG, PNG);
    let file = open_bytes(raw).unwrap();
    let name = "/xl/drawings/drawing1.xml";
    let xml = super::member(&file, name);
    let (before, second) = xml.rsplit_once("<a:blip ").unwrap();
    let id = |s: &str| {
        s.split_once("r:embed=\"")
            .unwrap()
            .1
            .split('"')
            .next()
            .unwrap()
            .to_owned()
    };
    let second = second.replacen(&id(second), &id(before), 1);
    let file = super::with_part(
        &file,
        name,
        format!("{before}<a:blip {second}").into_bytes(),
    );
    let dump = file.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        for path in ["/sheet[1]/picture[1]", "/sheet[1]/picture[2]"] {
            assert_eq!(image(replay.file(), path), image(&file, path));
        }
    }
}

#[test]
fn a_model_and_vector_sharing_preview_bytes_use_separate_replay_references() {
    let blank = create(FileFormat::Pptx).unwrap();
    let slide = "/slide[1]";
    let mut file = blank
        .add(
            "/",
            NewNode::wire("slide").prop(Key::wire("layout"), "Blank"),
        )
        .unwrap()
        .into_file();
    let glb = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/assets/colored-triangle-007.glb"
    );
    for _ in 0..2 {
        file = file
            .add(
                slide,
                NewNode::wire("picture").prop(Key::wire("src"), src(SVG)),
            )
            .unwrap()
            .into_file();
    }
    for _ in 0..2 {
        file = file
            .add(
                slide,
                NewNode::wire("model3d").prop(Key::wire("src"), glb).prop(
                    Key::wire("preview"),
                    src(litchi_ooxml_common::picture::TRANSPARENT_PNG),
                ),
            )
            .unwrap()
            .into_file();
    }
    let dump = file.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = blank.batch(dump.items(), mode).unwrap();
        let file = replay.file();
        assert_eq!(file.query("model3d").unwrap().count(), 2);
        for path in ["/slide[1]/picture[1]", "/slide[1]/picture[2]"] {
            assert_eq!(image(file, path), SVG);
        }
    }
}
