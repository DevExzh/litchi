use super::{File, Must, NewNode, PNG, props, workbook};
use litchi_ops::Key;

fn picture() -> NewNode<'static> {
    NewNode::wire("picture").prop(Key::wire("src"), PNG)
}

fn anchored() -> File {
    workbook()
        .add("/Sheet1", picture().prop(Key::wire("anchor"), "C3:E6"))
        .must()
        .file
}

fn modify(file: &File, update: impl FnOnce(&str) -> String) -> File {
    use std::io::{Cursor, Read as _, Write as _};
    let mut zip = zip::ZipArchive::new(Cursor::new(file.to_bytes().must())).unwrap();
    let mut dest = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let mut update = Some(update);
    for i in 0..zip.len() {
        let mut entry = zip.by_index(i).unwrap();
        if entry.name().unwrap() != "content.xml" {
            dest.raw_copy_file(entry).unwrap();
            continue;
        }
        let mut raw = String::new();
        entry.read_to_string(&mut raw).unwrap();
        dest.start_file("content.xml", zip::write::SimpleFileOptions::default())
            .unwrap();
        dest.write_all(update.take().unwrap()(&raw).as_bytes())
            .unwrap();
    }
    litchi_ops::open_bytes(dest.finish().unwrap().into_inner()).must()
}

#[test]
fn previews_are_never_pictures() {
    let file = litchi_ops::open(format!(
        "{}/../../test-data/odf/charts/shared-axis.ods",
        env!("CARGO_MANIFEST_DIR")
    ))
    .must();
    assert_eq!(file.query("chart").must().count(), 1);
    assert_eq!(file.query("picture").must().count(), 0);
    let path = "/sheet[1]/picture[1]";
    assert!(file.get(path).is_err());
    assert!(file.remove(path).is_err());
    assert!(file.set(path, props! {Key::wire("src")=>PNG}).is_err());
    for owner in [
        "object",
        "object-ole",
        "control",
        "text-box",
        "plugin",
        "applet",
        "floating-frame",
    ] {
        let other = modify(&anchored(), |x| {
            x.replace("<draw:frame ",r#"<draw:g xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"><draw:frame "#)
            .replace("</draw:frame>",&format!("<draw:{owner}/></draw:frame></draw:g>"))
        });
        assert_eq!(other.query("picture").must().count(), 0, "{owner}");
        assert!(other.remove("/Sheet1/picture[1]").is_err());
        assert!(
            other
                .dump()
                .must()
                .items()
                .iter()
                .all(|i| i.kind.as_deref() != Some("picture"))
        );
    }
}
use super::part;
const PIC: &str = "/Sheet1/picture[1]";

#[test]
fn validate_every_source_before_replacement() {
    use base64::{Engine as _, engine::general_purpose::STANDARD};
    let file = anchored();
    let bytes = file.to_bytes().must();
    let mut buf = STANDARD.decode(PNG.split_once(',').unwrap().1).unwrap();
    let truncated = format!(
        "data:image/png;base64,{}",
        STANDARD.encode(&buf[..buf.len() - 12])
    );
    buf[16..20].copy_from_slice(&32768u32.to_be_bytes());
    buf[20..24].copy_from_slice(&8193u32.to_be_bytes());
    let huge = format!("data:image/png;base64,{}", STANDARD.encode(&buf));
    for bad in [
        "data:image/png;base64,iVBORw0KGgo=",
        "data:image/gif;base64,R0lGODlh",
        "data:image/jpeg;base64,/9j/",
        &truncated,
        &huge,
        &PNG.replace("png", "jpeg"),
    ] {
        let err = file
            .set(
                PIC,
                props! {Key::wire("Image")=>bad,Key::wire("name")=>"Changed"},
            )
            .unwrap_err();
        assert_eq!(err.property_wire(), Some("Image"));
        assert!(
            file.add(
                "/Sheet1",
                NewNode::wire("picture").prop(Key::wire("src"), bad)
            )
            .is_err()
        );
        assert_eq!(file.to_bytes().must(), bytes);
    }
}

#[test]
fn broken_member_cannot_be_reused_or_dumped() {
    let mut writer = litchi_odf_common::core::PackageWriter::new(Default::default());
    writer
        .set_mimetype("application/vnd.oasis.opendocument.spreadsheet")
        .unwrap();
    writer
        .add_file("content.xml", part(&anchored(), "content.xml").as_bytes())
        .unwrap();
    writer
        .add_file_with_media_type("Pictures/image1.png", b"\x89PNG\r\n\x1a\n", "image/png")
        .unwrap();
    let file = litchi_ops::open_bytes(writer.finish_to_bytes().unwrap()).must();
    assert!(
        file.add(
            "/Sheet1",
            NewNode::wire("picture").prop(Key::wire("PaTh"), "cid:Pictures/image1.png")
        )
        .is_err()
    );
    let dump = file.dump().must();
    assert!(
        dump.items()
            .iter()
            .all(|item| item.kind.as_deref() != Some("picture"))
    );
    assert!(
        dump.warnings()
            .iter()
            .any(|e| e.to_string().contains("pictures"))
    );
}
use super::prop;
const SHAPE: &str = "/Sheet1/shape[1]";

fn repeated(rows: u32, cols: u32, objects: &str) -> File {
    modify(&anchored(), |xml| {
        let mut xml = xml.to_owned();
        let row = xml.rfind("<table:table-row").unwrap() + "<table:table-row".len();
        xml.insert_str(row, &format!(r#" table:number-rows-repeated="{rows}""#));
        let cell = xml.find("<table:table-cell><draw:frame ").unwrap();
        xml.insert_str(cell + "<table:table-cell>".len(), objects);
        xml.insert_str(cell+"<table:table-cell".len(),&format!(r#" table:number-columns-repeated="{cols}" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0""#));
        xml
    })
}

#[test]
fn splitting_repeats_keeps_anchored_content_once() {
    for (rows, cols) in [(1, 3), (3, 1), (3, 3)] {
        let file = repeated(
            rows,
            cols,
            r#"<office:annotation/><draw:rect draw:name="Stamp"/><draw:frame draw:name="Sales"><draw:object xlink:href="./Sales"/></draw:frame>"#,
        );
        let target = if rows == 1 {
            "D3:E5"
        } else if cols == 1 {
            "H4:I6"
        } else {
            "D4:E6"
        };
        let check = |book: &File| {
            let xml = part(book, "content.xml");
            for mark in [
                "<office:annotation",
                "draw:name=\"Stamp\"",
                "draw:name=\"Sales\"",
                "draw:name=\"Picture 1\"",
            ] {
                assert_eq!(xml.matches(mark).count(), 1, "{rows}x{cols} {mark} {xml}");
            }
            assert_eq!(prop(book, SHAPE, "x").as_deref(), Some("2"));
            assert_eq!(prop(book, SHAPE, "y").as_deref(), Some("2"));
        };
        check(&file);
        let added = file
            .add(
                "/Sheet1",
                picture()
                    .prop(Key::wire("anchor"), target)
                    .prop(Key::wire("name"), "Added"),
            )
            .must();
        check(&added.file);
        assert_eq!(added.file.query("picture").must().count(), 2);
        assert_eq!(
            prop(&added.file, &added.path.to_string(), "name").as_deref(),
            Some("Added")
        );
        let moved = file.set(PIC, props! {Key::wire("X")=>3}).must();
        check(&moved);
        assert_eq!(prop(&moved, PIC, "x").as_deref(), Some("3"));
    }
}
use litchi_ops::BatchMode;

#[test]
fn omitted_column_width_cannot_break_picture_replay() {
    let book = workbook()
        .set("/Sheet1/col[A]", props! {Key::wire("width")=>"5mm"})
        .must()
        .add(
            "/Sheet1",
            picture()
                .prop(Key::wire("width"), 4429)
                .prop(Key::wire("height"), 1),
        )
        .must()
        .file;
    let dump = book.dump().must();
    let replay = litchi_ops::create(litchi_core::FileFormat::Ods)
        .must()
        .batch(dump.items(), BatchMode::Atomic)
        .must()
        .into_file();
    assert!(
        replay.query("picture").must().count() == 1
            || dump
                .warnings()
                .iter()
                .any(|e| e.to_string().contains("picture"))
    );
}

#[test]
fn offset_loss_names_first_picture() {
    for one in [true, false] {
        let book = modify(&anchored(), |s| {
            if one {
                s.replace(
                    r#" table:end-cell-address="Sheet1.F7" table:end-x="0cm" table:end-y="0cm""#,
                    "",
                )
                .replace(r#"svg:x="0cm""#, r#"svg:x="0.5cm""#)
            } else {
                s.replace(r#"table:end-y="0cm""#, r#"table:end-y="0.25cm""#)
            }
        });
        assert!(
            book.dump()
                .must()
                .warnings()
                .iter()
                .any(|e| e.to_string().contains("/sheet[1]/picture[1]"))
        );
    }
}

#[test]
fn anchored_shape_follows_the_grid() {
    let file = workbook()
        .set("/Sheet1/H12", props! {Key::wire("value")=>1})
        .must()
        .add(
            "/Sheet1",
            NewNode::wire("shape")
                .prop(Key::wire("text"), "Hi")
                .prop(Key::wire("anchor"), "C3:E6")
                .prop(Key::wire("rotation"), 30),
        )
        .must()
        .file;
    let at = |i| litchi_ops::Placement::Position(litchi_core::Position::new(i));
    for (path, key, kind) in [
        ("/Sheet1/row[1]", "y", "row"),
        ("/Sheet1/col[A]", "x", "col"),
    ] {
        let inserted = file
            .add("/Sheet1", NewNode::wire(kind).at(at(0)))
            .must()
            .file;
        assert_eq!(prop(&inserted, SHAPE, key).as_deref(), Some("3"));
        let back = inserted.remove(path).must();
        assert_eq!(prop(&back, SHAPE, key).as_deref(), Some("2"));
        let moved = back.move_to(path, at(4)).must();
        assert_eq!(prop(&moved, SHAPE, key).as_deref(), Some("1"));
    }
    let renamed = file
        .set("/Sheet1", props! {Key::wire("name")=>"Other"})
        .must();
    assert!(part(&renamed, "content.xml").contains("Other.F7"));
    let mut item = litchi_ops::BatchItem::new("add");
    item.parent = Some("/".into());
    item.from = Some("/Sheet1".into());
    item.props = Some(litchi_ops::Props::from_props(props! {Key::wire("name")=>"Copy"}).must());
    let titled = file
        .set(
            "/Sheet1",
            props! {Key::wire("printTitleRows")=>"1:2", Key::wire("printTitleCols")=>"A:B"},
        )
        .must();
    let copy = titled.apply(item).must().into_file();
    let xml = part(&copy, "content.xml");
    for name in ["Sheet1", "Copy"] {
        assert!(xml.contains(&format!("{name}.F7")));
        assert_eq!(
            prop(&copy, &format!("/{name}"), "printTitleRows").as_deref(),
            Some("1:2")
        );
        assert_eq!(
            prop(&copy, &format!("/{name}"), "printTitleCols").as_deref(),
            Some("A:B")
        );
    }
}

#[test]
fn rotation_moves_both_markers_together() {
    for kind in ["picture", "shape"] {
        for angle in [30, 90] {
            let node = if kind == "picture" {
                picture()
            } else {
                NewNode::wire("shape").prop(Key::wire("text"), "Hello")
            };
            let file = workbook()
                .add(
                    "/Sheet1",
                    node.prop(Key::wire("anchor"), "C3:E6")
                        .prop(Key::wire("rotation"), angle),
                )
                .must()
                .file;
            let path = if kind == "picture" { PIC } else { SHAPE };
            for book in [
                &file,
                &file
                    .set(
                        path,
                        props! {Key::wire("width")=>4,Key::wire("rotation")=>45},
                    )
                    .must(),
            ] {
                let xml = part(book, "content.xml");
                let attr = |k: &str| {
                    xml.split_once(&format!("{k}=\""))
                        .unwrap()
                        .1
                        .split('"')
                        .next()
                        .unwrap()
                };
                let (x, y) = attr("draw:transform")
                    .split_once("translate (")
                    .unwrap()
                    .1
                    .trim_end_matches(')')
                    .split_once(' ')
                    .unwrap();
                let cm = litchi_ods::advanced::sheet_features::length_cm;
                for (key, offset) in [("table:end-x", x), ("table:end-y", y)] {
                    assert!((cm(attr(key)).unwrap() - cm(offset).unwrap()).abs() < 0.00001);
                }
                if kind == "shape" {
                    assert!(xml.contains(r#"draw:auto-grow-height="false""#));
                }
                let flat = book.set(path, props! {Key::wire("rotation")=>0}).must();
                assert!(
                    part(&flat, "content.xml").contains(r#"table:end-x="0cm" table:end-y="0cm""#),
                    "{}",
                    part(&flat, "content.xml")
                );
            }
        }
    }
}

#[test]
fn two_cell_physical_size_tracks_excel_grid() {
    let file = anchored();
    let xml = part(&file, "content.xml");
    assert!(
        xml.contains(r#"svg:width="5.08cm""#) && xml.contains(r#"svg:height="2.116667cm""#),
        "{xml}"
    );
    let resized = file
        .set(PIC, props! {Key::wire("height")=>2,Key::wire("width")=>4})
        .must();
    let xml = part(&resized, "content.xml");
    assert!(
        xml.contains(r#"svg:width="6.773333cm""#) && xml.contains(r#"svg:height="1.058333cm""#),
        "{xml}"
    );
}
use super::Code;

#[test]
fn invalid_target_and_value_name_the_spelling() {
    let file = anchored();
    for (k, v) in [
        ("Y", "1048576"),
        ("HEigHT", "0"),
        ("PaTh", "cid:Pictures/../../bad.png"),
    ] {
        let e = file.set(PIC, props! {Key::wire(k)=>v}).unwrap_err();
        assert_eq!(e.property_wire(), Some(k), "{e}");
    }
    let shape = modify(
        &workbook()
            .add(
                "/Sheet1",
                NewNode::wire("shape").prop(Key::wire("anchor"), "C3:E6"),
            )
            .must()
            .file,
        |x| x.replace("draw:name=", r#"draw:transform="skewX(0.3)" draw:name="#),
    );
    let covered = workbook()
        .set("/Sheet1/D3:E3", props! {Key::wire("merge")=>true})
        .must()
        .add("/Sheet1", picture().prop(Key::wire("anchor"), "B3:C5"))
        .must()
        .file;
    for (book, path, key, val) in [
        (&shape, SHAPE, "rot", "45"),
        (&shape, SHAPE, "WiDtH", "5cm"),
        (&covered, PIC, "X", "4"),
    ] {
        for props in [
            props! {Key::wire(key)=>val,Key::wire("name")=>"After"},
            props! {Key::wire("name")=>"After",Key::wire(key)=>val},
        ] {
            let mut item = litchi_ops::BatchItem::new("set");
            item.path = Some(path.into());
            item.props = Some(litchi_ops::Props::from_props(props).must());
            let error = book.apply(&item).expect_err(key);
            assert_eq!(error.code(), Code::UnsupportedProperty);
            assert_eq!(error.property_wire(), Some(key));
            let commit = book
                .apply_with(
                    &item,
                    &litchi_ops::batch::Options::new()
                        .unsupported(litchi_ops::batch::Unsupported::Warn),
                )
                .must();
            assert_eq!(prop(commit.file(), path, "name").as_deref(), Some("After"));
        }
    }
}

#[test]
fn remove_all_image_representations_only_at_last_use() {
    let file = anchored()
        .add(
            "/Sheet1",
            NewNode::wire("picture")
                .prop(
                    Key::wire("src"),
                    "data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw==",
                )
                .prop(Key::wire("anchor"), "H8:J10"),
        )
        .must()
        .file;
    let file = modify(&file, |s| {
        s.replacen(
            "</draw:frame>",
            r#"<draw:image xlink:href="./Pictures/image1.gif"/></draw:frame>"#,
            1,
        )
    });
    let kept = file.remove("/Sheet1/picture[2]").must();
    assert!(part(&kept, "META-INF/manifest.xml").contains("image/gif"));
    let gone = kept.remove(PIC).must();
    assert!(!part(&gone, "META-INF/manifest.xml").contains("image/"));
}

#[test]
fn large_finite_angles_never_emit_nan() {
    let rotated = anchored()
        .set(PIC, props! {Key::wire("RoTation")=>1e308})
        .must();
    assert!(!part(&rotated, "content.xml").contains("NaN"));
    assert_eq!(prop(&rotated, PIC, "rotation").as_deref(), Some("296"));
}

#[test]
fn relative_path_survives_equal_bytes() {
    let file = modify(&anchored(), |s| {
        s.replace("Pictures/image1.png", "./Pictures/image1.png")
    });
    let same = file.set(PIC, props! {Key::wire("src")=>PNG}).must();
    assert_eq!(file.to_bytes().must(), same.to_bytes().must());
}

#[test]
fn line_edits_split_only_the_repeated_data() {
    let file = repeated(3, 3, r#"<draw:rect draw:name="Badge"/>"#);
    let at = |i| litchi_ops::Placement::Position(litchi_core::Position::new(i));
    for (kind, later, axis) in [
        ("row", "/Sheet1/row[4]", "y"),
        ("col", "/Sheet1/col[D]", "x"),
    ] {
        let check = |book: &File, origin: &str| {
            assert_eq!(book.query("picture").must().count(), 1, "{kind}");
            assert_eq!(prop(book, PIC, axis).as_deref(), Some(origin));
            assert_eq!(part(book, "content.xml").matches("<draw:rect").count(), 1);
        };
        check(
            &file
                .add("/Sheet1", NewNode::wire(kind).at(at(3)))
                .must()
                .file,
            "2",
        );
        check(&file.move_to(later, at(0)).must(), "3");
        check(&file.move_to(later, at(2)).must(), "3");
        check(&file.remove(later).must(), "2");
        let first = if kind == "row" {
            "/Sheet1/row[3]"
        } else {
            "/Sheet1/col[C]"
        };
        let removed = file.remove(first).must();
        assert_eq!(removed.query("picture").must().count(), 0);
        assert!(!part(&removed, "content.xml").contains("<draw:rect"));
    }
}

#[test]
fn moving_an_offset_only_span_retains_its_physical_size() {
    let file = modify(&anchored(), |xml| {
        xml.replace("Sheet1.F7", "Sheet1.C3")
            .replace("table:end-x=\"0cm\"", "table:end-x=\"1cm\"")
            .replace("table:end-y=\"0cm\"", "table:end-y=\"0.2cm\"")
            .replace("svg:width=\"5.08cm\"", "svg:width=\"1cm\"")
            .replace("svg:height=\"2.116667cm\"", "svg:height=\"0.2cm\"")
    });
    let moved = file
        .set(
            PIC,
            props! {Key::wire("X")=>6,Key::wire("Y")=>5,Key::wire("name")=>"Moved"},
        )
        .must();
    let xml = part(&moved, "content.xml");
    for mark in [
        "Sheet1.G6",
        "svg:width=\"1cm\"",
        "svg:height=\"0.2cm\"",
        "table:end-x=\"1cm\"",
        "table:end-y=\"0.2cm\"",
    ] {
        assert!(xml.contains(mark), "{mark}");
    }
}

#[test]
fn resizing_a_repeated_row_keeps_one_copy_of_the_objects() {
    let book = repeated(3, 1, r#"<draw:rect draw:name="Box"/><office:annotation/>"#);
    for (key, val, row) in [
        ("height", "40pt", "4"),
        ("hidden", "true", "3"),
        ("height", "23pt", "5"),
    ] {
        let changed = book
            .set(
                format!("/Sheet1/row[{row}]").as_str(),
                props! {Key::wire(key)=>val},
            )
            .must();
        for path in [PIC, SHAPE] {
            assert_eq!(prop(&changed, path, "y").as_deref(), Some("2"));
        }
        for mark in ["<draw:frame ", "<draw:rect ", "<office:annotation"] {
            assert_eq!(
                part(&changed, "content.xml").matches(mark).count(),
                1,
                "{mark}"
            );
        }
    }
}

fn large_header_images() -> [String; 2] {
    use base64::{Engine as _, engine::general_purpose::STANDARD};
    let mut png = STANDARD.decode(PNG.split_once(',').unwrap().1).unwrap();
    // A valid tEXt chunk, followed by a 300 dpi pHYs before the first IDAT.
    let mut chunks = 100005u32.to_be_bytes().to_vec();
    chunks.extend_from_slice(b"tEXtNote\0");
    chunks.extend(std::iter::repeat_n(b'.', 100000));
    chunks.extend_from_slice(&0x4233b598u32.to_be_bytes());
    chunks.extend_from_slice(b"\0\0\0\tpHYs\0\0\x2e\x23\0\0\x2e\x23\x01\x78\xa5\x3f\x76");
    png.splice(33..33, chunks);
    let mut jpeg = std::fs::read(format!(
        "{}/../../test-data/images/jpg/abstract1.jpg",
        env!("CARGO_MANIFEST_DIR")
    ))
    .unwrap();
    let mut comment = vec![0xff, 0xfe, 0xd6, 0xda];
    comment.resize(55004, b'.');
    jpeg.splice(2..2, comment.repeat(2));
    [
        format!("data:image/png;base64,{}", STANDARD.encode(png)),
        format!("data:image/jpeg;base64,{}", STANDARD.encode(jpeg)),
    ]
}

#[test]
fn long_headers_preserve_crop_on_both_owners_replacement_and_replay() {
    for image in large_header_images() {
        let book = workbook()
            .add(
                "/Sheet1",
                NewNode::wire("picture")
                    .prop(Key::wire("src"), image.as_str())
                    .prop(Key::wire("cropLeft"), 25),
            )
            .must()
            .file;
        let disk = tempfile::Builder::new().suffix(".ods").tempfile().unwrap();
        std::fs::write(disk.path(), book.to_bytes().must()).unwrap();
        let check = |book: &File| {
            let crop = prop(book, PIC, "cropLeft").unwrap().parse::<f64>().unwrap();
            assert!((crop - 25.).abs() < 0.01, "{crop}");
        };
        for file in [
            super::reopen(&book, true),
            litchi_ops::open(disk.path()).must(),
        ] {
            check(&file);
            let dump = file.dump().must();
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let replay = workbook().batch(dump.items(), mode).must().into_file();
                check(&replay);
                assert_eq!(replay.dump().must().items(), dump.items());
            }
            check(&file.set(PIC, props! {Key::wire("Image")=>PNG}).must());
        }
    }
}

#[test]
fn unknown_clip_refuses_replacement_and_warns_at_its_path() {
    let file = modify(
        &anchored()
            .set(PIC, props! {Key::wire("cropLeft")=>20})
            .must(),
        |s| s.replace("rect(", "unknown("),
    );
    let gif = "data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw==";
    for (key, value) in [("ImAge", gif), ("crop.r", "10")] {
        let err = file
            .set(
                PIC,
                props! {Key::wire(key)=>value,Key::wire("name")=>"After"},
            )
            .unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some(key));
    }
    let dump = file.dump().must();
    assert!(
        dump.items()
            .iter()
            .all(|item| item.kind.as_deref() != Some("picture"))
    );
    assert!(
        dump.warnings()
            .iter()
            .any(|e| e.to_string().contains("/sheet[1]/picture[1]")
                && e.to_string().contains("crop"))
    );
}

fn assert_drawing_namespaces(book: &File) {
    use quick_xml::{NsReader, events::Event, name::ResolveResult};
    let xml = part(book, "content.xml");
    let mut reader = NsReader::from_str(&xml);
    loop {
        let (ns, event) = reader.read_resolved_event().unwrap();
        assert!(!matches!(ns, ResolveResult::Unknown(_)));
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                let mut names = Vec::new();
                for attr in tag.attributes() {
                    let attr = attr.unwrap();
                    if attr.key.as_ref().starts_with(b"xmlns") {
                        continue;
                    }
                    let (uri, local) = reader.resolver().resolve_attribute(attr.key);
                    assert!(!matches!(uri, ResolveResult::Unknown(_)), "{:?}", attr.key);
                    assert!(
                        !names.contains(&(uri.clone(), local)),
                        "duplicate {:?} on {:?}",
                        attr.key,
                        tag.name()
                    );
                    names.push((uri, local));
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
}

fn aliased_drawings() -> File {
    let file = workbook()
        .set("/Sheet1/H12", props! {Key::wire("value")=>1})
        .must()
        .add(
            "/Sheet1",
            picture()
                .prop(Key::wire("anchor"), "C3:E6")
                .prop(Key::wire("name"), "Photo")
                .prop(Key::wire("alt"), "View")
                .prop(Key::wire("cropLeft"), 20)
                .prop(Key::wire("rotation"), 30),
        )
        .must()
        .file
        .add(
            "/Sheet1",
            NewNode::wire("shape")
                .prop(Key::wire("anchor"), "C3:E6")
                .prop(Key::wire("name"), "Box")
                .prop(Key::wire("rotation"), 30),
        )
        .must()
        .file;
    modify(&file, |s| {
        let mut s = s
            .replace(
                "office:version=",
                r#"xmlns:t="urn:oasis:names:tc:opendocument:xmlns:table:1.0" office:version="#,
            )
            .replace(" table:end-", " t:end-");
        for (prefix, alias) in [
            ("draw", "d"),
            ("svg", "v"),
            ("fo", "f"),
            ("style", "s"),
            ("xlink", "l"),
        ] {
            s = s
                .replace(&format!("xmlns:{prefix}="), &format!("xmlns:{alias}="))
                .replace(&format!("{prefix}:"), &format!("{alias}:"))
                .replace(
                    &format!("xmlns:{alias}:1.0"),
                    &format!("xmlns:{prefix}:1.0"),
                );
        }
        s
    })
}

#[test]
fn renamed_drawing_attributes_survive_read_edit_and_replay() {
    let file = aliased_drawings();
    assert_drawing_namespaces(&file);
    for (path, kind, name) in [(PIC, "picture", "Photo"), (SHAPE, "shape", "Box")] {
        assert_eq!(file.query(kind).must().count(), 1);
        assert_eq!(prop(&file, path, "name").as_deref(), Some(name));
        assert_eq!(prop(&file, path, "rotation").as_deref(), Some("30"));
        assert_eq!(prop(&file, path, "width").as_deref(), Some("3"));
        let same = file
            .set(
                path,
                props! {Key::wire("name")=>name, Key::wire("rotation")=>30},
            )
            .must();
        assert_eq!(same.to_bytes().must(), file.to_bytes().must());
        let changed=file.set(path,props!{Key::wire("name")=>"New",Key::wire("alt")=>"After",Key::wire("width")=>4,Key::wire("rotation")=>45}).must();
        assert_drawing_namespaces(&changed);
        for (k, v) in [
            ("name", "New"),
            ("alt", "After"),
            ("width", "4"),
            ("rotation", "45"),
        ] {
            assert_eq!(prop(&changed, path, k).as_deref(), Some(v), "{path} {k}");
        }
        let moved = changed
            .set(path, props! {Key::wire("X")=>3,Key::wire("rotation")=>0})
            .must();
        assert_drawing_namespaces(&moved);
        assert_eq!(prop(&moved, path, "x").as_deref(), Some("3"));
        let removed = moved.remove(path).must();
        assert_drawing_namespaces(&removed);
        assert_eq!(removed.query(kind).must().count(), 0);
    }
    assert_eq!(prop(&file, PIC, "cropLeft").as_deref(), Some("20"));
    let changed=file.set(PIC,props!{Key::wire("cropLeft")=>40, Key::wire("title")=>"Changed",Key::wire("brightness")=>10}).must();
    assert_drawing_namespaces(&changed);
    assert_eq!(prop(&changed, PIC, "cropLeft").as_deref(), Some("40"));
    let added = changed
        .add(
            "/Sheet1",
            picture()
                .prop(Key::wire("anchor"), "F7:G9")
                .prop(Key::wire("name"), "More"),
        )
        .must()
        .file;
    assert_drawing_namespaces(&added);
    let replay = workbook()
        .batch(added.dump().must().items(), BatchMode::Atomic)
        .must()
        .into_file();
    assert_drawing_namespaces(&replay);
    assert_eq!(prop(&replay, PIC, "cropLeft").as_deref(), Some("40"));
    assert_eq!(prop(&replay, PIC, "anchorMode").as_deref(), Some("twoCell"));
}

#[test]
fn renamed_end_markers_and_image_links_follow_grid_changes() {
    let file = aliased_drawings();
    let at = |i| litchi_ops::Placement::Position(litchi_core::Position::new(i));
    let shifted = file
        .add("/Sheet1", NewNode::wire("row").at(at(0)))
        .must()
        .file;
    assert_drawing_namespaces(&shifted);
    assert_eq!(
        part(&shifted, "content.xml").matches("Sheet1.F8").count(),
        2
    );
    let wider = file
        .add("/Sheet1", NewNode::wire("col").at(at(3)))
        .must()
        .file;
    assert_drawing_namespaces(&wider);
    assert_eq!(part(&wider, "content.xml").matches("Sheet1.G7").count(), 2);
    assert_eq!(
        part(&wider, "content.xml")
            .matches(r#"v:width="6.773333cm""#)
            .count(),
        2
    );
    let renamed = file
        .set("/Sheet1", props! {Key::wire("name")=>"Other"})
        .must();
    assert_eq!(part(&renamed, "content.xml").matches("Other.F7").count(), 2);
    let mut copy = litchi_ops::BatchItem::new("add");
    copy.parent = Some("/".into());
    copy.from = Some("/Sheet1".into());
    copy.props = Some(litchi_ops::Props::from_wire([("name", "Copy")]));
    let copy = file.apply(copy).must().into_file();
    assert_drawing_namespaces(&copy);
    assert_eq!(part(&copy, "content.xml").matches("Copy.F7").count(), 2);
    let kept = copy.remove("/Sheet1/row[3]").must();
    assert!(part(&kept, "META-INF/manifest.xml").contains("image/png"));
    let removed = kept.remove("/Copy/col[C]").must();
    assert!(!part(&removed, "META-INF/manifest.xml").contains("image/png"));
}

#[test]
fn row_and_cell_prefixes_keep_the_same_drawing_origins() {
    let file = modify(&anchored(), |s| {
        s.replace("xmlns:table=", "xmlns:tt=")
            .replace("table:", "tt:")
            .replace("xmlns:tt:1.0", "xmlns:table:1.0")
    });
    assert_drawing_namespaces(&file);
    assert_eq!(prop(&file, PIC, "x").as_deref(), Some("2"));
    let moved = file
        .set(PIC, props! {Key::wire("x")=>5, Key::wire("y")=>8})
        .must();
    assert_drawing_namespaces(&moved);
    let row = moved
        .add(
            "/Sheet1",
            NewNode::wire("row").at(litchi_ops::Placement::Position(litchi_core::Position::new(
                0,
            ))),
        )
        .must()
        .file;
    assert_drawing_namespaces(&row);
    let renamed = row
        .set("/Sheet1", props! {Key::wire("name")=>"Moved"})
        .must();
    assert_eq!(
        prop(&renamed, "/Moved/picture[1]", "y").as_deref(),
        Some("9")
    );
}

#[test]
fn relocation_retains_local_drawing_namespaces() {
    let file = modify(&anchored(), |s| {
        s.replace(
            "<table:table-cell><draw:frame",
            r#"<table:table-cell xmlns:local="http://www.w3.org/1999/xlink"><draw:frame"#,
        )
        .replace(" xlink:href=", " local:href=")
    });
    assert_drawing_namespaces(&file);
    let moved = file
        .set(PIC, props! {Key::wire("x")=>7,Key::wire("y")=>5})
        .must();
    assert_drawing_namespaces(&moved);
    assert_eq!(prop(&moved, PIC, "src"), prop(&file, PIC, "src"));
}

#[test]
fn changing_drawing_labels_keeps_their_language_and_prefix() {
    let source = modify(&aliased_drawings(), |xml| {
        xml.replace("<v:desc>", r#"<v:desc xml:lang="fr">"#)
            .replace("</v:desc>", r#"</v:desc><v:title xml:lang="en"/>"#)
    });
    let changed = source
        .set(
            PIC,
            props! {Key::wire("alt")=>"Été",Key::wire("title")=>"A & B"},
        )
        .must();
    assert_drawing_namespaces(&changed);
    let xml = part(&changed, "content.xml");
    assert!(
        xml.contains(r#"<v:desc xml:lang="fr">Été</v:desc>"#),
        "{xml}"
    );
    assert!(
        xml.contains(r#"<v:title xml:lang="en">A &amp; B</v:title>"#),
        "{xml}"
    );
}

#[test]
fn foreign_bindings_do_not_capture_new_drawing_fields() {
    let file = modify(&workbook(), |s| {
        s.replace("office:version=",r#"xmlns:draw="urn:foreign" xmlns:svg="urn:foreign" xmlns:style="urn:foreign" xmlns:fo="urn:foreign" office:version="#)
    });
    let added = file
        .add(
            "/Sheet1",
            picture()
                .prop(Key::wire("rotation"), 30)
                .prop(Key::wire("cropLeft"), 20)
                .prop(Key::wire("alt"), "View"),
        )
        .must()
        .file;
    assert_drawing_namespaces(&added);
    for (key, value) in [("rotation", "30"), ("cropLeft", "20"), ("alt", "View")] {
        assert_eq!(prop(&added, PIC, key).as_deref(), Some(value), "{key}");
    }
    let changed = added.set(PIC, props! {Key::wire("cropLeft")=>40}).must();
    assert_drawing_namespaces(&changed);
    assert_eq!(prop(&changed, PIC, "cropLeft").as_deref(), Some("40"));
}

#[test]
fn shape_alt_precedes_text_and_geometry_as_in_excel() {
    let book = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("shape")
                .prop(Key::wire("text"), "Hello")
                .prop(Key::wire("anchor"), "C3:E6"),
        )
        .must()
        .file;
    let changed = book
        .set(
            SHAPE,
            props! {Key::wire("alt")=>"Review",Key::wire("rotation")=>45},
        )
        .must();
    let xml = part(&changed, "content.xml");
    let shape = xml.split_once("<draw:custom-shape").unwrap().1;
    assert!(shape.find("</svg:desc>").unwrap() < shape.find("<text:p").unwrap());
    assert!(shape.find("</svg:desc>").unwrap() < shape.find("<draw:enhanced-geometry").unwrap());
}

#[test]
fn aliased_repeats_do_not_change_the_layout_splitter() {
    let rows = r#"<table:table-row xmlns:t="urn:oasis:names:tc:opendocument:xmlns:table:1.0" t:number-rows-repeated="3"><table:table-cell office:value-type="float" office:value="1"/></table:table-row><table:table-row table:number-rows-repeated="6"/>"#;
    let book = super::structure::input("", "", rows, "", "");
    for row in 1..=3 {
        for (key, value) in [("height", "40pt"), ("hidden", "true")] {
            let after = book
                .set(
                    format!("/S/row[{row}]").as_str(),
                    props! {Key::wire(key)=>value},
                )
                .must();
            let xml = part(&after, "content.xml");
            assert_eq!(xml.matches("t:number-rows-repeated").count(), 1, "{xml}");
            assert_eq!(xml.matches("office:value=\"1\"").count(), 1);
        }
    }
}
