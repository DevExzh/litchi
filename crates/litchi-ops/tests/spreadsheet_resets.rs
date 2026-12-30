//! Verify the fill a cell actually uses, including explicit colourless patterns.
#![cfg(all(feature = "xlsx", feature = "xlsb"))]

use litchi_core::FileFormat;
use litchi_opc::{OpcPackage, PackURI, SourceLimits};
use litchi_ops::{BatchMode, File, Key, OpenOptions, PropValue, Props, SourceMode};
use litchi_xlsb::raw::{Limits, Records, kind};
use quick_xml::{Reader, events::Event};

fn package(file: &File) -> OpcPackage {
    OpcPackage::from_vec(file.to_bytes().unwrap(), SourceLimits::default()).unwrap()
}

fn part<'a>(book: &'a OpcPackage, path: &str) -> &'a [u8] {
    book.get_part(&PackURI::new(path).unwrap()).unwrap().blob()
}

// The stylesheet can still hold the old fill for other cells. Follow the
// cell's XF instead of searching for a colour in the entire part.
fn element<'a>(xml: &'a [u8], tag: &[u8], mut index: usize) -> &'a [u8] {
    let mut reader = Reader::from_reader(xml);
    loop {
        let start = reader.buffer_position() as usize;
        let event = reader.read_event().unwrap();
        match &event {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == tag => {
                if index == 0 {
                    if matches!(event, Event::Start(_)) {
                        reader.read_to_end(e.name()).unwrap();
                    }
                    return &xml[start..reader.buffer_position() as usize];
                }
                index -= 1;
            },
            Event::Eof => panic!("missing element {tag:?}"),
            _ => {},
        }
    }
}

fn index(xml: &[u8], name: &[u8]) -> usize {
    let mut reader = Reader::from_reader(xml);
    match reader.read_event().unwrap() {
        Event::Start(e) | Event::Empty(e) => e.try_get_attribute(name).unwrap().map_or(0, |a| {
            std::str::from_utf8(&a.value).unwrap().parse().unwrap()
        }),
        _ => panic!("expected a cell or XF"),
    }
}

fn resource<'a>(book: &'a OpcPackage, cell: usize, id: &[u8], table: &[u8], tag: &[u8]) -> &'a str {
    let worksheet = part(book, "/xl/worksheets/sheet1.xml");
    let styles = part(book, "/xl/styles.xml");
    let xf = index(element(worksheet, b"c", cell), b"s");
    let record = element(element(styles, b"cellXfs", 0), b"xf", xf);
    std::str::from_utf8(element(element(styles, table, 0), tag, index(record, id))).unwrap()
}

fn fill_record(book: &OpcPackage, cell: usize) -> &[u8] {
    let mut cells = Records::new(part(book, "/xl/worksheets/sheet1.bin"), Limits::DEFAULT)
        .map(Result::unwrap)
        .filter(|r| matches!(r.kind(), kind::CELL_RK | kind::CELL_REAL));
    let record = cells.nth(cell).unwrap();
    let data = record.payload();
    let xf = u32::from_le_bytes([data[4], data[5], data[6], 0]) as usize;
    let records =
        || Records::new(part(book, "/xl/styles.bin"), Limits::DEFAULT).map(Result::unwrap);
    let record = records()
        .skip_while(|r| r.kind() != kind::BEGIN_CELL_XFS)
        .filter(|r| r.kind() == kind::XF)
        .nth(xf)
        .unwrap();
    let id = u16::from_le_bytes(record.payload()[6..8].try_into().unwrap());
    records()
        .filter(|r| r.kind() == kind::FILL)
        .nth(id as usize)
        .unwrap()
        .payload()
}

fn assert_unfilled(book: &OpcPackage, fmt: FileFormat, cell: usize) {
    if fmt == FileFormat::Xlsx {
        let fill = resource(book, cell, b"fillId", b"fills", b"fill");
        assert!(
            fill.contains("patternFill")
                && !fill.contains("solid")
                && !fill.contains("Color")
                && !fill.contains("gradientFill"),
            "{fill}"
        );
    } else {
        let fill = fill_record(book, cell);
        assert_eq!(&fill[..4], &[0; 4]);
    }
}

#[test]
fn solid_fill_resets_to_no_pattern_in_stored_cells_and_ranges() {
    for fmt in [FileFormat::Xlsx, FileFormat::Xlsb] {
        let original = litchi_ops::create(fmt)
            .unwrap()
            .set(
                "/Sheet1/B1:C2",
                Props::new()
                    .with(Key::wire("value"), 42)
                    .with(Key::wire("fill"), "FF0000"),
            )
            .unwrap();
        let bytes = original.to_bytes().unwrap();
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let file =
                litchi_ops::open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode))
                    .unwrap();
            for (range, indices) in [
                ("B1", &[0][..]),
                ("B1:C1", &[0, 1]),
                ("B1:B2", &[0, 2]),
                ("B1:C2", &[0, 1, 2, 3]),
            ] {
                let cmd = format!(
                    r#"[{{"command":"set","path":"/Sheet1/{range}","props":{{"fill":null}}}}]"#
                );
                let items =
                    litchi_ops::batch::from_bytes(cmd.as_bytes(), &Default::default()).unwrap();
                for batch in [BatchMode::Atomic, BatchMode::BestEffort] {
                    let edit = file.batch(&items, batch).unwrap();
                    let saved = package(edit.file());
                    for &i in indices {
                        assert_unfilled(&saved, fmt, i);
                    }
                    let again = edit.file().batch(&items, batch).unwrap();
                    assert!(again.patch().is_noop());
                    assert_eq!(
                        edit.patch()
                            .inverse()
                            .apply(edit.file())
                            .unwrap()
                            .to_bytes()
                            .unwrap(),
                        bytes
                    );
                }
            }
        }
    }
}

#[test]
fn mixed_fill_reset_removes_only_the_foreground_of_a_pattern() {
    for fmt in [FileFormat::Xlsb, FileFormat::Xlsx] {
        let original = litchi_ops::create(fmt)
            .unwrap()
            .set(
                "/Sheet1/A4:B4",
                Props::new()
                    .with(Key::wire("value"), 42)
                    .with(Key::wire("fill"), "FF0000"),
            )
            .unwrap()
            .set(
                "/Sheet1/B4",
                Props::from_wire([("fillPattern", "lightGrid"), ("fillBg", "00FF00")]),
            )
            .unwrap();
        let before = package(&original);
        let painted = original
            .set("/Sheet1/B4", Props::from_wire([("fill", "FF0000")]))
            .unwrap();
        let clear = Props::from_wire([("fill", PropValue::Null)]);
        for path in ["/Sheet1/B4", "/Sheet1/A4:B4"] {
            let changed = painted.set(path, &clear).unwrap();
            let after = package(&changed);
            if path == "/Sheet1/A4:B4" {
                assert_unfilled(&after, fmt, 0);
            }
            // The workbook can retain old shared styles. Compare the bytes
            // of the active fill with the original uncolored pattern.
            if fmt == FileFormat::Xlsx {
                let fill = resource(&after, 1, b"fillId", b"fills", b"fill");
                assert!(fill.contains("lightGrid") && fill.contains("00FF00"));
                assert!(!fill.contains("fgColor"), "{fill}");
                assert_eq!(fill, resource(&before, 1, b"fillId", b"fills", b"fill"));
            } else {
                let fill = fill_record(&after, 1);
                assert_eq!(&fill[4..12], &[0; 8]);
                assert_eq!(fill, fill_record(&before, 1));
            }
            assert!(
                changed.set(path, &clear).unwrap().to_bytes().unwrap()
                    == changed.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn fill_resets_clear_solid_backgrounds_and_preserve_pattern_backgrounds() {
    let sample = litchi_ops::create(FileFormat::Xlsx).unwrap();
    for fill in ["accent2+tint40", "FF0000-00FF00-45"] {
        let painted = sample
            .set("/Sheet1/A1", Props::from_wire([("fill", fill)]))
            .unwrap();
        let reset = painted
            .set("/Sheet1/A1", Props::from_wire([("bg", PropValue::Null)]))
            .unwrap();
        assert_unfilled(&package(&reset), FileFormat::Xlsx, 0);
    }
    let painted = sample
        .set(
            "/Sheet1/A1",
            Props::from_wire([
                ("fill", "AA0022"),
                ("fillPattern", "solid"),
                ("fillBg", "DD0000"),
            ]),
        )
        .unwrap();
    let clear = Props::from_wire([("fill", PropValue::Null)]);
    assert_unfilled(
        &package(&painted.set("/Sheet1/A1", clear).unwrap()),
        FileFormat::Xlsx,
        0,
    );
    for reversed in [false, true] {
        let mut values = [
            ("fill", PropValue::Null),
            ("fillPattern", "darkGray".into()),
            ("fillBg", "00AAFF".into()),
        ];
        if reversed {
            values.reverse();
        }
        let updated = painted.set("/Sheet1/A1", Props::from_wire(values)).unwrap();
        let book = package(&updated);
        let fill = resource(&book, 0, b"fillId", b"fills", b"fill");
        assert!(
            fill.contains("darkGray") && fill.contains("00AAFF") && !fill.contains("AA0022"),
            "{fill}"
        );
        let tinted = updated
            .set("/Sheet1/A1", Props::from_wire([("fill", "accent2+tint40")]))
            .unwrap();
        let reset = tinted
            .set("/Sheet1/A1", Props::from_wire([("bg", PropValue::Null)]))
            .unwrap();
        assert_eq!(
            resource(&package(&reset), 0, b"fillId", b"fills", b"fill"),
            fill
        );
    }
}

#[test]
fn clearing_a_line_removes_its_dependent_colour_and_directions() {
    let source = litchi_ops::create(FileFormat::Xlsx).unwrap();
    for (line, colour) in [
        ("border.left.style", "border.left.color"),
        ("border.all", "border.all.color"),
        ("border", "border.color"),
        ("border.diagonal", "border.diagonal.color"),
    ] {
        let mut props = Props::from_wire([(line, "thin"), (colour, "accent2+tint40")]);
        if line == "border.diagonal" {
            props.push(Key::wire("border.diagonalUp"), true);
            props.push(Key::wire("border.diagonalDown"), true);
        }
        let file = source.set("/Sheet1/A1", props).unwrap();
        let reset = Props::from_wire([(line, PropValue::Null)]);
        let cleared = file.set("/Sheet1/A1", &reset).unwrap();
        let saved = package(&cleared);
        let border = resource(&saved, 0, b"borderId", b"borders", b"border");
        assert!(
            !border.contains("color")
                && !border.contains("style=")
                && !border.contains("diagonalUp")
                && !border.contains("diagonalDown"),
            "{line} {border}"
        );
        assert_eq!(
            cleared
                .set("/Sheet1/A1", reset)
                .unwrap()
                .to_bytes()
                .unwrap(),
            cleared.to_bytes().unwrap()
        );
    }
}

#[test]
fn named_line_survives_the_reset_of_other_sides() {
    let source = litchi_ops::create(FileFormat::Xlsx)
        .unwrap()
        .set(
            "/Sheet1/A1",
            Props::from_wire([("border.all", "thin"), ("border.color", "FF0000")]),
        )
        .unwrap();
    for reversed in [false, true] {
        let mut props = [
            ("border.all", PropValue::Null),
            ("border.top", "double".into()),
        ];
        if reversed {
            props.reverse();
        }
        let file = source.set("/Sheet1/A1", Props::from_wire(props)).unwrap();
        let saved = package(&file);
        let border = resource(&saved, 0, b"borderId", b"borders", b"border");
        assert!(border.contains(r#"<top style="double""#), "{border}");
        assert_eq!(border.matches("FFFF0000").count(), 1, "{border}");
    }
}

#[cfg(feature = "xls")]
#[test]
fn redrawing_an_xls_border_does_not_resurrect_the_old_palette_color() {
    let path = "/Sheet1/A1";
    let file = litchi_ops::create(FileFormat::Xls)
        .unwrap()
        .set(path, Props::from_wire([("value", "one")]))
        .unwrap()
        .set(
            path,
            Props::from_wire([("border.all", "thin"), ("border.color", "FF0000")]),
        )
        .unwrap();
    for line in ["border.left", "border.all"] {
        let cleared = file
            .set(path, Props::from_wire([(line, PropValue::Null)]))
            .unwrap();
        let reopened = litchi_ops::open_bytes(cleared.to_bytes().unwrap()).unwrap();
        let redrawn = reopened
            .set(path, Props::from_wire([(line, "thin")]))
            .unwrap();
        let cell = redrawn.get(path).unwrap();
        let color = |side: &str| {
            cell.view()
                .format()
                .unwrap()
                .find(|f| f.key() == side)
                .map(|f| f.value().to_string())
        };
        assert_eq!(color("border.left.color"), None);
        assert_eq!(
            color("border.right.color").as_deref(),
            (line == "border.left").then_some("#FF0000")
        );
    }
}

#[test]
fn xlsx_reset_preserves_extensions_on_the_color_elements() {
    let path = "/Sheet1/A1";
    let source = litchi_ops::create(FileFormat::Xlsx)
        .unwrap()
        .set(
            path,
            Props::from_wire([
                ("fill", "FF0000"),
                ("border.left", "thin"),
                ("border.left.color", "accent2+tint40"),
            ]),
        )
        .unwrap();
    let mut book = package(&source);
    let styles = book
        .get_part_mut(&PackURI::new("/xl/styles.xml").unwrap())
        .unwrap();
    let xml = std::str::from_utf8(styles.blob())
        .unwrap()
        .replace("<styleSheet ", r#"<styleSheet xmlns:v="urn:vendor" "#)
        .replace("<fgColor ", r#"<fgColor v:note="keep-fill" "#)
        .replace("<color ", r#"<color v:note="keep-border" "#);
    styles.set_blob(xml.into_bytes());
    let file = litchi_ops::open_bytes(litchi_opc::PackageWriter::to_bytes(&book).unwrap()).unwrap();
    for (key, id, table, tag, marker) in [
        ("fill", "fillId", "fills", "fill", "keep-fill"),
        (
            "border.left",
            "borderId",
            "borders",
            "border",
            "keep-border",
        ),
    ] {
        let reset = Props::from_wire([(key, PropValue::Null)]);
        let cleared = file.set(path, &reset).unwrap();
        let saved = package(&cleared);
        let xml = resource(&saved, 0, id.as_bytes(), table.as_bytes(), tag.as_bytes());
        assert!(
            xml.contains(marker)
                && !xml.contains("rgb=")
                && !xml.contains("theme=")
                && !xml.contains("tint="),
            "{xml}"
        );
        assert!(
            cleared.set(path, &reset).unwrap().to_bytes().unwrap() == cleared.to_bytes().unwrap()
        );
    }
}

#[test]
fn xlsb_resets_leave_excels_unused_fill_and_border_colors_intact() {
    // Excel stores indexed colors for the no-pattern fill and automatic
    // colors for the absent lines of its default border.
    let bytes = include_bytes!("../../../test-data/microsoft-office/excel/excel-metadata.xlsb");
    let file = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    for key in [
        "fill",
        "fillBg",
        "border.left",
        "border.all",
        "border.diagonal",
        "border.diagonal.color",
    ] {
        let clear = Props::from_wire([(key, PropValue::Null)]);
        let unchanged = file.set("/Sheet1/A1:B1", clear).unwrap();
        assert!(unchanged.to_bytes().unwrap() == bytes, "{key}");
    }
}
