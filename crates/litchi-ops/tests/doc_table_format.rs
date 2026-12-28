//! Direct table formatting through existing DOC paths.
#![cfg(feature = "doc")]

#[path = "doc_table_format/add.rs"]
mod add;
#[path = "doc_table_format/compatibility.rs"]
mod compatibility;
#[path = "doc_table_format/dump.rs"]
mod dump;

use std::io::Cursor;

use litchi_cfb::{OleFile, OleFileLimits};
use litchi_doc::{Builder, Package};
use litchi_ops::{Props, open_bytes};

fn document(columns: usize) -> Vec<u8> {
    let mut builder = Builder::new();
    builder
        .add_style(litchi_doc::writer::StyleDefinition::new(
            litchi_doc::StyleKind::Table,
            "Light Grid",
        ))
        .unwrap();
    let table = builder.add_table(2, columns).unwrap();
    builder.set_table_cell_text(table, 0, 0, "one").unwrap();
    builder.set_table_cell_text(table, 0, 1, "two").unwrap();
    let mut output = Cursor::new(Vec::new());
    builder.build().unwrap().write_to(&mut output).unwrap();
    output.into_inner()
}

const CELL: &str = "/body/tbl[1]/tr[1]/tc[2]";

#[test]
fn row_marks_keep_adjacent_borders_and_undo_exactly() {
    let source = document(2);
    let initial = open_bytes(source.clone()).unwrap();
    let result = initial
        .edit(|tx| {
            tx.set(
                "/body/table[1]",
                Props::from_wire([
                    ("style", "Light Grid"),
                    ("align", "center"),
                    ("colWidths", "3000,4200"),
                    ("width", "7200dxa"),
                    ("indent", "120"),
                    ("cellSpacing", "30"),
                    ("padding", "80"),
                    ("border.all", "single;4;000000"),
                    ("border.vertical", "dotted;8;445566"),
                ]),
            )?;
            tx.set(
                "/body/tbl[1]/tr[1]",
                Props::from_wire([
                    ("header", "true"),
                    ("height.exact", "36pt"),
                    ("cantSplit", "true"),
                ]),
            )?;
            tx.set(
                "/body/tbl[1]/tr[1]/tc[1]",
                Props::from_wire([("fill", "123456"), ("border.right", "single;8;FF0000")]),
            )?;
            tx.set(
                CELL,
                Props::from_wire([
                    ("width", "4000"),
                    ("fill", "#FFEEDD"),
                    ("valign", "bottom"),
                    ("padding.left", "125"),
                    ("border.left", "double;12;008000"),
                    ("border.tl2br", "single"),
                    ("border.tr2bl", "single"),
                    ("nowrap", "true"),
                    ("fitText", "true"),
                    ("textDirection", "tbRl"),
                ]),
            )?;
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    let bytes = result.file().to_bytes().unwrap();
    let saved = Package::from_bytes(&bytes).unwrap();
    let rows = saved.document().tables().unwrap()[0].rows().unwrap();
    assert!(rows[0].is_header() && !rows[0].properties().unwrap().allow_row_break);
    assert_eq!(rows[0].height(), Some(-720));
    assert!(!rows[1].is_header());
    assert_eq!(rows[1].height(), None);
    for row in &rows {
        let p = row.properties().unwrap();
        assert_eq!(p.table_style_index, Some(15));
        assert_eq!(p.preferred_indent.unwrap().value, 120);
        assert_eq!(p.preferred_width.unwrap().value, 7200);
        assert_eq!(p.cell_spacing.unwrap().width, 30);
        assert_eq!(p.border_vertical.unwrap().color, Some((68, 85, 102)));
    }
    assert_eq!(
        rows[0].properties().unwrap().cell_boundaries,
        [120, 3120, 7120]
    );
    assert_eq!(
        rows[1].properties().unwrap().cell_boundaries,
        [120, 3120, 7320]
    );
    let cells = rows[0].cells().unwrap();
    let left = cells[0].properties().unwrap();
    let right = cells[1].properties().unwrap();
    assert_eq!(cells[0].text().unwrap(), "one");
    assert_eq!(cells[1].text().unwrap(), "two");
    assert_eq!(left.background_color, Some((18, 52, 86)));
    assert_eq!(left.padding_left, Some(80));
    assert!(!left.no_wrap && !left.fit_text);
    assert_eq!(left.borders.right.unwrap().color, Some((255, 0, 0)));
    assert_eq!(right.borders.left.unwrap().color, Some((0, 128, 0)));
    assert!(right.borders.diagonal_down.is_some() && right.borders.diagonal_up.is_some());
    let file = open_bytes(bytes.clone()).unwrap();
    let node = file.get(CELL).unwrap();
    let format = node
        .view()
        .format()
        .unwrap()
        .map(|v| (v.key().to_owned(), v.to_string()))
        .collect::<std::collections::BTreeMap<_, _>>();
    for (key, value) in [
        ("width", "4000dxa"),
        ("fill", "#FFEEDD"),
        ("valign", "bottom"),
        ("padding.left", "125"),
        ("tcFitText", "true"),
        ("nowrap", "true"),
        ("textDirection", "tbRl"),
    ] {
        assert_eq!(format[key], value);
    }
    let mut a = OleFile::open(Cursor::new(&source), OleFileLimits::default()).unwrap();
    let mut b = OleFile::open(Cursor::new(&bytes), OleFileLimits::default()).unwrap();
    assert_eq!(a.list_streams(), b.list_streams());
    for path in a.list_streams() {
        let path = path.iter().map(String::as_str).collect::<Vec<_>>();
        if !matches!(path.as_slice(), ["WordDocument" | "0Table" | "1Table"]) {
            assert_eq!(a.open_stream(&path).unwrap(), b.open_stream(&path).unwrap());
        }
    }
    let restored = result.patch().inverse().apply(result.file()).unwrap();
    assert_eq!(restored.to_bytes().unwrap(), source);
}

#[test]
fn invalid_and_complex_edits_leave_the_original_bytes() {
    let mut nested = Builder::new();
    let table = nested.add_table(1, 2).unwrap();
    nested.add_nested_table_in_cell(table, 0, 0, 1, 1).unwrap();
    for (source, reason) in [
        (nested.build().unwrap().to_bytes().unwrap(), "nested table"),
        (
            include_bytes!("../../../test-data/ole/doc/table-merged-cells.doc").to_vec(),
            "vertically merged",
        ),
    ] {
        let file = open_bytes(source.clone()).unwrap();
        for (path, key, value) in [
            (CELL, "fill", "222222"),
            ("/body/tbl[1]", "align", "center"),
        ] {
            let err = file
                .set(path, Props::from_wire([(key, value)]))
                .unwrap_err();
            assert!(err.message().contains(reason), "{err}");
            assert_eq!(file.to_bytes().unwrap(), source);
        }
    }
    for (source, key, value) in [
        (document(20), "fill", "112233"),
        (document(2), "width", "41000"),
        (document(2), "padding.top", "-10"),
        (document(2), "border.bottom", "unknown"),
    ] {
        let file = open_bytes(source.clone()).unwrap();
        file.get(CELL).unwrap();
        assert!(
            file.set(CELL, Props::from_wire([(key, value)])).is_err(),
            "{key}={value}"
        );
        assert_eq!(file.to_bytes().unwrap(), source);
    }
}

#[test]
fn formatting_many_rows_rebuilds_the_pages_once() {
    let mut builder = Builder::new();
    builder.add_table(200, 3).unwrap();
    let source = builder.build().unwrap().to_bytes().unwrap();
    let edited = open_bytes(source.clone())
        .unwrap()
        .set("/body/tbl[1]", Props::from_wire([("align", "center")]))
        .unwrap()
        .to_bytes()
        .unwrap();
    // One replacement set of formatting pages and one new bin table fit
    // within the cost of two more copies of this simple source document.
    assert!(edited.len() < source.len() * 3);
    let doc = Package::from_bytes(&edited).unwrap();
    let table = doc.document().tables().unwrap().remove(0);
    assert_eq!(table.row_count().unwrap(), 200);
    assert!(
        table
            .iter_rows()
            .all(|row| row.properties().unwrap().justification
                == litchi_doc::parts::tap::TableJustification::Center)
    );
}

fn read(file: &litchi_ops::File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|v| v.key() == key)
        .map(|v| v.to_string())
}

#[test]
fn table_style_keeps_other_sides_when_overriding_one_border() {
    use litchi_doc::{StyleKind, writer::StyleDefinition};
    // The style centres the table. An explicit left alignment matches
    // the original row but must override this style in either order.
    let mut borders = vec![0x8a, 0x54, 1, 0, 0x13, 0xd6, 48];
    for _ in 0..6 {
        borders.extend([0, 0, 255, 0, 8, 1, 0, 0]);
    }
    let mut b = Builder::new();
    let mut style = StyleDefinition::new(StyleKind::Table, "Boxed");
    style.property_sets[0] = borders;
    b.add_style(style).unwrap();
    b.add_table(2, 2).unwrap();
    let file = open_bytes(b.build().unwrap().to_bytes().unwrap()).unwrap();
    let table = "/body/tbl[1]";
    let blue = ("style", "Boxed");
    let red = ("border.top", "single;8;FF0000");
    let styled = file.set(table, Props::from_wire([blue])).unwrap();
    assert_eq!(read(&styled, table, "align").as_deref(), Some("center"));
    let left = ("align", "left");
    for result in [
        styled.set(table, Props::from_wire([red, left])),
        file.set(table, Props::from_wire([blue, red, left])),
        file.set(table, Props::from_wire([left, red, blue])),
    ] {
        let result = result.unwrap();
        assert_eq!(read(&result, table, "align").as_deref(), Some("left"));
        let saved = Package::from_bytes(&result.to_bytes().unwrap()).unwrap();
        for r in saved.document().tables().unwrap()[0].iter_rows() {
            let p = r.properties().unwrap();
            assert_eq!(p.border_top.unwrap().color, Some((255, 0, 0)));
            for side in [
                p.border_left,
                p.border_bottom,
                p.border_right,
                p.border_horizontal,
                p.border_vertical,
            ] {
                assert_eq!(side.unwrap().color, Some((0, 0, 255)));
            }
        }
    }
}

#[test]
fn reported_table_row_and_cell_values_are_exact_noops() {
    let t = "/body/tbl[1]";
    let r = "/body/tbl[1]/tr[1]";
    let file = open_bytes(
        include_bytes!("../../../test-data/ole/doc/HeaderFooterProblematic.doc").to_vec(),
    )
    .unwrap();
    let before = file.to_bytes().unwrap();
    for (path, keys) in [
        (t, &["align", "width"][..]),
        (r, &["header", "cantSplit"]),
        ("/body/tbl[1]/tr[1]/tc[1]", &["width"]),
        (
            "/body/tbl[1]/tr[59]/tc[2]",
            &["valign", "nowrap", "tcFitText", "textDirection"],
        ),
    ] {
        let values = Props::from_wire(keys.iter().map(|&k| (k, read(&file, path, k).unwrap())));
        assert_eq!(
            file.set(path, values).unwrap().to_bytes().unwrap(),
            before,
            "{path}"
        );
    }
    let exact = file
        .set(r, Props::from_wire([("height.exact", "40pt")]))
        .unwrap();
    assert_eq!(read(&exact, r, "height.rule").as_deref(), Some("exact"));
    let reported = read(&exact, r, "height").unwrap();
    assert_eq!(
        exact
            .set(r, Props::from_wire([("height", reported)]))
            .unwrap()
            .to_bytes()
            .unwrap(),
        exact.to_bytes().unwrap()
    );
    let changed = exact
        .set(r, Props::from_wire([("height", "42pt")]))
        .unwrap();
    assert_eq!(read(&changed, r, "height.rule").as_deref(), Some("atLeast"));
}

#[test]
fn mixed_row_values_are_not_reported_as_table_properties() {
    use litchi_doc::{body_text::TableValue as V, parts::tap::TableJustification as A};
    let src = Package::from_bytes(&document(2)).unwrap();
    let rows = src.document().tables().unwrap()[0].rows().unwrap();
    let mut e = src.edit().unwrap();
    e.set_row_values(
        &rows[0],
        None,
        &[
            V::Align(A::Center),
            V::Indent(400),
            V::CellSpacing(20),
            V::Width(6000),
        ],
    )
    .unwrap();
    e.set_row_values(
        &rows[1],
        None,
        &[
            V::Align(A::Right),
            V::Indent(100),
            V::CellSpacing(50),
            V::Width(4000),
        ],
    )
    .unwrap();
    let file = open_bytes(e.commit().unwrap().package().to_bytes().unwrap()).unwrap();
    let t = "/body/tbl[1]";
    for key in ["align", "indent", "cellSpacing"] {
        assert_eq!(read(&file, t, key), None);
    }
    assert_eq!(read(&file, t, "width").as_deref(), Some("6000dxa"));
    let same = file
        .set(t, Props::from_wire([("align", "center")]))
        .unwrap();
    assert_eq!(read(&same, t, "align").as_deref(), Some("center"));
    assert_eq!(read(&same, t, "indent"), None);
}

#[test]
fn table_refusals_explain_the_storage_and_limits() {
    // A second pointer in the compatibility copy is ambiguous.
    let mut source = include_bytes!("../../../test-data/ole/doc/commented-table.doc").to_vec();
    let at = source
        .windows(14)
        .position(|p| {
            p == [
                0x6b, 0x64, 0, 0, 0, 0, 0x16, 0x24, 1, 0x17, 0x24, 1, 0x49, 0x66,
            ]
        })
        .unwrap();
    source[at + 12..at + 18].copy_from_slice(&[0x6b, 0x64, 0, 0, 0, 0]);
    let modern = open_bytes(source.clone()).unwrap();
    let err = modern
        .set(CELL, Props::from_wire([("fill", "112233")]))
        .unwrap_err();
    assert!(err.message().contains("Data stream"), "{err}");
    assert_eq!(modern.to_bytes().unwrap(), source);
    assert!(err.suggestion().is_some_and(|s| s.contains("LibreOffice")));
    let file = open_bytes(document(2)).unwrap();
    for (key, value, limit) in [
        ("width", "0", "31680"),
        ("indent", "-31600", "31560"),
        ("indent", "30000", "31680"),
        ("cellSpacing", "15841", "15840"),
        ("colWidths", "300", "2 cells"),
    ] {
        let err = file
            .set("/body/tbl[1]", Props::from_wire([(key, value)]))
            .unwrap_err();
        assert_eq!(err.property_wire(), Some(key));
        assert!(err.message().contains(limit), "{err}");
    }
    let err = file
        .set(CELL, Props::from_wire([("text", "word")]))
        .unwrap_err();
    assert!(err.suggestion().is_none());
}

#[test]
fn padding_noop_does_not_reorder_existing_properties() {
    let file = open_bytes(document(2)).unwrap();
    let a = file
        .set(CELL, Props::from_wire([("padding.top", "80")]))
        .unwrap();
    let b = a
        .set(CELL, Props::from_wire([("padding.left", "100")]))
        .unwrap();
    let c = b
        .set(CELL, Props::from_wire([("padding.top", "80")]))
        .unwrap();
    assert_eq!(b.to_bytes().unwrap(), c.to_bytes().unwrap());
}

#[test]
fn clearing_an_inherited_table_line_writes_a_cell_override_only_once() {
    let file = open_bytes(document(2))
        .unwrap()
        .set(
            "/body/tbl[1]",
            Props::from_wire([("border.all", "single;12;112233")]),
        )
        .unwrap();
    let clear = Props::from_wire([("border.right", "none")]);
    let changed = file.set(CELL, clear.clone()).unwrap();
    let bytes = changed.to_bytes().unwrap();
    assert!(bytes != file.to_bytes().unwrap());
    assert_eq!(
        open_bytes(bytes.clone())
            .unwrap()
            .set(CELL, clear)
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
}

// Shorten the builder's two-column TDefTable to just the grid. Keep the
// PAPX size by using the old descriptor space for the header look and an
// unknown variable-length SPRM.
fn without_descriptors(bytes: &mut [u8]) {
    let mut count = 0;
    for i in 0..=bytes.len() - 51 {
        if bytes[i..i + 5] == [0x08, 0xd6, 48, 0, 2] {
            bytes[i + 2] = 8;
            bytes[i + 11..i + 20].copy_from_slice(&[0x0a, 0x74, 0, 0, 0x20, 0, 0xfe, 0xd6, 31]);
            count += 1;
        }
    }
    assert!(count > 0);
}

#[test]
fn direct_cell_values_override_a_style_in_either_order_without_tc80() {
    use litchi_doc::parts::tap::{
        BorderStyle, BorderType, CellBorders, CellShading, TableConditionalFormatting,
        TableStyleBorder, TableStyleCondition, TableStyleDefaults, TableStyleShading,
        VerticalAlignment,
    };
    use litchi_doc::writer::{StyleDefinition, tap::generate_table_style_sprms_with_conditionals};
    let line = Some(TableStyleBorder::Border(BorderStyle {
        width: 8,
        color: Some((0, 0, 255)),
        border_type: BorderType::Single,
        spacing: 0,
        shadow: false,
        frame: false,
    }));
    let mut style = StyleDefinition::new(litchi_doc::StyleKind::Table, "Boxed");
    style.property_sets[0] = generate_table_style_sprms_with_conditionals(
        &TableStyleDefaults {
            no_wrap: Some(true),
            vertical_alignment: Some(VerticalAlignment::Center),
            padding_top: Some(200),
            padding_left: Some(200),
            padding_bottom: Some(200),
            padding_right: Some(200),
            shading: Some(TableStyleShading::Shading(CellShading {
                background_color: Some((0, 0, 255)),
                ..Default::default()
            })),
            ..Default::default()
        },
        &[TableConditionalFormatting {
            condition: TableStyleCondition::HeaderRow,
            properties: TableStyleDefaults {
                border_top: line,
                border_left: line,
                border_bottom: line,
                border_right: line,
                border_diagonal_down: line,
                border_diagonal_up: line,
                ..Default::default()
            },
            raw_grpprl: vec![],
        }],
    )
    .unwrap();
    let mut b = Builder::new();
    b.add_style(style).unwrap();
    b.add_table(1, 2).unwrap();
    let mut bytes = b.build().unwrap().to_bytes().unwrap();
    without_descriptors(&mut bytes);
    let base = open_bytes(bytes)
        .unwrap()
        .set("/body/tbl[1]", Props::from_wire([("style", "Boxed")]))
        .unwrap();
    let cells = |file: &litchi_ops::File| {
        let p = Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
        p.document().tables().unwrap()[0].rows().unwrap()[0]
            .cells()
            .unwrap()
    };
    let original = cells(&base);
    let old = original[1].properties().unwrap();
    assert!(old.no_wrap);
    assert_eq!(old.vertical_alignment, VerticalAlignment::Center);
    assert_eq!(old.background_color, Some((0, 0, 255)));
    let lines = old.borders;
    assert!(
        [
            lines.top,
            lines.left,
            lines.bottom,
            lines.right,
            lines.diagonal_down,
            lines.diagonal_up
        ]
        .iter()
        .all(Option::is_some)
    );
    let mut props = [
        ("fill", "FF0000"),
        ("nowrap", "false"),
        ("valign", "top"),
        ("padding.left", "0"),
        ("padding.right", "0"),
        ("padding.top", "0"),
        ("padding.bottom", "0"),
        ("border.left", "none"),
        ("border.right", "none"),
        ("border.top", "none"),
        ("border.bottom", "none"),
        ("border.tl2br", "none"),
        ("border.tr2bl", "none"),
    ];
    for _ in 0..2 {
        let saved = base.set(CELL, Props::from_wire(props)).unwrap();
        let edited = cells(&saved);
        let c = edited[1].properties().unwrap();
        assert!(!c.no_wrap);
        assert_eq!(c.vertical_alignment, VerticalAlignment::Top);
        assert_eq!(c.background_color, Some((255, 0, 0)));
        assert_eq!(
            [
                c.padding_top,
                c.padding_left,
                c.padding_bottom,
                c.padding_right
            ],
            [Some(0); 4]
        );
        assert_eq!(c.borders, CellBorders::default());
        let neighbour = edited[0].properties().unwrap();
        assert_eq!(neighbour.background_color, old.background_color);
        assert_eq!(neighbour.borders, old.borders);
        props.reverse();
        assert!(
            saved
                .set(CELL, Props::from_wire(props))
                .unwrap()
                .to_bytes()
                .unwrap()
                == saved.to_bytes().unwrap()
        );
    }
}

#[test]
fn matching_grid_does_not_hide_a_different_preferred_cell_width() {
    let mut bytes = document(2);
    // Deliberately disagree with the 4320-twip grid in the first TC80.
    for i in 0..=bytes.len() - 51 {
        if bytes[i..i + 5] == [0x08, 0xd6, 48, 0, 2] {
            bytes[i + 13..i + 15].copy_from_slice(&2000i16.to_le_bytes());
        }
    }
    let file = open_bytes(bytes).unwrap();
    let cell = "/body/tbl[1]/tr[1]/tc[1]";
    assert_eq!(read(&file, cell, "width").as_deref(), Some("2000dxa"));
    let saved = file
        .set(
            "/body/tbl[1]",
            Props::from_wire([("colWidths", "4320,4320")]),
        )
        .unwrap();
    assert_eq!(read(&saved, cell, "width").as_deref(), Some("4320dxa"));
}

#[test]
fn column_and_table_widths_must_match_across_every_row() {
    use litchi_doc::{body_text::TableValue as V, parts::tap::TableJustification as A};
    let line = litchi_doc::parts::tap::BorderStyle {
        width: 8,
        color: Some((17, 34, 51)),
        border_type: litchi_doc::parts::tap::BorderType::Single,
        spacing: 0,
        shadow: false,
        frame: false,
    };
    let mut b = Builder::new();
    b.add_style(litchi_doc::writer::StyleDefinition::new(
        litchi_doc::StyleKind::Table,
        "Grid",
    ))
    .unwrap();
    b.add_table(3, 2).unwrap();
    let src = b.build().unwrap();
    let rows = src.document().tables().unwrap()[0].rows().unwrap();
    let mut edit = src.edit().unwrap();
    edit.set_row_values(
        &rows[0],
        None,
        &[
            V::Width(6000),
            V::Columns(vec![2500, 3500]),
            V::Style(15),
            V::CellSpacing(40),
            V::Indent(300),
            V::Padding(15, 50),
            V::Border(63, line),
            V::Align(A::Center),
        ],
    )
    .unwrap();
    edit.set_row_values(&rows[1], None, &[V::Width(4000)])
        .unwrap();
    let file = open_bytes(edit.commit().unwrap().package().to_bytes().unwrap()).unwrap();
    let props = [
        ("width", "6000"),
        ("align", "center"),
        ("style", "Grid"),
        ("indent", "300"),
        ("cellSpacing", "40"),
        ("colWidths", "2500,3500"),
        ("padding", "50"),
        ("border.all", "single;8;112233"),
    ];
    let table = "/body/tbl[1]";
    for n in [1, 2, props.len()] {
        let set = Props::from_wire(props[..n].iter().copied());
        let saved = file.set(table, set.clone()).unwrap();
        let bytes = saved.to_bytes().unwrap();
        let doc = Package::from_bytes(&bytes).unwrap();
        for row in doc.document().tables().unwrap()[0].iter_rows() {
            let tap = row.properties().unwrap();
            assert_eq!(tap.preferred_width.unwrap().value, 6000);
            if n > 1 {
                assert_eq!(tap.justification, A::Center);
            }
            if n == props.len() {
                assert_eq!(tap.table_style_index, Some(15));
                assert_eq!(
                    [
                        tap.border_top,
                        tap.border_left,
                        tap.border_bottom,
                        tap.border_right,
                        tap.border_horizontal,
                        tap.border_vertical
                    ],
                    [Some(line); 6]
                );
                assert_eq!(tap.preferred_indent.unwrap().value, 300);
                assert_eq!(tap.cell_spacing.unwrap().width, 40);
                assert_eq!(tap.cell_boundaries, [300, 2800, 6300]);
                assert!(
                    tap.cell_properties
                        .iter()
                        .all(|c| c.padding_left == Some(50))
                );
            }
        }
        assert!(saved.set(table, set).unwrap().to_bytes().unwrap() == bytes);
    }
}

fn data_stream(bytes: &[u8]) -> Vec<u8> {
    OleFile::open(Cursor::new(bytes), OleFileLimits::default())
        .unwrap()
        .open_stream(&["Data"])
        .unwrap()
}

// Hide the new pointer to exercise the compatibility definition alone.
fn inline_copy(mut bytes: Vec<u8>, offset: usize) -> litchi_ops::File {
    let mut pointer = vec![0x6b, 0x64];
    pointer.extend(u32::try_from(offset).unwrap().to_le_bytes());
    pointer.extend([0x16, 0x24, 1, 0x17, 0x24, 1]);
    let at = bytes
        .windows(pointer.len())
        .position(|p| p == pointer)
        .unwrap();
    bytes[at..at + 2].copy_from_slice(&[0xff, 0x65]);
    open_bytes(bytes).unwrap()
}

#[test]
fn a_shared_list_is_copied_only_for_the_edited_row() {
    let mut source =
        include_bytes!("../../../test-data/microsoft-office/word/word-layout-extensions.doc")
            .to_vec();
    // The two rows have identical PrcData records at offsets 0 and 117.
    let at = source
        .windows(9)
        .position(|p| p == [0x6b, 0x64, 117, 0, 0, 0, 0x16, 0x24, 1])
        .unwrap();
    source[at + 2] = 0;
    let data = data_stream(&source);
    let file = open_bytes(source.clone()).unwrap();
    let first = "/body/tbl[1]/tr[1]";
    let second = "/body/tbl[1]/tr[2]";
    let result = file
        .edit(|tx| {
            tx.set(
                first,
                Props::from_wire([("height.exact", "36pt"), ("header", "true")]),
            )?;
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    let edited = result.file().to_bytes().unwrap();
    assert!(data_stream(&edited).starts_with(&data));
    let inline = inline_copy(edited.clone(), data.len());
    for view in [result.file(), &inline] {
        assert_eq!(read(view, first, "header").as_deref(), Some("true"));
        assert_eq!(read(view, first, "height.rule").as_deref(), Some("exact"));
        assert_eq!(read(view, second, "header").as_deref(), Some("false"));
        assert_eq!(read(view, second, "height"), None);
    }
    assert_eq!(
        result
            .file()
            .set(
                first,
                Props::from_wire([("height", "36pt"), ("header", "true")])
            )
            .unwrap()
            .to_bytes()
            .unwrap(),
        edited
    );
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(result.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        source
    );
}

#[test]
fn external_cell_edits_keep_both_views_and_support_later_edits() {
    let source = include_bytes!("../../../test-data/ole/doc/commented-table.doc").to_vec();
    let file = open_bytes(source.clone()).unwrap();
    let offset = data_stream(&source).len();
    let keys = [
        ("fill", "112233"),
        ("valign", "bottom"),
        ("width", "2222"),
        ("nowrap", "true"),
    ];
    for props in [
        Props::from_wire(keys),
        Props::from_wire(keys.into_iter().rev()),
    ] {
        let cell = file.set(CELL, props).unwrap();
        let bytes = cell.to_bytes().unwrap();
        let inline = inline_copy(bytes.clone(), offset);
        for view in [&cell, &inline] {
            for (key, value) in [
                ("fill", "#112233"),
                ("valign", "bottom"),
                ("width", "2222dxa"),
                ("nowrap", "true"),
            ] {
                assert_eq!(read(view, CELL, key).as_deref(), Some(value));
            }
        }
        assert_eq!(
            cell.set(CELL, Props::from_wire(keys))
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
    let run = "/body/p[2]/r[1]";
    let edited = file
        .edit(|tx| {
            tx.set(CELL, Props::from_wire([("fill", "112233")]))?;
            tx.set(
                "/body/tbl[1]",
                Props::from_wire([("align", "right"), ("colWidths", "3000,4000")]),
            )?;
            tx.set(run, Props::from_wire([("text", "Edited.")]))?;
            tx.set(run, Props::from_wire([("bold", "true")]))?;
            tx.set(
                "/body/tbl[1]/tr[1]",
                Props::from_wire([("cantSplit", "true")]),
            )?;
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    let reopened = open_bytes(edited.file().to_bytes().unwrap()).unwrap();
    assert_eq!(
        reopened.get(run).unwrap().view().text().unwrap().as_deref(),
        Some("Edited.")
    );
    assert_eq!(read(&reopened, run, "bold").as_deref(), Some("true"));
    assert_eq!(read(&reopened, CELL, "fill").as_deref(), Some("#112233"));
    assert_eq!(read(&reopened, CELL, "width").as_deref(), Some("4000dxa"));
    assert_eq!(
        read(&reopened, "/body/tbl[1]", "align").as_deref(),
        Some("right")
    );
    assert_eq!(
        read(&reopened, "/body/tbl[1]/tr[1]", "cantSplit").as_deref(),
        Some("true")
    );
    assert_eq!(
        edited
            .patch()
            .inverse()
            .apply(edited.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        source
    );
}

#[test]
fn huge_row_marks_reopen_with_their_full_compatibility_lists() {
    let source =
        include_bytes!("../../../test-data/microsoft-office/word/word-mailmerge-source.doc");
    let file = open_bytes(source.to_vec()).unwrap();
    let path = "/body/tbl[1]/tr[2]/tc[8]";
    let a = ("fitText", "true");
    let b = ("tcFitText", "false");
    for conflict in [[a, b], [b, a]] {
        assert!(file.set(path, Props::from_wire(conflict)).is_err());
    }
    assert_eq!(file.to_bytes().unwrap(), source);
    let table = "/body/tbl[1]";
    let edited = file
        .set(table, Props::from_wire([("align", "center")]))
        .unwrap();
    let bytes = edited
        .set(path, Props::from_wire([a]))
        .unwrap()
        .to_bytes()
        .unwrap();
    let reopened = open_bytes(bytes).unwrap();
    assert_eq!(read(&reopened, table, "align").as_deref(), Some("center"));
    assert_eq!(read(&reopened, path, "tcFitText").as_deref(), Some("true"));
    assert_eq!(
        read(&reopened, "/body/tbl[1]/tr[3]/tc[8]", "tcFitText").as_deref(),
        Some("false")
    );
}
