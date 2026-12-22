//! Direct table formatting through existing DOC paths.
#![cfg(feature = "doc")]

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
        (
            include_bytes!("../../../test-data/ole/doc/commented-table.doc").to_vec(),
            "fill",
            "222222",
        ),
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
    let mut borders = vec![0x13, 0xd6, 48];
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
    for result in [
        styled.set(table, Props::from_wire([red])),
        file.set(table, Props::from_wire([blue, red])),
        file.set(table, Props::from_wire([red, blue])),
    ] {
        let saved = Package::from_bytes(&result.unwrap().to_bytes().unwrap()).unwrap();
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
    let modern =
        open_bytes(include_bytes!("../../../test-data/ole/doc/commented-table.doc").to_vec())
            .unwrap();
    let err = modern
        .set(CELL, Props::from_wire([("fill", "112233")]))
        .unwrap_err();
    assert!(err.message().contains("Data stream"), "{err}");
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
