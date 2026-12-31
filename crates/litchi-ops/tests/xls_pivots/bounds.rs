//! Pivot tables at the edge of the grid, with named or with unreadable sources.

use super::moves::{at, grouped, insert, place};
use litchi_ops::{Code, File, Key, NewNode, Props};
use litchi_xls::{Package, cell_values::SemanticPatch};

/// The start of the stored view of the report `E8:F13`.
const VIEW: [u16; 7] = [7, 12, 4, 5, 9, 9, 5];
/// The stored source `Sheet1!B4:C18`.
const SOURCE: &[u8] = b"\x03\x00\x11\x00\x01\x02\x07\x00\x00\x02Sheet1";

fn wire(values: &[u16]) -> Vec<u8> {
    values.iter().flat_map(|v| v.to_le_bytes()).collect()
}

fn patched(file: &File, old: &[u8], new: &[u8]) -> File {
    assert_eq!(old.len(), new.len());
    let mut bytes = file.to_bytes().unwrap();
    let start = bytes.windows(old.len()).position(|b| b == old).unwrap();
    bytes[start..start + new.len()].copy_from_slice(new);
    litchi_ops::open_bytes(bytes).unwrap()
}

/// The report and the source of `grouped`, each moved to a new first cell.
fn placed(report: (u16, u16), source: (u16, u8)) -> File {
    let (row, column) = report;
    let view = [
        row,
        row + 5,
        column,
        column + 1,
        row + 2,
        row + 2,
        column + 1,
    ];
    let file = patched(&grouped(), &wire(&VIEW), &wire(&view));
    let mut data = wire(&[source.0, source.0 + 14]);
    data.extend([source.1, source.1 + 1]);
    data.extend(&SOURCE[6..]);
    patched(&file, SOURCE, &data)
}

fn assert_refused(result: litchi_ops::Result<File>, name: &str) {
    let error = result.unwrap_err();
    assert!(error.message().contains("pivot"), "{error}");
    assert!(error.message().contains(name), "{error}");
}

#[test]
fn ranges_leave_the_last_row_and_column_with_both_ends() {
    let file = placed((65530, 4), (65521, 1));
    assert_eq!(
        place(&file),
        ("Sheet1!B65522:C65536".into(), "E65531:F65536".into())
    );
    let after = file.remove("/sheet[1]/row[100]").unwrap();
    assert_eq!(
        place(&after),
        ("Sheet1!B65521:C65535".into(), "E65530:F65535".into())
    );
    assert_refused(insert(&file, "row", 0), "Sheet1");

    let file = placed((7, 254), (3, 254));
    assert_eq!(place(&file), ("Sheet1!IU4:IV18".into(), "IU8:IV13".into()));
    let after = file.remove("/sheet[1]/col[100]").unwrap();
    assert_eq!(place(&after), ("Sheet1!IT4:IU18".into(), "IT8:IU13".into()));
    assert_refused(insert(&file, "column", 0), "Sheet1");
}

#[test]
fn stored_inverses_are_exact_at_the_last_row_and_column() {
    let stored = |patch: &SemanticPatch| {
        SemanticPatch::from_deterministic_json(&patch.to_deterministic_json().unwrap()).unwrap()
    };
    for gap in 0..3_u16 {
        let near = placed((65530 - gap, 4), (65521 - gap, 1));
        let side = placed((7, 254 - gap), (3, 254 - gap as u8));
        let (last, column) = (
            65536 - u32::from(gap),
            ["$IU$1:$IV$4", "$IT$1:$IU$4", "$IS$1:$IT$4"],
        );
        let named_near = named(&format!("Sheet1!$C${}:$D${last}", last - 3));
        let named_side = named(&format!("Sheet1!{}", column[usize::from(gap)]));
        for (file, sheet, rows) in [
            (near, 0, true),
            (side, 0, false),
            (named_near, 1, true),
            (named_side, 1, false),
        ] {
            let source = Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
            let mut edit = source.edit().unwrap();
            let added = if rows {
                edit.insert_rows(sheet, 0, 1)
            } else {
                edit.insert_columns(sheet, 0, 1)
            };
            let result = added.and_then(|()| edit.commit());
            if gap == 0 {
                assert!(result.is_err());
                continue;
            }
            let result = result.unwrap();
            let undone = result
                .package()
                .apply_semantic(&stored(result.patch().inverse().semantic()))
                .unwrap();
            assert!(
                undone.package().cell_values().unwrap().workbook_stream()
                    == source.cell_values().unwrap().workbook_stream(),
                "{gap} {sheet} {rows}"
            );
        }
    }
}

/// The pivot of the first sheet reads `Sheet1!C1:D4` of the second sheet by
/// the name `SourceTable`.
fn named(definition: &str) -> File {
    let file = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/libreoffice-core/sc/qa/unit/data/xls/pivottable_empty_item.xls"
    ))
    .unwrap();
    let name = NewNode::wire("namedrange")
        .prop(Key::wire("name"), "SourceTable")
        .prop(Key::wire("ref"), definition);
    let file = file.add("/", name).unwrap().file;
    patched(
        &file,
        b"\x51\x00\x10\x00\x00\x00\x03\x00\x02\x03\x07\x00\x00\x02Sheet1",
        b"\x52\x00\x10\x00\x0b\x00\x00SourceTable\x00\x00",
    )
}

fn insert_on(
    file: &File,
    sheet: usize,
    axis: &'static str,
    index: usize,
) -> litchi_ops::Result<File> {
    file.add(
        format!("/sheet[{sheet}]").as_str(),
        at(NewNode::wire(axis), index),
    )
    .map(|added| added.file)
}

#[test]
fn a_named_source_keeps_its_fields() {
    let file = named("Sheet1!$C$1:$D$4");
    assert_refused(insert_on(&file, 2, "column", 3), "SourceTable");
    for (sheet, axis, index, expected) in [
        (2, "column", 0, "'Sheet1'!$D$1:$E$4"),
        (2, "row", 0, "'Sheet1'!$C$2:$D$5"),
        (2, "row", 2, "'Sheet1'!$C$1:$D$5"),
        (1, "row", 0, "'Sheet1'!$C$1:$D$4"),
        (1, "column", 0, "'Sheet1'!$C$1:$D$4"),
    ] {
        let after = insert_on(&file, sheet, axis, index).unwrap();
        assert_eq!(definition(&after), expected, "{sheet} {axis} {index}");
    }
}

fn definition(file: &File) -> String {
    let node = file.get("/namedrange[1]").unwrap();
    node.view().text().unwrap().unwrap().into_owned()
}

#[test]
fn a_named_source_moves_with_both_ends_at_the_edge_of_the_grid() {
    for (low, high, axis, line) in [
        ("$C$65532:$D$65535", "$C$65533:$D$65536", "row", "row[100]"),
        ("$IT$1:$IU$4", "$IU$1:$IV$4", "column", "col[100]"),
    ] {
        let line = format!("/sheet[2]/{line}");
        let [low_text, high_text] = [low, high].map(|range| format!("'Sheet1'!{range}"));
        let file = named(&format!("Sheet1!{low}"));
        let after = insert_on(&file, 2, axis, 0).unwrap();
        assert_eq!(definition(&after), high_text);
        let back = after.remove(line.as_str()).unwrap();
        assert_eq!(definition(&back), low_text);

        let file = named(&format!("Sheet1!{high}"));
        assert_refused(insert_on(&file, 2, axis, 0), "SourceTable");
        let after = file.remove(line.as_str()).unwrap();
        assert_eq!(definition(&after), low_text);
        let back = insert_on(&after, 2, axis, 0).unwrap();
        assert_eq!(definition(&back), high_text);
    }
}

#[test]
fn a_named_source_of_whole_columns_keeps_its_rows() {
    let file = named("Sheet1!$C$1:$D$65536");
    for index in [0, 2] {
        let after = insert_on(&file, 2, "row", index).unwrap();
        assert_eq!(definition(&after), definition(&file));
    }
    let after = insert_on(&file, 2, "column", 0).unwrap();
    assert_eq!(definition(&after), "'Sheet1'!$D$1:$E$65536");
    assert_refused(insert_on(&file, 2, "column", 3), "SourceTable");
}

#[test]
fn a_name_that_is_not_one_range_blocks_the_sheets_it_can_reach() {
    for definition in [
        "Sheet1!$C$1:$D$4,Sheet1!$F$1:$G$4",
        "OFFSET(Sheet1!$C$1,0,0,4,2)",
    ] {
        let file = named(definition);
        assert_refused(insert_on(&file, 2, "row", 0), "SourceTable");
        assert_refused(insert_on(&file, 2, "column", 5), "SourceTable");
        insert_on(&file, 1, "row", 0).unwrap();
    }
    let file = named("INDIRECT(\"Sheet1!C1:D4\")");
    assert_refused(insert_on(&file, 1, "row", 0), "SourceTable");
    assert_refused(insert_on(&file, 2, "row", 0), "SourceTable");
}

#[test]
fn edits_that_an_unreadable_source_may_depend_on_are_refused() {
    let mut data = SOURCE.to_vec();
    data[8] = 2;
    let file = patched(&grouped(), SOURCE, &data);
    let before = file.to_bytes().unwrap();
    assert_refused(insert(&file, "row", 0), "Sheet1");
    assert_refused(insert(&file, "column", 0), "Sheet1");
    let rename = |file: &File| file.set("/sheet[1]", Props::from_wire([("name", "Sales")]));
    assert_refused(rename(&file), "");
    assert!(file.to_bytes().unwrap() == before);

    let file = named("Sheet1!$C$1:$D$4");
    let file = patched(
        &file,
        b"\x0b\x00\x00SourceTable",
        b"\x0b\x00\x02SourceTable",
    );
    assert_refused(insert_on(&file, 1, "row", 0), "Sheet2");
    assert_refused(insert_on(&file, 2, "row", 0), "Sheet1");
    assert_refused(rename(&file), "");
    assert_refused(file.remove("/namedrange[1]"), "");
    for (key, value) in [("NaMe", "Other"), ("ScOpE", "Sheet1")] {
        let error = file
            .set("/namedrange[1]", Props::from_wire([(key, value)]))
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some(key));
        assert!(error.message().contains("pivot"), "{error}");
    }
    file.set("/namedrange[1]", Props::from_wire([("comment", "kept")]))
        .unwrap();
}

#[test]
fn damaged_report_cells_do_not_wrap() {
    for (field, value, axis) in [
        (4, u16::MAX, "row"),
        (5, u16::MAX, "row"),
        (6, 255, "column"),
    ] {
        let mut view = VIEW;
        view[field] = value;
        let file = patched(&grouped(), &wire(&VIEW), &wire(&view));
        assert_refused(insert(&file, axis, 0), "PivotTable3");
    }
}

#[test]
fn coordinates_and_constants_are_not_mistaken_for_names() {
    let mut definitions: Vec<String> = [
        "OFFSET(Sheet1!$C$1,0,0,35,57)",
        "OFFSET(Sheet1!$C$1,0,0,148,2)",
        "OFFSET(Sheet1!$C$1,0,0,4,LEN(\"#9CYcy\"))",
        "OFFSET(Sheet1!$C$1,0,0,4,35.57)",
    ]
    .map(String::from)
    .into();
    for row in [35, 36, 37, 58, 68, 90, 100, 122, 149] {
        definitions.push(format!("OFFSET(Sheet1!$C${row},0,0,4,2)"));
    }
    for column in ["AJ", "BF", "BP", "CL", "CV", "DR", "ES"] {
        definitions.push(format!("OFFSET(Sheet1!${column}$1,0,0,4,2)"));
    }
    for definition in definitions {
        let file = named(&definition)
            .add(
                "/",
                NewNode::wire("sheet").prop(Key::wire("name"), "Elsewhere"),
            )
            .unwrap()
            .file
            .add(
                "/sheet[3]",
                NewNode::wire("cell")
                    .prop(Key::wire("ref"), "B2")
                    .prop(Key::wire("value"), "x"),
            )
            .unwrap()
            .file;
        for (axis, moved) in [("row", "/sheet[3]/B3"), ("column", "/sheet[3]/C2")] {
            let after = insert_on(&file, 3, axis, 0).unwrap();
            let node = after.get(moved).unwrap();
            assert_eq!(
                node.view().text().unwrap().as_deref(),
                Some("x"),
                "{definition}"
            );
            assert_refused(insert_on(&file, 2, axis, 0), "SourceTable");
        }
    }
}

#[test]
fn a_name_inside_a_named_source_blocks_every_sheet() {
    let file = named("OFFSET(Sheet1!$C$1,0,0,4,2)");
    let bytes = file.to_bytes().unwrap();
    // The first operand is the reference to C1. Put a name in its place, with
    // two parentheses to keep the length, or a name of another workbook.
    let prefix = b"SourceTable\x19\x01\x00\x00";
    let start = bytes
        .windows(prefix.len())
        .position(|b| b == prefix)
        .unwrap()
        + prefix.len();
    let operand = &bytes[start..start + 7];
    assert_eq!(operand[0], 0x3a);
    for name in [
        [0x23, 1, 0, 0, 0, 0x15, 0x15],
        [0x39, operand[1], operand[2], 1, 0, 0, 0],
    ] {
        let file = patched(&file, operand, &name);
        assert_refused(insert_on(&file, 1, "row", 0), "SourceTable");
        assert_refused(insert_on(&file, 2, "column", 5), "SourceTable");
    }
}

/// `named` with `SUM(SourceTable)` and its stored result `sum` in `Sheet2!K1`.
fn summed(definition: &str, sum: f64) -> File {
    let cell = |file: &File, cell: &'static str, key: &'static str, value: &'static str| {
        let node = NewNode::wire("cell")
            .prop(Key::wire("ref"), cell)
            .prop(Key::wire(key), value);
        file.add("/sheet[1]", node).unwrap().file
    };
    let file = cell(&named(definition), "K1", "formula", "SUM($K$20:$L$30)");
    // The formula writer takes no names. Five bytes of a name and four
    // parentheses replace the nine bytes of the range.
    let end = b"\x01\x00\x00\x00\x00\x00\x0d\x00";
    // The placeholder of a result that is not calculated yet.
    let old = [&b"\x03\0LCHI\xff\xff"[..], &end[..]].concat();
    let new = [&sum.to_le_bytes(), &end[..]].concat();
    let range = b"\x25\x13\x00\x1d\x00\x0a\x00\x0b\x00";
    let name = b"\x23\x01\x00\x00\x00\x15\x15\x15\x15";
    patched(
        &file,
        &[&old[..], range].concat(),
        &[&new[..], name].concat(),
    )
}

#[test]
fn lines_inserted_first_above_a_whole_named_source_can_be_removed() {
    // The sum of the numbers in `Sheet1!C:D` and in the first four rows.
    let columns = summed("Sheet1!$C$1:$D$65536", 13126.0);
    let rows = summed("Sheet1!$A$1:$IV$4", 140_260.0);
    for (file, by_rows) in [(&columns, true), (&rows, false)] {
        let source = Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
        let stream = |package: &Package| {
            let cells = package.cell_values().unwrap();
            cells.workbook_stream().to_vec()
        };
        let check = |package: &Package| {
            let after = litchi_ops::open_bytes(package.to_bytes().unwrap()).unwrap();
            assert_eq!(definition(&after), definition(file));
            let [old, new] = [file, &after].map(|file| {
                let node = file.get("/sheet[1]/K1").unwrap();
                let view = node.view();
                let formula = view.format().unwrap().find(|p| p.key() == "formula");
                (
                    view.text().unwrap().unwrap().into_owned(),
                    formula.unwrap().value().to_string(),
                )
            });
            assert!(new.1.contains("SourceTable"), "{}", new.1);
            assert_eq!(new, old);
        };
        check(&source);
        for count in [1_u8, 2] {
            let mut edit = source.edit().unwrap();
            if by_rows {
                edit.insert_rows(1, 0, count.into()).unwrap();
            } else {
                edit.insert_columns(1, 0, count).unwrap();
            }
            let result = edit.commit().unwrap();
            let inserted = Package::from_bytes(&result.package().to_bytes().unwrap()).unwrap();
            check(&inserted);

            let stored = result.patch().inverse().semantic().to_deterministic_json();
            let stored = SemanticPatch::from_deterministic_json(&stored.unwrap()).unwrap();
            let undone = inserted.apply_semantic(&stored).unwrap();
            assert!(stream(undone.package()) == stream(&source));

            let mut edit = inserted.edit().unwrap();
            if by_rows {
                edit.delete_rows(1, 0, count.into()).unwrap();
            } else {
                edit.delete_columns(1, 0, count).unwrap();
            }
            let result = edit.commit().unwrap();
            check(result.package());
            assert!(stream(result.package()) == stream(&source));
        }
        let (axis, line) = if by_rows {
            ("row", "row[1]")
        } else {
            ("column", "col[1]")
        };
        let after = insert_on(file, 2, axis, 0).unwrap();
        let back = after.remove(format!("/sheet[2]/{line}").as_str()).unwrap();
        assert_eq!(definition(&back), definition(file));
    }
}
