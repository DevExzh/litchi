//! Unified PPTX table rows: `tr` add with seed texts and
//! placement, `set height`, `remove`, merge consistency, on both owners and
//! after a byte round trip.
#![cfg(feature = "pptx")]

use litchi_ops::{Code, File, NewNode, OpenOptions, Placement, SourceMode, props};

const TABLE: &str = "/slide[1]/table[1]";

fn fixture() -> Vec<u8> {
    let mut builder = litchi_pptx::builder::Builder::new().unwrap();
    builder.presentation().unwrap().add_slide().unwrap();
    let package = builder.build().unwrap();
    let mut edit = package.edit().unwrap();
    edit.add_table(
        0usize,
        &[
            vec!["a1".to_owned(), "b1".to_owned()],
            vec!["a2".to_owned(), "b2".to_owned()],
        ],
        (0, 1_000_000, 2_000_000, 600_000),
    )
    .unwrap();
    edit.commit().unwrap().into_package().to_bytes().unwrap()
}

fn open(bytes: &[u8], eager: bool) -> File {
    litchi_ops::open_bytes_with(
        bytes.to_vec(),
        &OpenOptions::new().source_mode(if eager {
            SourceMode::Eager
        } else {
            SourceMode::Auto
        }),
    )
    .unwrap()
}

fn reopen(file: &File, eager: bool) -> File {
    open(&file.to_bytes().unwrap(), eager)
}

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap_or_default()
        .into_owned()
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).unwrap();
    node.view()
        .format()
        .unwrap()
        .find(|property| property.key() == key)
        .map(|property| property.value().to_string())
}

fn code(result: litchi_ops::Result<impl Sized>) -> Code {
    match result {
        Ok(_) => panic!("expected a refusal"),
        Err(error) => error.code(),
    }
}

fn rows(file: &File) -> usize {
    prop(file, TABLE, "rows").unwrap().parse().unwrap()
}

#[test]
fn rows_are_added_with_seed_texts_and_placement() {
    let bytes = fixture();
    for eager in [false, true] {
        let file = open(&bytes, eager);
        let height = prop(&file, &format!("{TABLE}/tr[1]"), "height").unwrap();
        let end = file
            .add(
                TABLE,
                NewNode::wire("row")
                    .prop(litchi_ops::Key::wire("c1"), "Bob")
                    .prop(litchi_ops::Key::wire("c2"), "205"),
            )
            .unwrap();
        assert_eq!(end.path.to_string(), "/slide[1]/table[1]/tr[3]");
        let start = end
            .file
            .add(
                TABLE,
                NewNode::wire("tr")
                    .prop(litchi_ops::Key::wire("c2"), "head")
                    .prop(litchi_ops::Key::wire("height"), "0.5in")
                    .at(Placement::Start),
            )
            .unwrap();
        assert_eq!(start.path.to_string(), "/slide[1]/table[1]/tr[1]");
        let after = start
            .file
            .add(
                TABLE,
                NewNode::wire("tr")
                    .prop(litchi_ops::Key::wire("cols"), 2)
                    .at(Placement::after("/slide[1]/table[1]/tr[2]").unwrap()),
            )
            .unwrap();
        assert_eq!(after.path.to_string(), "/slide[1]/table[1]/tr[3]");
        for file in [&after.file, &reopen(&after.file, eager)] {
            assert_eq!(rows(file), 5, "{eager}");
            assert_eq!(text(file, "/slide[1]/table[1]/tr[1]/tc[2]"), "head");
            assert_eq!(text(file, "/slide[1]/table[1]/tr[1]/tc[1]"), "");
            assert_eq!(text(file, "/slide[1]/table[1]/tr[2]/tc[1]"), "a1");
            assert_eq!(text(file, "/slide[1]/table[1]/tr[3]/tc[1]"), "");
            assert_eq!(text(file, "/slide[1]/table[1]/tr[5]/tc[1]"), "Bob");
            assert_eq!(text(file, "/slide[1]/table[1]/tr[5]/tc[2]"), "205");
            assert_eq!(
                prop(file, "/slide[1]/table[1]/tr[1]", "height").as_deref(),
                Some("1.27cm")
            );
            // A new row takes the first row's height by default.
            assert_eq!(
                prop(file, "/slide[1]/table[1]/tr[5]", "height"),
                Some(height.clone())
            );
        }
        // The input handle is unchanged.
        assert_eq!(rows(&file), 2);
    }
}

#[test]
fn row_seed_texts_and_cols_are_checked() {
    let file = open(&fixture(), false);
    assert_eq!(
        code(file.add(
            TABLE,
            NewNode::wire("tr").prop(litchi_ops::Key::wire("cols"), 3)
        )),
        Code::InvalidValue
    );
    assert_eq!(
        code(file.add(
            TABLE,
            NewNode::wire("tr").prop(litchi_ops::Key::wire("c3"), "x")
        )),
        Code::OutOfRange
    );
    assert_eq!(
        code(file.add(
            TABLE,
            NewNode::wire("tr").prop(litchi_ops::Key::wire("c21"), "x")
        )),
        Code::UnsupportedProperty
    );
    assert_eq!(
        code(file.add("/slide[1]", NewNode::wire("tr"))),
        Code::UnsupportedType
    );
}

#[test]
fn row_height_is_set_and_the_frame_follows() {
    let bytes = fixture();
    for eager in [false, true] {
        let file = open(&bytes, eager);
        let table_height = |file: &File| prop(file, TABLE, "height");
        let before = table_height(&file);
        let set = file
            .set(
                "/slide[1]/table[1]/tr[2]",
                props! { litchi_ops::Key::wire("height") => "2in" },
            )
            .unwrap();
        let file = reopen(&set, eager);
        assert_eq!(
            prop(&file, "/slide[1]/table[1]/tr[2]", "height").as_deref(),
            Some("5.08cm")
        );
        assert_ne!(table_height(&file), before);
        // An equal height is an exact no-op.
        let again = file
            .set(
                "/slide[1]/table[1]/tr[2]",
                props! { litchi_ops::Key::wire("height") => "2in" },
            )
            .unwrap();
        assert_eq!(again.to_bytes().unwrap(), file.to_bytes().unwrap());
        assert_eq!(
            code(file.set(
                "/slide[1]/table[1]/tr[2]",
                props! { litchi_ops::Key::wire("height") => "-1in" }
            )),
            Code::InvalidValue
        );
    }
}

#[test]
fn rows_are_removed_but_one_is_kept() {
    let bytes = fixture();
    for eager in [false, true] {
        let file = open(&bytes, eager);
        let removed = file.remove("/slide[1]/table[1]/tr[1]").unwrap();
        let file = reopen(&removed, eager);
        assert_eq!(rows(&file), 1);
        assert_eq!(text(&file, "/slide[1]/table[1]/tr[1]/tc[1]"), "a2");
        assert_eq!(
            code(file.remove("/slide[1]/table[1]/tr[1]")),
            Code::UnsupportedCapability
        );
    }
}

#[test]
fn tables_are_added_from_data_or_a_grid() {
    let bytes = fixture();
    for eager in [false, true] {
        let file = open(&bytes, eager);
        let added = file
            .add(
                "/slide[1]",
                NewNode::wire("table")
                    .prop(litchi_ops::Key::wire("data"), "Name,Score;Ann,9;Bob")
                    .prop(litchi_ops::Key::wire("x"), "1in")
                    .prop(litchi_ops::Key::wire("width"), "4in")
                    .prop(litchi_ops::Key::wire("name"), "Scores"),
            )
            .unwrap();
        assert_eq!(added.path.to_string(), "/slide[1]/table[2]");
        let file = reopen(&added.file, eager);
        let table = "/slide[1]/table[2]";
        assert_eq!(prop(&file, table, "rows").as_deref(), Some("3"));
        assert_eq!(prop(&file, table, "cols").as_deref(), Some("2"));
        assert_eq!(prop(&file, table, "name").as_deref(), Some("Scores"));
        assert_eq!(text(&file, "/slide[1]/table[2]/tr[2]/tc[2]"), "9");
        assert_eq!(text(&file, "/slide[1]/table[2]/tr[3]/tc[2]"), "");
        // The default grid is three by three; rows and cols widen data.
        let grid = file.add("/slide[1]", NewNode::wire("table")).unwrap();
        assert_eq!(
            prop(&grid.file, "/slide[1]/table[3]", "rows").as_deref(),
            Some("3")
        );
        assert_eq!(
            prop(&grid.file, "/slide[1]/table[3]", "cols").as_deref(),
            Some("3")
        );
        assert_eq!(
            prop(&grid.file, "/slide[1]/table[3]", "name").as_deref(),
            Some("Table 3")
        );
        let wide = file
            .add(
                "/slide[1]",
                NewNode::wire("table")
                    .prop(litchi_ops::Key::wire("data"), "a")
                    .prop(litchi_ops::Key::wire("cols"), 4),
            )
            .unwrap();
        assert_eq!(
            prop(&wide.file, "/slide[1]/table[3]", "cols").as_deref(),
            Some("4")
        );
        // The new table takes row and column edits.
        let more = grid
            .file
            .add(
                "/slide[1]/table[3]",
                NewNode::wire("tr").prop(litchi_ops::Key::wire("c3"), "z"),
            )
            .unwrap();
        assert_eq!(text(&more.file, "/slide[1]/table[3]/tr[4]/tc[3]"), "z");
        assert_eq!(
            code(file.add(
                "/slide[1]",
                NewNode::wire("table").prop(litchi_ops::Key::wire("rows"), 0)
            )),
            Code::InvalidValue
        );
        assert_eq!(
            code(file.add("/slide[1]/table[1]", NewNode::wire("table"))),
            Code::UnsupportedType
        );
    }
}

/// `ppt/tables/tables-nested.sh:86`: a table-level set of the
/// frame's name and the six style switches; equal values are a no-op, and
/// add-only keys are refused without a change.
#[test]
fn table_name_and_style_switches_are_set() {
    let bytes = fixture();
    for eager in [false, true] {
        let file = open(&bytes, eager);
        let set = file
            .set(
                TABLE,
                props! {
                    litchi_ops::Key::wire("name") => "QuarterlySales",
                    litchi_ops::Key::wire("firstRow") => true,
                    litchi_ops::Key::wire("lastRow") => true,
                    litchi_ops::Key::wire("firstCol") => true,
                    litchi_ops::Key::wire("lastCol") => false,
                    litchi_ops::Key::wire("bandedRows") => true,
                    litchi_ops::Key::wire("bandedCols") => false,
                },
            )
            .unwrap();
        for read in [reopen(&set, false), reopen(&set, true)] {
            assert_eq!(
                prop(&read, TABLE, "name").as_deref(),
                Some("QuarterlySales")
            );
            assert_eq!(prop(&read, TABLE, "firstRow").as_deref(), Some("true"));
            assert_eq!(prop(&read, TABLE, "lastRow").as_deref(), Some("true"));
            assert_eq!(prop(&read, TABLE, "firstCol").as_deref(), Some("true"));
            assert_eq!(prop(&read, TABLE, "lastCol"), None);
            assert_eq!(prop(&read, TABLE, "bandedRows").as_deref(), Some("true"));
            assert_eq!(prop(&read, TABLE, "bandedCols"), None);
        }
        let off = set
            .set(
                TABLE,
                props! { litchi_ops::Key::wire("bandedRows") => false },
            )
            .unwrap();
        assert_eq!(prop(&off, TABLE, "bandedRows").as_deref(), Some("false"));
        let same = set
            .set(
                TABLE,
                props! { litchi_ops::Key::wire("lastRow") => true, litchi_ops::Key::wire("name") => "QuarterlySales" },
            )
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), set.to_bytes().unwrap());
        let before = set.to_bytes().unwrap();
        assert_eq!(
            code(set.set(TABLE, props! { litchi_ops::Key::wire("rows") => 4 })),
            Code::UnsupportedProperty
        );
        assert_eq!(set.to_bytes().unwrap(), before);
    }
}

#[test]
fn moving_and_resizing_a_table_uses_the_staged_grid() {
    for eager in [true, false] {
        let file = open(&fixture(), eager);
        let resized = file
            .set(
                TABLE,
                props! { litchi_ops::Key::wire("colWidths") => "1in,1in" },
            )
            .unwrap();
        let expected = resized
            .set(TABLE, props! { litchi_ops::Key::wire("x") => "1in" })
            .unwrap();
        let combined = file.set(TABLE, props! { litchi_ops::Key::wire("x") => "1in", litchi_ops::Key::wire("colWidths") => "1in,1in" }).unwrap();
        for key in ["x", "width", "colWidths"] {
            assert_eq!(prop(&combined, TABLE, key), prop(&expected, TABLE, key));
        }
    }
}

#[test]
fn oversized_table_sums_identify_the_requested_dimension() {
    let file = open(&fixture(), false);
    for (target, key) in [("tr", "height"), ("col", "width")] {
        let path = format!("{TABLE}/{target}[1]");
        let failure = file
            .set(
                path.as_str(),
                props! { litchi_ops::Key::wire(key) => "27273042316900emu" },
            )
            .err()
            .unwrap();
        assert_eq!(failure.code(), Code::InvalidValue);
        assert_eq!(failure.property_wire(), Some(key));
    }
}

#[test]
fn table_add_applies_grid_style_and_cell_paint_together() {
    use litchi_ops::Key;
    for eager in [false, true] {
        let file = open(&fixture(), eager);
        let added = file
            .add(
                "/slide[1]",
                NewNode::wire("table")
                    .prop(Key::wire("data"), "a,b;c,d")
                    .prop(Key::wire("colWidths"), "1in;2in")
                    .prop(Key::wire("rowHeight"), "1in")
                    .prop(Key::wire("style"), "medium2-accent1")
                    .prop(Key::wire("firstRow"), false)
                    .prop(Key::wire("bandedCols"), true)
                    .prop(Key::wire("headerFill"), "00FF00")
                    .prop(Key::wire("bodyFill"), "FF0000")
                    .prop(Key::wire("border.vertical"), "1pt solid 0000FF"),
            )
            .unwrap();
        let changed = reopen(&added.file, eager);
        let table = "/slide[1]/table[2]";
        for (key, expected) in [
            ("colWidths", "2.54cm,5.08cm"),
            ("height", "5.08cm"),
            ("bandedCols", "true"),
            ("border.vertical", "1pt solid #0000FF"),
        ] {
            assert_eq!(
                prop(&changed, table, key).as_deref(),
                Some(expected),
                "{key}"
            );
        }
        assert_ne!(prop(&changed, table, "firstRow").as_deref(), Some("true"));
        for (row, color) in [(1, "#00FF00"), (2, "#FF0000")] {
            let cell = format!("{table}/tr[{row}]/tc[2]");
            assert_eq!(prop(&changed, &cell, "fill").as_deref(), Some(color));
        }
        assert!(file.get(table).is_err());
    }
}

#[test]
fn cell_spans_cover_a_rectangle_without_dropping_cell_text() {
    use litchi_ops::Key;
    for eager in [false, true] {
        let file = open(&fixture(), eager);
        let path = "/slide[1]/table[1]/tr[1]/tc[1]";
        let span = || props! {Key::wire("colspan") => 2, Key::wire("rowspan") => 2};
        let merged = reopen(&file.set(path, span()).unwrap(), eager);
        for key in ["colspan", "rowspan"] {
            assert_eq!(prop(&merged, path, key).as_deref(), Some("2"));
        }
        let corner = "/slide[1]/table[1]/tr[2]/tc[2]";
        for key in ["hmerge", "vmerge"] {
            assert_eq!(prop(&merged, corner, key).as_deref(), Some("true"));
        }
        assert_eq!(text(&merged, corner), "b2");
        assert!(
            merged
                .set(corner, props! {Key::wire("text") => "hidden"})
                .is_err()
        );
        let original = merged.to_bytes().unwrap();
        assert!(
            merged
                .set(
                    "/slide[1]/table[1]/tr[2]/tc[1]",
                    props! {Key::wire("gridSpan")=>2}
                )
                .unwrap()
                .to_bytes()
                .unwrap()
                == original
        );
        assert_eq!(
            merged.set(path, span()).unwrap().to_bytes().unwrap(),
            original
        );
        let again = file
            .set(
                path,
                props! {Key::wire("merge.right") => 1, Key::wire("merge.down") => 2},
            )
            .unwrap();
        assert_eq!(prop(&again, path, "colspan").as_deref(), Some("2"));
        assert!(file.set(path, props! {Key::wire("colspan") => 3}).is_err());
    }
}

#[test]
fn table_failures_identify_the_requested_fill_or_span() {
    use litchi_ops::Key;
    for eager in [false, true] {
        let file = open(&fixture(), eager);
        let cell = "/slide[1]/table[1]/tr[1]/tc[1]";
        let err = file
            .add(
                "/slide[1]",
                NewNode::wire("table")
                    .prop(Key::wire("rows"), 1)
                    .prop(Key::wire("headerFill"), "FF0000")
                    .prop(Key::wire("bodyFill"), "00FF00"),
            )
            .unwrap_err();
        assert_eq!(err.property_wire(), Some("bodyFill"));
        assert!(err.message().contains("no body rows"));
        let err = file
            .set(
                cell,
                props! {Key::wire("GridSpan")=>0,Key::wire("text")=>"invalid"},
            )
            .unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue);
        assert_eq!(err.property_wire(), Some("GridSpan"));
        let merged = file.set(cell, props! {Key::wire("colspan") => 2}).unwrap();
        for (key, count) in [
            ("colspan", 3),
            ("rowspan", 3),
            ("merge.right", 2),
            ("merge.down", 3),
        ] {
            let err = file
                .set(cell, props! {Key::wire(key) => count})
                .unwrap_err();
            assert_eq!(err.property_wire(), Some(key));
            assert!(err.to_string().contains("extends past"), "{err}");
            let err = merged
                .set(cell, props! {Key::wire(key) => count})
                .unwrap_err();
            assert_eq!(err.property_wire(), Some(key));
            assert!(err.to_string().contains("extends past"), "{err}");
        }
        let err = file
            .set(
                cell,
                props! {Key::wire("colspan") => 2, Key::wire("merge.down") => 3},
            )
            .unwrap_err();
        assert_eq!(err.property_wire(), Some("merge.down"));
    }
}

#[test]
fn table_perimeter_and_merged_seams() {
    use litchi_ops::{Key, props::wire_entries};
    let anchor = "/slide[1]/table[1]/tr[1]/tc[1]";
    let corner = "/slide[1]/table[1]/tr[2]/tc[2]";
    for eager in [false, true] {
        let file = open(&fixture(), eager);
        let merged = file
            .set(
                anchor,
                props! {Key::wire("colspan")=>2,Key::wire("rowspan")=>2},
            )
            .unwrap();
        let bytes = merged.to_bytes().unwrap();
        let stroke = "1pt solid #AABBCC";
        let commit = merged
            .edit(|e| e.set(TABLE, props! {Key::wire("border.all")=>"single;8;AABBCC"}))
            .unwrap();
        let changed = reopen(commit.file(), eager);
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(&changed)
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        for key in [
            "border.top",
            "border.bottom",
            "border.left",
            "border.right",
            "border.all",
        ] {
            assert_eq!(prop(&changed, TABLE, key).as_deref(), Some(stroke), "{key}");
            assert_eq!(
                changed
                    .set(TABLE, props! {Key::wire(key)=>stroke})
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                changed.to_bytes().unwrap()
            );
        }
        for key in ["border.top", "border.left"] {
            assert_eq!(prop(&changed, anchor, key).as_deref(), Some(stroke));
            assert_eq!(prop(&changed, corner, key), None);
        }
        for key in ["border.bottom", "border.right"] {
            assert_eq!(prop(&changed, anchor, key).as_deref(), Some(stroke));
            assert_eq!(prop(&changed, corner, key), None);
        }
        for assignments in [
            ["border.all=1pt solid #AABBCC", "border.left=none"],
            ["border.left=none", "border.all=1pt solid #AABBCC"],
        ] {
            let next = changed.set(TABLE, wire_entries(&assignments[..])).unwrap();
            assert_eq!(prop(&next, anchor, "border.left").as_deref(), Some("none"));
            assert_eq!(prop(&next, anchor, "border.right").as_deref(), Some(stroke));
        }
        let added = file
            .add(
                "/slide[1]",
                NewNode::wire("table")
                    .prop(Key::wire("data"), "a,b;c,d")
                    .prop(Key::wire("border.horizontal"), "none")
                    .prop(Key::wire("border.all"), stroke),
            )
            .unwrap();
        let path = "/slide[1]/table[2]";
        let result = added
            .file
            .set(path, props! {Key::wire("border.right")=>"none"})
            .unwrap();
        assert_eq!(prop(&result, path, "border.all"), None);
        assert_eq!(prop(&result, path, "border.right").as_deref(), Some("none"));
        assert_eq!(
            prop(&result, path, "border.horizontal").as_deref(),
            Some("none")
        );
        for key in ["border.vertical", "border.left"] {
            assert_eq!(prop(&result, path, key).as_deref(), Some(stroke));
        }
    }
}

#[test]
fn merged_dividers_follow_the_anchor_and_update_existing_copies() {
    use litchi_ops::Key;
    let anchor = "/slide[1]/table[1]/tr[1]/tc[1]";
    let copy = "/slide[1]/table[1]/tr[1]/tc[2]";
    let file = open(&fixture(), false)
        .set(copy, props! {Key::wire("border.right")=>"1pt solid 0000FF"})
        .unwrap()
        .set(anchor, props! {Key::wire("colspan")=>2})
        .unwrap()
        .set(
            TABLE,
            props! {
                Key::wire("border.right")=>"2pt solid FF0000",
                Key::wire("border.horizontal")=>"1pt solid 008800",
                Key::wire("border.vertical")=>"none"
            },
        )
        .unwrap();
    let file = reopen(&file, false);
    for path in [anchor, copy, TABLE] {
        assert_eq!(
            prop(&file, path, "border.right").as_deref(),
            Some("2pt solid #FF0000")
        );
    }
    for (path, key) in [(TABLE, "border.horizontal"), (anchor, "border.bottom")] {
        assert_eq!(prop(&file, path, key).as_deref(), Some("1pt solid #008800"));
    }
    assert_eq!(
        prop(&file, TABLE, "border.vertical").as_deref(),
        Some("none")
    );
    assert_eq!(prop(&file, copy, "border.bottom"), None);
    let cleared = file
        .set(TABLE, props! {Key::wire("border.all")=>"none"})
        .unwrap();
    for path in [anchor, copy, TABLE] {
        assert_eq!(
            prop(&cleared, path, "border.right").as_deref(),
            Some("none")
        );
    }
}

#[test]
fn slide_cell_coordinates_expand_to_row_and_cell_steps() {
    let path = "/slide[1]/table[1]/cell[1,2]";
    let canonical = "/slide[1]/table[1]/tr[1]/tc[2]";
    assert_eq!(
        litchi_ops::path::Path::parse(path).unwrap().to_string(),
        canonical
    );
    for invalid in [
        "0,1",
        "1,0",
        "-1,2",
        "1,2,3",
        "1,",
        "1,999999999999999999999",
    ] {
        assert!(litchi_ops::path::Path::parse(&format!("{TABLE}/cell[{invalid}]")).is_err());
    }
    for eager in [false, true] {
        let file = open(&fixture(), eager);
        assert_eq!(text(&file, path), "b1");
        let edited = file
            .set(path, props! {litchi_ops::Key::wire("text")=>"new"})
            .unwrap();
        assert_eq!(text(&reopen(&edited, eager), canonical), "new");
        assert_eq!(text(&edited, "/slide[1]/table[1]/cell[2,1]"), "a2");
    }
}
#[test]
fn resize_each_axis_without_resetting_the_other() {
    use litchi_ops::Key;
    let path = "/slide[1]/table[1]/tr[1]/tc[1]";
    let right = "/slide[1]/table[1]/tr[1]/tc[2]";
    let bottom = "/slide[1]/table[1]/tr[2]/tc[1]";
    for eager in [false, true] {
        let original = open(&fixture(), eager);
        let mut file = original.clone();
        for (key, n, w, h) in [
            ("gridSpan", 2, true, false),
            ("merge.down", 2, true, true),
            ("merge.right", 0, false, true),
            ("colspan", 2, true, true),
            ("rowspan", 1, true, false),
            ("gridspan", 1, false, false),
        ] {
            let set = |f: &File| f.set(path, props! {Key::wire(key)=>n}).unwrap();
            let saved = set(&file);
            let bytes = saved.to_bytes().unwrap();
            file = open(&bytes, eager);
            assert_eq!(prop(&file, path, "colspan").is_some(), w);
            assert_eq!(prop(&file, path, "rowspan").is_some(), h);
            assert_eq!(prop(&file, right, "hmerge").is_some(), w);
            assert_eq!(prop(&file, bottom, "vmerge").is_some(), h);
            assert!(set(&file).to_bytes().unwrap() == bytes);
        }
        for keys in [
            ["gridSpan", "merge.right"],
            ["merge.right", "gridSpan"],
            ["colspan", "gridSpan"],
        ] {
            assert!(
                file.set(path, props! {Key::wire(keys[0])=>2, Key::wire(keys[1])=>1})
                    .is_err()
            );
        }
    }
}

#[test]
fn overlaps_name_the_requested_axis_and_warning_mode_keeps_the_rest() {
    use litchi_ops::{
        BatchItem, BatchMode, Key, Props,
        batch::{Options, Unsupported},
    };
    let file = open(&fixture(), false);
    let path = "/slide[1]/table[1]/tr[1]/tc[1]";
    let file = file
        .set(
            "/slide[1]/table[1]/tr[1]/tc[2]",
            props! {Key::wire("rowspan")=>2},
        )
        .unwrap();
    let warn = Options::new().unsupported(Unsupported::Warn);
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::from_wire([("GridSpan", "2"), ("text", "kept")]));
    let err = file.apply(&item).unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedProperty);
    assert_eq!(err.property_wire(), Some("GridSpan"));
    let mut edge = item.clone();
    edge.path = Some("/slide[1]/table[1]/tr[1]/tc[2]".into());
    edge.props = Some(Props::from_wire([
        ("Border.Left", "1pt solid 223344"),
        ("text", "visible"),
    ]));
    let edited = file.apply_with(&edge, &warn).unwrap();
    assert_eq!(
        edited.value().warnings[0].property_wire(),
        Some("Border.Left")
    );
    assert_eq!(
        text(edited.file(), "/slide[1]/table[1]/tr[1]/tc[2]"),
        "visible"
    );
    let saved = file.apply_with(&item, &warn).unwrap();
    assert_eq!(text(saved.file(), path), "kept");
    assert_eq!(saved.value().warnings[0].property_wire(), Some("GridSpan"));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let items = [("rowspan", "2"), ("merge.down", "1")].map(|(key, n)| {
            let mut item = BatchItem::new("set");
            item.path = Some(path.into());
            item.props = Some(Props::from_wire([(key, n)]));
            item
        });
        let batch = file.batch(items, mode).unwrap();
        let undone = batch.patch().inverse().apply(batch.file()).unwrap();
        assert!(undone.to_bytes().unwrap() == file.to_bytes().unwrap());
        assert_eq!(prop(batch.file(), path, "rowspan"), None);
        assert_eq!(
            prop(batch.file(), "/slide[1]/table[1]/tr[2]/tc[1]", "vmerge"),
            None
        );
    }
}

#[test]
fn inserting_and_removing_inside_a_rectangle_updates_both_edges() {
    use litchi_core::Position;
    use litchi_ops::Key;
    let file = open(&fixture(), false);
    let anchor = "/slide[1]/table[1]/tr[1]/tc[1]";
    let merged = file
        .set(
            anchor,
            props! {Key::wire("rowspan")=>2,Key::wire("gridspan")=>2},
        )
        .unwrap();
    let insert = |file: &File, kind| {
        file.add(
            TABLE,
            NewNode::wire(kind).at(Placement::Position(Position::new(1))),
        )
        .unwrap()
        .file
    };
    let wide = insert(&merged, "col");
    let tall = insert(&wide, "tr");
    for (path, key) in [
        ("/slide[1]/table[1]/tr[1]/tc[2]", "rowspan"),
        ("/slide[1]/table[1]/tr[2]/tc[1]", "colspan"),
    ] {
        assert_eq!(prop(&tall, path, key).as_deref(), Some("3"));
    }
    for marker in ["vmerge", "hmerge"] {
        assert_eq!(
            prop(&tall, "/slide[1]/table[1]/tr[2]/tc[2]", marker).as_deref(),
            Some("true")
        );
    }
    for n in 1..=3 {
        let smaller = tall.remove(format!("{TABLE}/col[{n}]").as_str()).unwrap();
        let smaller = smaller.remove(format!("{TABLE}/tr[{n}]").as_str()).unwrap();
        let split = smaller
            .set(
                anchor,
                props! {Key::wire("colspan")=>1,Key::wire("rowspan")=>1},
            )
            .unwrap();
        assert_eq!(prop(&split, anchor, "rowspan"), None);
    }
}

#[test]
fn table_extents_scale_unequal_rows_and_columns() {
    use litchi_ops::props::wire_entries;
    for eager in [true, false] {
        let file = open(&fixture(), eager);
        let file = file
            .set(TABLE, wire_entries(["colWidths=1cm,3cm", "rowHeight=1cm"]))
            .unwrap();
        let file = file
            .set("/slide[1]/table[1]/tr[2]", wire_entries(["height=2cm"]))
            .unwrap();
        let resized = file
            .set(TABLE, wire_entries(["width=8cm", "height=6cm"]))
            .unwrap();
        let file = reopen(&resized, eager);
        for (part, key, expected) in [
            ("", "width", "8cm"),
            ("", "height", "6cm"),
            ("/col[1]", "width", "2cm"),
            ("/col[2]", "width", "6cm"),
            ("/tr[1]", "height", "2cm"),
            ("/tr[2]", "height", "4cm"),
        ] {
            assert_eq!(
                prop(&file, &format!("{TABLE}{part}"), key).as_deref(),
                Some(expected)
            );
        }
        let same = file
            .set(TABLE, wire_entries(["height=6cm", "width=8cm"]))
            .unwrap();
        assert!(same.to_bytes().unwrap() == file.to_bytes().unwrap());
        for keys in [
            ["height=6cm", "rowHeight=2cm"],
            ["width=8cm", "colWidths=2cm,3cm"],
        ] {
            for pair in [keys, [keys[1], keys[0]]] {
                assert!(file.set(TABLE, wire_entries(pair)).is_err());
            }
        }
    }
}

#[path = "pptx_table_rows/merges.rs"]
mod merges;

#[test]
fn dump_restores_table_dimensions_and_text() {
    use litchi_ops::{BatchMode, Key};
    for eager in [false, true] {
        let file = open(&fixture(), eager)
            .set(
                TABLE,
                props! { Key::wire("style")=>"medium2-accent1",Key::wire("colWidths")=>"1in,2in" },
            )
            .unwrap();
        let blank = litchi_ops::create(litchi_core::FileFormat::Pptx).unwrap();
        let replay = blank
            .batch(file.dump().unwrap().into_items(), BatchMode::Atomic)
            .unwrap();
        let restored = reopen(replay.file(), eager);
        assert_eq!(text(&restored, "/slide[1]/table[1]/tr[2]/tc[2]"), "b2");
        for key in ["height", "width", "colWidths", "rowHeight", "name"] {
            assert_eq!(
                prop(&restored, TABLE, key),
                prop(&file, TABLE, key),
                "{key}"
            );
        }
    }
}

#[test]
fn dump_restores_table_sizes_cell_formatting_and_merges() {
    use litchi_ops::{BatchMode, Key};
    let bytes = fixture();
    let anchor = "/slide[1]/table[1]/tr[1]/tc[1]";
    let last = "/slide[1]/table[1]/tr[2]/tc[2]";
    for eager in [false, true] {
        let file = open(&bytes, eager)
            .set(TABLE, props! {Key::wire("colWidths")=>"1in,2in",Key::wire("style")=>"medium2-accent1"})
            .unwrap()
            .set("/slide[1]/table[1]/tr[1]", props! {Key::wire("height")=>"1in"})
            .unwrap()
            .set(TABLE,props! {Key::wire("alt")=>"Sales"})
            .unwrap()
            .set(anchor,props! {Key::wire("text")=>" a,b;c ",Key::wire("bold")=>true,Key::wire("fill")=>"accent1"})
            .unwrap()
            .set(last,props! {Key::wire("border.bottom")=>"1pt solid #123456", Key::wire("wrap")=>false})
            .unwrap()
            .set(anchor,props! {Key::wire("border.left")=>"1pt solid #345678"}).unwrap()
            .set(anchor,props! {Key::wire("colspan")=>2})
            .unwrap();
        let dump = file.dump().unwrap();
        // Each assignment of an unchanged wrap alongside bold forces its own
        // native edit. Only the cell that disables wrapping needs this key.
        let mut wraps = dump.items().iter().filter(|item| {
            item.props
                .as_ref()
                .is_some_and(|p| p.get(Key::wire("wrap")).is_some())
        });
        assert_eq!(wraps.next().unwrap().path.as_deref(), Some(last));
        assert!(wraps.next().is_none());
        let blank = litchi_ops::create(litchi_core::FileFormat::Pptx).unwrap();
        let replay = blank.batch(dump.into_items(), BatchMode::Atomic).unwrap();
        let restored = reopen(replay.file(), eager);
        assert_eq!(text(&restored, anchor), " a,b;c ");
        assert_eq!(text(&restored, last), "b2");
        for (path, key) in [
            (TABLE, "colWidths"),
            (TABLE, "height"),
            (TABLE, "alt"),
            ("/slide[1]/table[1]/tr[1]", "height"),
            (anchor, "fill"),
            (anchor, "colspan"),
            (anchor, "border.left"),
            (last, "border.bottom"),
            (last, "wrap"),
            ("/slide[1]/table[1]/tr[1]/tc[1]/paragraph[1]/run[1]", "bold"),
        ] {
            let expected = prop(&file, path, key).unwrap();
            assert_eq!(prop(&restored, path, key), Some(expected), "{path} {key}");
        }
    }
}

#[test]
fn dump_keeps_mixed_runs_paragraphs_and_soft_breaks() {
    use litchi_ops::{BatchMode, Key};
    let cell = "/slide[1]/table[1]/tr[2]/tc[1]";
    let first = format!("{cell}/paragraph[1]");
    let second = format!("{cell}/paragraph[2]");
    let source = open(&fixture(),false)
        .set(cell, props!{Key::wire("padding.left")=>"2pt",Key::wire("padding.bottom")=>"3pt"}).unwrap()
        .set(&first, props!{Key::wire("text")=>" one ;, ",Key::wire("bold")=>true,Key::wire("align")=>"center"}).unwrap()
        .set(&first,props!{Key::wire("indent")=>"5pt"}).unwrap()
        .add(&first,NewNode::wire("run").prop(Key::wire("text"),"two").prop(Key::wire("italic"),true)).unwrap().file
        .add(cell,NewNode::wire("paragraph").prop(Key::wire("text"),"three\nfour").prop(Key::wire("align"),"right")).unwrap().file;
    let dump = source.dump().unwrap();
    let blank = litchi_ops::create(litchi_core::FileFormat::Pptx).unwrap();
    let replay = blank.batch(dump.into_items(), BatchMode::Atomic).unwrap();
    let target = reopen(replay.file(), false);
    assert_eq!(text(&target, cell), " one ;, two\nthree\nfour");
    assert_eq!(text(&target, &second), "three\nfour");
    for (path, key) in [
        (cell.to_owned(), "padding.left"),
        (cell.to_owned(), "padding.bottom"),
        (format!("{first}/run[1]"), "bold"),
        (format!("{first}/run[2]"), "italic"),
        (first.clone(), "indent"),
        (first, "align"),
        (second, "align"),
    ] {
        assert_eq!(
            prop(&target, &path, key),
            Some(prop(&source, &path, key).unwrap()),
            "{path} {key}"
        );
    }
}
