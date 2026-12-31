//! Writer addresses after a merge and ranges written from any corner.
use super::{super::flat_table, CELL, Code, Key, MODES, check, prop, props, set, text};

const TOTAL: &str = "/body/tbl[1]/tr[3]/tc[1]";

fn table(first: &str, second: &str, formula: &str) -> super::super::File {
    let row = |cells: &str| format!("<table:table-row>{cells}</table:table-row>");
    let last = format!(
        r#"<table:table-cell table:formula="ooow:SUM &lt;{formula}&gt;" office:value-type="float" office:value="66"><text:p>66</text:p></table:table-cell>"#
    );
    flat_table(
        "",
        r#"<table:table-column table:number-columns-repeated="4"/>"#,
        &format!("{}{}{}", row(first), row(second), row(&last)),
    )
}

#[test]
fn merged_columns_do_not_consume_writer_addresses() {
    let first = r#"<table:table-cell table:number-columns-spanned="2"><text:p>11</text:p></table:table-cell><table:covered-table-cell/><table:table-cell><text:p>13</text:p></table:table-cell><table:table-cell><text:p>42</text:p></table:table-cell>"#;
    let src = table(first, "<table:table-cell/>", "A1:C1");
    for mode in MODES {
        let edited = src
            .batch([set("/body/tbl[1]/tr[1]/tc[4]", &[("value", "500")])], mode)
            .unwrap();
        assert_eq!(prop(edited.file(), TOTAL, "value"), None);
        assert_eq!(text(edited.file(), TOTAL), "");
        assert_eq!(
            edited
                .patch()
                .inverse()
                .apply(edited.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            src.to_bytes().unwrap()
        );
    }
    let change = |formula| {
        src.set(
            TOTAL,
            props! {Key::wire("formula")=>formula,Key::wire("value")=>13},
        )
    };
    check(&change("<B1>").unwrap(), TOTAL, &[("formula", "<B1>")]);
    assert_eq!(
        change("<D1>").unwrap_err().code(),
        Code::UnsupportedProperty
    );
}

#[test]
fn totals_from_all_four_corners_lose_stale_results() {
    let row = |a, b| {
        format!(
            "<table:table-cell><text:p>{a}</text:p></table:table-cell><table:table-cell><text:p>{b}</text:p></table:table-cell>"
        )
    };
    for range in ["B2:A1", "A2:B1", "B1:A2", "A1:B2"] {
        let file = table(&row(11, 12), &row(21, 22), range);
        let edited = file.set(CELL, props! {Key::wire("value")=>900}).unwrap();
        assert_eq!(prop(&edited, TOTAL, "value"), None, "{range}");
        assert!(prop(&edited, TOTAL, "formula").is_some());
        let new = file
            .set(
                TOTAL,
                props! {Key::wire("value")=>67, Key::wire("formula")=>format!("SUM <{range}>")},
            )
            .unwrap();
        check(&new, TOTAL, &[("value", "67")]);
    }
}

#[test]
fn a_range_crossing_a_merged_row_uses_the_actual_endpoint_cells() {
    let first = r#"<table:table-cell table:number-columns-spanned="2"><text:p>11</text:p></table:table-cell><table:covered-table-cell/><table:table-cell><text:p>13</text:p></table:table-cell><table:table-cell><text:p>14</text:p></table:table-cell>"#;
    let second = "<table:table-cell><text:p>1</text:p></table:table-cell>".repeat(4);
    let file = table(first, &second, "C1:A2");
    let change = |path| file.set(path, props! {Key::wire("value")=>500}).unwrap();
    assert_eq!(
        prop(&change("/body/tbl[1]/tr[2]/tc[4]"), TOTAL, "value"),
        None
    );
    let invalid = file.set(
        TOTAL,
        props! {Key::wire("value")=>99,Key::wire("formula")=>"SUM <D1:A2>"},
    );
    assert_eq!(invalid.unwrap_err().code(), Code::UnsupportedProperty);
    let narrow = table(first, &second, "B1:C2");
    for (col, expected) in [(2, Some("66")), (3, None), (4, Some("66"))] {
        let path = format!("/body/tbl[1]/tr[2]/tc[{col}]");
        let edited = narrow.set(&path, props! {Key::wire("value")=>500}).unwrap();
        assert_eq!(prop(&edited, TOTAL, "value").as_deref(), expected);
    }
}

#[test]
fn renaming_a_table_only_invalidates_named_references() {
    let src = super::linked();
    let total = "/body/tbl[1]/tr[2]/tc[1]";
    let other = "/body/tbl[2]/tr[1]/tc[1]";
    for mode in MODES {
        let rename = set("/body/tbl[1]", &[("name", "Renamed")]);
        let changed = src.batch([rename.clone()], mode).unwrap();
        check(changed.file(), total, &[("value", "30")]);
        assert!(prop(changed.file(), other, "value").is_none());
        let old = "<T.?>*2";
        check(changed.file(), other, &[("formula", old)]);
        let same = changed
            .file()
            .set(other, super::cli([("formula", old)]))
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), changed.file().to_bytes().unwrap());
        let back = src
            .batch(
                [rename.clone(), set("/body/tbl[1]", &[("name", "T")])],
                mode,
            )
            .unwrap();
        check(back.file(), "/body/tbl[1]", &[("name", "T")]);
        check(back.file(), other, &[("formula", old), ("text", "")]);
        assert_eq!(
            back.patch()
                .inverse()
                .apply(back.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            src.to_bytes().unwrap()
        );
        let cache = set(other, &[("value", "20"), ("formula", "<Renamed.A1>*2")]);
        let next = src.batch([rename, cache], mode).unwrap();
        check(
            next.file(),
            other,
            &[("value", "20"), ("formula", "<Renamed.A1>*2")],
        );
    }
}

#[test]
fn inserting_a_blank_only_invalidates_aggregates_that_can_change_and_their_readers() {
    use litchi_ops::{NewNode, Placement};
    let total = "/body/tbl[1]/tr[2]/tc[1]";
    let second = "/body/tbl[1]/tr[2]/tc[2]";
    let remote = "/body/tbl[2]/tr[1]/tc[1]";
    for (operation, values, keep) in [
        ("SUM", ["30", "60", "120"], true),
        ("MEAN", ["15", "30", "60"], false),
        ("MIN", ["10", "20", "40"], false),
        ("MAX", ["20", "40", "80"], true),
    ] {
        let xml = super::flat_xml(&super::linked())
            .replace("SUM &lt;A1:B1", &format!("{operation} &lt;B1:A1"))
            .replace("30", values[0])
            .replace("60", values[1])
            .replace("120", values[2]);
        let file = super::super::open_bytes(xml.into_bytes()).unwrap();
        let add = NewNode::wire("column").at(Placement::before("/body/tbl[1]/col[2]").unwrap());
        let file = file.add("/body/tbl[1]", add).unwrap().file;
        let formula = format!("{operation} <C1:A1>");
        check(&file, total, &[("formula", &formula)]);
        let shifted = "/body/tbl[1]/tr[2]/tc[3]";
        check(&file, shifted, &[("formula", "<A2>*2")]);
        check(&file, remote, &[("formula", "<T.C2>*2")]);
        for (path, value) in [total, shifted, remote].into_iter().zip(values) {
            assert_eq!(prop(&file, path, "value").as_deref(), keep.then_some(value));
        }
        let restored = file.remove("/body/tbl[1]/col[2]").unwrap();
        check(&restored, second, &[("formula", "<A2>*2")]);
        assert_eq!(prop(&restored, total, "value"), None);
    }
}

#[test]
fn moved_rows_keep_their_own_references_through_undo_and_replay() {
    use litchi_ops::{BatchItem, create};
    let src = super::linked();
    for mode in MODES {
        let mut mv = BatchItem::new("move");
        mv.path = Some("/body/tbl[1]/tr[2]".into());
        mv.index = Some(0);
        let edit = src.batch([mv], mode).unwrap();
        let file = edit.file();
        let replay = create(super::FileFormat::Odt)
            .unwrap()
            .batch(file.dump().unwrap().items(), mode)
            .unwrap();
        for current in [file, replay.file()] {
            check(
                current,
                CELL,
                &[("formula", "SUM <A2:B2>"), ("value", "30")],
            );
            check(
                current,
                super::SECOND,
                &[("formula", "<A1>*2"), ("value", "60")],
            );
            check(
                current,
                "/body/tbl[2]/tr[1]/tc[1]",
                &[("formula", "<T.B1>*2"), ("value", "120")],
            );
        }
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(file)
                .unwrap()
                .to_bytes()
                .unwrap(),
            src.to_bytes().unwrap()
        );
    }
}

#[test]
fn writer_columns_use_lowercase_after_z_and_preserve_quoted_text() {
    use litchi_ops::{NewNode, Placement};
    let formula = r#"<table:table-cell table:formula="ooow:IF &quot;&lt;Z1&gt;&quot; EQ &quot;X&quot; THEN &lt;Z1&gt; ELSE &lt;z1&gt;" office:value-type="float" office:value="7"><text:p>7</text:p></table:table-cell>"#;
    let src = flat_table(
        "",
        r#"<table:table-column table:number-columns-repeated="52"/>"#,
        &format!(
            "<table:table-row>{formula}{}</table:table-row>",
            "<table:table-cell/>".repeat(51)
        ),
    );
    let file = src
        .add("/body/tbl[1]", NewNode::wire("column").at(Placement::Start))
        .unwrap()
        .file;
    check(
        &file,
        super::SECOND,
        &[
            ("formula", r#"IF "<Z1>" EQ "X" THEN <a1> ELSE <AA1>"#),
            ("value", "7"),
        ],
    );
}

#[test]
fn copied_formulas_use_relative_rows_and_keep_external_links_absolute() {
    use litchi_ops::NewNode;
    let src = super::linked();
    let copy = src
        .add("/body/tbl[1]", NewNode::copy_from("/body/tbl[1]/tr[2]"))
        .unwrap()
        .file;
    check(&copy, TOTAL, &[("formula", "SUM <A2:B2>")]);
    let dependent = "/body/tbl[1]/tr[3]/tc[2]";
    check(&copy, dependent, &[("formula", "<A3>*2")]);
    for path in [TOTAL, dependent] {
        assert_eq!(prop(&copy, path, "value"), None);
    }
    check(
        &copy,
        "/body/tbl[1]/tr[2]/tc[1]",
        &[("formula", "SUM <A1:B1>"), ("value", "30")],
    );
    let copy = src
        .add("/body/tbl[2]", NewNode::copy_from("/body/tbl[2]/tr[1]"))
        .unwrap()
        .file;
    check(
        &copy,
        "/body/tbl[2]/tr[2]/tc[1]",
        &[("formula", "<T.B2>*2"), ("value", "120")],
    );
}

#[test]
fn a_missing_corner_does_not_freeze_the_other_end_of_a_range() {
    use litchi_ops::{NewNode, Placement};
    let table = "/body/tbl[1]";
    let remote = "/body/tbl[2]/tr[1]/tc[1]";
    let xml = super::flat_xml(&super::linked()).replace("&lt;T.B2&gt;*2", "SUM &lt;T.A1:B1&gt;");
    let src = super::super::open_bytes(xml.into_bytes()).unwrap();
    let deleted = src.remove("/body/tbl[1]/col[1]").unwrap();
    check(
        &deleted,
        remote,
        &[("formula", "SUM <T.?:A1>"), ("text", "")],
    );
    let moved = deleted
        .add(table, NewNode::wire("column").at(Placement::Start))
        .unwrap()
        .file;
    check(&moved, remote, &[("formula", "SUM <T.?:B1>"), ("text", "")]);
}

#[test]
fn swapping_a_row_out_of_a_range_clears_its_result() {
    let cell = |v: u32, more: &str| {
        format!(
            r#"<table:table-cell{more} office:value-type="float" office:value="{v}"><text:p>{v}</text:p></table:table-cell>"#
        )
    };
    let row = |cells: String| format!("<table:table-row>{cells}</table:table-row>");
    let rows = [
        row(cell(1, "") + &cell(6, r#" table:formula="ooow:SUM &lt;A1:A3&gt;""#)),
        row(cell(2, "") + &cell(0, "")),
        row(cell(3, "") + &cell(0, "")),
        row(cell(4, "") + &cell(10, r#" table:formula="ooow:SUM &lt;A1:A4&gt;""#)),
    ];
    let columns = r#"<table:table-column table:number-columns-repeated="2"/>"#;
    let src = flat_table("", columns, &rows.concat());
    let path = |row: u32| format!("/body/tbl[1]/tr[{row}]");
    let out = src.swap(&path(2), &path(4)).unwrap();
    assert_eq!(prop(&out, "/body/tbl[1]/tr[1]/tc[2]", "value"), None);
    let within = src.swap(&path(2), &path(3)).unwrap();
    check(
        &within,
        "/body/tbl[1]/tr[4]/tc[2]",
        &[("formula", "SUM <A1:A4>"), ("value", "10")],
    );
}

#[test]
fn a_range_loses_its_result_when_a_merged_cell_at_its_edge_is_split() {
    use litchi_ops::{NewNode, Placement};
    let cell = |v: u32, more: &str| {
        format!(
            r#"<table:table-cell{more} office:value-type="float" office:value="{v}"><text:p>{v}</text:p></table:table-cell>"#
        )
    };
    // Writer adds A2 as well, because B1 reaches the second row.
    let rows = format!(
        "<table:table-row>{}{}{}</table:table-row><table:table-row>{}<table:covered-table-cell/>{}</table:table-row>",
        cell(1, ""),
        cell(2, r#" table:number-rows-spanned="2""#),
        cell(0, ""),
        cell(4, ""),
        cell(7, r#" table:formula="ooow:SUM &lt;A1:B1&gt;""#),
    );
    let columns = r#"<table:table-column table:number-columns-repeated="3"/>"#;
    let src = flat_table("", columns, &rows);
    let cell = NewNode::wire("cell").at(Placement::Start);
    let file = src.add("/body/tbl[1]/tr[1]", cell).unwrap().file;
    check(
        &file,
        "/body/tbl[1]/tr[2]/tc[3]",
        &[("formula", "SUM <B1:C1>"), ("text", "")],
    );
    let row = NewNode::wire("row").at(Placement::Start);
    let file = src.add("/body/tbl[1]", row).unwrap().file;
    check(
        &file,
        "/body/tbl[1]/tr[3]/tc[3]",
        &[("formula", "SUM <A2:B2>"), ("value", "7")],
    );
}

#[test]
fn copies_of_repeated_cells_keep_their_own_addresses() {
    let cell = |v: u32, more: &str| {
        format!(
            r#"<table:table-cell{more} office:value-type="float" office:value="{v}"><text:p>{v}</text:p></table:table-cell>"#
        )
    };
    let twice = r#" table:number-columns-repeated="2""#;
    let rows = format!(
        "<table:table-row>{}{}{}</table:table-row><table:table-row>{}{}{}</table:table-row>",
        cell(5, &format!(r#"{twice} table:formula="ooow:&lt;C1&gt;""#)),
        cell(5, ""),
        cell(7, ""),
        cell(2, twice),
        cell(4, r#" table:formula="ooow:SUM &lt;A2:B2&gt;""#),
        cell(0, ""),
    );
    let columns = r#"<table:table-column table:number-columns-repeated="4"/>"#;
    let src = flat_table("", columns, &rows);
    // The first copy goes, the second one still follows its input.
    let file = src.remove("/body/tbl[1]/col[1]").unwrap();
    check(
        &file,
        "/body/tbl[1]/tr[1]/tc[1]",
        &[("formula", "<B1>"), ("value", "5")],
    );
    check(
        &file,
        "/body/tbl[1]/tr[2]/tc[2]",
        &[("formula", "SUM <?:A2>"), ("text", "")],
    );
}
