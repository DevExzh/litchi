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
        let cache = set(other, &[("value", "20"), ("formula", "<Renamed.A1>*2")]);
        let next = src.batch([rename, cache], mode).unwrap();
        check(
            next.file(),
            other,
            &[("value", "20"), ("formula", "<Renamed.A1>*2")],
        );
    }
}
