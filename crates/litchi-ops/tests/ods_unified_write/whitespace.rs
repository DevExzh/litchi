//! Raw white space in cells, as Calc writes it, and edits next to it.

use super::{Must, content_xml, props, styled_inputs, text};
use litchi_ops::{File, Key, open_bytes};

const NEIGHBORS: &str = r#"<table:table-cell office:value-type='string'><text:p>Data </text:p></table:table-cell><table:table-cell office:value-type='string'><text:p xml:space="preserve">w  z</text:p></table:table-cell>"#;
const TARGET: &str =
    r#"<table:table-cell office:value-type="string"><text:p>x</text:p></table:table-cell>"#;

fn grouped(rows: &str) -> String {
    format!("<table:table-row-group>{rows}</table:table-row-group>")
}

fn undone(file: &File, path: &str, value: &'static str) -> File {
    let edit = file
        .edit(|tx| tx.set(path, props! {Key::wire("value")=>value}))
        .must();
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .must()
            .to_bytes()
            .must(),
        file.to_bytes().must()
    );
    edit.file().clone()
}

#[test]
fn an_edit_keeps_the_raw_whitespace_of_neighboring_cells() {
    for repeat in ["", r#" table:number-rows-repeated="2""#] {
        let row = format!("<table:table-row{repeat}>{NEIGHBORS}{TARGET}</table:table-row>");
        for rows in [grouped(&row), row] {
            for bytes in styled_inputs("", &rows) {
                let file = open_bytes(bytes).must();
                let after = undone(&file, "/S/C1", "new");
                let lines = if repeat.is_empty() { 1 } else { 2 };
                for line in 1..=lines {
                    assert_eq!(text(&after, &format!("/S/A{line}")), "Data ");
                    assert_eq!(text(&after, &format!("/S/B{line}")), "w  z");
                }
                assert_eq!(text(&after, "/S/C1"), "new");
                if repeat.is_empty() {
                    assert!(content_xml(&after).contains(NEIGHBORS));
                } else {
                    assert_eq!(text(&after, "/S/C2"), "x");
                }
            }
        }
    }
}

#[test]
fn setting_the_printed_text_changes_nothing() {
    let rows = format!("<table:table-row>{NEIGHBORS}{TARGET}</table:table-row>");
    for bytes in styled_inputs("", &grouped(&rows)) {
        let file = open_bytes(bytes.clone()).must();
        for (path, value) in [("/S/A1", "Data "), ("/S/B1", "w  z")] {
            let same = file.set(path, props! {Key::wire("value")=>value}).must();
            assert_eq!(same.to_bytes().must(), bytes);
        }
    }
}

#[test]
fn a_repeated_cell_with_a_comment_is_editable_in_a_grouped_row() {
    let cell = r#"<table:table-cell table:number-columns-repeated="3" office:value-type="string"><office:annotation><text:p>memo </text:p></office:annotation><text:p>one<text:s/>two </text:p></table:table-cell>"#;
    let rows = format!("<table:table-row>{NEIGHBORS}{cell}</table:table-row>");
    for bytes in styled_inputs("", &grouped(&rows)) {
        let file = open_bytes(bytes).must();
        let after = undone(&file, "/S/D1", " a  b");
        let xml = content_xml(&after);
        assert!(xml.contains(NEIGHBORS));
        assert_eq!(xml.matches("memo ").count(), 3);
        for (column, value) in [("C", "one two "), ("D", " a  b"), ("E", "one two ")] {
            assert_eq!(text(&after, &format!("/S/{column}1")), value);
        }
    }
}

#[test]
fn rewriting_a_row_keeps_the_explicit_value_of_other_cells() {
    let stale = r#"<table:table-cell office:value-type="string" office:string-value="a&#9;&amp;"><text:p>shown</text:p></table:table-cell>"#;
    let rows = format!(
        r#"<table:table-row table:number-rows-repeated="2">{stale}{TARGET}</table:table-row>"#
    );
    for bytes in styled_inputs("", &rows) {
        let after = undone(&open_bytes(bytes).must(), "/S/B1", "new");
        assert_eq!(
            content_xml(&after)
                .matches(r#"office:string-value="a&#9;&amp;""#)
                .count(),
            2
        );
    }
}

#[test]
fn the_last_of_two_value_keys_wins() {
    for bytes in styled_inputs("", &format!("<table:table-row>{TARGET}</table:table-row>")) {
        let file = open_bytes(bytes).must();
        for (first, second) in [("value", "text"), ("text", "value")] {
            let after = file
                .set(
                    "/S/A1",
                    props! {Key::wire(first)=>"5",Key::wire(second)=>"6"},
                )
                .must();
            assert_eq!(text(&after, "/S/A1"), "6");
        }
    }
}

#[test]
fn a_damaged_space_count_leaves_the_workbook_editable() {
    let damaged = r#"<table:table-cell office:value-type="string"><office:annotation><text:p>m<text:s text:c="x"/>n</text:p></office:annotation><text:p>a<text:s text:c="-1"/>b<text:span>c<text:s text:c="x"/>d</text:span></text:p></table:table-cell>"#;
    for bytes in styled_inputs(
        "",
        &format!(
            "<table:table-row>{damaged}</table:table-row><table:table-row>{TARGET}</table:table-row>"
        ),
    ) {
        let file = open_bytes(bytes).must();
        assert_eq!(text(&file, "/S/A1"), "a bc d");
        assert_eq!(text(&file, "/S/A1/run[2]"), "c d");
        assert_eq!(text(&file, "/S/comment[1]"), "m n");
        let after = undone(&file, "/S/A2", "new");
        assert!(content_xml(&after).contains(damaged));
    }
}

/// Calc drops `text:s`, `text:tab` and `text:line-break` inside `text:a`.
fn assert_plain_links(file: &File, anchors: &[&str]) {
    let xml = content_xml(file);
    let found: Vec<_> = xml
        .split("<text:a ")
        .skip(1)
        .map(|rest| {
            let (anchor, _) = rest.split_once("</text:a>").unwrap();
            anchor.split_once('>').unwrap().1
        })
        .collect();
    assert_eq!(found, anchors);
}

const LINKED: &str = r#"<table:table-cell office:value-type="string"><text:p><text:a xmlns:xlink="http://www.w3.org/1999/xlink" xlink:type="simple" xlink:href="http://x.y/">a  b </text:a></text:p><text:p><text:a xmlns:xlink="http://www.w3.org/1999/xlink" xlink:type="simple" xlink:href="http://x.y/"> c	d</text:a></text:p></table:table-cell>"#;

#[test]
fn link_text_is_written_as_plain_characters() {
    let plain = r#"<table:table-cell office:value-type="string"><text:p>a<text:s text:c="2"/>b<text:s/></text:p></table:table-cell>"#;
    for bytes in styled_inputs(
        "",
        &format!("<table:table-row>{plain}{TARGET}</table:table-row>"),
    ) {
        let file = open_bytes(bytes).must();
        let link = || props! {Key::wire("link")=>"http://x.y/"};
        let added = file.set("/S/A1", link()).must();
        assert_plain_links(&added, &["a  b "]);
        assert_eq!(text(&added, "/S/A1"), "a  b ");
        for value in ["a  b ", " a\t b"] {
            let set = file
                .set(
                    "/S/B1",
                    props! {Key::wire("value")=>value,Key::wire("link")=>"http://x.y/"},
                )
                .must();
            assert_plain_links(&set, &[value]);
            assert_eq!(text(&set, "/S/B1"), value);
        }
    }
}

#[test]
fn edits_keep_the_plain_text_of_a_neighboring_link() {
    for (repeat, links) in [("", 1), (r#" table:number-rows-repeated="2""#, 2)] {
        let row = format!("<table:table-row{repeat}>{TARGET}{LINKED}{TARGET}</table:table-row>");
        for rows in [grouped(&row), row] {
            for bytes in styled_inputs("", &rows) {
                let file = open_bytes(bytes).must();
                let one = undone(&file, "/S/C1", "new");
                let both = file
                    .edit(|tx| {
                        tx.set("/S/A1", props! {Key::wire("value")=>"left"})?;
                        tx.set("/S/C1", props! {Key::wire("value")=>"right"})
                    })
                    .must();
                for after in [&one, both.file()] {
                    assert_plain_links(after, &["a  b ", " c\td"].repeat(links));
                    for line in 1..=links {
                        assert_eq!(text(after, &format!("/S/B{line}")), "a  b \n c\td");
                    }
                }
            }
        }
    }
}
