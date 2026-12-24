//! Edits of producer-indented rows and cells, including split repetitions.

use super::{Must, NewNode, content_xml, json, props, styled_inputs, text};
use litchi_ops::{Code, Key, open_bytes};
use std::io::{Cursor, Read, Write};

fn indented(rows: &str) -> [Vec<u8>; 2] {
    // Package authoring requires compact XML. Add producer indentation after
    // authoring, leaving the paragraph data alone.
    let [package, flat] = styled_inputs("", rows);
    let indent = |xml: String| {
        xml.replace("gap marker", "  ")
            .replace("line marker", "\r\n")
            .replace(
                "><office:annotation>",
                ">\r\n   <office:annotation>\r\n    ",
            )
            .replace(
                "</text:p></office:annotation>",
                "</text:p>\r\n   </office:annotation>",
            )
            .replace("><table:table-cell", ">\n    <table:table-cell")
            .replace("><text:p>", ">\n      <text:p>")
            .replace(
                "</text:p></table:table-cell>",
                "</text:p>\n    </table:table-cell>",
            )
            .replace("></table:table-row>", ">\n  </table:table-row>")
    };
    let mut source = zip::ZipArchive::new(Cursor::new(package)).unwrap();
    let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..source.len() {
        let mut part = source.by_index(i).unwrap();
        if part.name().unwrap() == "content.xml" {
            let mut xml = String::new();
            part.read_to_string(&mut xml).unwrap();
            out.start_file("content.xml", zip::write::SimpleFileOptions::default())
                .unwrap();
            out.write_all(indent(xml).as_bytes()).unwrap();
        } else {
            out.raw_copy_file(part).unwrap();
        }
    }
    [
        out.finish().unwrap().into_inner(),
        indent(String::from_utf8(flat).unwrap()).into_bytes(),
    ]
}

#[test]
fn indented_cells_splice_or_split_without_losing_paragraph_text() {
    for (rows, columns, at) in [(1, 1, "A1"), (1, 3, "B1"), (3, 1, "A2"), (3, 3, "B2")] {
        let source = format!(
            r#"<table:table-column table:number-columns-repeated="4"/><table:table-row table:number-rows-repeated="{rows}"><table:table-cell office:value-type="string" table:number-columns-repeated="{columns}"><text:p>left  <text:span>middle</text:span> right</text:p></table:table-cell><table:table-cell office:value-type="string"><text:p>untouched &amp; safe</text:p></table:table-cell></table:table-row>"#
        );
        for bytes in indented(&source) {
            let file = open_bytes(bytes.clone()).must();
            let cell = format!("/S/{at}");
            let path = format!("{cell}/run[2]");
            let commit = file
                .edit(|tx| tx.set(path.as_str(), props! {Key::wire("italic")=>true}))
                .must();
            let after = commit.file();
            assert_eq!(json(after, &path)["format"]["italic"], true);
            assert_eq!(text(after, &cell).trim_ascii(), "left  middle right");
            let xml = content_xml(after);
            assert!(xml.contains("<text:p>untouched &amp; safe</text:p>"));
            if rows == 1 && columns == 1 {
                let original = content_xml(&file);
                let table = |s: &str| s.split_once("<table:table ").unwrap().1.to_owned();
                assert_eq!(
                    table(&xml),
                    table(&original)
                        .replace("<text:span>", r#"<text:span text:style-name="Litchi_T1">"#)
                );
            }
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(after)
                    .must()
                    .to_bytes()
                    .must(),
                bytes
            );
            let added = file
                .add(
                    cell.as_str(),
                    NewNode::wire("run").prop(Key::wire("text"), "!"),
                )
                .must()
                .file;
            assert_eq!(text(&added, &cell).trim_ascii(), "left  middle right!");
            let removed = file.edit(|tx| tx.remove(cell.as_str())).must();
            assert_eq!(json(removed.file(), &cell)["format"]["empty"], true);
            assert_eq!(
                removed
                    .patch()
                    .inverse()
                    .apply(removed.file())
                    .must()
                    .to_bytes()
                    .must(),
                bytes
            );
            if at != "A1" {
                for changed in [after, &added, removed.file()] {
                    assert_eq!(text(changed, "/S/A1"), "left  middle right");
                    assert!(json(changed, "/S/A1/run[2]")["format"]["italic"].is_null());
                }
            }
        }
    }
}

#[test]
fn rich_cells_with_independent_values_refuse_all_run_edits_consistently() {
    for attr in [r#"table:formula="of:=1""#, r#"office:string-value="other""#] {
        let rows = format!(
            r#"<table:table-column/><table:table-row><table:table-cell {attr} office:value-type="string"><text:p>q<text:span>x</text:span></text:p></table:table-cell></table:table-row>"#
        );
        for bytes in indented(&rows) {
            let file = open_bytes(bytes.clone()).must();
            let set = file.set("/S/A1/run[2]", props! {Key::wire("bold")=>true});
            let add = file.add("/S/A1", NewNode::wire("run").prop(Key::wire("text"), "x"));
            let remove = file.edit(|tx| tx.remove("/S/A1"));
            for error in [set.err(), add.err()] {
                assert_eq!(error.unwrap().code(), Code::UnsupportedProperty);
            }
            assert_eq!(remove.unwrap_err().code(), Code::UnsupportedCapability);
            assert_eq!(file.to_bytes().must(), bytes);
        }
    }
}

#[cfg(feature = "xlsx")]
#[test]
#[ignore = "requires LibreOffice Calc and GNU timeout"]
fn calc_exports_the_same_cells_from_compact_and_indented_twins() {
    use std::{fs, process::Command};

    let rows = r#"<table:table-column table:number-columns-repeated="3"/><table:table-row table:number-rows-repeated="3"><table:table-cell office:value-type="string" table:number-columns-repeated="3"><text:p>one<text:span>two</text:span></text:p></table:table-cell></table:table-row>"#;
    let [ods, flat] = indented(rows);
    let [compact, _] = styled_inputs("", rows);
    let dir = tempfile::tempdir().unwrap();
    let mut command = Command::new("timeout");
    command
        .args(["-k", "10", "120", "soffice", "--headless"])
        .arg(format!(
            "-env:UserInstallation=file://{}/profile",
            dir.path().display()
        ))
        .args(["--convert-to", "xlsx", "--outdir"])
        .arg(dir.path());
    for (name, input) in [
        ("compact.ods", compact),
        ("pretty.ods", ods),
        ("flat.fods", flat),
    ] {
        let file = open_bytes(input)
            .must()
            .set(
                "/S/B2/run[2]",
                props! {Key::wire("text")=>"changed",Key::wire("italic")=>true},
            )
            .must()
            .add(
                "/S/B2",
                NewNode::wire("run")
                    .prop(Key::wire("text"), "!")
                    .prop(Key::wire("bold"), true),
            )
            .must()
            .file
            .remove("/S/A1")
            .must();
        let path = dir.path().join(name);
        let xml = file.to_bytes().must();
        if name.ends_with(".fods") {
            fs::write(
                &path,
                [
                    b"<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n".as_slice(),
                    &xml,
                ]
                .concat(),
            )
            .unwrap();
        } else {
            fs::write(&path, xml).unwrap();
        }
        command.arg(path);
    }
    let result = command.output().unwrap();
    assert!(result.status.success(), "{result:?}");
    for name in ["compact", "pretty", "flat"] {
        let exported =
            open_bytes(fs::read(dir.path().join(format!("{name}.xlsx"))).unwrap()).must();
        assert_eq!(text(&exported, "/S/A1"), "(empty)");
        assert_eq!(text(&exported, "/S/B2"), "onechanged!");
        for neighbor in ["A2", "C2", "B1", "B3"] {
            assert_eq!(text(&exported, &format!("/S/{neighbor}")), "onetwo");
        }
        assert_eq!(json(&exported, "/S/B2/run[2]")["format"]["italic"], true);
        assert_eq!(json(&exported, "/S/B2/run[3]")["format"]["bold"], true);
    }
}

#[test]
fn whitespace_between_spans_is_paragraph_data() {
    let rows = r#"<table:table-column table:number-columns-repeated="2"/><table:table-row><table:table-cell table:number-columns-repeated="2" office:value-type="string"><text:p><text:span>one</text:span>gap marker<text:span>two</text:span></text:p></table:table-cell></table:table-row>"#;
    for bytes in indented(rows) {
        let file = open_bytes(bytes).must();
        let changed = file
            .set("/S/A1/run[1]", props! {Key::wire("italic")=>true})
            .must();
        assert_eq!(text(&changed, "/S/A1"), "one  two");
        assert_eq!(text(&changed, "/S/B1"), "one  two");
    }
}

#[test]
fn remove_resolves_value_and_style_attributes_at_the_cell() {
    let rows = r#"<table:table-column/><table:table-row xmlns:v="urn:other" xmlns:t="urn:oasis:names:tc:opendocument:xmlns:table:1.0"><table:table-cell xmlns:v="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:ext="urn:other" xmlns:c="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0" v:value-type="string" c:value-type="string" t:style-name="ce" ext:value-type="keep" ext:style-name="also"><text:p>a<text:span>b</text:span></text:p></table:table-cell></table:table-row>"#;
    for bytes in styled_inputs("", rows) {
        let file = open_bytes(bytes.clone()).must();
        let edit = file.edit(|tx| tx.remove("/S/A1")).must();
        let xml = content_xml(edit.file());
        assert_eq!(edit.file().query("cell").must().count(), 0);
        assert_eq!(xml.matches(":value-type=").count(), 1);
        assert_eq!(xml.matches(":style-name=").count(), 1);
        assert!(xml.contains(r#"ext:value-type="keep""#));
        assert!(xml.contains(r#"ext:style-name="also""#));
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .must()
                .to_bytes()
                .must(),
            bytes
        );
    }
}

#[test]
fn splitting_preserves_comment_and_paragraph_line_endings() {
    let rows = r#"<table:table-column table:number-columns-repeated="2"/><table:table-row><table:table-cell table:number-columns-repeated="2" office:value-type="string"><office:annotation><text:p>memo</text:p></office:annotation><text:p><text:span>one</text:span>line marker<text:span>two</text:span></text:p></table:table-cell></table:table-row>"#;
    for bytes in indented(rows) {
        let file = open_bytes(bytes.clone()).must();
        let edit = file
            .edit(|tx| tx.set("/S/A1/run[1]", props! {Key::wire("italic")=>true}))
            .must();
        let xml = content_xml(edit.file());
        assert_eq!(xml.matches("<text:p>memo</text:p>").count(), 2);
        assert!(!xml.contains("&#13;"));
        for at in ["A1", "B1"] {
            assert_eq!(text(edit.file(), &format!("/S/{at}")), "one\ntwo");
        }
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .must()
                .to_bytes()
                .must(),
            bytes
        );
    }
}

#[test]
fn repeated_plain_text_edit_keeps_the_indented_note() {
    let rows = r#"<table:table-column table:number-columns-repeated="3"/><table:table-row><table:table-cell table:number-columns-repeated="3" office:value-type="string"><office:annotation><text:p>memo<text:tab/>here</text:p></office:annotation><text:p>one<text:s/>two</text:p></table:table-cell></table:table-row>"#;
    for bytes in indented(rows) {
        let file = open_bytes(bytes.clone()).must();
        let edit = file
            .edit(|tx| tx.set("/S/B1", props! {Key::wire("value")=>" a  b\n"}))
            .must();
        let xml = content_xml(edit.file());
        assert_eq!(xml.matches("memo<text:tab/>here").count(), 3);
        assert_eq!(text(edit.file(), "/S/A1"), "one two");
        assert_eq!(text(edit.file(), "/S/B1"), " a  b\n");
        assert_eq!(text(edit.file(), "/S/C1"), "one two");
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .must()
                .to_bytes()
                .must(),
            bytes
        );
    }
}
