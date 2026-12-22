//! Hyperlinks and merged spans in packaged and flat spreadsheets.

use super::{BatchMode, FileFormat, Must, NewNode, json, props, reopen, text};

#[test]
fn cell_hyperlinks_split_repeated_rows_and_columns_and_undo_exactly() {
    use litchi_ops::Key;
    let flat = br#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
        xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
        xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
        office:mimetype="application/vnd.oasis.opendocument.spreadsheet" office:version="1.3">
        <office:body><office:spreadsheet><table:table table:name="S">
        <table:table-column table:number-columns-repeated="3"/>
        <table:table-row table:number-rows-repeated="3">
        <table:table-cell office:value-type="string" table:number-columns-repeated="3"><text:p>old</text:p></table:table-cell>
        </table:table-row></table:table></office:spreadsheet></office:body></office:document>"#;
    let file = litchi_ops::open_bytes(flat.to_vec()).must();
    let props = || props! {Key::wire("url") => "https://example.org/?a=1&b=2", Key::wire("screentip") => "A & B", Key::wire("display") => "東京"};
    let commit = file.edit(|tx| tx.set("/S/B2", props())).must();
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .must()
            .to_bytes()
            .must(),
        flat
    );
    let bytes = commit.file().to_bytes().must();
    let file = litchi_ops::open_bytes(bytes.clone()).must();
    assert_eq!(file.set("/S/B2", props()).must().to_bytes().must(), bytes);
    let values = json(&file, "/S/B2");
    assert_eq!(values["format"]["link"], "https://example.org/?a=1&b=2");
    assert_eq!(values["format"]["tooltip"], "A & B");
    assert_eq!(text(&file, "/S/B2"), "東京");
    for other in ["/S/A2", "/S/C2", "/S/B1", "/S/B3"] {
        assert_eq!(text(&file, other), "old");
        assert!(json(&file, other)["format"]["link"].is_null());
    }
    let file = file
        .set(
            "/S/B2",
            props! {Key::wire("tooltip") => litchi_ops::PropValue::Null},
        )
        .must();
    assert!(json(&file, "/S/B2")["format"]["tooltip"].is_null());
    let file = file
        .set("/S/B2", props! {Key::wire("link") => "none"})
        .must();
    assert_eq!(text(&file, "/S/B2"), "東京");
    assert_eq!(file.query("hyperlink").must().count(), 0);
}

#[test]
fn cell_links_and_merges_share_an_edit_and_dump_replays() {
    use litchi_ops::Key;
    let blank = litchi_ops::create(FileFormat::Ods).must();
    let added = blank
        .add(
            "/Sheet1",
            NewNode::wire("cell")
                .prop(Key::wire("ref"), "B2")
                .prop(Key::wire("value"), "data")
                .prop(Key::wire("link"), "#Sheet1!A1")
                .prop(Key::wire("merge"), "B2:C3,E2:F3"),
        )
        .must();
    let file = reopen(&added.file);
    assert_eq!(json(&file, "/Sheet1/B2")["format"]["link"], "#Sheet1.A1");
    assert_eq!(json(&file, "/Sheet1/C3")["format"]["merge"], "B2:C3");
    assert_eq!(file.query("mergeCell").must().count(), 2);
    let bytes = file.to_bytes().must();
    assert_eq!(
        file.set("/Sheet1/B2", props! {Key::wire("merge")=>"B2:C3"})
            .must()
            .to_bytes()
            .must(),
        bytes
    );
    for (cell, key, value) in [
        ("C3", "link", "https://example.org"),
        ("B2", "merge", "A1:B2"),
        ("A1", "merge", "A1:A2,A2:A3"),
        ("A1", "merge", "A1:XFD1048576"),
        ("A1", "tooltip", "orphan"),
        ("B2", "link", "javascript:bad"),
    ] {
        assert!(
            file.set(
                format!("/Sheet1/{cell}").as_str(),
                props! {Key::wire(key)=>value}
            )
            .is_err(),
            "{cell} {key}"
        );
    }
    assert_eq!(file.to_bytes().must(), bytes);
    let dump = file.dump().must();
    assert_eq!(dump.warnings().len(), 1);
    let replay = blank.batch(dump.items(), BatchMode::Atomic).must();
    assert_eq!(text(replay.file(), "/Sheet1/B2"), "data");
    let file = reopen(
        &file
            .set("/Sheet1/B2", props! {Key::wire("merge")=>false})
            .must(),
    );
    assert_eq!(file.query("mergeCell").must().count(), 1);
    assert_eq!(text(&file, "/Sheet1/B2"), "data");
    assert!(
        file.set("/Sheet1/A1", props! {Key::wire("merge")=>"A1:B2"})
            .is_err()
    );
}

#[test]
fn extended_cell_style_does_not_drop_link_or_merge_changes() {
    use litchi_ops::Key;
    let file = litchi_ops::create(FileFormat::Ods)
        .must()
        .set(
            "/Sheet1/A1",
            props! {
                Key::wire("alignment.horizontal") => "center",
                Key::wire("link") => "https://example.org/",
                Key::wire("merge") => "A1:B1"
            },
        )
        .must();
    let reopened = reopen(&file);
    let props = &json(&reopened, "/Sheet1/A1")["format"];
    assert_eq!(props["alignment.horizontal"], "center");
    assert_eq!(props["link"], "https://example.org/");
    assert_eq!(props["merge"], "A1:B1");
}

#[test]
fn adding_a_cell_must_create_the_requested_cell() {
    use litchi_ops::Key;
    let blank = litchi_ops::create(FileFormat::Ods).must();
    for (key, value) in [("link", "none"), ("merge", "false"), ("merge", "C4:D5")] {
        let cell = NewNode::wire("cell")
            .prop(Key::wire("ref"), "A1")
            .prop(Key::wire(key), value);
        assert_eq!(
            blank.add("/Sheet1", cell).unwrap_err().code(),
            litchi_ops::Code::InvalidArgument
        );
    }
    assert_eq!(blank.query("mergeCell").must().count(), 0);
}

#[test]
fn a_cleared_display_keeps_the_text_of_the_cell() {
    use litchi_ops::{Key, PropValue::Null};
    let flat = br#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
        xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
        office:mimetype="application/vnd.oasis.opendocument.spreadsheet" office:version="1.3">
        <office:body><office:spreadsheet><table:table table:name="Sheet1">
        <table:table-row><table:table-cell/></table:table-row>
        </table:table></office:spreadsheet></office:body></office:document>"#;
    for file in [
        litchi_ops::create(FileFormat::Ods).must(),
        litchi_ops::open_bytes(flat.to_vec()).must(),
    ] {
        let file = file
            .set("/Sheet1/A1", props! {Key::wire("value") => "old"})
            .must();
        let link = "https://example.org/";
        let linked = file
            .set(
                "/Sheet1/A1",
                props! {Key::wire("link") => link, Key::wire("display") => Null},
            )
            .must();
        assert_eq!(text(&linked, "/Sheet1/A1"), "old");
        assert_eq!(json(&linked, "/Sheet1/A1")["format"]["link"], link);
        let cleared = linked
            .set("/Sheet1/A1", props! {Key::wire("display") => Null})
            .must();
        assert_eq!(text(&cleared, "/Sheet1/A1"), "old");
        assert_eq!(cleared.to_bytes().must(), linked.to_bytes().must());
        // Only a cell without text shows the address itself.
        let empty = file
            .set(
                "/Sheet1/B1",
                props! {Key::wire("link") => link, Key::wire("display") => Null},
            )
            .must();
        assert_eq!(text(&empty, "/Sheet1/B1"), link);
    }
}
