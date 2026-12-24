//! Rich text editing through the workbook vocabulary.

#[path = "runs/indented.rs"]
mod indented;
#[path = "runs/producer.rs"]
mod producer;
#[path = "runs/warnings.rs"]
mod warnings;
use super::{
    BatchMode, FileFormat, Must, NewNode, Placement, content_xml, json, props, reopen,
    styled_inputs, text,
};
use litchi_ops::{Key, PropValue, create, open_bytes};

#[test]
fn rich_run_preserves_repetitions_and_shared_styles() {
    let styles = r#"<style:style style:name="T1" style:family="text"><style:text-properties fo:font-weight="700" fo:font-size="0.5in" fo:language="en"/></style:style>"#;
    let rows = r#"<table:table-column table:number-columns-repeated="3"/><table:table-row table:number-rows-repeated="3"><table:table-cell office:value-type="string" table:number-columns-repeated="3"><text:p>A&amp;<text:span text:style-name="T1">B&#x21;</text:span>C</text:p></table:table-cell></table:table-row>"#;
    for bytes in styled_inputs(styles, rows) {
        let file = open_bytes(bytes.clone()).must();
        let path = "/S/B2/run[2]";
        assert_eq!(file.query("run").must().count(), 27);
        assert_eq!(text(&file, path), "B!");
        assert_eq!(text(&file, "/S/B2/run[last()]"), "C");
        assert_eq!(
            file.set(
                path,
                props! {Key::wire("bold")=>true,Key::wire("fontsize")=>"36pt"}
            )
            .must()
            .to_bytes()
            .must(),
            bytes
        );
        let props = || props! {Key::wire("font.bold")=>true,Key::wire("font.italic")=>true,Key::wire("underline")=>"dbl",Key::wire("strike")=>true,Key::wire("superscript")=>true,Key::wire("fontname")=>"Liberation Sans",Key::wire("font.color")=>"#334455"};
        let commit = file.edit(|tx| tx.set(path, props())).must();
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .must()
                .to_bytes()
                .must(),
            bytes
        );
        let changed = commit.file().to_bytes().must();
        let file = open_bytes(changed.clone()).must();
        assert_eq!(file.set(path, props()).must().to_bytes().must(), changed);
        let f = &json(&file, path)["format"];
        assert_eq!(f["bold"], true);
        assert_eq!(f["italic"], true);
        assert_eq!(f["underline"], "double");
        assert_eq!(f["strike"], true);
        assert_eq!(f["superscript"], true);
        assert_eq!(f["font"], "Liberation Sans");
        assert_eq!(f["size"], "36pt");
        assert_eq!(f["color"], "#334455");
        assert_eq!(text(&file, "/S/B2"), "A&B!C");
        assert!(content_xml(&file).contains("B&#x21;"));
        for at in ["A2", "C2", "B1", "B3"] {
            assert!(json(&file, &format!("/S/{at}/run[2]"))["format"]["italic"].is_null());
        }
        let file = file.set("/S/A1/run[2]", props()).must();
        let xml = content_xml(&file);
        assert_eq!(xml.matches("style:family=\"text\"").count(), 2);
        assert_eq!(xml.matches("<style:font-face ").count(), 1);
        assert_eq!(xml.matches("fo:language=\"en\"").count(), 2);
        let file=file.set(path,props!{Key::wire("text")=>"東京<&",Key::wire("italic")=>PropValue::Null,Key::wire("subscript")=>true}).must();
        let format = &json(&file, path)["format"];
        assert!(format["italic"].is_null());
        assert!(format["superscript"].is_null());
        assert_eq!(format["subscript"], true);
        assert_eq!(text(&file, "/S/B2"), "A&東京<&C");
    }
}

#[test]
fn plain_and_missing_cells_accept_runs_and_dump_as_text() {
    let blank = create(FileFormat::Ods).must();
    let file = blank
        .set("/Sheet1/A1", props! {Key::wire("value")=>"A"})
        .must();
    let run = || {
        NewNode::wire("run")
            .prop(Key::wire("text"), "B")
            .prop(Key::wire("bold"), true)
    };
    let added = file.add("/Sheet1/A1", run()).must();
    assert_eq!(added.path.to_string(), "/sheet[1]/A1/run[2]");
    let file = reopen(&added.file);
    assert_eq!(text(&file, "/Sheet1/A1/run[1]"), "A");
    assert_eq!(text(&file, "/Sheet1/A1/run[2]"), "B");
    let file = file
        .add("/Sheet1/A1", run().at(Placement::Start))
        .must()
        .file;
    let file = file.add("/Sheet1/D5", run()).must().file;
    assert_eq!(text(&file, "/Sheet1/A1"), "BAB");
    assert_eq!(text(&file, "/Sheet1/D5/run[1]"), "B");
    assert_eq!(
        content_xml(&file).matches("style:family=\"text\"").count(),
        1
    );
    let dump = file.dump().must();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("rich text"))
    );
    let replay = blank.batch(dump.items(), BatchMode::Atomic).must();
    assert_eq!(text(replay.file(), "/Sheet1/A1"), "BAB");
    assert_eq!(text(replay.file(), "/Sheet1/D5"), "B");
}

#[test]
fn invalid_and_conflicting_run_assignments_are_atomic() {
    let file = create(FileFormat::Ods)
        .must()
        .add(
            "/Sheet1/A1",
            NewNode::wire("run")
                .prop(Key::wire("text"), "one")
                .prop(Key::wire("bold"), true),
        )
        .must()
        .file;
    let bytes = file.to_bytes().must();
    let path = "/Sheet1/A1/run[1]";
    for (a, b) in [
        ("bold", "font.bold"),
        ("font.bold", "bold"),
        ("subscript", "superscript"),
        ("superscript", "subscript"),
    ] {
        assert!(
            file.set(path, props! {Key::wire(a)=>true,Key::wire(b)=>false})
                .is_err()
        );
    }
    for (k, v) in [
        ("color", "#FF000080"),
        ("underline", "singleAccounting"),
        ("size", "0pt"),
    ] {
        assert!(
            file.set(path, props! {Key::wire("text")=>"bad",Key::wire(k)=>v})
                .is_err()
        );
    }
    assert_eq!(bytes, file.to_bytes().must());
}

#[test]
fn formatting_keeps_other_package_members_verbatim() {
    let original = super::open_bytes("odf/corpus/calc-two-sheets.ods");
    let bytes = original.to_bytes().must();
    let aligned = original
        .set(
            "/sheet1/A1",
            props! {Key::wire("alignment.horizontal")=>"center"},
        )
        .must();
    let added = original
        .add(
            "/sheet1/A1",
            NewNode::wire("run")
                .prop(Key::wire("text"), "new")
                .prop(Key::wire("italic"), true),
        )
        .must();
    for edited in [aligned, added.file] {
        let after = edited.to_bytes().must();
        let unchanged = litchi_odf_common::package::raw_identical_members(&bytes, &after)
            .expect("ordinary ZIP package");
        for part in [
            "META-INF/manifest.xml",
            "styles.xml",
            "settings.xml",
            "meta.xml",
        ] {
            assert!(unchanged.contains(part), "{part}");
        }
    }
}

#[test]
fn display_and_value_round_trip_through_cells_comments_and_replay() {
    let blank = create(FileFormat::Ods).must();
    let value = "  a   b\tc\n\n尾 ";
    let file = blank
        .set("/Sheet1/A1", props! {Key::wire("value")=>value})
        .must();
    let file = reopen(&file);
    let source = content_xml(&file);
    for tag in [
        r#"<text:s text:c="3"/>"#,
        "<text:tab/>",
        "</text:p><text:p>",
    ] {
        assert!(source.contains(tag), "{tag}");
    }
    assert_eq!(text(&file, "/Sheet1/A1"), value);
    let bytes = file.to_bytes().must();
    assert_eq!(
        file.set("/Sheet1/A1", props! {Key::wire("text")=>value})
            .must()
            .to_bytes()
            .must(),
        bytes
    );
    let change = file
        .edit(|tx| {
            tx.set("/Sheet1/A1", props! {Key::wire("text")=>"a b"})?;
            tx.set("/Sheet1/A1", props! {Key::wire("value")=>value})
        })
        .must();
    assert_eq!(text(change.file(), "/Sheet1/A1"), value);
    assert_eq!(
        change
            .patch()
            .inverse()
            .apply(change.file())
            .must()
            .to_bytes()
            .must(),
        bytes
    );
    let note = file
        .add(
            "/Sheet1/A1",
            NewNode::wire("comment").prop(Key::wire("text"), value),
        )
        .must()
        .file;
    assert_eq!(text(&note, "/Sheet1/comment[1]"), value);
    assert_eq!(
        note.set("/Sheet1/comment[1]", props! {Key::wire("text")=>value})
            .must()
            .to_bytes()
            .must(),
        note.to_bytes().must()
    );
    let replay = blank
        .batch(note.dump().must().items(), BatchMode::Atomic)
        .must();
    assert_eq!(text(replay.file(), "/Sheet1/A1"), value);
}

#[test]
fn cell_text_preserves_untouched_markup_and_repairs_a_stale_value() {
    let neighbor = r#"<table:table-cell office:value-type='string'><text:p>l&#101;ft <text:s text:c='2'/>right</text:p></table:table-cell>"#;
    let rows = format!(
        r#"<table:table-row>{neighbor}<table:table-cell office:value-type="string" office:string-value="stale"><text:p>a<text:tab/>b</text:p></table:table-cell></table:table-row>"#
    );
    for bytes in styled_inputs("", &rows) {
        let file = open_bytes(bytes.clone()).must();
        assert_eq!(text(&file, "/S/A1"), "left   right");
        assert_eq!(file.query("cell[text='left   right']").must().count(), 1);
        let fixed = file.set("/S/B1", props! {Key::wire("text")=>"a\tb"}).must();
        let xml = content_xml(&fixed);
        assert!(!xml.contains("stale"));
        assert!(xml.contains(neighbor), "{xml}");
        let same = fixed
            .set("/S/B1", props! {Key::wire("value")=>"a\tb"})
            .must();
        assert_eq!(same.to_bytes().must(), fixed.to_bytes().must());
    }
}

#[test]
fn appending_and_broadcasting_preserve_calc_cells_in_the_same_row() {
    let keep = r#"<table:table-cell xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0" calcext:value-type="string" office:value-type='string'><text:p>A&#33;<text:s text:c='2'/>B</text:p></table:table-cell>"#;
    for rest in ["", "<table:table-cell/><table:table-cell/>"] {
        let rows = format!("<table:table-row>{keep}{rest}</table:table-row>");
        for bytes in styled_inputs("", &rows) {
            let file = open_bytes(bytes).must();
            let set = file
                .set("/S/B1:C1", props! {Key::wire("value")=>" b\tc "})
                .must();
            assert!(content_xml(&set).contains(keep));
            assert_eq!(text(&set, "/S/C1"), " b\tc ");
        }
    }
}
