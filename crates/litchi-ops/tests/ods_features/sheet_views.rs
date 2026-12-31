//! Calc keeps worksheet views by name, including in a flat document.
use super::{File, Must, part, prop, reopen};
use litchi_ops::{BatchItem, Code, Key, Placement, props};

const NS: &str = concat!(
    r#"xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "#,
    r#"xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" "#,
    r#"xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" "#,
    r#"xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" office:version="1.3""#
);
const CURSOR: &str = r#"<config:config-item config:name="CursorPositionX" config:type="int">47</config:config-item>"#;

fn sample(flat: bool, filter: bool, styles: &str) -> File {
    let view = format!(
        concat!(
            r#"<office:settings><config:config-item-set config:name="ooo:view-settings"><config:config-item-map-indexed config:name="Views"><config:config-item-map-entry>"#,
            r#"<config:config-item-map-named config:name="Tables"><config:config-item-map-entry config:name="Data">{}"#,
            r#"<config:config-item config:name="VerticalSplitMode" config:type="short">2</config:config-item><config:config-item config:name="VerticalSplitPosition" config:type="int">3</config:config-item>"#,
            r#"<config:config-item config:name="ShowGrid" config:type="boolean">false</config:config-item><config:config-item config:name="ZoomValue" config:type="int">140</config:config-item></config:config-item-map-entry>"#,
            r#"<config:config-item-map-entry config:name="Unused"/><config:config-item-map-entry config:name="Other"><config:config-item config:name="ZoomValue" config:type="int">90</config:config-item></config:config-item-map-entry></config:config-item-map-named>"#,
            r#"<config:config-item config:name="ActiveTable" config:type="string">Data</config:config-item></config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set>"#,
            r#"<config:config-item-set config:name="vendor"><config:config-item config:name="ActiveTable" config:type="string">Data</config:config-item><config:config-item-map-named config:name="Tables"><config:config-item-map-entry config:name="Data"/></config:config-item-map-named></config:config-item-set>"#,
            r#"<config:config-item-set config:name="ooo:configuration-settings"><config:config-item-map-named config:name="ScriptConfiguration"><config:config-item-map-entry config:name="Data">"#,
            r#"<config:config-item config:name="CodeName" config:type="string">Data</config:config-item></config:config-item-map-entry></config:config-item-map-named></config:config-item-set></office:settings>"#
        ),
        CURSOR
    );
    let filter = if filter {
        r#"<table:database-ranges><table:database-range table:name="Sales" table:display-filter-buttons="true" table:target-range-address="Data.A1:Data.C4"/></table:database-ranges>"#
    } else {
        ""
    };
    let body = format!(
        r#"<office:body><office:spreadsheet><table:table table:name="Data"><table:table-column/><table:table-row table:number-rows-repeated="4"><table:table-cell/></table:table-row></table:table><table:table table:name="Other"><table:table-row/></table:table>{filter}</office:spreadsheet></office:body>"#
    );
    let mime = "application/vnd.oasis.opendocument.spreadsheet";
    if flat {
        return litchi_ops::open_bytes(format!(r#"<office:document {NS} office:mimetype="{mime}">{view}<office:scripts><office:script><ooo:libraries xmlns:ooo="http://openoffice.org/2004/office"/></office:script></office:scripts>{styles}{body}</office:document>"#).into_bytes()).must();
    }
    let mut writer = litchi_odf_common::core::PackageWriter::new(Default::default());
    writer.set_mimetype(mime).unwrap();
    for (name, text) in [
        ("content", body.as_str()),
        ("settings", view.as_str()),
        ("styles", styles),
    ] {
        if !text.is_empty() {
            writer
                .add_file(
                    &format!("{name}.xml"),
                    format!("<office:document-{name} {NS}>{text}</office:document-{name}>")
                        .as_bytes(),
                )
                .unwrap();
        }
    }
    litchi_ops::open_bytes(writer.finish_to_bytes().unwrap()).must()
}
fn xml(file: &File, flat: bool, name: &str) -> String {
    if flat {
        String::from_utf8(file.to_bytes().must()).unwrap()
    } else {
        part(file, name)
    }
}
fn check(file: &File, name: &str) {
    for (k, v) in [("freeze", "A4"), ("gridlines", "false"), ("zoom", "140")] {
        assert_eq!(prop(file, name, k).as_deref(), Some(v), "{name} {k}");
    }
    assert_eq!(prop(file, "/Other", "zoom").as_deref(), Some("90"));
}

#[test]
fn view_records_follow_sheet_identity_and_undo() {
    for flat in [false, true] {
        for filter in [true, false] {
            let file = sample(flat, filter, "");
            let before = file.to_bytes().must();
            let commit = file
                .edit(|tx| tx.set("/Data", props! {Key::wire("NaMe")=>"A & B"}))
                .must();
            let renamed = reopen(commit.file(), true);
            check(&renamed, "/sheet[1]");
            let settings = xml(&renamed, flat, "settings.xml");
            assert_eq!(settings.matches(r#"config:name="A &amp; B""#).count(), 2);
            assert!(settings.contains(CURSOR));
            assert!(settings.contains(r#"<config:config-item-map-entry config:name="Data"/>"#));
            assert_eq!(
                settings
                    .matches(r#"config:type="string">Data</config:config-item>"#)
                    .count(),
                2
            );
            assert_eq!(prop(&renamed, "/", "activeTab").as_deref(), Some("0"));
            let same = renamed
                .set("/sheet[1]", props! {Key::wire("name")=>"A & B"})
                .must();
            assert_eq!(same.to_bytes().must(), renamed.to_bytes().must());
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .must()
                    .to_bytes()
                    .must(),
                before
            );
            let round_trip = file
                .edit(|tx| {
                    tx.set("/sheet[1]", props! {Key::wire("name")=>"New"})?;
                    tx.set("/sheet[1]", props! {Key::wire("name")=>"Data"})
                })
                .must();
            assert_eq!(
                xml(round_trip.file(), flat, "settings.xml"),
                xml(&file, flat, "settings.xml")
            );
            let moved = renamed.move_to("/sheet[1]", Placement::End).must();
            check(&moved, "/sheet[2]");
            assert_eq!(prop(&moved, "/", "activeTab").as_deref(), Some("1"));
            let mut copy = BatchItem::new("add");
            copy.parent = Some("/".into());
            copy.from = Some("/sheet[2]".into());
            let copied = moved.apply(copy).must();
            check(copied.file(), "/sheet[3]");
            let dropped = moved.remove("/sheet[2]").must();
            let saved = xml(&dropped, flat, "settings.xml");
            assert!(!saved.contains("A &amp; B"));
            assert!(!saved.contains(CURSOR));
            assert_eq!(prop(&dropped, "/", "activeTab").as_deref(), Some("0"));
        }
    }
}

#[test]
fn a_common_style_map_tracks_the_data_sheet() {
    let styles = r#"<office:styles><style:style style:name="Good" style:family="table-cell"/><style:style style:name="cm" style:family="table-cell"><style:map style:condition="is-true-formula([$Data.$C$4]&gt;1)" style:apply-style-name="Good" style:base-cell-address="Data.B2"/></style:style></office:styles>"#;
    for flat in [false, true] {
        let file = sample(flat, true, styles);
        let changed = file.set("/Data", props! {Key::wire("name")=>"New"}).must();
        let map = xml(&changed, flat, "styles.xml");
        assert!(map.contains("[$New.$C$4]"));
        assert!(map.contains(r#"style:base-cell-address="New.B2""#));
        let shrunk = changed.remove("/New/row[3]").must();
        assert!(xml(&shrunk, flat, "styles.xml").contains("[$New.$C$3]"));
    }
}

#[test]
fn a_view_record_without_a_sheet_does_not_stop_a_rename() {
    for flat in [false, true] {
        let file = sample(flat, false, "");
        let before = file.to_bytes().must();
        let commit = file
            .edit(|tx| tx.set("/Data", props! {Key::wire("name")=>"Unused"}))
            .must();
        check(&reopen(commit.file(), true), "/Unused");
        let settings = xml(commit.file(), flat, "settings.xml");
        let records = settings.matches(r#"config-item-map-entry config:name="Unused""#);
        // One view and one script record.
        assert_eq!(records.count(), 2, "{settings}");
        let undone = commit.patch().inverse().apply(commit.file()).must();
        assert_eq!(undone.to_bytes().must(), before);
    }
}

#[test]
fn opaque_sheet_references_are_named_and_leave_the_source_intact() {
    for (body, reason) in [
        (
            r##"<table:table-row><table:table-cell office:value-type="string"><text:p><text:a xmlns:xlink="http://www.w3.org/1999/xlink" xlink:href="#Data.B5">go</text:a></text:p></table:table-cell></table:table-row>"##,
            "hyperlink",
        ),
        (
            r#"<office:event-listeners><office:event-listener/></office:event-listeners><table:table-row/>"#,
            "event listeners",
        ),
    ] {
        let file = super::layout_file("", body);
        let before = file.to_bytes().must();
        let err = file
            .set("/Data", props! {Key::wire("NaMe")=>"New"})
            .unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some("NaMe"));
        assert!(err.message().contains(reason), "{err}");
        assert_eq!(before, file.to_bytes().must());
    }
}

#[test]
fn flat_views_edit_the_selected_sheet_and_restore_exact_xml() {
    use litchi_ops::BatchMode;
    let original = sample(true, false, "");
    let before = original.to_bytes().must();
    let change =
        props! {Key::wire("zoom")=>125,Key::wire("gridlines")=>true,Key::wire("freeze")=>"C4"};
    let edited = original.edit(|tx| tx.set("/Data", change.clone())).must();
    let file = edited.file();
    assert_eq!(prop(file, "/Data", "zoom").as_deref(), Some("125"));
    assert_eq!(prop(file, "/Data", "freeze").as_deref(), Some("C4"));
    assert_eq!(prop(file, "/Data", "gridlines"), None);
    assert_eq!(prop(file, "/Other", "zoom").as_deref(), Some("90"));
    assert!(xml(file, true, "").contains(CURSOR));
    assert_eq!(
        file.set("/Data", change).must().to_bytes().must(),
        file.to_bytes().must()
    );
    assert_eq!(
        edited
            .patch()
            .inverse()
            .apply(file)
            .must()
            .to_bytes()
            .must(),
        before
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = super::workbook()
            .batch(file.dump().must().items(), mode)
            .must();
        assert_eq!(
            prop(replay.file(), "/Data", "freeze").as_deref(),
            Some("C4")
        );
        assert_eq!(prop(replay.file(), "/Other", "zoom").as_deref(), Some("90"));
    }
}
