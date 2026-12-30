//! Charts and the sheets and hosts that hold them.
use super::{Code, File, FileFormat, Key, Must, part, prop, props, with_member};
use litchi_ops::{BatchItem, BatchMode, NewNode, Props};

const SHEETS: [&str; 3] = ["One", "Two", "Three"];

fn flat(sheet: &str) -> File {
    let mut xml = String::from(
        r#"<?xml version="1.0" encoding="UTF-8"?><office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:chart="urn:oasis:names:tc:opendocument:xmlns:chart:1.0" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.spreadsheet"><office:body><office:spreadsheet>"#,
    );
    for name in SHEETS {
        xml.push_str(&format!(r#"<table:table table:name="{name}"><table:shapes>{sheet}</table:shapes><table:table-column table:number-columns-repeated="3"/><table:table-row><table:table-cell office:value-type="float" office:value="1"><text:p>1</text:p></table:table-cell></table:table-row></table:table>"#).replace("<table:shapes></table:shapes>", ""));
    }
    xml.push_str("</office:spreadsheet></office:body></office:document>");
    open(xml)
}

fn open(xml: String) -> File {
    litchi_ops::open_bytes(xml.into_bytes()).must()
}

fn xml(file: &File) -> String {
    String::from_utf8(file.to_bytes().must()).unwrap()
}

fn packaged() -> File {
    let mut file = litchi_ops::create(FileFormat::Ods).must();
    file = file
        .set("/Sheet1", props! {Key::wire("name")=>SHEETS[0]})
        .must();
    for name in &SHEETS[1..] {
        file = file
            .add("/", NewNode::wire("sheet").prop(Key::wire("name"), *name))
            .must()
            .file;
    }
    file
}

fn over(range: &str) -> NewNode<'static> {
    NewNode::wire("chart")
        .prop(Key::wire("dataRange"), range.to_owned())
        .prop(Key::wire("title"), "T")
}

/// The messages of an error and its causes.
fn reason(error: &litchi_ops::Error) -> String {
    let mut text = error.to_string();
    let mut source = std::error::Error::source(error);
    while let Some(cause) = source {
        text.push_str(&cause.to_string());
        source = cause.source();
    }
    text
}

fn literal(title: &str) -> NewNode<'static> {
    NewNode::wire("chart")
        .prop(Key::wire("data"), "A:1,2")
        .prop(Key::wire("title"), title.to_owned())
}

#[test]
fn a_sheet_that_a_chart_elsewhere_reads_stays() {
    for (mut file, is_flat) in [(packaged(), false), (flat(""), true)] {
        file = file.add("/Three", over("Two!A1:C4")).must().file;
        if is_flat {
            // The chart itself names the sheet, whatever its frame says.
            let text = xml(&file);
            let at = text.find(" draw:notify-on-update-of-ranges=").unwrap();
            let end = at + text[at..].find("\">").unwrap() + 1;
            file = open([&text[..at], &text[end..]].concat());
        }
        let error = file.remove("/Two").err().unwrap();
        assert_eq!(error.code(), Code::UnsupportedCapability, "{error}");
        assert!(reason(&error).contains("Two"), "{error}");
        let after = file.remove("/One").must();
        assert_eq!(
            prop(&after, "/Three/chart[1]", "title").as_deref(),
            Some("T")
        );
        // Its own chart goes with a sheet.
        let after = file.remove("/Three").must();
        assert_eq!(after.query("chart").must().count(), 0);
        after.remove("/Two").must();
    }
}

#[test]
fn a_removed_sheet_takes_its_charts_and_keeps_the_later_ones() {
    for mut file in [packaged(), flat("")] {
        for (sheet, title) in [("/One", "a"), ("/Two", "b"), ("/Two", "c"), ("/Three", "d")] {
            file = file.add(sheet, literal(title)).must().file;
        }
        let source = file.to_bytes().must();
        let commit = file
            .edit(|tx| {
                tx.remove("/Two")?;
                Ok(())
            })
            .must();
        let after = commit.file();
        for (path, title) in [("/One/chart[1]", "a"), ("/Three/chart[1]", "d")] {
            assert_eq!(prop(after, path, "title").as_deref(), Some(title));
        }
        assert_eq!(after.query("chart").must().count(), 2);
        let undone = commit.patch().inverse().apply(after).must();
        assert!(undone.to_bytes().must() == source);
    }
    // No object stays behind to stop a later structural edit.
    let file = packaged().add("/Two", literal("b")).must().file;
    let after = file.remove("/Two").must();
    assert!(!part(&after, "META-INF/manifest.xml").contains("Object 1"));
    after.add("/One", NewNode::wire("row")).must();
}

#[test]
fn protection_covers_charts_in_both_hosts() {
    let chart = flat("").add("/One", literal("T")).must().file;
    let text = xml(&chart);
    let sheet = text.replacen(
        "table:name=\"Two\"",
        "table:name=\"Two\" table:protected=\"true\"",
        1,
    );
    let structure = text.replacen(
        "<office:spreadsheet>",
        "<office:spreadsheet table:structure-protected=\"true\">",
        1,
    );
    let book = super::chart_book();
    let content = part(&book, "content.xml");
    let member = |from: &str, to: &str| {
        assert!(content.contains(from));
        with_member("content.xml", &content.replacen(from, to, 1), false)
    };
    for (file, sheet) in [
        (open(sheet), "/One"),
        (open(structure), "/One"),
        (
            member("<table:table ", "<table:table table:protected=\"true\" "),
            "/Sheet1",
        ),
        (
            member(
                "<office:spreadsheet",
                "<office:spreadsheet table:structure-protected=\"true\"",
            ),
            "/Sheet1",
        ),
    ] {
        let path = format!("{sheet}/chart[1]");
        for error in [
            file.add(sheet, literal("N")).err(),
            file.set(&path, props! {Key::wire("title")=>"N"}).err(),
            file.remove(&path).err(),
        ] {
            assert_eq!(error.unwrap().code(), Code::DocumentProtected);
        }
    }
}

#[test]
fn an_inline_chart_may_use_the_prefixes_of_its_host() {
    let chart = r#"<draw:frame svg:width="9cm" svg:height="5cm"><draw:object><office:document office:mimetype="application/vnd.oasis.opendocument.chart" office:version="1.3"><office:body><office:chart><chart:chart chart:class="chart:bar"><chart:title><text:p>Old</text:p></chart:title><chart:plot-area><chart:axis chart:dimension="y" chart:name="primary-y"/></chart:plot-area></chart:chart></office:chart></office:body></office:document></draw:object></draw:frame>"#;
    let file = flat(chart);
    let path = "/Two/chart[1]";
    assert_eq!(prop(&file, path, "title").as_deref(), Some("Old"));
    let after = file.set(path, props! {Key::wire("title")=>"New"}).must();
    assert_eq!(prop(&after, path, "title").as_deref(), Some("New"));
    assert_eq!(prop(&after, ROOT_ONE, "title").as_deref(), Some("Old"));
    // The host's declarations are not copied into the chart.
    assert_eq!(
        xml(&after).matches("xmlns:table=").count(),
        xml(&file).matches("xmlns:table=").count()
    );
    let same = after.set(path, props! {Key::wire("title")=>"New"}).must();
    assert!(same.to_bytes().must() == after.to_bytes().must());
}

const ROOT_ONE: &str = "/One/chart[1]";

#[test]
fn other_nested_documents_open_and_are_not_charts() {
    let text = r#"<draw:frame svg:width="9cm" svg:height="5cm"><draw:object><office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3"><office:body><office:text><text:p>Inside</text:p></office:text></office:body></office:document></draw:object></draw:frame>"#;
    let file = flat(text);
    assert_eq!(file.query("chart").must().count(), 0);
    assert!(!file.text().must().contains("Inside"));
    let after = file
        .set("/One/A1", props! {Key::wire("value")=>5})
        .must()
        .add("/Two", literal("T"))
        .must()
        .file;
    assert_eq!(xml(&after).matches("Inside").count(), 3);
    assert_eq!(prop(&after, "/Two/chart[1]", "title").as_deref(), Some("T"));
}

#[test]
fn a_batch_names_the_first_chart_that_fails() {
    // The signature stops the first chart at its publication.
    let mut add = BatchItem::new("add");
    add.parent = Some("/Sheet1".into());
    add.kind = Some("chart".into());
    add.props = Some(Props::from_wire([("data", "A:1,2")]));
    let content = part(&super::chart_book(), "content.xml");
    let signed = with_member("content.xml", &content, true);
    let error = signed
        .batch(vec![add.clone(); 3], BatchMode::Atomic)
        .err()
        .unwrap();
    assert_eq!(error.item(), Some(0), "{error}");
    assert!(reason(&error).contains("signature"), "{error}");
}

#[test]
fn calc_chart_ranges_follow_the_sheet_including_the_cache() {
    let file = super::chart_book();
    let original = file.to_bytes().must();
    let commit = file
        .edit(|tx| tx.set("/Sheet1", props! {Key::wire("NaMe")=>"O'Brien & Co"}))
        .must();
    let after = commit.file();
    for path in ["content.xml", "Sales/content.xml"] {
        let expected = part(&file, path)
            .replace("Sheet1.", "&apos;O&apos;&apos;Brien &amp; Co&apos;.")
            .replace(
                r#"table:name="Sheet1""#,
                r#"table:name="O&apos;Brien &amp; Co""#,
            );
        assert_eq!(part(after, path), expected);
    }
    for path in ["Sales/styles.xml", "Sales/meta.xml"] {
        assert_eq!(part(after, path), part(&file, path));
    }
    assert_eq!(after.query("chart").must().count(), 1);
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(after)
            .must()
            .to_bytes()
            .must(),
        original
    );
}

#[test]
fn charts_on_other_sheets_keep_their_data_source() {
    let file = packaged()
        .add("/Three", over("Two!A1:C4"))
        .must()
        .file
        .add("/One", literal("Two.A1"))
        .must()
        .file;
    let set = |name: &'static str| {
        let mut item = BatchItem::new("set");
        item.path = Some("/sheet[2]".into());
        item.props = Some(Props::from_wire([("name", name)]));
        item
    };
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let after = file
            .batch([set("New"), set("Current")], mode)
            .must()
            .into_file();
        for path in ["content.xml", "Object 1/content.xml"] {
            assert_eq!(
                part(&after, path),
                part(&file, path)
                    .replace("Two.", "Current.")
                    .replace(r#"table:name="Two""#, r#"table:name="Current""#)
            );
        }
        assert_eq!(
            part(&after, "Object 2/content.xml"),
            part(&file, "Object 2/content.xml")
        );
        let moved = after
            .move_to("/Current", litchi_ops::Placement::Start)
            .must();
        assert_eq!(
            part(&moved, "Object 1/content.xml"),
            part(&after, "Object 1/content.xml")
        );
        assert_eq!(
            prop(&moved, "/sheet[1]", "name").as_deref(),
            Some("Current")
        );
        let back = file
            .batch([set("New"), set("Two")], mode)
            .must()
            .into_file();
        assert_eq!(
            part(&back, "Object 1/content.xml"),
            part(&file, "Object 1/content.xml")
        );
        let dump = after.dump().must();
        let replay = litchi_ops::create(FileFormat::Ods)
            .must()
            .batch(dump.items(), mode)
            .must()
            .into_file();
        assert_eq!(replay.text().must(), after.text().must());
    }
}

#[test]
fn a_chart_table_can_have_the_same_name_as_a_sheet() {
    let path = "Sales/content.xml";
    let linked = part(&super::chart_book(), path).replace("local-table", "Sheet1");
    let local = linked
        .replace(r#" xlink:href="..""#, "")
        .replace(r#" table:cell-range-address="Sheet1.A1:Sheet1.C4""#, "");
    let rename = |xml: &str| {
        with_member(path, xml, false).set("/Sheet1", props! {Key::wire("name")=>"West"})
    };
    assert_eq!(part(&rename(&local).must(), path), local);
    let error = rename(&linked).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert!(reason(&error).contains(path));
}

#[test]
fn unreadable_chart_address_only_blocks_the_rename() {
    use litchi_ops::batch::{Options, Unsupported};
    let path = "Sales/content.xml";
    let xml = part(&super::chart_book(), path).replace("Sheet1.B2", "Sheet1.???");
    let file = with_member(path, &xml, false);
    let warn = Options::new().unsupported(Unsupported::Warn);
    for props in [
        [("NaMe", "West"), ("tabColor", "#11AA44")],
        [("tabColor", "#11AA44"), ("NaMe", "West")],
    ] {
        let mut set = BatchItem::new("set");
        set.path = Some("/Sheet1".into());
        set.props = Some(Props::from_wire(props));
        let single = file.apply_with(&set, &warn).must();
        assert_eq!(single.value().warnings[0].property_wire(), Some("NaMe"));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let after = file.batch_with([&set], &warn.mode(mode)).must().into_file();
            assert_eq!(
                prop(&after, "/Sheet1", "tabColor").as_deref(),
                Some("#11AA44")
            );
            assert_eq!(part(&after, path), xml);
        }
    }
}
