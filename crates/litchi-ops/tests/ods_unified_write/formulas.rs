//! Formula text that LibreOffice can read.
use super::{Must, content_xml, reopen};
use litchi_core::FileFormat;
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchItem, BatchMode, Code, File, Key, Props, props};

const PREFIX: &str = r#" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2""#;

fn formula(file: &File, text: &'static str) -> File {
    file.set("/Sheet1/B1", props! {Key::wire("formula") => text})
        .must()
}

#[test]
fn a_new_formula_has_its_prefix_declared() {
    let new = litchi_ops::create(FileFormat::Ods).must();
    let saved = content_xml(&formula(&new, "[.A2]*2"));
    assert_eq!(saved.matches(PREFIX).count(), 1, "{saved}");
    // A document that has not used the prefix so far.
    let xml = content_xml(&new).replace(PREFIX, "");
    let mut writer = litchi_odf_common::core::PackageWriter::new(Default::default());
    writer
        .set_mimetype("application/vnd.oasis.opendocument.spreadsheet")
        .unwrap();
    writer.add_file("content.xml", xml.as_bytes()).unwrap();
    let old = litchi_ops::open_bytes(writer.finish_to_bytes().unwrap()).must();
    let saved = content_xml(&reopen(&formula(&old, "[.A2]*2")));
    assert_eq!(saved.matches(PREFIX).count(), 1, "{saved}");
    let value = old
        .set("/Sheet1/B1", props! {Key::wire("value") => 1})
        .must();
    assert!(!content_xml(&value).contains(PREFIX));
}

#[test]
fn a_reference_with_an_exclamation_mark_is_stored_as_open_formula() {
    let new = litchi_ops::create(FileFormat::Ods).must();
    let file = formula(&new, "Sheet1!A2+SUM('Sheet1'!A2:A3)");
    let saved = content_xml(&file);
    assert!(
        saved.contains(r#""of:=[$Sheet1.A2]+SUM([$&apos;Sheet1&apos;.A2:.A3])""#)
            || saved.contains(r#""of:=[$Sheet1.A2]+SUM([$'Sheet1'.A2:.A3])""#),
        "{saved}"
    );
    let mut item = BatchItem::new("set");
    item.path = Some("/Sheet1/B2".into());
    item.props = Some(Props::from_wire([
        ("Formula", "Sheet1!"),
        ("font.bold", "true"),
    ]));
    let error = file.apply(&item).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("Formula"));
    let options = Options::new().unsupported(Unsupported::Warn);
    let single = file.apply_with(&item, &options).must();
    assert_eq!(single.value().warnings[0].property_wire(), Some("Formula"));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file.batch_with([&item], &options.mode(mode)).must();
        let cell = super::json(commit.file(), "/Sheet1/B2").to_string();
        assert!(cell.contains("bold"), "{cell}");
    }
}

#[test]
fn a_formula_in_a_flat_document_declares_its_prefix() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/odf/ods/rich-text-hyperlinks.fods");
    let source = std::fs::read_to_string(path).unwrap();
    // A declaration on an element before the body does not reach the cells.
    let scripts = format!("<office:scripts{PREFIX}/><office:body>");
    for (text, declared) in [
        (source.clone(), 1),
        (source.replacen("<office:body>", &scripts, 1), 2),
    ] {
        let file = litchi_ops::open_bytes(text.into_bytes()).must();
        let edited = file
            .set("/sheet[1]/B9", props! {Key::wire("formula") => "[.A1]*2"})
            .must();
        let again = edited
            .set("/sheet[1]/B8", props! {Key::wire("formula") => "[.A1]*3"})
            .must();
        let saved = String::from_utf8(again.to_bytes().must()).unwrap();
        assert!(saved.contains(r#"table:formula="of:=[.A1]*2""#));
        assert_eq!(saved.matches(PREFIX).count(), declared, "{saved}");
    }
}

#[test]
fn an_exclamation_mark_after_a_named_range_is_an_intersection() {
    let add = |kind: &'static str, props: &[(&'static str, &'static str)]| {
        let mut item = BatchItem::new("add");
        item.parent = Some("/".into());
        item.kind = Some(kind.into());
        item.props = Some(Props::from_wire(props.iter().copied()));
        item
    };
    let set = |path: &'static str, formula: &'static str| {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::from_wire([("formula", formula)]));
        item
    };
    let items = [
        add(
            "namedrange",
            &[("name", "RowTwo"), ("ref", "Sheet1!$A$2:$C$2")],
        ),
        add(
            "namedrange",
            &[("name", "ColB"), ("ref", "Sheet1!$B$1:$B$3")],
        ),
        set("/Sheet1/D1", "RowTwo!ColB"),
        set("/Sheet1/D2", "SUM(RowTwo![.B1:.B3])"),
        // No sheet has this name yet.
        set("/Sheet1/D3", "B2!A1:C3"),
        add("sheet", &[("name", "B2")]),
        set("/Sheet1/D4", "b2!A1:C3"),
        set("/Sheet1/D5", "$B2!$A$1"),
        // For a sheet and a named range of one name, LibreOffice takes the
        // named range, unless the sheet name is quoted.
        add("sheet", &[("name", "rowtwo")]),
        set("/Sheet1/D6", "RowTwo!B1:B3"),
        set("/Sheet1/D7", "'RowTwo'!B1:B3"),
        set("/Sheet1/D8", "Other!B1"),
    ];
    let new = litchi_ops::create(FileFormat::Ods).must();
    let batch = new.batch(&items, BatchMode::Atomic).must();
    let mut single = new;
    for item in &items {
        single = single.apply(item).must().into_file();
    }
    for file in [batch.file(), &single] {
        let saved = content_xml(file).replace("&apos;", "'");
        for stored in [
            "RowTwo!ColB",
            "SUM(RowTwo![.B1:.B3])",
            "B2!A1:C3",
            "[$B2.A1:.C3]",
            "[$B2.$A$1]",
            "RowTwo!B1:B3",
            "[$'rowtwo'.B1:.B3]",
            "Other!B1",
        ] {
            let stored = format!("table:formula=\"of:={stored}\"");
            assert_eq!(saved.matches(&stored).count(), 1, "{stored} in {saved}");
        }
    }
}

#[test]
fn a_reference_spells_the_sheet_as_the_workbook_does() {
    let mut file = litchi_ops::create(FileFormat::Ods).must();
    for name in ["Straße", "Übersicht", "Data", "It's", "a.b"] {
        let sheet = litchi_ops::NewNode::wire("sheet").prop(Key::wire("name"), name);
        file = file.add("/", sheet).must().file;
    }
    for (written, stored) in [
        ("STRASSE!A1", "[$Straße.A1]"),
        ("U\u{308}bersicht!A1", "[$Übersicht.A1]"),
        ("$data!A1+DATA!B2", "[$Data.A1]+[$Data.B2]"),
        ("'IT''S'!A1", "[$'It''s'.A1]"),
        ("A.B!A1", "[$'a.b'.A1]"),
        ("'Gone'!A1", "[$'Gone'.A1]"),
    ] {
        let saved = content_xml(&formula(&file, written)).replace("&apos;", "'");
        assert!(
            saved.contains(&format!("table:formula=\"of:={stored}\"")),
            "{written}: {saved}"
        );
    }
    // The next snapshot knows the new name, and no longer the old one.
    let file = formula(&file, "Data!A1");
    let file = file
        .set("/Data", props! {Key::wire("name") => "Numbers"})
        .must();
    let saved = content_xml(&formula(&file, "Data!A1+numbers!A1"));
    assert!(saved.contains("of:=Data!A1+[$Numbers.A1]"), "{saved}");
}

/// A workbook with these sheets after `Sheet1`. Names that fold alike are
/// refused by `add`, but LibreOffice writes such workbooks.
fn with_sheets(names: &[&str]) -> File {
    let mut file = litchi_ops::create(FileFormat::Ods).must();
    for position in 0..names.len() {
        let name = format!("Placeholder{position}");
        let sheet = litchi_ops::NewNode::wire("sheet").prop(Key::wire("name"), name);
        file = file.add("/", sheet).must().file;
    }
    let mut xml = content_xml(&file);
    for (position, name) in names.iter().enumerate() {
        xml = xml.replace(&format!("Placeholder{position}"), name);
    }
    let mut writer = litchi_odf_common::core::PackageWriter::new(Default::default());
    writer
        .set_mimetype("application/vnd.oasis.opendocument.spreadsheet")
        .unwrap();
    writer.add_file("content.xml", xml.as_bytes()).unwrap();
    litchi_ops::open_bytes(writer.finish_to_bytes().unwrap()).must()
}

fn assert_stored(file: &File, cases: &[(&'static str, &str)]) {
    for (written, stored) in cases {
        let saved = content_xml(&formula(file, written)).replace("&apos;", "'");
        assert!(
            saved.contains(&format!("table:formula=\"of:={stored}\"")),
            "{written} is not {stored}: {saved}"
        );
    }
}

#[test]
fn a_reference_finds_the_nearest_of_sheet_names_that_fold_alike() {
    for names in [["Straße", "strasse"], ["strasse", "Straße"]] {
        assert_stored(
            &with_sheets(&names),
            &[
                ("strasse!B1", "[$strasse.B1]"),
                ("'strasse'!B1", "[$'strasse'.B1]"),
                ("Straße!B1", "[$Straße.B1]"),
                ("'Straße'!B1", "[$'Straße'.B1]"),
                ("STRASSE!B1", "[$strasse.B1]"),
                ("'STRASSE'!B1", "[$'strasse'.B1]"),
                ("STRAßE!B1", "[$Straße.B1]"),
                ("'straße'!B1", "[$'Straße'.B1]"),
            ],
        );
    }
    for names in [["Straße", "Strasse"], ["Strasse", "Straße"]] {
        assert_stored(
            &with_sheets(&names),
            &[
                ("strasse!B1", "[$Strasse.B1]"),
                ("STRASSE!B1", "[$Strasse.B1]"),
                ("straße!B1", "[$Straße.B1]"),
            ],
        );
    }
    // The first sheet stands for a spelling that is neither.
    assert_stored(
        &with_sheets(&["DATA", "data"]),
        &[
            ("DATA!B1", "[$DATA.B1]"),
            ("data!B1", "[$data.B1]"),
            ("'data'!B1", "[$'data'.B1]"),
            ("Data!B1", "[$DATA.B1]"),
        ],
    );
}

#[test]
fn a_named_range_that_folds_like_a_sheet_hides_only_its_own_spellings() {
    for names in [["Straße", "strasse"], ["strasse", "Straße"]] {
        let range = litchi_ops::NewNode::wire("namedrange")
            .prop(Key::wire("name"), "Strasse")
            .prop(Key::wire("ref"), "Sheet1!$A$2:$C$2");
        let file = with_sheets(&names).add("/", range).must().file;
        assert_stored(
            &file,
            &[
                ("strasse!B1:B3", "strasse!B1:B3"),
                ("STRASSE!B1:B3", "STRASSE!B1:B3"),
                ("'strasse'!B1", "[$'strasse'.B1]"),
                ("Straße!B1", "[$Straße.B1]"),
                ("'Straße'!B1", "[$'Straße'.B1]"),
            ],
        );
    }
}

#[test]
fn a_formula_of_excel_is_stored_as_open_formula() {
    let item =
        |command: &'static str, path: &'static str, props: &[(&'static str, &'static str)]| {
            let mut item = BatchItem::new(command);
            item.props = Some(Props::from_wire(props.iter().copied()));
            match command {
                "add" => {
                    item.parent = Some("/".into());
                    item.kind = Some(path.into());
                },
                _ => item.path = Some(path.into()),
            }
            item
        };
    let items = [
        item("add", "sheet", &[("name", "My Sheet")]),
        item(
            "add",
            "namedrange",
            &[("name", "Two"), ("ref", "'My Sheet'!$A$1:$A$2")],
        ),
        item("set", "/Sheet1/B1", &[("formula", "=SUM(A2,A4)")]),
        item(
            "set",
            "/Sheet1/B2",
            &[("formula", "IF('My Sheet'!A1>1,\"yes, sir\",Two)")],
        ),
        item("set", "/Sheet1/B3", &[("formula", "SUM([.A2];[.A4])")]),
    ];
    let new = litchi_ops::create(FileFormat::Ods).must();
    let commit = new.batch(items.iter(), BatchMode::Atomic).must();
    let saved = content_xml(commit.file());
    for text in [
        r#""of:=SUM([.A2];[.A4])""#,
        r#""of:=IF([$'My Sheet'.A1]&gt;1;&quot;yes, sir&quot;;Two)""#,
        r#"table:cell-range-address="$'My Sheet'.$A$1:.$A$2""#,
    ] {
        assert!(saved.replace("&apos;", "'").contains(text), "{saved}");
    }
    assert_eq!(saved.matches(r#""of:=SUM([.A2];[.A4])""#).count(), 2);
    // The same formula again, and the one that a read reports, change nothing.
    let file = commit.file();
    let bytes = file.to_bytes().must();
    for text in ["SUM(A2,A4)", "SUM([.A2];[.A4])", "of:=SUM([.A2];[.A4])"] {
        assert_eq!(formula(file, text).to_bytes().must(), bytes, "{text}");
    }
}
