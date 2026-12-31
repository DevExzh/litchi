//! Row sorting through the sheet and range adapters.
#![cfg(feature = "xlsx")]

use litchi_core::FileFormat;
use litchi_opc::{OpcPackage, PackURI};
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{
    BatchItem, BatchMode, Code, File, ItemResult, Key, NewNode, Props, create, open_bytes, props,
};

fn sheet(data: &str, tail: &str) -> File {
    let bytes = create(FileFormat::Xlsx).unwrap().to_bytes().unwrap();
    let mut package = OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let xml = format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>{data}</sheetData>{tail}</worksheet>"#
    );
    package
        .get_part_mut(&PackURI::new("/xl/worksheets/sheet1.xml").unwrap())
        .unwrap()
        .set_blob(xml.into_bytes());
    let mut bytes = Vec::new();
    package.write_to(&mut bytes).unwrap();
    open_bytes(bytes).unwrap()
}

fn xml(file: &File) -> String {
    let bytes = file.to_bytes().unwrap();
    let book = OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let part = book
        .get_part(&PackURI::new("/xl/worksheets/sheet1.xml").unwrap())
        .unwrap();
    String::from_utf8(part.blob().to_vec()).unwrap()
}

fn read(file: &File, path: &str, key: &str) -> Option<String> {
    if key == "value" {
        return file
            .get(path)
            .unwrap()
            .view()
            .text()
            .unwrap()
            .map(|s| s.into_owned());
    }
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.value().to_string())
}

fn set(path: &'static str, value: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::new().with(Key::wire("SoRt"), value));
    item
}

const DATA: &str = r#"<row r="1"><c r="A1" t="str"><v>Label</v></c></row><row r="2" ht="30" customHeight="1"><c r="A2" t="str"><v>cat</v></c><c r="B2"><v>2</v></c><c r="C2" s="0"><f>$B2+B$2</f><v>4</v></c></row><row r="3"><c r="A3" t="str"><v>Cat</v></c><c r="B3"><v>10</v></c></row>"#;

#[test]
fn sheet_filter_formulas_notes_and_undo() {
    let f = sheet(DATA, r#"<autoFilter ref="A1:C3"/>"#)
        .add(
            "/Sheet1/B2",
            NewNode::wire("comment").prop(Key::wire("text"), "Check"),
        )
        .unwrap()
        .file
        .set(
            "/Sheet1/A2",
            props! { Key::wire("link")=>"https://example.org" },
        )
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("validation")
                .prop(Key::wire("type"), "list")
                .prop(Key::wire("ref"), "B2")
                .prop(Key::wire("formula1"), "2,3"),
        )
        .unwrap()
        .file;
    let original = f.to_bytes().unwrap();
    let commit = f.apply(set("/Sheet1", "A,B desc")).unwrap();
    let sorted = commit.file();
    let bytes = xml(sorted);
    assert!(bytes.contains(r#"<row r="3" ht="30""#), "{bytes}");
    assert!(
        bytes.contains(r#"<c s="0" r="C3"><f>$B3+B$2</f></c>"#),
        "{bytes}"
    );
    assert!(
        bytes.contains(r#"<autoFilter ref="A1:C3"><sortState ref="A2:C3">"#),
        "{bytes}"
    );
    assert!(bytes.contains(r#"sqref="B3""#), "{bytes}");
    for (path, address) in [("/Sheet1/comment[1]", "B3"), ("/Sheet1/hyperlink[1]", "A3")] {
        assert_eq!(read(sorted, path, "ref").as_deref(), Some(address));
    }
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(sorted)
            .unwrap()
            .to_bytes()
            .unwrap(),
        original
    );
    let saved = sorted.to_bytes().unwrap();
    let reopened = open_bytes(saved.clone()).unwrap();
    for path in ["/Sheet1", "/Sheet1/A1:C3", "/Sheet1/A2:C3"] {
        assert_eq!(
            read(&reopened, path, "sort").as_deref(),
            Some("A:asc,B:desc")
        );
    }
    assert_eq!(
        reopened
            .apply(set("/Sheet1", "A:asc,B:desc"))
            .unwrap()
            .file()
            .to_bytes()
            .unwrap(),
        saved
    );
    let cleared = sorted.apply(set("/Sheet1", "none")).unwrap();
    assert!(!xml(cleared.file()).contains("sortState"));
}

#[test]
fn stable_types_sparse_rows_and_neighbours() {
    let f = sheet(
        r#"<row r="1"><c r="A1" t="str"><v>X</v></c><c r="B1"><v>1</v></c><c r="D1"><f>B1</f><v>1</v></c></row>
    <row r="3"><c r="A3" t="e"><v>#N/A</v></c></row>
    <row r="4"><c r="A4" t="b"><v>1</v></c></row>
    <row r="5"><c r="A5"><v>20</v></c></row>
    <row r="6"><c r="A6" t="str"><v>x</v></c></row>
    <row r="7"><c r="A7"><v>3</v></c></row>"#,
        "",
    );
    let path = "/Sheet1/A1:B7";
    let sorted = f.apply(set(path, "A")).unwrap().into_file();
    let bytes = xml(&sorted);
    assert!(bytes.contains(r#"<c r="D1"><f>B1</f></c>"#));
    assert!(bytes.contains(r#"<c r="B3"><v>1</v>"#), "{bytes}");
    let values = |f: &File| {
        (1..=7)
            .map(|i| read(f, &format!("/Sheet1/A{i}"), "value").unwrap_or_default())
            .collect::<Vec<_>>()
    };
    assert_eq!(
        values(&sorted),
        ["3", "20", "X", "x", "TRUE", "#N/A", "(empty)"]
    );
    let reverse = sorted.apply(set(path, "A desc")).unwrap().into_file();
    assert_eq!(
        values(&reverse),
        ["#N/A", "TRUE", "X", "x", "20", "3", "(empty)"]
    );
}

#[test]
fn header_order_batch_and_replay() {
    let f = sheet(DATA, "");
    let path = "/Sheet1/A1:C3";
    let a = f
        .set(
            path,
            props! {Key::wire("sort")=>"B desc",Key::wire("sortHeader")=>true},
        )
        .unwrap();
    let b = f
        .set(
            path,
            props! {Key::wire("sortHeader")=>true,Key::wire("sort")=>"B desc"},
        )
        .unwrap();
    assert_eq!(a.to_bytes().unwrap(), b.to_bytes().unwrap());
    assert_eq!(read(&a, "/Sheet1/B2", "value").as_deref(), Some("10"));
    let batch = a
        .batch(
            [set("/Sheet1/A2:C3", "B"), set("/Sheet1/A2:C3", "B desc")],
            BatchMode::Atomic,
        )
        .unwrap();
    assert_eq!(
        read(batch.file(), "/Sheet1/B2", "value").as_deref(),
        Some("10")
    );
    let dump = a.dump().unwrap();
    let replay = create(FileFormat::Xlsx)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(read(replay.file(), path, "sort").as_deref(), Some("B:desc"));
    assert_eq!(
        read(replay.file(), "/Sheet1/B2", "value").as_deref(),
        Some("10")
    );
}

#[test]
fn refusal_names_the_callers_key() {
    let opts = Options::new().unsupported(Unsupported::Warn);
    for tail in [
        r#"<mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>"#,
        r#"<sheetProtection sheet="1"/>"#,
    ] {
        let file = sheet(DATA, tail);
        let mut item = set("/Sheet1", "B");
        item.props.as_mut().unwrap().push(Key::wire("zoom"), 120);
        let err = file.apply(&item).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty, "{err}");
        assert_eq!(err.property_wire(), Some("SoRt"));
        let one = file.apply_with(&item, &opts).unwrap();
        assert_eq!(one.value().warnings[0].property_wire(), Some("SoRt"));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = file.batch_with([&item], &opts.mode(mode)).unwrap();
            let ItemResult::Applied(a) = &batch.value()[0] else {
                panic!("edit failed")
            };
            assert_eq!(a.warnings[0].property_wire(), Some("SoRt"));
            assert_eq!(
                read(batch.file(), "/Sheet1", "zoom").as_deref(),
                Some("120")
            );
        }
    }
    for value in ["B foo", "B,B desc", "D", "XFE", "asc"] {
        let error = sheet(DATA, "")
            .apply_with(set("/Sheet1", value), &opts)
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue, "{error}");
    }
}

#[test]
fn table_data_and_pivot_results_are_distinct_targets() {
    for suffix in ["", "-strict"] {
        let path = format!(
            "{}/../../test-data/microsoft-office/excel/excel-visual-analytics{suffix}.xlsx",
            env!("CARGO_MANIFEST_DIR")
        );
        let bytes = std::fs::read(path).unwrap();
        let f = open_bytes(bytes.clone()).unwrap();
        assert_eq!(read(&f, "/Sheet1/A2:F8", "sort").as_deref(), Some("D:desc"));
        for target in ["/Sheet1/A2:B6", "/Sheet2/A3:D7"] {
            let err = f.apply(set(target, "A")).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty, "{err}");
            assert_eq!(err.property_wire(), Some("SoRt"));
        }
        let c = f.apply(set("/Sheet1/A2:F9", "D")).unwrap();
        let sorted = open_bytes(c.file().to_bytes().unwrap()).unwrap();
        assert_eq!(
            read(&sorted, "/Sheet1/A2:F9", "sort").as_deref(),
            Some("D:asc")
        );
        assert!(!xml(&sorted).contains("sortState"));
        assert_eq!(
            c.patch()
                .inverse()
                .apply(c.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}

#[test]
fn sorting_with_a_new_filter_uses_its_header_in_either_order() {
    let f = sheet(DATA, "");
    let first = f
        .set(
            "/Sheet1",
            props! {Key::wire("sort")=>"B desc",Key::wire("autoFilter")=>"A1:C3"},
        )
        .unwrap();
    let last = f
        .set(
            "/Sheet1",
            props! {Key::wire("autoFilter")=>"A1:C3",Key::wire("sort")=>"B desc"},
        )
        .unwrap();
    assert_eq!(first.to_bytes().unwrap(), last.to_bytes().unwrap());
    assert_eq!(read(&last, "/Sheet1/B2", "value").as_deref(), Some("10"));
    assert_eq!(
        read(&last, "/Sheet1/A2:C3", "sort").as_deref(),
        Some("B:desc")
    );
}

#[test]
fn validation_formula_moves_relative_to_its_new_anchor() {
    let f = sheet(
        DATA,
        r#"<dataValidations count="1"><dataValidation type="custom" sqref="C2"><formula1>$B2&gt;B$1</formula1></dataValidation></dataValidations>"#,
    );
    let sorted = f.apply(set("/Sheet1/A2:C3", "B desc")).unwrap();
    let bytes = xml(sorted.file());
    assert!(
        bytes.contains(r#"sqref="C3"><formula1>$B3&gt;B$1</formula1>"#),
        "{bytes}"
    );
}

#[path = "xlsx_sort/reapply.rs"]
mod reapply;

#[path = "xlsx_sort/drawings.rs"]
mod drawings;

#[path = "xlsx_sort/regions.rs"]
mod regions;

#[test]
fn deleting_the_sorted_column_names_the_stored_order() {
    for tail in ["", r#"<autoFilter ref="A1:C3"/>"#] {
        let sorted = sheet(DATA, tail)
            .apply(set("/Sheet1", "A"))
            .unwrap()
            .into_file();
        let error = sorted.remove("/Sheet1/col[A]").unwrap_err();
        let reason = std::error::Error::source(&error).unwrap().to_string();
        assert!(reason.contains("sort=none"), "{reason}");
        sorted
            .apply(set("/Sheet1", "none"))
            .unwrap()
            .file()
            .remove("/Sheet1/col[A]")
            .unwrap();
        // Another column carries no key.
        sorted.remove("/Sheet1/col[C]").unwrap();
    }
}

#[test]
fn auto_filter_precedes_sort_and_later_worksheet_elements() {
    for next in [
        r#"<sortState ref="A2:B3"><sortCondition ref="B2:B3"/></sortState>"#,
        r#"<dataConsolidate/>"#,
        r#"<customSheetViews/>"#,
    ] {
        let file = sheet(DATA, next);
        let filtered = file
            .set("/Sheet1", Props::from_wire([("autoFilter", "A1:B3")]))
            .unwrap();
        let output = xml(&filtered);
        assert!(
            output.find("<autoFilter").unwrap() < output.find(next).unwrap(),
            "{output}"
        );
        file.set(
            "/Sheet1",
            Props::from_wire([("headings", "false"), ("autoFilter", "A1:B3")]),
        )
        .unwrap();
    }
}

#[test]
fn protect_after_sheet_sort_in_either_order() {
    let file = sheet(DATA, r#"<autoFilter ref="A1:C3"/>"#);
    let mut fields = [("sort", "B desc"), ("protect", "true")];
    for _ in 0..2 {
        let after = file.set("/Sheet1", Props::from_wire(fields)).unwrap();
        assert_eq!(read(&after, "/Sheet1/B2", "value").as_deref(), Some("10"));
        assert_eq!(read(&after, "/Sheet1", "protect").as_deref(), Some("true"));
        assert_eq!(
            after
                .set("/Sheet1", Props::from_wire(fields))
                .unwrap()
                .to_bytes()
                .unwrap(),
            after.to_bytes().unwrap()
        );
        let unlocked = after
            .set(
                "/Sheet1",
                Props::from_wire([("protect", "false"), ("sort", "B asc")]),
            )
            .unwrap();
        assert_eq!(read(&unlocked, "/Sheet1/B2", "value").as_deref(), Some("2"));
        assert!(read(&unlocked, "/Sheet1", "protect").is_none());
        fields.reverse();
    }
}

#[test]
fn batch_sort_warns_when_using_the_pre_edit_key_without_publishing_it() {
    let f = sheet(
        r#"<row r="1"><c r="A1"><v>6</v></c><c r="B1"><f>A1*2</f><v>12</v></c></row>
    <row r="2"><c r="A2"><v>3</v></c><c r="B2"><f>A2*2</f><v>6</v></c></row>"#,
        "",
    );
    let mut change = BatchItem::new("set");
    change.path = Some("/Sheet1/A2".into());
    change.props = Some(Props::new().with(Key::wire("value"), 100));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let out = f
            .batch([&change, &set("/Sheet1/A1:B2", "B asc")], mode)
            .unwrap();
        let ItemResult::Applied(sort) = &out.value()[1] else {
            panic!("sort failed")
        };
        assert_eq!(sort.warnings.len(), 1);
        assert_eq!(sort.warnings[0].property_wire(), Some("SoRt"));
        assert_eq!(
            read(out.file(), "/Sheet1/A1", "value").as_deref(),
            Some("100")
        );
        assert_eq!(read(out.file(), "/Sheet1/B1", "cachedValue"), None);
        assert_eq!(
            out.patch()
                .inverse()
                .apply(out.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            f.to_bytes().unwrap()
        );
    }
}

#[test]
fn a_second_sort_uses_the_saved_key_of_the_moved_formula() {
    let input = sheet(
        r#"<row r="1"><c r="A1"><v>2</v></c><c r="B1"><v>1.5</v></c></row>
       <row r="2"><c r="A2"><v>1</v></c><c r="B2"><f>ROW(A2)</f><v>2</v></c></row>"#,
        "",
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let out = input
            .batch([set("/Sheet1/A1:B2", "A"), set("/Sheet1/A1:B2", "B")], mode)
            .unwrap();
        let ItemResult::Applied(second) = &out.value()[1] else {
            panic!("sort failed")
        };
        assert_eq!(second.warnings.len(), 1);
        assert_eq!(
            read(out.file(), "/Sheet1/A1", "value").as_deref(),
            Some("2")
        );
        assert_eq!(read(out.file(), "/Sheet1/B2", "cachedValue"), None);
    }
}

#[path = "xlsx_sort/saved_keys.rs"]
mod saved_keys;
