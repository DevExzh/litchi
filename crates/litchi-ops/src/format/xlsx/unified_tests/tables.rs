//! ListObject identity and dependent references.

use super::{STRINGS, both, data_sheet, kitchen, small_sheet, styles, workbook};
use crate::{Code, File, Key, props};

const TABLE: &str = "/Data/table[1]";

#[test]
fn rename_updates_both_identifiers_and_preserves_the_other_facets() {
    for xlsx in both(&kitchen()) {
        let file = File::Xlsx(xlsx);
        for key in ["name", "displayName"] {
            let rename = props! {Key::wire(key) => "Orders", Key::wire("showFirstColumn") => true};
            let commit = file.edit(|e| e.set(TABLE, rename.clone())).unwrap();
            let bytes = commit.file().to_bytes().unwrap();
            let reopened = crate::open_bytes(bytes.clone()).unwrap();
            let table = reopened.get("/table[@name=Orders]").unwrap();
            for (k, v) in [
                ("name", "Orders"),
                ("displayName", "Orders"),
                ("style", "TableStyleMedium2"),
                ("firstCol", "true"),
                ("columns", "Region,Sales,Status"),
            ] {
                assert_eq!(
                    table
                        .view()
                        .format()
                        .unwrap()
                        .find(|p| p.key() == k)
                        .unwrap()
                        .to_string(),
                    v
                );
            }
            assert_eq!(
                reopened.set(TABLE, rename).unwrap().to_bytes().unwrap(),
                bytes
            );
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
        }
        for invalid in [
            "R1C1",
            "R23C",
            "RC1",
            "A1",
            "R",
            "C",
            "two words",
            "2foo",
            &"x".repeat(256),
        ] {
            let err = file
                .set(TABLE, props! {Key::wire("name") => invalid})
                .unwrap_err();
            assert_eq!(err.code(), Code::InvalidValue, "{invalid}");
        }
        for duplicate in ["local", "TOTAL"] {
            assert_eq!(
                file.set(TABLE, props! {Key::wire("name") => duplicate})
                    .unwrap_err()
                    .code(),
                Code::UnsupportedProperty
            );
        }
        for props in [
            props! {Key::wire("name") => "Orders", Key::wire("displayName") => "Other"},
            props! {Key::wire("displayName") => "Other", Key::wire("name") => "Orders"},
        ] {
            let err = file.set(TABLE, props).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert_eq!(err.property_wire(), Some("displayName"));
        }
    }
}

#[test]
fn renaming_a_referenced_table_fails_by_property() {
    for xml in [
        "SUM(sALES[Status])",
        "ROWS(Sales)",
        "SUM(Sal&#101;s[Region])",
    ] {
        let other = small_sheet(
            "Other",
            &format!(r#"<row r="1"><c r="A1"><f>{xml}</f></c></row>"#),
        );
        let bytes = workbook(&[data_sheet(), other], "", STRINGS, &styles());
        for xlsx in both(&bytes) {
            let file = File::Xlsx(xlsx);
            let err = file.set(TABLE, props!{Key::wire("displayNAME") => "People", Key::wire("style") => "TableStyleMedium3"}).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert_eq!(err.property_wire(), Some("displayNAME"));
            assert_eq!(
                file.set(TABLE, props! {Key::wire("name") => "Sales"})
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                bytes
            );
        }
    }
}

#[test]
fn resizing_preserves_column_ids_and_checks_the_destination() {
    let mut data = data_sheet();
    data.xml = data.xml.replace("E1:F2", "B7:C8");
    let source = workbook(&[data], "", STRINGS, &styles());
    for owner in both(&source) {
        let file = File::Xlsx(owner);
        let grown = file.set(TABLE, props! {Key::wire("ref")=>"A1:C6"}).unwrap();
        let saved = grown.to_bytes().unwrap();
        let pkg = litchi_xlsx::Package::from_bytes(&saved).unwrap();
        let (_, part) = pkg.workbook_ref().table("Sales").unwrap().unwrap();
        assert_eq!(part.table().auto_filter_range.as_deref(), Some("A1:C6"));
        assert_eq!(
            part.table()
                .columns
                .iter()
                .map(|c| c.id)
                .collect::<Vec<_>>(),
            [1, 2, 3]
        );
        let err = grown
            .set(TABLE, props! {Key::wire("REF")=>"A1:C7"})
            .unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some("REF"));
    }
}

#[test]
fn a_single_unchanged_name_preserves_distinct_identifiers() {
    let mut data = data_sheet();
    data.table = data
        .table
        .map(|xml| xml.replace("displayName=\"Sales\"", "displayName=\"Regions\""));
    let bytes = workbook(&[data], "", STRINGS, &styles());
    for owner in both(&bytes) {
        let file = File::Xlsx(owner);
        for (key, value) in [("name", "Sales"), ("displayName", "Regions")] {
            let same = file.set(TABLE, props! {Key::wire(key)=>value}).unwrap();
            assert_eq!(same.to_bytes().unwrap(), bytes);
        }
        for name in ["RCC", "हिन्दी"] {
            let changed = file.set(TABLE, props! {Key::wire("name")=>name}).unwrap();
            let again = changed
                .set(TABLE, props! {Key::wire("displayName")=>name})
                .unwrap();
            assert_eq!(again.to_bytes().unwrap(), changed.to_bytes().unwrap());
        }
    }
}

#[test]
fn names_with_combining_marks_still_protect_structured_references() {
    let mut data = data_sheet();
    data.table = data.table.map(|xml| xml.replace("Sales", "हिन्दी"));
    let other = small_sheet(
        "Other",
        r#"<row r="1"><c r="A1"><f>ROWS(हिन्दी[Status])</f></c></row>"#,
    );
    let bytes = workbook(&[data, other], "", STRINGS, &styles());
    let file = crate::open_bytes(bytes).unwrap();
    assert_eq!(
        file.set(TABLE, props! {Key::wire("name")=>"Regions"})
            .unwrap_err()
            .code(),
        Code::UnsupportedProperty
    );
}

#[test]
fn preexisting_merges_allow_shrink_and_do_not_mask_new_conflicts() {
    let mut data = data_sheet();
    data.xml = data
        .xml
        .replace(
            r#"<mergeCell ref="E1:F2"/>"#,
            r#"<mergeCell ref="A2:B2"/><mergeCell ref="A8:B8"/>"#,
        )
        .replace("mergeCells count=\"1\"", "mergeCells count=\"2\"");
    data.table = data.table.map(|xml| {
        xml.replace(
            "totalsRowShown=\"0\"",
            "totalsRowShown=\"1\" totalsRowCount=\"1\"",
        )
        .replace("autoFilter ref=\"A1:C5\"", "autoFilter ref=\"A1:C4\"")
    });
    let source = workbook(&[data], "", STRINGS, &styles());
    for owner in both(&source) {
        let file = File::Xlsx(owner);
        let resized = file
            .set(TABLE, props! {Key::wire("totalRow")=>false})
            .unwrap();
        for end in [3, 7] {
            let range = format!("A1:C{end}");
            let changed = resized
                .set(TABLE, props! {Key::wire("ref")=>range.clone()})
                .unwrap();
            let pkg = litchi_xlsx::Package::from_bytes(&changed.to_bytes().unwrap()).unwrap();
            let (_, part) = pkg.workbook_ref().table("Sales").unwrap().unwrap();
            assert_eq!(
                part.table().auto_filter_range.as_deref(),
                Some(range.as_str())
            );
        }
        let err = resized
            .set(TABLE, props! {Key::wire("ref")=>"A1:C8"})
            .unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
    }
}

#[test]
fn unreadable_dependency_is_a_rename_warning_and_does_not_block_style() {
    use crate::batch::{Options, Unsupported};
    use crate::{BatchItem, Props};

    let file = File::Xlsx(super::open_path(
        "libreoffice-core/sc/qa/unit/data/xlsx/tdf66377.xlsx",
    ));
    let mut item = BatchItem::new("set");
    item.path = Some("/sheet[1]/table[1]".into());
    let style = Props::new().with(Key::wire("style"), "TableStyleMedium3");
    let expected = file.set("/sheet[1]/table[1]", style.clone()).unwrap();
    item.props = Some(style.with(Key::wire("naMe"), "Orders"));
    let change = file
        .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
        .unwrap();
    assert_eq!(change.value().warnings.len(), 1);
    assert_eq!(change.value().warnings[0].property_wire(), Some("naMe"));
    assert_eq!(
        change.file().to_bytes().unwrap(),
        expected.to_bytes().unwrap()
    );
}
