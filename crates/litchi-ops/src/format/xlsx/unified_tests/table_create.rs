//! Worksheet table creation on both workbook owners.
use super::{STRINGS, both, kitchen, small_sheet, styles, workbook};
use crate::batch::{Options, Unsupported};
use crate::{BatchItem, Code, File, Key, Props, props};
use litchi_xlsx::{Cell, Package, Value};

fn add(props: impl crate::IntoProps<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some("/Data".into());
    item.kind = Some("listobject".into());
    item.props = Some(Props::from_props(props).unwrap());
    item
}

#[test]
fn headings_use_cached_text_and_expand_only_through_contiguous_rows() {
    let data = small_sheet(
        "Data",
        r#"<row r="1"><c r="B1" t="s"><v>0</v></c><c r="C1" t="inlineStr"><is><r><t>Re</t></r><r><t>gion</t></r></is></c><c r="D1"><v>42</v></c><c r="E1"><f>1+1</f><v>2</v></c></row><row r="2"><c r="A2"><v>1</v></c></row><row r="4"><c r="B4"><v>2</v></c></row>"#,
    );
    let bytes = workbook(&[data], "", STRINGS, &styles());
    for file in both(&bytes).map(File::Xlsx) {
        let item = add(
            props! {Key::wire("range")=>"A1:E1",Key::wire("autoExpand")=>true,Key::wire("showBandedColumns")=>true},
        );
        let commit = file.apply(&item).unwrap();
        let after = commit.file().to_bytes().unwrap();
        let package = Package::from_bytes(&after).unwrap();
        let (sheet, part) = package.workbook_ref().table("Table1").unwrap().unwrap();
        let table = part.table();
        assert_eq!(table.ref_range, "A1:E2");
        assert_eq!(
            table.column_names(),
            ["Column1", "Region", "Region2", "42", "2"]
        );
        for (col, name) in table.column_names().into_iter().enumerate() {
            let at = litchi_sheet::Cell::at(0, col as u32).unwrap();
            assert_eq!(
                sheet.cell(at).unwrap().stored(),
                Some(&Cell::Value(Value::text(name)))
            );
        }
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        let removed = commit.file().remove("/Data/table[1]").unwrap();
        assert!(removed.get("/Data/table[1]").is_err());
        assert_eq!(
            removed
                .get("/Data/C1")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .unwrap(),
            "Region2"
        );
    }
}

#[test]
fn refuses_conflicts_by_the_requested_key_and_preserves_other_tables() {
    for file in both(&kitchen()).map(File::Xlsx) {
        for area in ["A2:D5", "D2:G3"] {
            let request = add(props! {Key::wire("raNge")=>area,Key::wire("name")=>"Extra"});
            let error = file.apply(&request).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty);
            assert_eq!(error.property_wire(), Some("raNge"));
        }
        for bad in ["sAles", "A1", "R1C1", "TOTAL"] {
            let request = add(
                props! {Key::wire("ref")=>"H1:I4",Key::wire("displayNAME")=>bad,
                Key::wire("columns")=>"Cost,Cost", Key::wire("showTotals")=>true, Key::wire("totalsRowFunction")=>"none,sum"},
            );
            let options = Options::new().unsupported(Unsupported::Warn);
            let commit = file.apply_with(&request, &options).unwrap();
            assert_eq!(
                commit.value().warnings[0].property_wire(),
                Some("displayNAME")
            );
            let package = Package::from_bytes(&commit.file().to_bytes().unwrap()).unwrap();
            let (_, part) = package.workbook_ref().table("Table2").unwrap().unwrap();
            assert_eq!(part.table().column_names(), ["Cost", "Cost2"]);
            assert_eq!(part.table().auto_filter_range.as_deref(), Some("H1:I3"));
            assert!(package.workbook_ref().table("Sales").unwrap().is_some());
        }
    }
}
