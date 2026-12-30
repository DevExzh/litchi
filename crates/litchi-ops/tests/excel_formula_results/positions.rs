use super::{book, cached, set};
use litchi_ops::{BatchItem, Key, props};

#[test]
fn computed_reference_positions_follow_structural_edits() {
    let formulas = [
        "ROW(INDEX(A1:A5,2))",
        "ROW(INDEX($A$1:$A$5,MATCH(3,$A$1:$A$5,0)))",
        "COLUMN(INDEX(A1:C1,1,2))",
        "ADDRESS(ROW(INDEX(A1:A5,2)),1)",
        "IF(ROW(INDEX(A1:A9,3))&gt;3,1,0)",
        "ROW(IF(TRUE,A5,A6))",
        "ROW(CHOOSE(1,A5,A6))",
        "_xlfn.LET(_xlpm.r,A5,ROW(_xlpm.r))",
        "_xlfn.FORMULATEXT(INDEX(H1:H3,1))",
        "ROW(_xlfn.XLOOKUP(1,A1:A5,B1:B5))",
        "ROW(A1:A5 A3:C3)",
        "ROWS(INDEX(A1:A5,0))",
        "COLUMNS(INDEX(A1:C1,0))",
        "AtRow(A5)",
    ];
    let mut xml = String::from(
        r#"<row r="1"><c r="A1"><v>1</v></c><c r="H1"><f>A1+1</f><v>2</v></c></row><row r="2"><c r="B2"><v>2</v></c></row><row r="9">"#,
    );
    let columns = &b"IJKLMNOPQRSTUV"[..formulas.len()];
    for (&col, f) in columns.iter().zip(formulas) {
        xml.push_str(&format!(
            r#"<c r="{}9"><f>{f}</f><v>2</v></c>"#,
            char::from(col)
        ));
    }
    xml.push_str("</row>");
    let file = book(
        &xml,
        "",
        r#"<definedName name="AtRow">_xlfn.LAMBDA(_xlpm.r,ROW(_xlpm.r))</definedName>"#,
    );
    let far = set(&file, "/Notes/A1");
    for &col in columns {
        assert!(cached(&far, &format!("/Sheet1/{}9", char::from(col))).is_some());
    }
    for (axis, index) in [("row", 0), ("row", 2), ("col", 0), ("col", 1)] {
        let mut item = BatchItem::new("add");
        item.parent = Some("/Sheet1".into());
        item.kind = Some(axis.into());
        item.index = Some(index);
        let added = file.apply(item).unwrap_or_else(|e| panic!("{e}"));
        let removed = file
            .remove(if axis == "row" {
                "/Sheet1/row[2]"
            } else {
                "/Sheet1/col[B]"
            })
            .unwrap();
        for &col in columns {
            let (c, r) = if axis == "row" {
                (col, 10)
            } else {
                (col + 1, 9)
            };
            assert_eq!(
                cached(added.file(), &format!("/Sheet1/{}{r}", char::from(c))),
                None,
                "{axis} {index} {}",
                char::from(col)
            );
            let (c, r) = if axis == "row" {
                (col, 8)
            } else {
                (col - 1, 9)
            };
            assert_eq!(
                cached(&removed, &format!("/Sheet1/{}{r}", char::from(c))),
                None
            );
        }
    }
}

#[test]
fn sort_drops_positions_of_let_parameters() {
    let f = book(
        r#"<row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>_xlfn.LET(_xlpm.x,A1,ROW(_xlpm.x))</f><v>1</v></c></row><row r="2"><c r="A2"><v>1</v></c></row>"#,
        "",
        "",
    );
    let out = f
        .set("/Sheet1/A1:B2", props! {Key::wire("sort")=>"A asc"})
        .unwrap();
    assert_eq!(cached(&out, "/Sheet1/B2"), None);
}

#[test]
fn empty_spill_followers_do_not_invalidate_unrelated_shared_readers() {
    let bytes = include_bytes!(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/libreoffice-core/sc/qa/unit/data/functions/dynamic_array/xlsx/DynamicArrayFixture.xlsx"
    ));
    let before = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    let out = set(&before, "/sheet[1]/AZX900");
    for at in ["A3", "C39", "C40", "C41"] {
        assert!(
            cached(&out, &format!("/Spill Operator/{at}")).is_some(),
            "{at}"
        );
    }
}
