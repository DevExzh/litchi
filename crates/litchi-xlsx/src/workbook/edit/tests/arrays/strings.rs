//! A structural edit must account for shared-string results it discards.

use super::*;
use crate::{Address, ColumnIndex, EditOptions, Rect, pivot};
use litchi_opc::{BlobPart, PackURI, TargetMode, constants};

const SST: &str = "/xl/sharedStrings.xml";
const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

fn strings(book: &Package) -> &str {
    std::str::from_utf8(
        book.opc()
            .get_part(&PackURI::new(SST).unwrap())
            .unwrap()
            .blob(),
    )
    .unwrap()
}

#[test]
fn sort_reconciles_the_shared_string_follower_and_undo() {
    let bytes = include_bytes!(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/poi/test-data/spreadsheet/66365.xlsx"
    ));
    let source = Package::from_bytes(bytes).unwrap();
    let (commit, _) = source
        .sort_rows_with_diagnostics(
            0,
            Some(Rect::from_a1("A1:A2").unwrap()),
            &[(ColumnIndex::from_a1("A").unwrap(), true)],
            Some(false),
            EditOptions::default(),
        )
        .unwrap();
    let (after, patch) = commit.into_parts();
    let expected = strings(&source).replace("count=\"3\"", "count=\"2\"");
    assert_eq!(strings(&after), expected);
    assert!(matches!(
        after
            .sheet(0usize)
            .unwrap()
            .unwrap()
            .cell("B2")
            .unwrap()
            .stored(),
        Some(Cell::Empty)
    ));
    let restored = after.apply_opc(&patch.inverse()).unwrap().into_package();
    assert!(restored.same_content(&source).unwrap());
}

fn shared_results(range: &str) -> Package {
    let source = two_sheet_workbook(WorksheetKind::Worksheet);
    let mut opc = source.inner.package.clone();
    let table = format!(
        r#"<sst xmlns="{MAIN}" count="3" uniqueCount="2"><si><t>Alice</t></si><si><t>Bob</t></si></sst>"#
    );
    opc.try_add_part(Box::new(BlobPart::new(
        PackURI::new(SST).unwrap(),
        constants::content_type::SML_SHARED_STRINGS.into(),
        table.into_bytes(),
    )))
    .unwrap();
    opc.get_part_mut(&source.inner.workbook_uri)
        .unwrap()
        .rels_mut()
        .try_add_relationship(
            constants::relationship_type::SHARED_STRINGS.into(),
            "sharedStrings.xml".into(),
            "rIdShared".into(),
            TargetMode::Internal,
        )
        .unwrap();
    let rows = [
        r#"<row r="1"><c r="A1" t="inlineStr"><is><t>Product</t></is></c><c r="B1" t="inlineStr"><is><t>Revenue</t></is></c></row>
           <row r="2"><c r="A2" t="s"><v>0</v></c><c r="B2"><v>3</v></c></row>
           <row r="3"><c r="A3" t="s"><v>1</v></c><c r="B3"><v>6</v></c></row>"#,
        r#"<row r="1"><c r="B1" t="str"><f t="array" ref="B1:B2">Sheet1!INPUT</f><v>Alice</v></c></row>
           <row r="2"><c r="B2" t="s"><v>1</v></c></row>"#,
    ];
    for (sheet, body) in source.inner.sheets.iter().zip(rows) {
        opc.get_part_mut(&sheet.part_uri).unwrap().set_blob(
            format!(r#"<worksheet xmlns="{MAIN}"><sheetData>{body}</sheetData></worksheet>"#)
                .replace("INPUT", range)
                .into_bytes(),
        );
    }
    Package::from_opc(opc).unwrap()
}

#[test]
fn shift_and_array_invalidation_share_the_final_string_count() {
    let book = shared_results("A2:A3");
    let cut = crate::workbook::settings::grid::Change::Cells {
        area: Rect::from_a1("A2").unwrap(),
        up: true,
    };
    let after = book
        .edit_grid(0, cut, EditOptions::default())
        .unwrap()
        .into_package();
    assert_eq!(
        strings(&after),
        strings(&book).replace("count=\"3\"", "count=\"1\"")
    );
}

#[test]
fn pivot_invalidates_shared_strings_on_another_sheet() {
    let source = shared_results("D2:D3");
    let mut request = pivot::Create::default();
    request.source = "Sheet1!A1:B3".into();
    request.position = Some(Address::from_a1("D1").unwrap());
    request.rows.push("Product".into());
    request
        .values
        .push(("Revenue".into(), pivot::fields::Subtotal::Sum));
    let (commit, _) = source
        .add_pivot(0, &request, EditOptions::default())
        .unwrap();
    let after = commit.into_package();
    // Restore the original array results in the workbook containing the
    // report to exercise both rebuild and removal from the same source.
    let mut cached = after.opc().clone();
    for uri in [
        PackURI::new(SST).unwrap(),
        source.inner.sheets[1].part_uri.clone(),
    ] {
        cached
            .get_part_mut(&uri)
            .unwrap()
            .set_blob(source.opc().get_part(&uri).unwrap().blob().to_vec());
    }
    let cached = Package::from_opc(cached).unwrap();
    request.position = Some(Address::from_a1("G1").unwrap());
    let moved = cached
        .change_pivot(0, 0, &request, EditOptions::default())
        .unwrap()
        .into_package();
    let removed = cached
        .remove_pivot(0, 0, EditOptions::default())
        .unwrap()
        .into_package();
    for book in [after, moved, removed] {
        assert_eq!(
            strings(&book),
            strings(&source).replace("count=\"3\"", "count=\"2\"")
        );
        let sheet = book.sheet(1usize).unwrap().unwrap();
        assert!(matches!(
            sheet.cell("B2").unwrap().stored(),
            Some(Cell::Empty)
        ));
    }
}

#[test]
fn a_shared_result_on_the_array_formula_itself_is_counted() {
    let source = shared_results("A2:A3");
    let sheet = source.inner.sheets[1].part_uri.clone();
    let mut opc = source.opc().clone();
    let part = opc.get_part_mut(&sheet).unwrap();
    let xml = std::str::from_utf8(part.blob()).unwrap();
    let changed = xml
        .replace(r#"r="B1" t="str""#, r#"r="B1" t="s""#)
        .replace("<v>Alice</v>", "<v>0</v>")
        .replace(r#"ref="B1:B2""#, r#"ref="B1""#)
        .replace(r#"<row r="2"><c r="B2" t="s"><v>1</v></c></row>"#, "");
    assert_ne!(changed, xml);
    part.set_blob(changed.into_bytes());
    let source = Package::from_opc(opc).unwrap();
    let (commit, _) = source
        .sort_rows_with_diagnostics(
            0,
            Some(Rect::from_a1("A2:B3").unwrap()),
            &[(ColumnIndex::from_a1("A").unwrap(), true)],
            Some(false),
            EditOptions::default(),
        )
        .unwrap();
    let after = commit.into_package();
    assert_eq!(
        strings(&after),
        strings(&source).replace("count=\"3\"", "count=\"2\"")
    );
}
