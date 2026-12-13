//! End-to-end differential proof for the benign `<sheetData>` lane and the
//! reduced post-write readback it admits.
//!
//! Every edit is committed and saved twice from the same source snapshot,
//! once with every lane disabled (which also disables the reduced readback),
//! and the published bytes or the refusal must be identical.

mod replay;

use litchi_opc::PackURI;

use super::super::super::Workbook;
use super::support::styled_workbook;
use crate::raw::worksheet::edit::writer_fault;
use crate::raw::worksheet::lane::corpus::Lcg;
use crate::raw::worksheet::lane::route::{self, Pass};
use crate::{Address, Formula};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

fn workbook_with_sheet(xml: &str) -> crate::Package {
    let baseline = styled_workbook();
    let mut package = baseline.inner.package.clone();
    package
        .get_part_mut(&PackURI::new("/xl/worksheets/sheet1.xml").expect("sheet URI"))
        .expect("worksheet part")
        .set_blob(xml.as_bytes().to_vec());
    crate::Package::from_opc(package).expect("generated workbook")
}

fn column_name(column: u32) -> String {
    crate::raw::worksheet::lane::corpus::column_name(column)
}

/// A dense generated worksheet above the validated-store handoff bound.
fn dense_sheet(random: &mut Lcg, rows: u32, columns: u32, suffix: &str) -> String {
    dense_sheet_with(random, rows, columns, "", suffix, false)
}

/// A dense worksheet with `prefix` and `suffix` markup around its
/// `<sheetData>`; `mixed` adds formula and inline-string cells, which the
/// lane never admits, in columns congruent to 3 and 5 modulo 7.
fn dense_sheet_with(
    random: &mut Lcg,
    rows: u32,
    columns: u32,
    prefix: &str,
    suffix: &str,
    mixed: bool,
) -> String {
    let mut body = String::new();
    for row in 1..=rows {
        body.push_str(&format!("<row r=\"{row}\">"));
        for column in 0..columns {
            let address = format!("{}{row}", column_name(column));
            if mixed && column % 7 == 3 {
                body.push_str(&format!(
                    "<c r=\"{address}\"><f>{row}+1</f><v>{}</v></c>",
                    row + 1
                ));
                continue;
            }
            if mixed && column % 7 == 5 {
                body.push_str(&format!(
                    "<c r=\"{address}\" t=\"inlineStr\"><is><t>inline {row}</t></is></c>"
                ));
                continue;
            }
            match random.next() % 10 {
                0 => body.push_str(&format!("<c r=\"{address}\" s=\"1\"><v>{row}.5</v></c>")),
                1 => body.push_str(&format!(
                    "<c r=\"{address}\" t=\"str\"><v>t{row}x{column}</v></c>"
                )),
                2 => body.push_str(&format!("<c r=\"{address}\" t=\"b\"><v>1</v></c>")),
                3 => body.push_str(&format!("<c r=\"{address}\" s=\"1\"/>")),
                _ => body.push_str(&format!(
                    "<c r=\"{address}\"><v>{}</v></c>",
                    row * 1000 + column
                )),
            }
        }
        body.push_str("</row>");
    }
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
         <worksheet xmlns=\"{MAIN}\"><dimension ref=\"A1:{}{rows}\"/>{prefix}<sheetData>{body}</sheetData>{suffix}</worksheet>",
        column_name(columns - 1)
    )
}

#[derive(Debug, Clone)]
enum Operation {
    Number(Address, i32),
    Text(Address, String),
    Bool(Address, bool),
    Formula(Address),
    Clear(Address),
    Remove(Address),
    Style(Address),
    ResetStyle(Address),
}

fn random_operations(random: &mut Lcg, rows: u32, columns: u32, count: usize) -> Vec<Operation> {
    let mut operations = Vec::new();
    for _ in 0..count {
        // Mostly existing cells, sometimes a new cell to the right or below.
        let row = u32::try_from(random.next()).expect("u32") % (rows + 2);
        let column = u32::try_from(random.next()).expect("u32") % (columns + 2);
        let address = Address::at(row, column).expect("address");
        operations.push(match random.next() % 12 {
            0 => Operation::Text(address, format!("edited {row}/{column}")),
            1 => Operation::Bool(address, random.next() % 2 == 0),
            2 => Operation::Clear(address),
            3 => Operation::Remove(address),
            4 => Operation::Style(address),
            5 => Operation::ResetStyle(address),
            6 => Operation::Formula(address),
            _ => Operation::Number(
                address,
                i32::try_from(random.next() % 100_000).expect("i32"),
            ),
        });
    }
    operations
}

fn commit_and_save(source: &crate::Package, operations: &[Operation]) -> Result<Vec<u8>, String> {
    let describe = |error: crate::Error| format!("{error:?} / {error}");
    let style = source.styles().map_err(describe)?.get(1).ok_or("style 1")?;
    let mut edit = source.edit().map_err(describe)?;
    {
        let mut sheet = edit.sheet("Sheet1").map_err(describe)?.ok_or("sheet")?;
        for operation in operations {
            match operation {
                Operation::Number(address, value) => sheet.set(*address, *value),
                Operation::Text(address, value) => sheet.set(*address, value.as_str()),
                Operation::Bool(address, value) => sheet.set(*address, *value),
                Operation::Formula(address) => {
                    sheet.set(*address, Formula::new("1+1").expect("formula"))
                },
                Operation::Clear(address) => sheet.clear(*address),
                Operation::Remove(address) => sheet.remove(*address),
                Operation::Style(address) => sheet.style(*address, &style),
                Operation::ResetStyle(address) => sheet.reset_style(*address),
            }
            .map_err(describe)?;
        }
    }
    let commit = edit.commit().map_err(describe)?;
    let bytes = commit.package().to_bytes().map_err(describe)?;
    // The published snapshot must read back the same cells on both routes.
    let sheet = commit
        .package()
        .sheet("Sheet1")
        .map_err(describe)?
        .ok_or("published sheet")?;
    let cells = sheet
        .cells("A1:XFD1048576")
        .map_err(describe)?
        .map(|(address, cell)| format!("{address:?}={cell:?}"))
        .collect::<Vec<_>>()
        .join(";");
    let mut outcome = bytes;
    outcome.extend_from_slice(cells.as_bytes());
    Ok(outcome)
}

/// Commit and save on both routes; return whether the reduced readback ran.
fn assert_parity(source_xml: &str, operations: &[Operation]) -> bool {
    let source = workbook_with_sheet(source_xml);
    route::reset();
    let fast = commit_and_save(&source, operations);
    let reduced = route::admitted(Pass::Readback) > 0;
    let slow_source = workbook_with_sheet(source_xml);
    let slow = route::without_lane(|| commit_and_save(&slow_source, operations));
    assert_eq!(route::admitted(Pass::Readback), usize::from(reduced));
    match (&fast, &slow) {
        (Ok(fast), Ok(slow)) => assert!(fast == slow, "published bytes differ for {operations:?}"),
        (Err(fast), Err(slow)) => assert_eq!(fast, slow, "{operations:?}"),
        _ => panic!("routes disagree for {operations:?}: {fast:?} vs {slow:?}"),
    }
    reduced
}

#[test]
fn random_edits_on_dense_sheets_publish_identical_bytes() {
    let mut random = Lcg(0x0744_0001);
    let mut reduced = 0usize;
    let mut refused = 0usize;
    for round in 0..40 {
        let rows = 70;
        let columns = 64;
        let suffix = if round % 4 == 0 {
            "<mergeCells count=\"1\"><mergeCell ref=\"B2:C3\"/></mergeCells>"
        } else {
            ""
        };
        let xml = dense_sheet(&mut random, rows, columns, suffix);
        let count = 1 + usize::try_from(random.next() % 6).expect("usize");
        let mut operations = random_operations(&mut random, rows, columns, count);
        if !suffix.is_empty() && round % 8 == 0 {
            // A covered merge follower must keep its typed refusal.
            operations.push(Operation::Number(Address::at(2, 2).expect("C3"), 1));
        }
        reduced += usize::from(assert_parity(&xml, &operations));
        let source = workbook_with_sheet(&xml);
        refused += usize::from(commit_and_save(&source, &operations).is_err());
    }
    assert!(reduced >= 5, "reduced readback ran {reduced} times");
    assert!(refused >= 1, "refusals were not exercised");
}

#[test]
fn value_updates_above_the_handoff_bound_take_the_reduced_readback() {
    let mut random = Lcg(7);
    let xml = dense_sheet(&mut random, 80, 60, "");
    let operations = [
        Operation::Number(Address::at(0, 0).expect("A1"), 42),
        Operation::Clear(Address::at(40, 30).expect("AE41")),
        Operation::Style(Address::at(41, 30).expect("AE42")),
        Operation::Bool(Address::at(79, 59).expect("last"), true),
    ];
    assert!(assert_parity(&xml, &operations));
    // The eager writer stores edited text as an inline string, which the
    // lane does not admit, so the complete readback verifies it.
    let text = [Operation::Text(
        Address::at(40, 30).expect("AE41"),
        "middle".to_owned(),
    )];
    assert!(!assert_parity(&xml, &text));
}

#[test]
fn small_sheets_keep_the_complete_readback_and_its_handoff() {
    let mut random = Lcg(11);
    let xml = dense_sheet(&mut random, 10, 10, "");
    let operations = [Operation::Number(Address::at(2, 2).expect("C3"), 5)];
    assert!(!assert_parity(&xml, &operations));
}

#[test]
fn markup_compatibility_and_noncompact_sources_keep_the_complete_readback() {
    let mut random = Lcg(13);
    let xml = dense_sheet(&mut random, 80, 60, "");
    let operations = [Operation::Number(Address::at(0, 0).expect("A1"), 42)];
    let with_mce = xml.replacen(
        &format!("<worksheet xmlns=\"{MAIN}\">"),
        &format!(
            "<worksheet xmlns=\"{MAIN}\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">"
        ),
        1,
    );
    assert!(!assert_parity(&with_mce, &operations));
    let noncompact = xml.replacen("?>", "?>\r\n", 1);
    assert!(!assert_parity(&noncompact, &operations));
    let formatted = xml.replace("<row ", "\n<row ");
    assert!(!assert_parity(&formatted, &operations));
}

#[test]
fn refused_edits_keep_their_refusal_on_the_reduced_route() {
    let mut random = Lcg(17);
    let xml = dense_sheet(
        &mut random,
        80,
        60,
        "<mergeCells count=\"1\"><mergeCell ref=\"B2:C3\"/></mergeCells>",
    );
    // Covered merge follower.
    let operations = [Operation::Number(Address::at(1, 2).expect("C2"), 1)];
    assert_parity(&xml, &operations);
    let source = workbook_with_sheet(&xml);
    assert!(commit_and_save(&source, &operations).is_err());
}

#[test]
fn a_foreign_sheet_data_before_the_body_keeps_the_complete_readback() {
    let operations = [Operation::Number(Address::at(40, 0).expect("A41"), 42)];
    for foreign in [
        "<x:sheetData xmlns:x=\"urn:foreign\"><row r=\"1\"/></x:sheetData>",
        "<sheetData xmlns=\"urn:foreign\"><row r=\"1\"/></sheetData>",
    ] {
        // The worksheet's own body holds formulas and inline strings, so only
        // the foreign element's body is lane-benign.
        let mut random = Lcg(31);
        let mixed = dense_sheet_with(&mut random, 80, 60, foreign, "", true);
        assert!(!assert_parity(&mixed, &operations), "{foreign}");
        // A benign worksheet body behind the same foreign element still
        // verifies through the reduced readback.
        let mut random = Lcg(37);
        let benign = dense_sheet_with(&mut random, 80, 60, foreign, "", false);
        assert!(assert_parity(&benign, &operations), "{foreign}");
    }
}

#[test]
fn worksheets_above_the_web_reader_limit_never_take_the_reduced_readback() {
    let mut random = Lcg(41);
    // A comment survives compaction unchanged and pushes the part past the
    // limit, so the edit is refused at the web-extension step on both routes.
    let padding = format!("<!--{}-->", "x".repeat(crate::raw::web::MAX_XML_BYTES));
    let xml = dense_sheet(&mut random, 80, 60, &padding);
    let operations = [Operation::Number(Address::at(40, 30).expect("AE41"), 42)];
    assert!(!assert_parity(&xml, &operations));
    let source = workbook_with_sheet(&xml);
    let error = commit_and_save(&source, &operations).expect_err("above the web limit");
    assert!(error.contains("web-extension parser limit"), "{error}");
}

#[test]
fn a_changed_cell_reemitted_into_an_omitted_run_keeps_the_complete_readback() {
    let mut random = Lcg(43);
    let xml = dense_sheet(&mut random, 80, 60, "");
    let operations = [Operation::Number(Address::at(40, 30).expect("AE41"), 42)];
    // Without the fault this edit verifies through the reduced readback.
    assert!(assert_parity(&xml, &operations));
    // The faulty writer keeps the old AE41 inside the preceding omitted run
    // and writes the new one after it. Only the complete parse sees both.
    let (fast, reduced) = writer_fault::with_reemitted_changed_cells(|| {
        route::reset();
        let result = commit_and_save(&workbook_with_sheet(&xml), &operations);
        (result, route::admitted(Pass::Readback))
    });
    let slow = writer_fault::with_reemitted_changed_cells(|| {
        route::without_lane(|| commit_and_save(&workbook_with_sheet(&xml), &operations))
    });
    assert_eq!(
        reduced, 0,
        "the collision check must refuse the reduced store"
    );
    assert_eq!(fast, slow);
    let error = fast.expect_err("the published row holds two AE41 records");
    assert!(error.contains("duplicate worksheet cell"), "{error}");
}

/// Commit `operations` and return the published worksheet part and the
/// cells the published snapshot reads back.
fn committed_worksheet(
    source: &crate::Package,
    operations: &[Operation],
) -> Result<(Vec<u8>, String), String> {
    let describe = |error: crate::Error| format!("{error:?} / {error}");
    let style = source.styles().map_err(describe)?.get(1).ok_or("style 1")?;
    let mut edit = source.edit().map_err(describe)?;
    {
        let mut sheet = edit.sheet("Sheet1").map_err(describe)?.ok_or("sheet")?;
        for operation in operations {
            match operation {
                Operation::Number(address, value) => sheet.set(*address, *value),
                Operation::Text(address, value) => sheet.set(*address, value.as_str()),
                Operation::Bool(address, value) => sheet.set(*address, *value),
                Operation::Formula(address) => {
                    sheet.set(*address, Formula::new("1+1").expect("formula"))
                },
                Operation::Clear(address) => sheet.clear(*address),
                Operation::Remove(address) => sheet.remove(*address),
                Operation::Style(address) => sheet.style(*address, &style),
                Operation::ResetStyle(address) => sheet.reset_style(*address),
            }
            .map_err(describe)?;
        }
    }
    let commit = edit.commit().map_err(describe)?;
    let part = commit
        .package()
        .inner
        .package
        .get_part(&PackURI::new("/xl/worksheets/sheet1.xml").expect("sheet URI"))
        .map_err(|error| error.to_string())?
        .blob()
        .to_vec();
    let cells = commit
        .package()
        .sheet("Sheet1")
        .map_err(describe)?
        .ok_or("published sheet")?
        .cells("A1:XFD1048576")
        .map_err(describe)?
        .map(|(address, cell)| format!("{address:?}={cell:?}"))
        .collect::<Vec<_>>()
        .join(";");
    Ok((part, cells))
}

#[test]
fn byte_order_marked_worksheets_edit_exactly_like_unmarked_ones() {
    // The edit scanner and the three lanes address document offsets, so a
    // marked worksheet takes the same routes and publishes the unmarked
    // worksheet's bytes behind the carried mark.
    let mut random = Lcg(47);
    let plain = dense_sheet(&mut random, 80, 60, "");
    let marked = format!("\u{feff}{plain}");
    for operations in [
        vec![Operation::Number(Address::at(0, 0).expect("A1"), 42)],
        vec![Operation::Text(
            Address::at(3, 3).expect("D4"),
            "bom".to_owned(),
        )],
        vec![
            Operation::Clear(Address::at(10, 10).expect("K11")),
            Operation::Bool(Address::at(79, 59).expect("BH80"), true),
            Operation::Formula(Address::at(81, 61).expect("BJ82")),
        ],
    ] {
        let reduced = assert_parity(&plain, &operations);
        assert_eq!(
            assert_parity(&marked, &operations),
            reduced,
            "{operations:?}"
        );
        let (plain_part, plain_cells) =
            committed_worksheet(&workbook_with_sheet(&plain), &operations).expect("plain edit");
        let (marked_part, marked_cells) =
            committed_worksheet(&workbook_with_sheet(&marked), &operations).expect("marked edit");
        assert!(!plain_part.starts_with(b"\xEF\xBB\xBF"));
        assert_eq!(marked_part.get(..3), Some(&b"\xEF\xBB\xBF"[..]));
        assert_eq!(&marked_part[3..], plain_part.as_slice(), "{operations:?}");
        assert_eq!(marked_cells, plain_cells, "{operations:?}");
    }
}

#[test]
fn indexed_scalar_replacements_match_whole_sheet_writes_across_branches() {
    use std::fmt::Write as _;
    let mut xml = format!(r#"<worksheet xmlns="{MAIN}"><sheetData>"#);
    for n in 1..=4_200 {
        write!(xml, r#"<row r="{n}"><c r="A{n}"><v>{n}</v></c></row>"#).unwrap();
    }
    xml.push_str("</sheetData></worksheet>");
    assert_indexed_replacements(&xml);
}

#[test]
fn producer_metadata_survives_indexed_replacement_and_replay() {
    use std::fmt::Write as _;
    let mut xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns="{MAIN}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" mc:Ignorable="x14ac"><dimension ref="A1:A4200"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15" x14ac:dyDescent="0.25"/><cols><col min="1" max="3" width="11" customWidth="1"/></cols><sheetData>"#
    );
    for n in 1..=4200 {
        write!(xml, r#"<row r="{n}" spans="1:1" ht="14" customHeight="1" x14ac:dyDescent="0.25"><c r="A{n}"><v>{n}</v></c></row>"#).unwrap();
    }
    xml.push_str(r#"</sheetData><pageMargins left="1" right="1" top="1" bottom="1" header="0" footer="0"/></worksheet>"#);
    assert_indexed_replacements(&xml);
    for rejected in [
        xml.replace("spreadsheetml/2009/9/ac", "unrecognized"),
        xml.replace(r#"customHeight="1""#, r#"s="2""#),
        xml.replace("<sheetViews>", r#"<sheetViews xmlns="urn:unrelated">"#),
        xml.replace("</sheetData>", "</sheetData><sheetProtection/>"),
        xml.replace(r#"defaultRowHeight="15""#, r#"defaultRowHeight="invalid""#),
    ] {
        assert!(crate::raw::worksheet::scalar::RowIndex::build(rejected.as_bytes()).is_none());
    }
}

#[test]
fn edits_on_distinct_rows_of_one_source_keep_the_grid_cold() {
    use std::fmt::Write as _;
    let mut xml = format!(r#"<worksheet xmlns="{MAIN}"><sheetData>"#);
    for n in 1..=4200 {
        write!(xml, r#"<row r="{n}"><c r="A{n}"><v>{n}</v></c></row>"#).unwrap();
    }
    xml.push_str("</sheetData></worksheet>");
    let book = workbook_with_sheet(&xml);
    let sheet = book.sheet(0usize).unwrap().unwrap();
    assert!(sheet.has_independent_scalar_rows().unwrap());
    for at in ["A1", "A2", "A4200", "A3"] {
        assert!(sheet.owned_cell(at).unwrap().stored().is_some());
        let mut edit = book.edit().unwrap();
        edit.sheet(0usize).unwrap().unwrap().set(at, "new").unwrap();
        assert!(
            edit.commit()
                .unwrap()
                .package()
                .sheet(0usize)
                .unwrap()
                .unwrap()
                .owned_cell(at)
                .unwrap()
                .stored()
                .is_some()
        );
        assert!(book.inner.sheets[0].cells.get().is_none());
    }
}

fn with_shared_table(xml: &str) -> crate::Package {
    use litchi_opc::{BlobPart, TargetMode, constants};
    let source = workbook_with_sheet(xml);
    let uri = PackURI::new("/xl/sharedStrings.xml").unwrap();
    let mut opc = source.inner.package.clone();
    let table = format!(
        r#"<s:sst xmlns:s="{MAIN}" count='1' uniqueCount="2"><s:si><s:t>Sales</s:t></s:si><s:si><s:r><s:t>Rich</s:t></s:r></s:si><s:extLst/></s:sst>"#
    );
    opc.try_add_part(Box::new(BlobPart::new(
        uri,
        constants::content_type::SML_SHARED_STRINGS.to_owned(),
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
    crate::Package::from_opc(opc).unwrap()
}

#[test]
fn added_and_removed_sheets_update_shared_reference_counts() {
    let source = with_shared_table(&format!(
        r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData></worksheet>"#
    ));
    let uri = PackURI::new("/xl/sharedStrings.xml").unwrap();
    let check = |book: &crate::Package, count: usize| {
        let xml = std::str::from_utf8(book.inner.package.get_part(&uri).unwrap().blob()).unwrap();
        assert!(xml.contains(&format!("count='{count}'")));
        assert!(xml.contains(r#"uniqueCount="3""#));
    };
    let mut edit = source.edit().unwrap();
    let mut other = edit.add("Other").unwrap();
    other.set("A1", "New").unwrap().set("B1", "Sales").unwrap();
    let added = edit.commit().unwrap().into_package();
    check(&added, 3);
    let mut edit = added.edit().unwrap();
    edit.remove("Other").unwrap().unwrap();
    let removed = edit.commit().unwrap();
    check(removed.package(), 1);
    assert_eq!(
        added
            .apply(removed.patch())
            .unwrap()
            .package()
            .to_bytes()
            .unwrap(),
        removed.package().to_bytes().unwrap()
    );
    assert_eq!(
        removed
            .package()
            .apply(&removed.patch().inverse())
            .unwrap()
            .package()
            .to_bytes()
            .unwrap(),
        added.to_bytes().unwrap()
    );
}

#[test]
fn mixed_shared_rows_match_forced_writer_and_keep_patch_endpoints() {
    use std::fmt::Write as _;
    let mut xml = format!(r#"<worksheet xmlns="{MAIN}"><sheetData>"#);
    for row in 1..=4200 {
        let shared = usize::from(row == 4200);
        write!(
            xml,
            r#"<row r="{row}"><c r="A{row}" t="s"><v>{shared}</v></c><c r="B{row}"><v>{row}</v></c></row>"#
        )
        .unwrap();
    }
    xml.push_str("</sheetData></worksheet>");
    let uri = PackURI::new("/xl/sharedStrings.xml").unwrap();
    let initial = with_shared_table(&xml);
    let bytes = initial.to_bytes().unwrap();
    let mut fast = initial.clone();
    let mut slow = crate::Package::from_bytes(&bytes).unwrap();
    let mut last = bytes.clone();
    for (at, value, refs, unique) in [
        ("A1", crate::Value::from(9), 4199, 2),
        ("A2", crate::Value::text("New & 雪"), 4199, 3),
        ("B3", crate::Value::text("New & 雪"), 4200, 3),
        ("A4", crate::Value::text("Rich"), 4200, 4),
        ("A2", crate::Value::text("Sales"), 4200, 4),
        ("A4200", crate::Value::text("Rich"), 4200, 4),
    ] {
        slow.inner.sheets[0].scalar_rows.set(None).ok();
        assert!(
            fast.sheet(0usize)
                .unwrap()
                .unwrap()
                .has_independent_scalar_rows()
                .unwrap()
        );
        let apply = |source: &crate::Package| {
            let mut edit = source.edit().unwrap();
            edit.sheet(0usize)
                .unwrap()
                .unwrap()
                .set(at, value.clone())
                .unwrap();
            edit.commit().unwrap()
        };
        let fc = apply(&fast);
        let sc = apply(&slow);
        let (_, before, after) = fc
            .patch()
            .changes()
            .iter()
            .find_map(|change| change.cell())
            .unwrap();
        for (state, endpoint) in [(before, &fast), (after, fc.package())] {
            if let crate::State::Cell {
                shared_string: Some(key),
                ..
            } = state
            {
                assert_eq!(
                    *key,
                    crate::cell::SharedStringKey::new(
                        key.raw(),
                        endpoint.inner.shared_string_lineage.clone()
                    )
                );
            }
        }
        let published = fc.package().to_bytes().unwrap();
        assert_eq!(published, sc.package().to_bytes().unwrap());
        assert_eq!(
            fast.apply(fc.patch())
                .unwrap()
                .package()
                .to_bytes()
                .unwrap(),
            published
        );
        assert_eq!(
            fc.package()
                .apply(&fc.patch().inverse())
                .unwrap()
                .package()
                .to_bytes()
                .unwrap(),
            last
        );
        let sheet = fc.package().sheet(0usize).unwrap().unwrap();
        assert_eq!(
            sheet.owned_cell(at).unwrap().stored(),
            Some(&crate::Cell::Value(value.clone()))
        );
        let reopened = crate::Package::from_bytes(&published).unwrap();
        assert_eq!(
            reopened
                .sheet(0usize)
                .unwrap()
                .unwrap()
                .cell(at)
                .unwrap()
                .stored(),
            Some(&crate::Cell::Value(value))
        );
        let table =
            std::str::from_utf8(fc.package().inner.package.get_part(&uri).unwrap().blob()).unwrap();
        assert!(table.contains(&format!("count='{refs}'")));
        assert!(table.contains(&format!(r#"uniqueCount="{unique}""#)));
        assert!(table.contains("<s:si><s:r><s:t>Rich</s:t></s:r></s:si>"));
        assert!(fast.inner.sheets[0].cells.get().is_none());
        assert!(
            fc.package().inner.sheets[0]
                .scalar_rows
                .get()
                .is_some_and(Option::is_some)
        );
        assert_eq!(initial.to_bytes().unwrap(), bytes);
        last = published;
        fast = fc.into_package();
        slow = sc.into_package();
    }
    let mut invalid = initial.inner.package.clone();
    invalid
        .get_part_mut(&initial.inner.sheets[0].part_uri)
        .unwrap()
        .set_blob(xml.replacen("<v>0</v>", "<v>2</v>", 1).into_bytes());
    let invalid = crate::Package::from_opc(invalid).unwrap();
    assert!(
        !invalid
            .sheet(0usize)
            .unwrap()
            .unwrap()
            .has_independent_scalar_rows()
            .unwrap()
    );
}

fn assert_indexed_replacements(xml: &str) {
    let source = workbook_with_sheet(xml);
    let original = source.to_bytes().unwrap();
    let fallback = workbook_with_sheet(xml);
    // Cache a declined index to exercise the full worksheet codec.
    fallback.inner.sheets[0].scalar_rows.set(None).unwrap();
    let replace = |source: &crate::Package, at: &[(&str, &str)]| {
        let mut edit = source.edit().unwrap();
        let mut sheet = edit.sheet(0usize).unwrap().unwrap();
        for &(address, value) in at {
            sheet.set(address, value).unwrap();
        }
        let commit = edit.commit().unwrap();
        let replay = source.apply(commit.patch()).unwrap();
        assert_eq!(
            replay.package().to_bytes().unwrap(),
            commit.package().to_bytes().unwrap()
        );
        let undo = commit.package().apply(&commit.patch().inverse()).unwrap();
        assert_eq!(
            undo.package().to_bytes().unwrap(),
            source.to_bytes().unwrap()
        );
        commit.into_package()
    };
    let edits = [("A1", "first"), ("A1402", "middle"), ("A4200", "last")];
    let branch = replace(&source, &edits);
    let full = replace(&fallback, &edits);
    assert!(branch.inner.sheets[0].scalar_rows.get().unwrap().is_some());
    assert_eq!(branch.to_bytes().unwrap(), full.to_bytes().unwrap());
    let next = replace(&branch, &[("A4200", "a longer last value")]);
    let sibling = replace(&branch, &[("A1", "short")]);
    for (after, address, value) in [
        (&next, "A4200", "a longer last value"),
        (&sibling, "A1", "short"),
        (&branch, "A1", "first"),
    ] {
        let bytes = after.to_bytes().unwrap();
        let reopened = crate::Package::from_bytes(&bytes).unwrap();
        for book in [after, &reopened] {
            let sheet = book.sheet(0usize).unwrap().unwrap();
            assert!(
                matches!(sheet.cell(address).unwrap().stored(), Some(crate::Cell::Value(crate::Value::Text(text))) if text.as_str() == value)
            );
        }
    }
    assert_eq!(source.to_bytes().unwrap(), original);
}

#[test]
fn appending_text_keeps_other_sheets_dangling_references_empty() {
    let xml = format!(
        r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row></sheetData></worksheet>"#
    );
    let base = with_shared_table(&xml);
    let mut edit = base.edit().unwrap();
    edit.add("Other").unwrap();
    let book = edit.commit().unwrap().into_package();
    let mut opc = book.inner.package.clone();
    let other = book.inner.sheets.last().unwrap().part_uri.clone();
    opc.get_part_mut(&other).unwrap().set_blob(format!(r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="A1" t="s"><v> <![CDATA[+]]>&#51; </v></c></row></sheetData></worksheet>"#).into_bytes());
    let base = crate::Package::from_opc(opc).unwrap();
    let original = base.to_bytes().unwrap();
    let empty = |book: &crate::Package| {
        let cell = book
            .sheet("Other")
            .unwrap()
            .unwrap()
            .owned_cell("A1")
            .unwrap();
        assert_eq!(
            cell.stored(),
            Some(&crate::Cell::Value(crate::Value::text("")))
        );
    };
    empty(&base);
    let mut edit = base.edit().unwrap();
    let mut sheet = edit.sheet(0usize).unwrap().unwrap();
    sheet
        .set("A1", "First")
        .unwrap()
        .set("B1", "Second")
        .unwrap();
    let commit = edit.commit().unwrap();
    let bytes = commit.package().to_bytes().unwrap();
    empty(commit.package());
    empty(&crate::Package::from_bytes(&bytes).unwrap());
    assert_eq!(
        commit
            .package()
            .inner
            .package
            .get_part(&other)
            .unwrap()
            .blob(),
        base.inner.package.get_part(&other).unwrap().blob()
    );
    assert_eq!(
        base.apply(commit.patch())
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        bytes
    );
    assert_eq!(
        commit
            .package()
            .apply(&commit.patch().inverse())
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        original
    );
    for (at, text) in [("A1", "First"), ("B1", "Second")] {
        assert_eq!(
            commit
                .package()
                .sheet(0usize)
                .unwrap()
                .unwrap()
                .owned_cell(at)
                .unwrap()
                .stored(),
            Some(&crate::Cell::Value(crate::Value::text(text)))
        );
    }
    let mut remove = commit.package().edit().unwrap();
    remove.remove("Other").unwrap().unwrap();
    let safe = remove.commit().unwrap().into_package();
    let mut edit = safe.edit().unwrap();
    edit.sheet(0usize)
        .unwrap()
        .unwrap()
        .set("C1", "Now safe")
        .unwrap();
    let appended = edit.commit().unwrap();
    assert!(
        appended
            .patch()
            .changes()
            .iter()
            .filter_map(|c| c.cell())
            .any(|(_, _, state)| matches!(
                state,
                crate::State::Cell {
                    shared_string: Some(_),
                    ..
                }
            ))
    );
}

#[test]
fn blank_shared_cells_do_not_contribute_to_published_counts() {
    let xml = format!(
        r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="A1" t="s"/><c r="B1" t="s"></c><c r="C1" t="s"><v>0</v></c><c r="D1"><v>3</v></c></row></sheetData></worksheet>"#
    );
    let source = with_shared_table(&xml);
    let mut edit = source.edit().unwrap();
    edit.sheet(0usize)
        .unwrap()
        .unwrap()
        .set("D1", "New")
        .unwrap();
    let result = edit.commit().unwrap().into_package();
    let uri = PackURI::new("/xl/sharedStrings.xml").unwrap();
    let table = std::str::from_utf8(result.inner.package.get_part(&uri).unwrap().blob()).unwrap();
    assert!(table.contains("count='2'"), "{table}");
}

#[test]
fn reusing_an_item_repairs_stale_counts_only_on_an_effective_edit() {
    let xml = format!(
        r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="A1" t="s"><v>1</v></c><c r="B1" t="s"><v>0</v></c></row></sheetData></worksheet>"#
    );
    let source = with_shared_table(&xml);
    let uri = PackURI::new("/xl/sharedStrings.xml").unwrap();
    let mut opc = source.inner.package.clone();
    let orig = std::str::from_utf8(opc.get_part(&uri).unwrap().blob())
        .unwrap()
        .replace(r#"uniqueCount="2""#, r#"uniqueCount="701""#);
    opc.get_part_mut(&uri)
        .unwrap()
        .set_blob(orig.as_bytes().to_vec());
    let source = crate::Package::from_opc(opc).unwrap();
    let mut noop = source.edit().unwrap();
    noop.sheet(0usize)
        .unwrap()
        .unwrap()
        .set("B1", "Sales")
        .unwrap();
    assert_eq!(
        noop.commit().unwrap().into_package().to_bytes().unwrap(),
        source.to_bytes().unwrap()
    );
    let mut edit = source.edit().unwrap();
    edit.sheet(0usize)
        .unwrap()
        .unwrap()
        .set("A1", "Sales")
        .unwrap();
    let commit = edit.commit().unwrap();
    let bytes = commit
        .package()
        .inner
        .package
        .get_part(&uri)
        .unwrap()
        .blob();
    assert_eq!(
        std::str::from_utf8(bytes).unwrap(),
        orig.replace("count='1'", "count='2'")
            .replace(r#"uniqueCount="701""#, r#"uniqueCount="2""#)
    );
    assert_eq!(
        commit
            .package()
            .apply(&commit.patch().inverse())
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        source.to_bytes().unwrap()
    );
}

#[test]
fn indexed_styled_cells_preserve_their_exact_style_and_refuse_dangling_styles() {
    use std::fmt::Write as _;
    let mut xml = format!(r#"<worksheet xmlns="{MAIN}"><sheetData>"#);
    for row in 1..=4200 {
        write!(xml, r#"<row r="{row}"><c r="A{row}" s="0"><v>{row}</v></c><c r="B{row}" s="1"><v>23</v></c></row>"#).unwrap();
    }
    xml.push_str("</sheetData></worksheet>");
    let source = workbook_with_sheet(&xml);
    let before = source.to_bytes().unwrap();
    assert!(
        source
            .sheet(0usize)
            .unwrap()
            .unwrap()
            .has_independent_scalar_rows()
            .unwrap()
    );
    let ordinary = crate::Package::from_bytes(&before).unwrap();
    ordinary.inner.sheets[0].scalar_rows.set(None).unwrap();
    let update = |p: &crate::Package| {
        let mut edit = p.edit().unwrap();
        edit.sheet(0usize)
            .unwrap()
            .unwrap()
            .set("B2500", 91)
            .unwrap();
        edit.commit().unwrap()
    };
    let edited = update(&source);
    assert_eq!(
        edited.package().to_bytes().unwrap(),
        update(&ordinary).package().to_bytes().unwrap()
    );
    let part = edited
        .package()
        .inner
        .package
        .get_part(&source.inner.sheets[0].part_uri)
        .unwrap();
    assert!(
        std::str::from_utf8(part.blob())
            .unwrap()
            .contains(r#"<c s="1" r="B2500""#)
    );
    assert!(
        edited.package().inner.sheets[0]
            .scalar_rows
            .get()
            .is_some_and(Option::is_some)
    );
    assert_eq!(
        edited
            .package()
            .apply(&edited.patch().inverse())
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        before
    );
    let bad = workbook_with_sheet(&xml.replacen(r#"s="1""#, r#"s="999""#, 1));
    assert!(
        !bad.sheet(0usize)
            .unwrap()
            .unwrap()
            .has_independent_scalar_rows()
            .unwrap()
    );
}

#[test]
fn styled_excel_rows_outside_merges_match_the_ordinary_writer() {
    let bytes = std::fs::read(
        std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/poi/test-data/spreadsheet/no_drawing_patriarch.xlsx"),
    )
    .unwrap();
    let fast = crate::Package::from_bytes(&bytes).unwrap();
    let slow = crate::Package::from_bytes(&bytes).unwrap();
    slow.inner.sheets[0].scalar_rows.set(None).unwrap();
    assert!(
        fast.sheet(0usize)
            .unwrap()
            .unwrap()
            .has_independent_scalar_rows()
            .unwrap()
    );
    assert!(matches!(
        fast.sheet(0usize)
            .unwrap()
            .unwrap()
            .owned_cell("B1")
            .unwrap(),
        crate::SourceCellView::Covered(_)
    ));
    let blocked = |book: &crate::Package| -> crate::Result<()> {
        let mut edit = book.edit()?;
        edit.sheet(0usize)?.unwrap().set("B1", "covered")?;
        edit.commit().map(drop)
    };
    assert_eq!(
        blocked(&fast).unwrap_err().to_string(),
        blocked(&slow).unwrap_err().to_string()
    );
    let part = fast.inner.sheets[0].part_uri.clone();
    for value in [crate::Value::from(91), crate::Value::text("Replacement")] {
        let change = |p: &crate::Package| {
            let mut edit = p.edit().unwrap();
            edit.sheet(0usize)
                .unwrap()
                .unwrap()
                .set("G3792", value.clone())
                .unwrap();
            edit.commit().unwrap().into_package()
        };
        let a = change(&fast);
        let b = change(&slow);
        // The input predates the default publication attribute limit.
        let serialize = |p: &crate::Package| {
            let mut out = Vec::new();
            p.write_to_with_xml_attribute_limit(&mut out, 1_000_000)
                .unwrap();
            out
        };
        assert!(serialize(&a) == serialize(&b));
        assert!(
            a.inner.sheets[0]
                .scalar_rows
                .get()
                .is_some_and(Option::is_some)
        );
        assert!(
            std::str::from_utf8(a.inner.package.get_part(&part).unwrap().blob())
                .unwrap()
                .contains(r#"<c s="15" r="G3792""#)
        );
    }
}
