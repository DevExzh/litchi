//! Print titles share a sheet-local name, separate from the print area.

use super::{NewNode, prop, props, reopen, workbook};
use litchi_ops::{File, Key};

fn titles(file: &File) -> String {
    let book = litchi_xlsb::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let names = book.workbook().unwrap().defined_name_entries().unwrap();
    let matching: Vec<_> = names
        .iter()
        .filter(|n| n.name == "Print_Titles" && n.built_in && n.scope == Some(0))
        .collect();
    assert_eq!(matching.len(), 1);
    matching[0].formula.clone().unwrap()
}

#[test]
fn repeat_rows_and_columns_independently() {
    let start = workbook()
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("name"), "Totals")
                .prop(Key::wire("ref"), "Sheet1!$B$1:$B$2"),
        )
        .unwrap()
        .file
        .set("/Sheet1", props! {Key::wire("printArea")=>"A1:E20"})
        .unwrap();
    for (eager, props) in [
        (
            false,
            props! {Key::wire("printTitleRows")=>"$1:$2",Key::wire("printTitleCols")=>"A:C"},
        ),
        (
            true,
            props! {Key::wire("printTitleCols")=>"$A:$C",Key::wire("printTitleRows")=>"1:2"},
        ),
    ] {
        let file = reopen(&start, eager);
        let edit = file
            .edit(|tx| {
                tx.set("/Sheet1", props)?;
                Ok(())
            })
            .unwrap();
        let saved = reopen(edit.file(), eager);
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
        let same = saved
            .set("/Sheet1", props! {Key::wire("printTitleRows")=>"1:2"})
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), saved.to_bytes().unwrap());
        let changed = same
            .set("/Sheet1", props! {Key::wire("printTitleRows")=>"2:4"})
            .unwrap();
        let formula = titles(&changed);
        assert!(
            formula.contains("$A$2:$XFD$4") && formula.contains("$A$1:$C$1048576"),
            "{formula}"
        );
        assert_eq!(
            prop(&changed, "/Sheet1", "printArea"),
            prop(&file, "/Sheet1", "printArea")
        );
        assert_eq!(
            prop(&changed, "/namedrange[1]", "ref"),
            prop(&file, "/namedrange[1]", "ref")
        );
    }
}

#[test]
fn invalid_bands_reject_the_whole_request() {
    for (rows, cols) in [
        ("2:1", "A:B"),
        ("0:1", "A:B"),
        ("1:2", "C:A"),
        ("1:2", "XFE:XFE"),
    ] {
        assert!(
            workbook()
                .set(
                    "/Sheet1",
                    props! {Key::wire("printTitleRows")=>rows,Key::wire("printTitleCols")=>cols}
                )
                .is_err()
        );
    }
    assert!(
        workbook()
            .set(
                "/Sheet1",
                props! {Key::wire("printTitleCols")=>"A:B",Key::wire("PRINTTITLECOLS")=>"B:C"}
            )
            .is_err()
    );
}

#[test]
fn excel_title_union_keeps_other_defined_names_byte_identical() {
    use litchi_xlsb::raw::{Limits, Records, kind};

    fn other_names(bytes: &[u8]) -> Vec<Vec<u8>> {
        let package = litchi_xlsb::Package::from_bytes(bytes).unwrap();
        let book = package.opc_package().main_document_part().unwrap();
        let mut records = Records::new(book.blob(), Limits::DEFAULT)
            .map(Result::unwrap)
            .filter(|r| r.kind() == kind::NAME);
        package
            .workbook()
            .unwrap()
            .defined_name_entries()
            .unwrap()
            .iter()
            .map(|entry| (entry, records.next().unwrap()))
            .filter(|(entry, _)| entry.name != "Print_Titles")
            .map(|(_, record)| record.payload().to_vec())
            .collect()
    }

    let bytes =
        include_bytes!("../../../../test-data/microsoft-office/excel/excel-interaction-print.xlsb");
    let book = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/excel/excel-interaction-print.xlsb"
    ))
    .unwrap();
    let same = book
        .set("/sheet[1]", props! {Key::wire("printTitleRows")=>"1:1"})
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), bytes);
    let changed = book
        .set("/sheet[1]", props! {Key::wire("printTitleCols")=>"A:E"})
        .unwrap();
    assert_eq!(
        other_names(&changed.to_bytes().unwrap()),
        other_names(bytes)
    );
    let formula = titles(&changed);
    assert!(
        formula.contains("$A$1:$E$1048576") && formula.contains("$A$1:$XFD$1"),
        "{formula}"
    );
}

#[test]
fn setting_titles_from_a_path_keeps_every_other_part() {
    fn parts(bytes: &[u8]) -> std::collections::BTreeMap<String, Vec<u8>> {
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
        (0..archive.len())
            .filter_map(|index| {
                let mut entry = archive.by_index(index).unwrap();
                let name = entry.name().unwrap().into_owned();
                if name == "xl/workbook.bin" {
                    return None;
                }
                let mut data = Vec::new();
                std::io::Read::read_to_end(&mut entry, &mut data).unwrap();
                Some((name, data))
            })
            .collect()
    }
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/excel/excel-interaction-print.xlsb"
    );
    let book = litchi_ops::open(path).unwrap();
    let changed = book
        .set("/sheet[1]", props! {Key::wire("printTitleRows")=>"1:4"})
        .unwrap();
    let after = parts(&changed.to_bytes().unwrap());
    let before = parts(&std::fs::read(path).unwrap());
    assert_eq!(before.len(), after.len());
    for (name, data) in before {
        assert!(after.get(&name) == Some(&data), "changed {name}");
    }
}
