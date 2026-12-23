//! Print titles share a sheet-local name, separate from the print area.

use super::{NewNode, prop, props, reopen, workbook};
use litchi_ops::{Code, File, Key};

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
            formula == "(Sheet1!$A$1:$C$1048576,Sheet1!$A$2:$XFD$4)",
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
        let error = workbook()
            .set(
                "/Sheet1",
                props! {Key::wire("printTitleRows")=>rows,Key::wire("printTitleCols")=>cols},
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(
            error.property_wire(),
            Some(if rows == "1:2" {
                "printTitleCols"
            } else {
                "printTitleRows"
            })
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

#[test]
fn unsupported_existing_title_is_distinct_from_invalid_input() {
    let file = workbook()
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("name"), "_xlnm.Print_Titles")
                .prop(Key::wire("scope"), "Sheet1")
                .prop(Key::wire("ref"), "Sheet1!A5:B10"),
        )
        .unwrap()
        .file;
    let error = file
        .set("/Sheet1", props! {Key::wire("printTitleRows")=>"1:2"})
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    assert_eq!(error.property_wire(), Some("printTitleRows"));
    assert!(error.message().contains("existing Print_Titles"), "{error}");
}

#[test]
fn mixed_title_and_name_warns_about_titles_and_keeps_the_rename() {
    use litchi_ops::batch::{Options, Unsupported};
    for props in [
        props! {Key::wire("printTitleRows")=>"1:2", Key::wire("name")=>"Zed"},
        props! {Key::wire("name")=>"Zed",Key::wire("printTitleRows")=>"1:2"},
    ] {
        let file = workbook();
        let mut item = litchi_ops::BatchItem::new("set");
        item.path = Some("/Sheet1".into());
        item.props = Some(litchi_ops::Props::from_props(props).unwrap());
        let error = file.apply(&item).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("printTitleRows"));
        let commit = file
            .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
            .unwrap();
        assert_eq!(commit.value().warnings.len(), 1);
        assert_eq!(
            commit.value().warnings[0].property_wire(),
            Some("printTitleRows")
        );
        let renamed = file
            .set("/Sheet1", props! {Key::wire("name")=>"Zed"})
            .unwrap();
        assert_eq!(
            commit.file().to_bytes().unwrap(),
            renamed.to_bytes().unwrap()
        );
    }
}
