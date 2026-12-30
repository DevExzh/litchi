//! A range can have several base styles.
use super::{Must, part, prop, workbook};
use litchi_ops::{BatchMode, Key, props};
#[test]
fn mixed_styles_derive_once_per_base_and_keep_unrelated_properties() {
    let file = litchi_ops::open("../../test-data/odf/corpus/calc-cell-styles.ods").must();
    let range = "/sheet[1]/B2:B4";
    let format = props! {Key::wire("font.italic")=>true,Key::wire("numberformat")=>"mm/dd/yyyy"};
    let edit = file.edit(|tx| tx.set(range, format.clone())).must();
    for n in 2..=4 {
        let path = format!("/sheet[1]/B{n}");
        assert_eq!(prop(edit.file(), &path, "fill"), prop(&file, &path, "fill"));
        assert_eq!(
            prop(edit.file(), &path, "font.italic").as_deref(),
            Some("true")
        );
        assert_eq!(
            prop(edit.file(), &path, "numberformat").as_deref(),
            Some("mm/dd/yyyy")
        );
    }
    assert_eq!(
        part(edit.file(), "content.xml")
            .matches("<number:date-style")
            .count(),
        1
    );
    assert_eq!(
        edit.file().set(range, format).must().to_bytes().must(),
        edit.file().to_bytes().must()
    );
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .must()
            .to_bytes()
            .must(),
        file.to_bytes().must()
    );
}
#[test]
fn date_time_and_decimal_codes_survive_dump_and_replay() {
    let codes = [
        "mm/dd/yyyy",
        "dd-mm-yyyy",
        "h:mm",
        "hh:mm",
        "0.0000%",
        "#,##0.000",
        "yyyy-mm-dd hh:mm",
    ];
    let mut file = workbook();
    for (i, code) in codes.iter().enumerate() {
        let path = format!("/Sheet1/B{}", i + 1);
        let format = props! {Key::wire("numberformat")=>*code,Key::wire("value")=>42};
        file = file.set(&path, format.clone()).must();
        assert_eq!(
            file.set(&path, format).must().to_bytes().must(),
            file.to_bytes().must()
        );
    }
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = workbook().batch(file.dump().must().items(), mode).must();
        for (i, code) in codes.iter().enumerate() {
            let path = format!("/Sheet1/B{}", i + 1);
            assert_eq!(
                prop(replay.file(), &path, "numberformat").as_deref(),
                Some(*code)
            );
        }
    }
}
