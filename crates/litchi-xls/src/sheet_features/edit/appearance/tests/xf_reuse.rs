//! Reuse of existing cell formats and the format table limit.

use super::*;

#[test]
fn full_xf_table_still_allows_reuse() {
    let edit = fixture(false);
    let globals = globals(&edit.stream).unwrap();
    let mut styles = Styles::read(&edit.stream, &globals).unwrap();
    let mut change = CellAppearance::default();
    change.format.text_rotation = Some(255);
    let index = styles.change(15, &change, None).unwrap();
    styles.xfs.resize(
        crate::writer::formatting::MAX_XF_RECORDS_WITH_XFCRC,
        styles.xfs[15].clone(),
    );
    assert_eq!(styles.change(15, &change, None).unwrap(), index);
    change.format.text_rotation = Some(45);
    assert!(matches!(
        styles.change(15, &change, None),
        Err(Error::Records(crate::Error::TooMany { .. }))
    ));
}

#[test]
fn mixed_format_changes_reuse_a_private_extended_xf() {
    let bytes = include_bytes!(
        "../../../../../../../test-data/microsoft-office/excel/excel-formula-owners.xls"
    );
    let package = crate::Package::from_bytes(bytes).unwrap();
    let mut edit = package.edit_sheet_features().unwrap();
    edit.ensure_ready().unwrap();
    let read = |edit: &Edit| Styles::read(&edit.stream, &globals(&edit.stream).unwrap()).unwrap();
    let before = read(&edit);
    let change = CellAppearance {
        number_format: Some("0.00".into()),
        format: FormatChange {
            text_rotation: Some(90),
            border_all: Some(crate::BorderStyle::Medium),
            ..Default::default()
        },
        ..Default::default()
    };
    for col in [2, 3] {
        edit.set_cell_appearance(&[(0, Reference::new(2, col).unwrap())], &change)
            .unwrap();
    }
    let after = read(&edit);
    let count = before.xfs.len();
    assert_eq!(after.xfs.len(), count + 1);
    assert_eq!(after.xfs[..count], before.xfs);
    let (new, original) = after.formatting.xf_extensions().split_last().unwrap();
    assert_eq!(original, before.formatting.xf_extensions());
    assert_eq!(new.xf_index() as usize, count);
    assert_eq!(
        new.properties(),
        original
            .iter()
            .find(|e| e.xf_index() == 15)
            .unwrap()
            .properties()
    );
    edit.commit().unwrap();
}
