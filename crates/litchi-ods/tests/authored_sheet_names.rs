use litchi_ods::{Package, Sheet};

#[test]
fn control_characters_are_rejected_before_staging_sheet_inserts() {
    let book = Package::new().unwrap();
    let mut edit = book.edit().unwrap();
    for name in ["\n", "Q1\tBudget", "A\rB", "A\u{7f}B"] {
        assert!(Sheet::new(name).is_err(), "{name:?}");
        let mut sheet = Sheet::new("Budget").unwrap();
        sheet.name = name.into();
        assert!(edit.append_sheet(&sheet).is_err(), "{name:?}");
    }
    edit.append_sheet(&Sheet::new("New sheet").unwrap())
        .unwrap();
    edit.commit().unwrap();
}
