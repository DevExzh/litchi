//! A durable copy must retain name scope and support exact inverse replay.

use litchi_core::{
    Position,
    sheet::{CellValue, WorkbookTrait as _},
};
use litchi_xlsb::builder::{Builder, Worksheet};
use litchi_xlsb::cell_values::{TransferLimits, structure::Patch};
use litchi_xlsb::named_ranges::{Definition, area3d_formula};
use litchi_xlsb::sheet::State;

#[test]
fn copied_local_names_target_their_own_sheet_after_replay() {
    let mut b = Builder::new();
    let mut data = Worksheet::new("Data");
    data.set_cell(0, 0, 7.);
    data.set_cell(
        0,
        1,
        CellValue::Formula {
            formula: "Rate+1".into(),
            cached_value: Some(Box::new(CellValue::Float(8.))),
            is_array: false,
            array_range: None,
        },
    );
    b.add_worksheet(data);
    b.add_named_range(
        Definition::new("Rate".into(), Some(0))
            .with_formula(area3d_formula(0, 0, 0, 0, 0).unwrap()),
    );
    let source = b.build().unwrap();
    let mut edit = source.edit().unwrap();
    edit.copy_sheet(
        Position::new(0),
        Position::new(0),
        "Budget".into(),
        State::Visible,
    )
    .unwrap();
    let result = edit.commit().unwrap();
    let wire = result.patch().to_bytes(TransferLimits::DEFAULT).unwrap();
    let patch = Patch::from_bytes(
        &wire,
        TransferLimits::DEFAULT,
        litchi_xlsb::raw::Limits::DEFAULT,
    )
    .unwrap();
    let after = source.apply(&patch).unwrap().into_package();
    assert_eq!(
        after.to_bytes().unwrap(),
        result.package().to_bytes().unwrap()
    );
    let book = after.workbook().unwrap();
    assert_eq!(book.worksheet_names(), ["Budget", "Data"]);
    let names = book.defined_name_entries().unwrap();
    assert_eq!(names.len(), 2);
    for (i, name) in names.iter().enumerate() {
        let sheet = book.worksheet_names()[1 - i].as_str();
        assert_eq!(name.name, "Rate");
        assert_eq!(name.scope, Some(1 - i));
        assert!(
            name.formula
                .as_ref()
                .unwrap()
                .starts_with(&format!("{sheet}!$A$1"))
        );
    }
    assert_eq!(
        after
            .apply(&patch.inverse())
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        source.to_bytes().unwrap()
    );
}
