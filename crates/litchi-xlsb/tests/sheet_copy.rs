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

#[test]
fn copied_excel_objects_have_their_own_parts_and_tables() {
    let copy = |data: &[u8], source| {
        let book = litchi_xlsb::Package::from_bytes(data).unwrap();
        let mut edit = book.edit().unwrap();
        edit.copy_sheet(
            Position::new(source),
            Position::new(0),
            "Budget".into(),
            State::Visible,
        )
        .unwrap();
        edit.commit().unwrap().into_package()
    };
    let values = include_bytes!(
        "../../../test-data/microsoft-office/excel/excel-values-formulas-chart.xlsb"
    );
    let result = copy(values, 1);
    let book = result.workbook().unwrap();
    let original = book.tables_on_sheet(1)[0];
    let added = book.tables_on_sheet(0)[0];
    assert_ne!(added.id, original.id);
    assert_ne!(added.display_name, original.display_name);
    assert_eq!(added.columns, original.columns);
    let merged = copy(values, 2);
    let book = merged.workbook().unwrap();
    assert_eq!(book.worksheet(0).unwrap().merged_cells().len(), 1);

    let objects = copy(
        include_bytes!("../../../test-data/microsoft-office/excel/excel-conditional-drawings.xlsb"),
        0,
    );
    let book = objects.workbook().unwrap();
    assert_eq!(book.sheet_drawing(0).unwrap().drawing.anchors.len(), 2);
    let count = book.worksheet(0).unwrap().conditional_formattings().len();
    assert!(count > 0);
    assert_eq!(
        count,
        book.worksheet(1).unwrap().conditional_formattings().len()
    );

    let charts = copy(
        include_bytes!("../../../test-data/microsoft-office/excel/excel-chart-families.xlsb"),
        0,
    );
    let mut links = Vec::new();
    for part in charts
        .opc_package()
        .iter_parts()
        .filter(|p| p.content_type() == litchi_opc::constants::content_type::DML_CHART)
    {
        let xml = charts
            .opc_package()
            .get_part(part.partname())
            .unwrap()
            .blob();
        for name in ["Budget", "Line_013"] {
            if String::from_utf8_lossy(xml).contains(&format!("{name}!$B$2:$B$6")) {
                links.push(name);
            }
        }
    }
    links.sort_unstable();
    assert_eq!(links, ["Budget", "Line_013"]);
}

#[test]
fn workbook_names_of_the_source_alone_become_local_on_the_copy() {
    let mut b = Builder::new();
    for name in ["Data", "Other"] {
        let mut sheet = Worksheet::new(name);
        sheet.set_cell(0, 0, 7.);
        if name == "Data" {
            sheet.set_cell(
                0,
                1,
                CellValue::Formula {
                    formula: "Rate+Base".into(),
                    cached_value: Some(Box::new(CellValue::Float(14.))),
                    is_array: false,
                    array_range: None,
                },
            );
        }
        b.add_worksheet(sheet);
    }
    for (name, sheet) in [("Rate", 0), ("Base", 1)] {
        b.add_named_range(
            Definition::new(name.into(), None)
                .with_formula(area3d_formula(sheet, 0, 0, 0, 0).unwrap()),
        );
    }
    let mut edit = b.build().unwrap().edit().unwrap();
    edit.copy_sheet(
        Position::new(0),
        Position::new(2),
        "Budget".into(),
        State::Visible,
    )
    .unwrap();
    let after = edit.commit().unwrap().into_package();
    let names = after.workbook().unwrap().defined_name_entries().unwrap();
    let found: Vec<_> = names
        .iter()
        .map(|n| (n.name.as_str(), n.scope, n.formula.as_deref().unwrap()))
        .collect();
    assert_eq!(found.len(), 3);
    assert!(found[0].2.starts_with("Data!") && found[0].1.is_none());
    assert!(found[1].2.starts_with("Other!") && found[1].1.is_none());
    assert_eq!((found[2].0, found[2].1), ("Rate", Some(2)));
    assert!(found[2].2.starts_with("Budget!"));
}
