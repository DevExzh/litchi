use std::fs::File;

use litchi_xls::{
    CompatibilityProfile, EditError, OpenOptions, Package,
    cell_values::{Reference, Value},
    raw::Reader,
};

#[test]
fn parses_poi_simple_and_multirow_indexes() {
    let simple_path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/poi/test-data/spreadsheet/Simple.xls"
    );
    let workbook = Reader::new(File::open(simple_path).unwrap()).unwrap();
    let index = workbook
        .xls_worksheet(0)
        .unwrap()
        .row_block_index()
        .unwrap()
        .unwrap();
    assert_eq!(
        (
            index.index_record().first_data_row(),
            index.index_record().last_data_row_exclusive()
        ),
        (0, 1)
    );
    assert_eq!(index.index_record().default_column_width_position(), 1_638);
    assert_eq!(index.blocks().len(), 1);
    assert_eq!(index.blocks()[0].dbcell().record_position(), 1_696);
    assert_eq!(index.first_cell_position(0), Some(1_682));

    let multi_path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/poi/test-data/spreadsheet/48968.xls"
    );
    let workbook = Reader::new(File::open(multi_path).unwrap()).unwrap();
    let index = workbook
        .xls_worksheet(0)
        .unwrap()
        .row_block_index()
        .unwrap()
        .unwrap();
    assert_eq!(
        (
            index.index_record().first_data_row(),
            index.index_record().last_data_row_exclusive()
        ),
        (0, 29)
    );
    assert_eq!(index.blocks().len(), 1);
    assert_eq!(index.blocks()[0].indexed_rows().len(), 24);
    assert_eq!(index.blocks()[0].dbcell().record_position(), 17_918);
    assert_eq!(index.first_cell_position(0), Some(16_491));
    assert_eq!(index.first_cell_position(8), None);
    assert_eq!(index.first_cell_position(28), Some(17_856));
}

#[test]
fn parses_real_sparse_and_rowless_dbcell_blocks() {
    let sparse_path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/ole/xls/ConditionalFormattingSamples.xls"
    );
    // The strict profile ignores the stale flag and records the repair; the
    // explicit profile keeps it.
    let strict = Reader::new(File::open(sparse_path).unwrap()).unwrap();
    assert!(
        strict
            .sheet(13)
            .and_then(litchi_xls::SheetMetadata::parsed_worksheet_index)
            .is_some(),
        "strict workbook parsing reads the formula and ignores its stale fShrFmla flag"
    );
    assert!(strict.tolerance_report().defects().iter().any(|defect| {
        defect.defect()
            == litchi_xls::Defect::Worksheet(litchi_xls::WorksheetDefect::SharedFormulaFlag)
    }));
    let compatibility_profile = CompatibilityProfile::SharedFormulaFlagWithoutPtgExpV1;
    let workbook = Reader::new_with_options(
        File::open(sparse_path).unwrap(),
        OpenOptions::new().compatibility_profile(compatibility_profile),
    )
    .unwrap();
    let worksheet_index = workbook
        .sheet(13)
        .and_then(litchi_xls::SheetMetadata::parsed_worksheet_index)
        .expect("workbook tab 13 must project to a parsed worksheet");
    let worksheet = workbook.xls_worksheet(worksheet_index).unwrap();
    let defect = worksheet
        .formula_metadata_defects()
        .iter()
        .find(|defect| {
            matches!(
                defect,
                litchi_xls::formula_metadata::Defect::SharedFlagWithoutPtgExp { .. }
            )
        })
        .copied()
        .expect("the selected profile must report the preserved Formula defect");
    let _: litchi_xls::formula_metadata::Cell = defect.cell();
    assert_eq!(defect.compatibility_profile(), compatibility_profile);
    assert_eq!(
        compatibility_profile.provenance(),
        "Apache POI spreadsheet test-data corpus mirror; original producer unknown"
    );
    let index = worksheet.row_block_index().unwrap().unwrap();
    assert_eq!(
        (
            index.index_record().first_data_row(),
            index.index_record().last_data_row_exclusive()
        ),
        (1, 92)
    );
    assert_eq!(index.blocks().len(), 3);
    assert!(index.blocks()[1].indexed_rows().is_empty());
    assert!(index.blocks()[1].dbcell().first_row_position().is_none());
    assert!(index.blocks()[1].dbcell().cell_offsets().is_empty());
}

#[test]
fn empty_sheet_with_legacy_dimension_extent_reports_typed_data_error() {
    let bytes = include_bytes!(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/govdocs1/xls/216485.xls"
    ));
    let package = Package::from_bytes(bytes).unwrap();
    let mut edit = package.edit().unwrap();
    let error = edit
        .set_value(0usize, Reference::new(0, 0).unwrap(), Value::Number(1.0))
        .unwrap_err();
    assert!(matches!(error, EditError::CellValues(_)));
    assert!(!error.to_string().contains("XLS edit invariant failed"));
}
